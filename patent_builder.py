#!/usr/bin/env python3
"""Build an editable patent-application draft from local research files.

Supported inputs: DOCX, PDF, XLSX/XLSM, CSV/TSV, SDF/MOL and plain text.
The program never silently invents missing experimental data.  LLM output is
optional and is grounded in a compact JSON representation of parsed facts.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import load_workbook
from pypdf import PdfReader


SUPPORTED = {".docx", ".pdf", ".xlsx", ".xlsm", ".csv", ".tsv", ".sdf", ".mol", ".txt", ".md"}
SECTION_TITLES = [
    "TECHNICAL FIELD",
    "BACKGROUND",
    "SUMMARY",
    "DETAILED DESCRIPTION",
    "EXAMPLES",
    "CLAIMS",
]
PATENT_TITLE = "SMALL MOLECULE INHIBITORS OF UBIQUITIN SPECIFIC PROTEASE 1 USP1 AND USES THEREOF"


@dataclass
class SourceFragment:
    source: str
    location: str
    kind: str
    text: str


@dataclass
class CompoundRecord:
    patent_id: int
    source_ids: list[str] = field(default_factory=list)
    molblock: str = ""
    properties: dict[str, str] = field(default_factory=dict)
    synthesis: list[str] = field(default_factory=list)
    provenance: list[dict[str, str]] = field(default_factory=list)


def clean_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def expand_inputs(paths: Iterable[str]) -> list[Path]:
    result: list[Path] = []
    for raw in paths:
        path = Path(raw).expanduser().resolve()
        if not path.exists():
            raise FileNotFoundError(f"Input does not exist: {path}")
        candidates = sorted(path.rglob("*")) if path.is_dir() else [path]
        result.extend(p for p in candidates if p.is_file() and p.suffix.lower() in SUPPORTED)
    unique: list[Path] = []
    seen: set[Path] = set()
    for path in result:
        if path not in seen:
            seen.add(path)
            unique.append(path)
    if not unique:
        raise ValueError("No supported input files found")
    return unique


def parse_docx(path: Path) -> list[SourceFragment]:
    doc = Document(path)
    out: list[SourceFragment] = []
    for i, paragraph in enumerate(doc.paragraphs, 1):
        text = clean_text(paragraph.text)
        if text:
            out.append(SourceFragment(path.name, f"paragraph {i}", "text", text))
    for ti, table in enumerate(doc.tables, 1):
        for ri, row in enumerate(table.rows, 1):
            values = [clean_text(cell.text) for cell in row.cells]
            if any(values):
                out.append(SourceFragment(path.name, f"table {ti}, row {ri}", "table", " | ".join(values)))
    return out


def extract_docx_images(path: Path) -> list[bytes]:
    """Return embedded Word images in document package order."""
    with zipfile.ZipFile(path) as archive:
        names = [name for name in archive.namelist() if name.startswith("word/media/")]
        names.sort(key=lambda name: int(re.search(r"(\d+)", Path(name).stem).group(1)) if re.search(r"(\d+)", Path(name).stem) else 10**9)
        return [archive.read(name) for name in names]


def find_structures_docx(sources: list[Path], explicit: str | None) -> Path | None:
    if explicit:
        path = Path(explicit).expanduser().resolve()
        if not path.exists():
            raise FileNotFoundError(f"Structures DOCX does not exist: {path}")
        return path
    candidates = [p for p in sources if p.suffix.lower() == ".docx" and len(extract_docx_images(p)) >= 5]
    local = Path("build_docx/patent_structures (что вышло при запуске на данных).docx").resolve()
    if local.exists():
        candidates.append(local)
    return candidates[0] if candidates else None


def parse_pdf(path: Path) -> list[SourceFragment]:
    out: list[SourceFragment] = []
    for i, page in enumerate(PdfReader(str(path)).pages, 1):
        text = clean_text(page.extract_text() or "")
        if text:
            out.append(SourceFragment(path.name, f"page {i}", "text", text))
    return out


def parse_sheet(path: Path) -> tuple[list[SourceFragment], list[dict[str, Any]]]:
    fragments: list[SourceFragment] = []
    rows: list[dict[str, Any]] = []
    if path.suffix.lower() in {".csv", ".tsv"}:
        delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
        with path.open(encoding="utf-8-sig", newline="") as stream:
            data = list(csv.reader(stream, delimiter=delimiter))
        header_index = next((i for i, row in enumerate(data) if sum(bool(clean_text(v)) for v in row) >= 2), 0)
        headers = [clean_text(v) or f"column_{i+1}" for i, v in enumerate(data[header_index])]
        for ri, values in enumerate(data[header_index + 1 :], header_index + 2):
            record = {headers[i]: values[i] if i < len(values) else None for i in range(len(headers))}
            if any(clean_text(v) for v in record.values()):
                rows.append(record)
                fragments.append(SourceFragment(path.name, f"row {ri}", "table", json.dumps(record, ensure_ascii=False)))
        return fragments, rows

    wb = load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        values = list(ws.iter_rows(values_only=True))
        header_index = next((i for i, row in enumerate(values) if sum(v is not None for v in row) >= 2), 0)
        headers = [clean_text(v) or f"column_{i+1}" for i, v in enumerate(values[header_index])]
        for ri, value_row in enumerate(values[header_index + 1 :], header_index + 2):
            record = {headers[i]: value_row[i] if i < len(value_row) else None for i in range(len(headers))}
            if any(v is not None and clean_text(v) for v in record.values()):
                record["__sheet__"] = ws.title
                record["__row__"] = ri
                rows.append(record)
                fragments.append(SourceFragment(path.name, f"{ws.title}!{ri}", "table", json.dumps(record, ensure_ascii=False, default=str)))
    return fragments, rows


def parse_sdf(path: Path) -> tuple[list[SourceFragment], list[dict[str, Any]]]:
    text = path.read_text(encoding="utf-8", errors="replace")
    blocks = [b.strip() for b in text.split("$$$$") if b.strip()] if path.suffix.lower() == ".sdf" else [text.strip()]
    records: list[dict[str, Any]] = []
    fragments: list[SourceFragment] = []
    for index, block in enumerate(blocks, 1):
        lines = block.splitlines()
        props: dict[str, str] = {}
        for match in re.finditer(r">\s*<([^>]+)>[^\n]*\n(.*?)(?=\n\s*\n|\Z)", block, flags=re.S):
            props[clean_text(match.group(1))] = clean_text(match.group(2))
        title = clean_text(lines[0] if lines else "") or str(index)
        record = {"index": index, "title": title, "molblock": block, "properties": props, "source": path.name}
        records.append(record)
        fragments.append(SourceFragment(path.name, f"record {index}", "structure", f"Compound {title}; properties: {json.dumps(props, ensure_ascii=False)}"))
    return fragments, records


def parse_inputs(paths: list[Path]) -> tuple[list[SourceFragment], list[dict[str, Any]], list[dict[str, Any]]]:
    fragments: list[SourceFragment] = []
    sheet_rows: list[dict[str, Any]] = []
    structures: list[dict[str, Any]] = []
    for path in paths:
        suffix = path.suffix.lower()
        if suffix == ".docx":
            fragments.extend(parse_docx(path))
        elif suffix == ".pdf":
            fragments.extend(parse_pdf(path))
        elif suffix in {".xlsx", ".xlsm", ".csv", ".tsv"}:
            parsed, rows = parse_sheet(path)
            fragments.extend(parsed)
            sheet_rows.extend(rows)
        elif suffix in {".sdf", ".mol"}:
            parsed, records = parse_sdf(path)
            fragments.extend(parsed)
            structures.extend(records)
        else:
            fragments.append(SourceFragment(path.name, "full file", "text", clean_text(path.read_text(encoding="utf-8", errors="replace"))))
    return fragments, sheet_rows, structures


def first_identifier(record: dict[str, Any]) -> str | None:
    for key, value in record.items():
        if key.startswith("__") or value in (None, ""):
            continue
        if re.search(r"(^|\b)(№|no\.?|number|compound|соединени)", key, flags=re.I):
            match = re.search(r"\d+", clean_text(value))
            if match:
                return match.group(0)
    return None


def build_compounds(structures: list[dict[str, Any]], rows: list[dict[str, Any]] | None = None) -> list[CompoundRecord]:
    """Соединения нумеруются подряд по порядку записей SDF (Compound 1…N).
    Данные берутся только из структурного файла; сторонние таблицы активностей не используются."""
    compounds = [CompoundRecord(patent_id=i + 1) for i in range(len(structures))]
    for i, structure in enumerate(structures):
        target = compounds[i]
        target.molblock = structure["molblock"]
        target.properties = structure["properties"]
        title = structure["title"]
        if title and not title.lower().endswith(".sdf"):
            target.source_ids.append(title)
        target.provenance.append({"file": structure["source"], "location": f"record {i+1}"})
    return compounds


def compact_facts(fragments: list[SourceFragment], compounds: list[CompoundRecord], max_chars: int) -> dict[str, Any]:
    selected: list[dict[str, str]] = []
    used = 0
    for fragment in fragments:
        item = asdict(fragment)
        encoded = json.dumps(item, ensure_ascii=False)
        if used + len(encoded) > max_chars:
            break
        selected.append(item)
        used += len(encoded)
    return {
        "compounds": [
            {
                "patent_id": c.patent_id,
                "source_ids": c.source_ids,
                "properties": c.properties,
                "provenance": c.provenance,
            }
            for c in compounds
        ],
        "source_fragments": selected,
        "truncated": len(selected) < len(fragments),
    }


PROVIDERS = {
    "groq": {"env": "GROQ_API_KEY", "model": "openai/gpt-oss-120b", "url": "https://api.groq.com/openai/v1/chat/completions"},
    "openai": {"env": "OPENAI_API_KEY", "model": "gpt-4o-mini", "url": "https://api.openai.com/v1/chat/completions"},
    "gemini": {"env": "GEMINI_API_KEY", "model": "gemini-2.5-flash", "url": None},
}


class LLMClient:
    def __init__(self, provider: str, model: str | None, timeout: int = 120):
        if provider not in PROVIDERS:
            raise RuntimeError(f"Unknown LLM provider: {provider}")
        cfg = PROVIDERS[provider]
        self.provider = provider
        self.model = model or cfg["model"]
        self.timeout = timeout
        self.api_key = os.getenv(cfg["env"])
        if not self.api_key:
            raise RuntimeError(f"Set {cfg['env']} or use --no-llm")

    def generate(self, system: str, prompt: str) -> str:
        if self.provider in ("groq", "openai"):
            headers = {"Authorization": f"Bearer {self.api_key}", "Content-Type": "application/json"}
            body = {"model": self.model, "messages": [{"role": "system", "content": system}, {"role": "user", "content": prompt}]}
            if self.provider == "groq":
                body["temperature"] = 0.1  # новые модели OpenAI принимают только температуру по умолчанию
            data = self._post_json(PROVIDERS[self.provider]["url"], headers, body)
            return data["choices"][0]["message"]["content"].strip()
        query = urllib.parse.urlencode({"key": self.api_key})
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{self.model}:generateContent?{query}"
        body = {"system_instruction": {"parts": [{"text": system}]}, "contents": [{"parts": [{"text": prompt}]}], "generationConfig": {"temperature": 0.1}}
        data = self._post_json(url, {"Content-Type": "application/json"}, body)
        return data["candidates"][0]["content"]["parts"][0]["text"].strip()

    def _post_json(self, url: str, headers: dict[str, str], body: dict[str, Any]) -> dict[str, Any]:
        request = urllib.request.Request(
            url,
            data=json.dumps(body, ensure_ascii=False).encode("utf-8"),
            headers=headers,
            method="POST",
        )
        with urllib.request.urlopen(request, timeout=self.timeout) as response:
            return json.loads(response.read().decode("utf-8"))


def deterministic_sections(fragments: list[SourceFragment], compounds: list[CompoundRecord]) -> dict[str, str]:
    """Черновые тексты разделов без LLM: только то, что следует из структур и записок."""
    n = len(compounds)
    n_syn = sum(1 for c in compounds if c.synthesis)
    background = (
        "Ubiquitin specific protease 1 participates in DNA damage repair. Compounds and pharmaceutical compositions targeting USP1, "
        "and methods of treating diseases associated with USP1 activity, including certain cancers, remain an area of active development. "
        "Accordingly, there is a need for additional small molecule inhibitors of USP1 and for compositions and methods employing such inhibitors."
    )
    summary = (
        f"The present disclosure relates to a family of small molecules represented by {n} specifically disclosed compounds and by the generalized Formula (I). "
        "The compounds are intended as inhibitors of ubiquitin specific protease 1 (USP1). "
        "The disclosure also provides pharmaceutically acceptable salts of the compounds, pharmaceutical compositions containing them, and uses associated with USP1 inhibition."
    )
    detailed = (
        "As used herein, the term compound refers to a specific chemical structure supplied in the structure file. "
        f"The compounds are numbered consecutively from Compound 1 through Compound {n}. "
        "A generalized Markush representation (Formula (I)) and its variable positions are defined below. "
        "A pharmaceutically acceptable salt includes a salt that retains the desired biological activity of the parent compound and is suitable for pharmaceutical use."
    )
    examples = (
        f"Synthesis procedures and analytical data are provided for {n_syn} of the {n} compounds; the remaining compounds are prophetic examples."
    )
    claims = (
        "1. A compound of Formula (I) shown below, or a pharmaceutically acceptable salt thereof, wherein the variables are as defined below.\n"
        f"2. The compound of claim 1, wherein the compound is selected from Compounds 1 to {n}, or a pharmaceutically acceptable salt thereof.\n"
        "3. A pharmaceutical composition comprising the compound of claim 1 and a pharmaceutically acceptable carrier.\n"
        "4. A method of inhibiting ubiquitin specific protease 1, comprising contacting USP1 with the compound of claim 1 or a pharmaceutically acceptable salt thereof.\n"
        "5. A method of treating cancer, comprising administering to a subject in need thereof an effective amount of the compound of claim 1 or a pharmaceutically acceptable salt thereof.\n"
        "6. The method of claim 5, wherein the cancer is associated with impaired DNA repair."
    )
    return {
        "TECHNICAL FIELD": "The present disclosure relates to medicinal chemistry, small molecule inhibitors of ubiquitin specific protease 1, pharmaceutical compositions, and their use in the treatment of oncological diseases, in particular diseases associated with impaired DNA repair.",
        "BACKGROUND": background,
        "SUMMARY": summary,
        "DETAILED DESCRIPTION": detailed,
        "EXAMPLES": examples,
        "CLAIMS": claims,
    }


def _llm_call(client: "LLMClient", system: str, prompt: str) -> str:
    for attempt in range(3):
        try:
            return client.generate(system, prompt)
        except urllib.error.HTTPError as exc:
            if exc.code == 429 and attempt < 2:
                time.sleep(2 ** attempt * 5)
                continue
            raise
    return ""


def _signature(paragraph: str) -> tuple[str, ...] | None:
    """Подпись абзаца по числам (массы, объёмы, температуры): одинаковые методики в разных записках дают одинаковую подпись."""
    nums = tuple(sorted(numeric_tokens(paragraph)))
    return nums if len(re.findall(r"\d+(?:[.,]\d+)?", paragraph)) >= 4 else None


def split_common_intermediates(compounds: list[CompoundRecord]) -> tuple[list[list[str]], dict[int, list[str]]]:
    """Находит цепочки абзацев, которые повторяются в записках нескольких соединений (синтез общих промежуточных продуктов).
    Возвращает список общих блоков (по одному представителю) и для каждого соединения его абзацы, где общий блок заменён
    ссылкой «Intermediate X»."""
    paras = {c.patent_id: list(c.synthesis) for c in compounds if c.synthesis}
    raw = {cid: [_signature(p) for p in ps] for cid, ps in paras.items()}
    # один и тот же этап может быть записан с данными ЯМР и без них: такие подписи (вложенные друг в друга) считаем одним этапом,
    # а в качестве текста берём самый полный вариант
    uniq = sorted({sg for ss in raw.values() for sg in ss if sg is not None}, key=len, reverse=True)
    canon_of: dict[tuple, tuple] = {}
    canon_list: list[tuple] = []
    for sg in uniq:
        for cn in canon_list:
            if set(sg) <= set(cn) and len(sg) >= 0.5 * len(cn):
                canon_of[sg] = cn
                break
        else:
            canon_list.append(sg)
            canon_of[sg] = sg
    sigs = {cid: [canon_of.get(sg) if sg is not None else None for sg in ss] for cid, ss in raw.items()}
    rep_text: dict[tuple, str] = {}
    for cid, ps in paras.items():
        for sg, text in zip(raw[cid], ps):
            if sg is not None and canon_of[sg] == sg and sg not in rep_text:
                rep_text[sg] = text
    holders: dict[tuple, set[int]] = {}
    for cid, ss in sigs.items():
        for sg in ss:
            if sg is not None:
                holders.setdefault(sg, set()).add(cid)
    shared = {sg for sg, ids in holders.items() if len(ids) >= 2}
    # абзацы a→b сливаются в один блок, только если во всех записках за a сразу идёт b (и перед b стоит именно a)
    succ: dict[tuple, set] = {}
    pred: dict[tuple, set] = {}
    for cid, ss in sigs.items():
        for k, sg in enumerate(ss):
            if sg in shared:
                nxt = ss[k + 1] if k + 1 < len(ss) and ss[k + 1] in shared else None
                prv = ss[k - 1] if k > 0 and ss[k - 1] in shared else None
                succ.setdefault(sg, set()).add(nxt)
                pred.setdefault(sg, set()).add(prv)

    def linked(a, b) -> bool:
        return succ.get(a) == {b} and pred.get(b) == {a}

    registry: dict[tuple, int] = {}
    blocks: list[list[str]] = []
    result: dict[int, list[str]] = {}
    for cid, ps in paras.items():
        out: list[str] = []
        i = 0
        while i < len(ps):
            if sigs[cid][i] in shared:
                j = i + 1
                while j < len(ps) and sigs[cid][j] in shared and linked(sigs[cid][j - 1], sigs[cid][j]):
                    j += 1
                key = tuple(sigs[cid][i:j])
                if key not in registry:
                    registry[key] = len(blocks)
                    blocks.append([rep_text[sg] for sg in key])
                label = chr(ord("A") + registry[key]) if registry[key] < 26 else str(registry[key] + 1)
                out.append(f"Intermediate {label} was prepared as described in the section Preparation of Intermediates (Intermediate {label}).")
                i = j
            else:
                out.append(ps[i])
                i += 1
        result[cid] = out
    return blocks, result


def build_examples(client: "LLMClient | None", compounds: list[CompoundRecord], bio_paragraphs: list[str],
                   general: list[tuple[str, list[str]]] | None = None, assays: list[tuple[str, list[str]]] | None = None) -> dict[str, Any]:
    """Раздел EXAMPLES: общие промежуточные продукты описываются один раз («Preparation of Intermediates»), затем по одному
    примеру на каждое соединение с описанным синтезом и описание биологических методов. С LLM текст переводится на английский;
    без LLM берётся исходный текст записок с пометкой о необходимости перевода."""
    system = (
        "You convert laboratory notes into a patent EXAMPLE in formal English. Translate faithfully and keep EVERY number, unit, "
        "reagent, solvent, temperature, time, yield, m/z value and NMR peak exactly as in the source. Never add, infer or round any fact. "
        "Do not mention 'notes', 'source' or 'original' documents, spreadsheets or files, and omit internal remarks of the authors "
        "(e.g. that nothing needs to be changed, or where data were exported). If a detail is missing in the source, simply omit it; do not write placeholders. "
        "Return plain text paragraphs separated by blank lines, no Markdown."
    )
    notes: list[dict[str, str]] = []
    blocks, per_compound = split_common_intermediates(compounds)

    def convert(task: str, source: str, marker: str) -> str:
        if client is None:
            return f"{marker}\n\n[TRANSLATION REQUIRED: text as written in the source note]\n\n{source}"
        text = _llm_call(client, system, f"{task}\n\nNOTES:\n{source}").strip() or source
        text, found = sanitize_example(text)
        notes.extend({"severity": "review", "message": f"{marker}: {f}"} for f in found)
        return text

    def titled(items: list[tuple[str, list[str]]] | None) -> str:
        out = []
        for title, paras in items or []:
            if paras:
                out.append(f"{title}\n\n" + convert(f"Write the section '{title}' from the notes below. State no results.", "\n\n".join(paras), title))
        return "\n\n".join(out)

    general_text = titled(general)
    assays_text = titled(assays)
    intermediates: list[str] = []
    for idx, block in enumerate(blocks):
        label = chr(ord("A") + idx) if idx < 26 else str(idx + 1)
        intermediates.append(convert(
            f"Write the procedure 'Intermediate {label}' from the notes below. Preserve all steps and analytical data.",
            "\n\n".join(block), f"Intermediate {label}"))
    intro = ""
    if intermediates:
        intro = "Preparation of Intermediates\n\n" + "\n\n".join(intermediates)

    by_compound: dict[int, str] = {}
    for c in compounds:
        if not c.synthesis:
            continue
        source = "\n\n".join(per_compound[c.patent_id])
        by_compound[c.patent_id] = convert(
            f"Write 'Example {c.patent_id}: Synthesis of Compound {c.patent_id}' from the notes below. Use the patent compound number {c.patent_id} "
            f"for the final product. Preserve all steps and analytical data. Keep sentences of the form 'Intermediate X was prepared as described in the section Preparation of Intermediates' unchanged.",
            source, f"Example {c.patent_id}: Synthesis of Compound {c.patent_id}")
    bio = ""
    if bio_paragraphs:
        source = "\n\n".join(bio_paragraphs)
        bio = convert("Write the section 'Biological Assays' (enzymatic and cellular assay protocols) from the notes below. "
                      "Do not state any results: none were provided.", source, "Biological Assays")
    if assays_text:
        bio = assays_text
    parts = ([general_text] if general_text else []) + ([intro] if intro else []) + [t for _, t in sorted(by_compound.items())] + ([bio] if bio else [])
    return {"by_compound": by_compound, "bio": bio, "intermediates": intro, "general": general_text, "text": "\n\n".join(parts), "notes": notes}


# ---------- очистка и проверка текста ----------
SERVICE_PHRASES = [
    "precursor", "evidence", "documentation", "source material", "provided files", "original note", "source note",
    "laboratory note", "lab note", "lack of", "not discussed", "not provided",
    "warranting", "future investigation", "accompanying document", "draft", "[NOT SPECIFIED]", "[REVIEW REQUIRED",
]
BACKGROUND_BANNED = ["was evaluated", "were evaluated", "was tested", "were tested", "Compound 1 ", "IC50"]
ELEMENT_WORDS = {"boron": "B", "silicon": "Si", "phosphorus": "P", "selenium": "Se", "iodine": "I", "bromine": "Br",
                 "chlorine": "Cl", "fluorine": "F", "sulfur": "S", "sulphur": "S", "nitrogen": "N", "oxygen": "O"}


def strip_heading(title: str, text: str) -> str:
    """LLM иногда повторяет заголовок раздела в первой строке: убираем его."""
    lines = text.strip().splitlines()
    while lines and re.sub(r"[^a-z ]", "", lines[0].lower()).strip() == title.lower():
        lines.pop(0)
    return "\n".join(lines).strip()


def sanitize_example(text: str) -> tuple[str, list[str]]:
    """Убирает из текста примера служебные оговорки модели; возвращает текст и список замечаний для проверки человеком."""
    notes: list[str] = []
    if "[NOT SPECIFIED]" in text:
        count = text.count("[NOT SPECIFIED]")
        text = re.sub(r"\s*[;,]\s*[^.;]*?\[NOT SPECIFIED\]", "", text)
        text = re.sub(r"[^.]*\[NOT SPECIFIED\][^.]*\.\s*", "", text)
        text = text.replace("[NOT SPECIFIED]", "")
        notes.append(f"В примере убрано {count} оговорок о неуказанных данных (например, температура): проверьте по записке химика.")
    pattern = r"(,?\s*(?:which was |that was )?(?:referred to|described|identified|named)\s+in the (?:original|source|laboratory|lab) notes?\s+as\s+)(an?\s)?"
    def repl(m):
        return " as " + (m.group(2) or "") if m.group(2) else ", identified as "
    if re.search(pattern, text):
        text = re.sub(pattern, repl, text)
        notes.append("В тексте убраны ссылки на «исходные записи»: проверьте названия веществ.")
    return text, notes


def molblock_elements(molblock: str) -> set[str]:
    lines = molblock.splitlines()
    found: set[str] = set()
    if "V3000" in molblock:
        found.update(re.findall(r"M  V30 \d+ ([A-Z][a-z]?) ", molblock))
        return found
    try:
        n_atoms = int(lines[3][:3])
    except (IndexError, ValueError):
        return found
    for line in lines[4:4 + n_atoms]:
        found.add(line[31:34].strip())
    return found


def check_section_text(title: str, text: str, compounds: list["CompoundRecord"]) -> list[str]:
    """Фактическая проверка текста раздела. Возвращает список причин, по которым текст нельзя использовать."""
    problems: list[str] = []
    low = text.lower()
    for phrase in SERVICE_PHRASES:
        if phrase.lower() in low:
            problems.append(f"служебная формулировка «{phrase}»")
    if title == "BACKGROUND":
        for phrase in BACKGROUND_BANNED:
            if phrase.lower() in low:
                problems.append(f"описание опытов в Background («{phrase.strip()}»)")
    present: set[str] = set()
    for c in compounds:
        present |= molblock_elements(c.molblock)
    if present:
        for word, symbol in ELEMENT_WORDS.items():
            if re.search(rf"\b{word}(?:-|\s)containing", low) and symbol not in present:
                problems.append(f"заявлены {word}-содержащие соединения, но в структурах нет элемента {symbol}")
    n = len(compounds)
    if n:
        for m in re.finditer(r"[Cc]ompounds?\s+((?:\d+\s*(?:,|and|to|through|-)\s*)+\d+)", text):
            nums = [int(x) for x in re.findall(r"\d+", m.group(1))]
            if re.search(r"to|through|-", m.group(1)):
                ok = nums[0] == 1 and nums[-1] == n
            else:
                ok = sorted(nums) == list(range(1, n + 1)) or len(nums) < 3
            if not ok:
                problems.append(f"перечень соединений «{m.group(0)}» не соответствует {n} соединениям в данных")
        for m in re.finditer(r"[Cc]ompounds?\s+(\d+)", text):
            if int(m.group(1)) > n:
                problems.append(f"упомянуто соединение {m.group(1)}, которого нет в данных")
    return sorted(set(problems))


def llm_fact_review(client: "LLMClient", sections: dict[str, str], compounds: list["CompoundRecord"]) -> list[dict[str, str]]:
    """Второй проход LLM: ищет в тексте утверждения, не следующие из фактов. Результат только для ручной проверки."""
    elements: set[str] = set()
    for c in compounds:
        elements |= molblock_elements(c.molblock)
    facts = {
        "number_of_compounds": len(compounds),
        "compounds_with_synthesis": [c.patent_id for c in compounds if c.synthesis],
        "prophetic_compounds": [c.patent_id for c in compounds if not c.synthesis],
        "elements_in_final_structures": sorted(elements),
        "target": "ubiquitin specific protease 1 (USP1)",
        "biological_results_provided": False,
    }
    text = "\n\n".join(f"## {k}\n{sections.get(k, '')}" for k in ("TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION"))
    system = "You are a strict fact checker for a pharmaceutical patent draft. Reply with a short bullet list of statements that contradict or are not supported by the FACTS. If all is consistent reply exactly: OK."
    try:
        answer = _llm_call(client, system, f"FACTS:\n{json.dumps(facts)}\n\nTEXT:\n{text}").strip()
    except Exception as exc:  # проверка вспомогательная: сбой не должен ломать сборку
        return [{"severity": "review", "message": f"LLM-проверка фактов не выполнена: {exc}"}]
    if answer.upper().startswith("OK"):
        return []
    return [{"severity": "review", "message": "LLM-проверка фактов: " + answer.replace("\n", " ")[:600]}]



def generate_sections(client: LLMClient | None, facts: dict[str, Any], fallback: dict[str, str],
                      compounds: list[CompoundRecord] | None = None, notes: list[dict[str, str]] | None = None) -> dict[str, str]:
    """Technical Field, Examples-вступление и Claims всегда формируются по фактам (без LLM): так в формулу не попадают
    выдумки. LLM пишет только Background, Summary и Detailed Description, и каждый текст проходит проверку фактов;
    при нарушении берётся текст по шаблону, а причина попадает в список замечаний."""
    result = dict(fallback)
    if client is None:
        return result
    compounds = compounds or []
    notes = notes if notes is not None else []
    system = (
        "You draft PCT-style patent text from supplied evidence. Write entirely in formal English. "
        "Never invent a structure, value, yield, assay, target, disease, citation or legal conclusion. "
        "Do not mention the evidence, notes, documentation, drafts or missing information; do not repeat the section heading; "
        "do not describe experiments or assay results. Do not claim elements or classes (e.g. boron-containing) that are not in the final structures. "
        "Return the section body only, without Markdown and without placeholders in square brackets."
    )
    payload = json.dumps(facts, ensure_ascii=False, default=str)
    instructions = {
        "BACKGROUND": "Describe in 2-4 sentences the role of ubiquitin specific protease 1 (USP1) and the need for USP1 inhibitors, without citing literature or experiments.",
        "SUMMARY": "Summarize the disclosed compound family (the compounds listed in the evidence), pharmaceutical compositions and use as USP1 inhibitors, without biological results and without enumerating compound numbers.",
        "DETAILED DESCRIPTION": "Define the disclosed series, numbering and general structural features in 2-3 paragraphs. The Markush formula and its definitions are inserted automatically: do not write them. Do not enumerate compound numbers except as the range from 1 to the total.",
    }
    for title, task in instructions.items():
        prompt = f"SECTION: {title}\nTASK: {task}\nEVIDENCE JSON:\n{payload}"
        text = strip_heading(title, _llm_call(client, system, prompt))
        problems = check_section_text(title, text, compounds) if text else ["пустой ответ"]
        if problems:
            notes.append({"severity": "review", "message": f"Раздел {title}: текст модели отклонён и заменён шаблонным ({'; '.join(problems)})."})
        else:
            result[title] = text
    return result


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=100, start=100, bottom=100, end=100) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def add_body(doc: Document, text: str) -> None:
    for block in re.split(r"\n\s*\n", text.strip()):
        if not block.strip():
            continue
        if re.match(r"^\d+\.\s", block.strip()) and "\n" in block:
            for line in block.splitlines():
                paragraph = doc.add_paragraph(clean_text(line))
                paragraph.paragraph_format.space_after = Pt(4)
        else:
            paragraph = doc.add_paragraph(clean_text(block))
            paragraph.paragraph_format.space_after = Pt(7)
            paragraph.paragraph_format.line_spacing = 1.12


def add_page_field(paragraph) -> None:
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)


def set_table_borders(table, color: str = "FFFFFF", size: str = "0") -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = borders.find(qn(f"w:{edge}"))
        if tag is None:
            tag = OxmlElement(f"w:{edge}")
            borders.append(tag)
        tag.set(qn("w:val"), "nil" if size == "0" else "single")
        tag.set(qn("w:sz"), size)
        tag.set(qn("w:color"), color)


def extract_markush_lines(path: Path | None) -> list[str]:
    if path is None:
        return []
    lines: list[str] = []
    active = False
    for paragraph in Document(path).paragraphs:
        value = clean_text(paragraph.text)
        if value.lower() == "wherein:":
            active = True
            continue
        if active and (value.startswith("*") or value.startswith("Выбранный уровень риска")
                       or paragraph.style.name.lower().startswith("heading")):
            break
        if active and value:
            lines.append(value.replace(" *", " [unsupported extension]"))
    return lines


def patent_heading(doc: Document, title: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(14)
    paragraph.paragraph_format.space_after = Pt(9)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(title.upper())
    run.bold = True
    run.font.name = "Times New Roman"
    run.font.size = Pt(13)


def numbered_patent_body(doc: Document, text: str, counter: list[int]) -> None:
    for block in re.split(r"\n\s*\n", text.strip()):
        block = clean_text(block)
        if not block or block.upper() in SECTION_TITLES:
            continue
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.left_indent = Inches(0.55)
        paragraph.paragraph_format.first_line_indent = Inches(-0.55)
        paragraph.paragraph_format.line_spacing = 1.45
        paragraph.paragraph_format.space_after = Pt(7)
        marker = paragraph.add_run(f"[{counter[0]:04d}]  ")
        marker.bold = True
        marker.font.name = "Times New Roman"
        marker.font.size = Pt(12)
        run = paragraph.add_run(block)
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        counter[0] += 1


def add_table(doc: Document, header: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1, cols=len(header))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for cell, text in zip(table.rows[0].cells, header):
        cell.text = ""
        run = cell.paragraphs[0].add_run(text)
        run.bold = True
        run.font.name = "Times New Roman"
        run.font.size = Pt(10)
    for row in rows:
        cells = table.add_row().cells
        for cell, text in zip(cells, row):
            cell.text = ""
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = cell.paragraphs[0].add_run(text)
            run.font.name = "Times New Roman"
            run.font.size = Pt(10)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def add_activity_tables(doc: Document, activity: dict[str, Any], counter: list[int]) -> None:
    """Результаты испытаний: категории по соединениям серии, цифры только для контролей и PK."""
    numbered_patent_body(doc, "Biological Activity\n\n" + activity["legend"], counter)
    add_table(doc, activity["header"], activity["rows"])
    if activity["ctrl_rows"]:
        numbered_patent_body(doc, "Reference compounds were tested in the same assays.", counter)
        add_table(doc, activity["ctrl_header"], activity["ctrl_rows"])
    if activity["pk_rows"]:
        numbered_patent_body(doc, "Pharmacokinetic parameters.", counter)
        add_table(doc, activity["pk_header"], activity["pk_rows"])


def write_docx(
    path: Path,
    sections: dict[str, str],
    compounds: list[CompoundRecord],
    sources: list[Path],
    structures_docx: Path | None = None,
    examples: dict[str, Any] | None = None,
    activity: dict[str, Any] | None = None,
) -> None:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.72)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.82)
    section.right_margin = Inches(0.82)
    section.header_distance = Inches(0.3)
    section.footer_distance = Inches(0.35)
    styles = doc.styles
    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"].font.size = Pt(12)
    styles["Title"].font.name = "Times New Roman"
    styles["Title"].font.size = Pt(14)
    styles["Title"].font.color.rgb = RGBColor(0, 0, 0)
    title_ppr = styles["Title"].element.get_or_add_pPr()
    title_border = title_ppr.find(qn("w:pBdr"))
    if title_border is not None:
        title_ppr.remove(title_border)
    for name, size in (("Heading 1", 13), ("Heading 2", 12)):
        styles[name].font.name = "Times New Roman"
        styles[name].font.size = Pt(size)
        styles[name].font.color.rgb = RGBColor(0, 0, 0)
        styles[name].font.bold = True

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_field(footer)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(15)
    title.paragraph_format.keep_with_next = True
    title_run = title.add_run(PATENT_TITLE)
    title_run.bold = True
    title_run.font.name = "Times New Roman"
    title_run.font.size = Pt(14)

    counter = [1]
    structure_images = extract_docx_images(structures_docx) if structures_docx else []
    markush_lines = extract_markush_lines(structures_docx)

    def add_formula_block() -> None:
        """Рисунок общей формулы (I) и определения заместителей."""
        if structure_images:
            formula = doc.add_paragraph()
            formula.alignment = WD_ALIGN_PARAGRAPH.CENTER
            formula.add_run().add_picture(io.BytesIO(structure_images[0]), width=Inches(5.5))
            caption = doc.add_paragraph("Formula (I)")
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            caption.paragraph_format.space_after = Pt(10)
        if markush_lines:
            intro = doc.add_paragraph("wherein:")
            intro.paragraph_format.left_indent = Inches(0.55)
            for line in markush_lines:
                paragraph = doc.add_paragraph(line)
                paragraph.paragraph_format.left_indent = Inches(0.55)
                paragraph.paragraph_format.space_after = Pt(3)
                paragraph.paragraph_format.line_spacing = 1.2

    # Порядок разделов: TECHNICAL FIELD, BACKGROUND, SUMMARY, DETAILED DESCRIPTION, EXAMPLES, CLAIMS
    patent_heading(doc, "Technical Field")
    numbered_patent_body(doc, sections.get("TECHNICAL FIELD", "[DATA NOT PROVIDED]"), counter)
    patent_heading(doc, "Background")
    numbered_patent_body(doc, sections.get("BACKGROUND", "[DATA NOT PROVIDED]"), counter)
    patent_heading(doc, "Summary")
    numbered_patent_body(doc, sections.get("SUMMARY", "[DATA NOT PROVIDED]"), counter)

    patent_heading(doc, "Detailed Description")
    numbered_patent_body(doc, sections.get("DETAILED DESCRIPTION", "[DATA NOT PROVIDED]"), counter)
    if structure_images or markush_lines:
        numbered_patent_body(doc, "The compounds of the disclosure are represented by Formula (I), in which the variable atoms and substituents have the following definitions.", counter)
        add_formula_block()

    patent_heading(doc, "Examples")
    compound_images = structure_images[1 : 1 + len(compounds)]

    def add_compound_figure(index: int, suffix: str = "") -> None:
        if index < len(compound_images):  # по одному соединению в строке
            picture = doc.add_paragraph()
            picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
            picture.paragraph_format.keep_with_next = True
            picture.add_run().add_picture(io.BytesIO(compound_images[index]), width=Inches(3.6))
        label = doc.add_paragraph(f"Compound {index + 1}{suffix}")
        label.alignment = WD_ALIGN_PARAGRAPH.CENTER
        label.paragraph_format.space_after = Pt(8)
        label.paragraph_format.keep_with_next = True
        for run in label.runs:
            run.font.name = "Times New Roman"
            run.font.size = Pt(10)
            run.bold = True

    if examples:
        if examples.get("general"):
            numbered_patent_body(doc, examples["general"], counter)
        if examples.get("intermediates"):
            numbered_patent_body(doc, examples["intermediates"], counter)
        by_compound = examples.get("by_compound", {})
        for index, compound in enumerate(compounds):
            text = by_compound.get(compound.patent_id) or by_compound.get(str(compound.patent_id))
            add_compound_figure(index, "" if text else " (prophetic example)")
            numbered_patent_body(doc, text or f"Compound {compound.patent_id} is disclosed as a prophetic example.", counter)
        if examples.get("bio"):
            numbered_patent_body(doc, examples["bio"], counter)
        if activity:
            add_activity_tables(doc, activity, counter)
    else:
        for index in range(len(compounds)):
            add_compound_figure(index)
        numbered_patent_body(doc, sections.get("EXAMPLES", "[DATA NOT PROVIDED]"), counter)

    patent_heading(doc, "Claims")
    claim_lines = [clean_text(c) for c in sections.get("CLAIMS", "[DATA NOT PROVIDED]").splitlines() if clean_text(c)]
    for number, claim in enumerate(claim_lines):
        paragraph = doc.add_paragraph(claim)
        paragraph.paragraph_format.left_indent = Inches(0.35)
        paragraph.paragraph_format.first_line_indent = Inches(-0.25)
        paragraph.paragraph_format.line_spacing = 1.35
        paragraph.paragraph_format.space_after = Pt(7)
        if number == 0 and (structure_images or markush_lines):
            add_formula_block()  # формула Маркуша повторяется в пункте 1 формулы изобретения
    doc.save(path)


def numeric_tokens(text: str) -> set[str]:
    return {t.replace(",", ".").replace("−", "-") for t in re.findall(r"\d+(?:[.,]\d+)?", text)}


def validate(sections: dict[str, str], compounds: list[CompoundRecord], source_text: str = "",
             generated_text: str = "") -> list[dict[str, str]]:
    warnings: list[dict[str, str]] = []
    for title in SECTION_TITLES:
        if not clean_text(sections.get(title, "")):
            warnings.append({"severity": "error", "message": f"Empty section: {title}"})
    ids = [c.patent_id for c in compounds]
    if ids and ids != list(range(1, len(ids) + 1)):
        warnings.append({"severity": "error", "message": "Compound numbering is not sequential"})
    for compound in compounds:
        if not compound.molblock:
            warnings.append({"severity": "warning", "message": f"Compound {compound.patent_id} has no parsed structure"})
    n = len(compounds)
    claims = sections.get("CLAIMS", "")
    if "Formula (I)" not in claims:
        warnings.append({"severity": "error", "message": "В пункте 1 формулы изобретения не указана формула Маркуша (Formula (I))."})
    for match in re.finditer(r"Compounds?\s+1\s+(?:to|through|-)\s+(\d+)", claims):
        if int(match.group(1)) != n:
            warnings.append({"severity": "error", "message": f"В Claims указан диапазон соединений до {match.group(1)}, а в данных {n} соединений."})
    if source_text and generated_text:
        known = numeric_tokens(source_text)
        unknown = sorted({t for t in numeric_tokens(generated_text) if t not in known and not (t.isdigit() and int(t) <= max(n, 12))}, key=float)
        if unknown:
            warnings.append({"severity": "error", "message": "Числа из сгенерированного текста не найдены в исходных документах (возможна ошибка перевода или выдумка): " + ", ".join(unknown[:25]) + "."})
    for marker in ("[NOT SPECIFIED]", "original note", "[REVIEW REQUIRED"):
        if generated_text and marker.lower() in generated_text.lower():
            warnings.append({"severity": "warning", "message": f"В тексте примеров осталась служебная формулировка «{marker}»: удалите её вручную."})
    if "[REVIEW REQUIRED]" in "\n".join(sections.values()):
        warnings.append({"severity": "review", "message": "LLM marked unresolved scope for expert review"})
    return warnings


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Create an editable patent draft from local scientific files")
    parser.add_argument("inputs", nargs="+", help="Input files and/or directories")
    parser.add_argument("-o", "--output", default="output/patent_draft.docx", help="Output DOCX path")
    parser.add_argument("--report", help="JSON report path; default: next to DOCX")
    parser.add_argument("--provider", choices=["groq", "openai", "gemini"], default="groq")
    parser.add_argument("--model", help="Provider model name")
    parser.add_argument("--no-llm", action="store_true", help="Build a deterministic draft without an API key")
    parser.add_argument("--structures-docx", help="DOCX containing a Markush figure and compound structure images")
    parser.add_argument("--max-context-chars", type=int, default=50000)
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        sources = expand_inputs(args.inputs)
        fragments, rows, structures = parse_inputs(sources)
        compounds = build_compounds(structures, rows)
        fallback = deterministic_sections(fragments, compounds)
        client = None if args.no_llm else LLMClient(args.provider, args.model)
        facts = compact_facts(fragments, compounds, args.max_context_chars)
        review_notes: list[dict[str, str]] = []
        sections = generate_sections(client, facts, fallback, compounds, review_notes)
        output = Path(args.output).expanduser().resolve()
        output.parent.mkdir(parents=True, exist_ok=True)
        structures_docx = find_structures_docx(sources, args.structures_docx)
        write_docx(output, sections, compounds, sources, structures_docx)
        report_path = Path(args.report).expanduser().resolve() if args.report else output.with_suffix(".report.json")
        report = {
            "output": str(output),
            "provider": "none" if args.no_llm else args.provider,
            "model": None if args.no_llm else client.model,
            "sources": [str(p) for p in sources],
            "counts": {"fragments": len(fragments), "sheet_rows": len(rows), "structures": len(structures), "compounds": len(compounds)},
            "structures_docx": str(structures_docx) if structures_docx else None,
            "warnings": validate(sections, compounds) + review_notes,
        }
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
        print(json.dumps({"docx": str(output), "report": str(report_path), "warnings": len(report["warnings"])}, ensure_ascii=False))
        return 0
    except Exception as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
