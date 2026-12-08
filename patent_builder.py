#!/usr/bin/env python3
"""Build an editable patent-application draft from local research files.

Supported inputs: DOCX, PDF, XLSX/XLSM, CSV/TSV, SDF/MOL, JSON and plain text.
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
import case_config as cc

PATENT_TITLE = cc.default_config().title  # заменяется параметрами заявки (case_config.json)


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
        if not data:
            return fragments, rows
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


# ---------- единицы измерения, «по аналогии», определения формулы ----------
FORMULA_MARK = "{{FORMULA}}"   # в тексте Detailed Description отделяет вводную часть от части после формулы

_RU_UNIT_SPECIAL = [("нг·ч/мл", "ng·h/mL"), ("нг*ч/мл", "ng·h/mL"), ("мкг·ч/мл", "µg·h/mL"), ("об/мин", "rpm"),
                    ("мкг/мл", "µg/mL"), ("нг/мл", "ng/mL"), ("мг/мл", "mg/mL"), ("мг/кг", "mg/kg"), ("мл/мин/кг", "mL/min/kg"),
                    ("мл/г", "mL/g"), ("мл/мин", "mL/min"), ("л/кг", "L/kg")]
_RU_UNIT_WORDS = [("мкмоль", "µmol"), ("ммоль", "mmol"), ("мкМ", "µM"), ("мМ", "mM"), ("нМ", "nM"), ("пМ", "pM"), ("мкл", "µL"),
                  ("мкг", "µg"), ("МГц", "MHz"), ("Гц", "Hz"), ("мин", "min"), ("сут", "day"), ("мл", "mL"), ("мг", "mg"),
                  ("нм", "nm"), ("мм", "mm"), ("см", "cm"), ("кг", "kg"), ("нг", "ng")]
_RU_UNIT_SINGLE = [("ч", "h"), ("с", "s"), ("г", "g"), ("л", "L"), ("М", "M")]
_NOT_CYR = r"(?<![А-Яа-яЁё])"
_NOT_CYR_AFTER = r"(?![А-Яа-яЁё])"


def normalize_units(text: str) -> str:
    """Русские единицы измерения и десятичные запятые -> английские обозначения (nM, min, h, mg/mL; 8,0 -> 8.0)."""
    text = text.replace("°С", "°C")  # кириллическая «С» в градусах Цельсия
    for ru, en in _RU_UNIT_SPECIAL:
        text = re.sub(_NOT_CYR + re.escape(ru) + _NOT_CYR_AFTER, en, text)
    for ru, en in _RU_UNIT_WORDS:
        text = re.sub(_NOT_CYR + re.escape(ru) + _NOT_CYR_AFTER, en, text)
    for ru, en in _RU_UNIT_SINGLE:  # однобуквенные единицы: только после числа или в скобках, чтобы не трогать слова
        text = re.sub(rf"(?<=\d)(\s?){ru}{_NOT_CYR_AFTER}", rf"\g<1>{en}", text)
        text = re.sub(rf"\(\s*{ru}\s*\)", f"({en})", text)
    text = re.sub(r"(?<![\d,.\[(])(\d+),(\d{1,3})(?![\d\-]|,\d)", r"\1.\2", text)
    return text


_SERVICE_SENT = re.compile(r"(?:Quantities|Amounts|Yields?)[^.]*?(?:not (?:specified|provided|indicated|given|available|reported)|were not (?:specified|provided|indicated))[^.]*\.\s*", re.I)


def strip_analogy(text: str) -> tuple[str, list[str]]:
    """«By analogy» и «prepared analogously» -> явное описание: оборот убирается, реагенты и условия остаются как в записке."""
    notes: list[str] = []

    def lead(m):
        word = m.group(2)
        if word.startswith("tert-"):   # tert-Butyl, а не Tert-butyl
            return m.group(1) + "tert-" + word[5:6].upper() + word[6:]
        return m.group(1) + word[:1].upper() + word[1:]

    # оборот снимается, остаётся явное описание из записки; первое слово предложения пишется с заглавной буквы
    text = re.sub(r"(^|(?<=[.!?]\s))(?:By analogy|Analogously|In an analogous manner|In a similar manner)[,:]?\s+(\S+)", lead, text, flags=re.M)
    text = re.sub(r"\s+(?:analogously|by analogy|in an analogous manner)\b(?=\s+(?:from|using|with|by|to)\b)", "", text, flags=re.I)
    text = re.sub(r"\s+(?:analogously|by analogy|in an analogous manner)\b(?=[\s.,;])", "", text, flags=re.I)
    text = _SERVICE_SENT.sub("", text)
    if re.search(r"\banalog(?:y|ous|ously)\b", text, re.I):
        notes.append("в тексте осталась ссылка «по аналогии»: опишите процедуру явно")
    return text, notes


TERM_ORDER = ["halo", "alkyl", "haloalkyl", "alkoxy", "heteroalkyl", "cycloalkyl"]


def _fmt_option(opt: str) -> str:
    opt = opt.strip()
    m = re.match(r"^(alkyl|haloalkyl|alkoxy|alkenyl|alkynyl|heteroalkyl|cycloalkyl|heterocycloalkyl) (C\d+(?:-\d+)?)$", opt)
    return f"{m.group(2)} {m.group(1)}" if m else opt


def _join(items: list[str]) -> str:
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]


def format_definition_line(line: str) -> str:
    """«each R7 is independently selected from: hydrogen; alkyl C1-2; heteroalkyl;» ->
    «each R7 is independently selected from hydrogen, C1-2 alkyl and heteroalkyl;»."""
    m = re.match(r"^(each\s+[RX]\d+'*\s+is independently selected from):\s*(.*?);?\s*$", line)
    if not m:
        return line
    options = [_fmt_option(o) for o in re.split(r";\s*", m.group(2)) if o.strip()]
    return f"{m.group(1)} {_join(options)};" if options else line


def definition_options(line: str) -> tuple[str, list[str]] | None:
    m = re.match(r"^each\s+([RX]\d+'*)\s+is independently selected from\s+(.*?);?\s*$", line)
    if not m:
        return None
    body = m.group(2)
    options = [o.strip() for o in re.split(r",\s*|\s+and\s+", body) if o.strip()]
    return m.group(1), options


def dependent_claims_from_raw(raw_lines: list[str], limit: int = 8) -> list[str]:
    """Зависимые пункты без LLM: переменная сужается до вариантов, подтверждённых примерами (без отмеченных расширений).
    raw_lines - определения формулы с отметкой « *» у расширений (extract_markush_lines(path, with_flags=True))."""
    out: list[str] = []
    for line in raw_lines:
        m = re.match(r"^each\s+([RX]\d+'*)\s+is independently selected from:\s*(.*?);?\s*$", line)
        if not m:
            continue
        opts = [o.strip() for o in re.split(r";\s*", m.group(2)) if o.strip()]
        kept = [_fmt_option(o) for o in opts if not o.endswith(" *")]
        if kept and len(kept) < len(opts):
            out.append(f"The compound of claim 1, wherein each {m.group(1)} is independently selected from {_join(kept)}.")
        if len(out) >= limit:
            break
    return out


def markush_context(path: Path | None) -> dict[str, Any]:
    raw = extract_markush_lines(path, with_flags=True)
    return {"lines": extract_markush_lines(path), "dependents": dependent_claims_from_raw(raw), "unsupported": unsupported_definitions(path)}


def validate_dependent_claim(text: str, markush_lines: list[str]) -> str | None:
    """None, если пункт допустим; иначе причина отклонения. Пункт может ссылаться только на claim 1 и на переменные и варианты из формулы."""
    if not re.match(r"^The compound of claim 1,\s", text):
        return "не начинается с «The compound of claim 1,»"
    defs = {}
    for line in markush_lines:
        d = definition_options(line)
        if d:
            defs[d[0]] = {o.lower() for o in d[1]}
        else:
            m = re.match(r"^([RX]\d+'*) is (.*?);?\s*$", line)
            if m:
                defs[m.group(1)] = {o.strip().lower() for o in re.split(r",\s*|\s+or\s+|\s+and\s+", m.group(2)) if o.strip()}
    mentioned = set(re.findall(r"\b([RX]\d+'*)", text))
    if not mentioned:
        return "не упоминает ни одной переменной формулы"
    for var in mentioned:
        if var not in defs:
            return f"переменная {var} отсутствует в формуле"
    for m in re.finditer(r"\b([RX]\d+'*)\s+(?:is|are)(?:\s+each)?(?:\s+independently)?(?:\s+selected from)?\s+([^;.]*)", text):
        var, body = m.group(1), m.group(2)
        for opt in re.split(r",\s*|\s+or\s+|\s+and\s+", body):
            opt = re.sub(r"^(?:the group consisting of|each|a|an)\s+", "", opt.strip().lower())
            if opt and not any(opt == d or opt in d or d in opt for d in defs[var]):
                return f"вариант «{opt}» не входит в определение {var}"
    if re.search(r"\d+\s*(?:mg|nM|µM|%)", text):
        return "содержит числовые значения с единицами"
    return None


def assemble_claims(cfg: "cc.CaseConfig", n: int, dependents: list[str]) -> str:
    claims = ["A compound of Formula (I) shown below, or a pharmaceutically acceptable salt thereof,"] + list(dependents)
    claims.append(f"The compound of claim 1, wherein the compound is selected from Compounds 1 to {n}, or a pharmaceutically acceptable salt thereof.")
    claims.append("A pharmaceutical composition comprising the compound of claim 1 and a pharmaceutically acceptable carrier.")
    if cfg.target:
        claims.append(f"A method of {cfg.verb} {cfg.target}, comprising contacting {cfg.short} with the compound of claim 1 or a pharmaceutically acceptable salt thereof.")
    if cfg.disease:
        claims.append(f"A method of treating {cfg.disease}, comprising administering to a subject in need thereof an effective amount of the compound of claim 1 or a pharmaceutically acceptable salt thereof.")
        if cfg.disease_detail:
            claims.append(f"The method of claim {len(claims)}, wherein the {cfg.disease} is {cfg.disease_detail}.")
    return "\n".join(f"{i}. {c}" for i, c in enumerate(claims, 1))



def variables_in(markush_lines: list[str]) -> tuple[list[str], list[str]]:
    """(переменные X, переменные R) в порядке появления в определениях формулы."""
    xs, rs = [], []
    for line in markush_lines:
        m = re.match(r"^(?:each\s+)?([RX])(\d+)('*)", line)
        if m:
            name = f"{m.group(1)}{m.group(2)}{m.group(3)}"
            (xs if m.group(1) == "X" else rs).append(name)
    return xs, rs


def deterministic_sections(fragments: list[SourceFragment], compounds: list[CompoundRecord],
                           cfg: "cc.CaseConfig | None" = None, markush_lines: list[str] | None = None,
                           dependents: list[str] | None = None) -> dict[str, str]:
    """Тексты разделов без LLM: только то, что следует из структур, записок, формулы и параметров заявки (cfg)."""
    cfg = cfg or cc.default_config()
    markush_lines = markush_lines or []
    n = len(compounds)
    n_syn = sum(1 for c in compounds if c.synthesis)
    tgt, disease, action = cfg.target, cfg.disease, cfg.action
    if tgt:
        background = (
            (cfg.background + " " if cfg.background else "")
            + f"Compounds and pharmaceutical compositions targeting {tgt}, "
            + (f"and methods of treating {disease} associated with the activity of {cfg.short}, " if disease else f"and methods of modulating {cfg.short}, ")
            + "remain an area of active development. "
            + f"Accordingly, there is a need for additional small molecule {action}s of {cfg.short} and for compositions and methods employing such {action}s."
        )
        summary_use = f"The compounds are intended as {action}s of {tgt}. "
        field_text = (f"The present disclosure relates to medicinal chemistry, small molecule {action}s of {tgt}, pharmaceutical compositions, and their use"
                      + (f" in the treatment of {disease}" + (f", in particular {disease} {cfg.disease_detail}" if cfg.disease_detail else "") if disease else "") + ".")
        use_text = (f"The compounds of Formula (I) are useful as {action}s of {tgt}. Accordingly, the disclosure provides methods of {cfg.verb} {cfg.short}, "
                    "comprising contacting the target with a compound of Formula (I) or a pharmaceutically acceptable salt thereof"
                    + (f", and methods of treating {disease}" + (f", including {disease} {cfg.disease_detail}" if cfg.disease_detail else "")
                       + ", comprising administering to a subject in need thereof an effective amount of such a compound" if disease else "") + ". "
                    "The effective amount, the dosing regimen and the route of administration are determined by the treating physician in view of the condition and the subject.")
    else:
        background = (
            (cfg.background + " " if cfg.background else "")
            + "Compounds and pharmaceutical compositions having therapeutic activity, and methods of their use, remain an area of active development. "
            "Accordingly, there is a need for additional small molecule compounds and for compositions and methods employing such compounds."
        )
        summary_use = "The compounds are intended for therapeutic use. "
        field_text = "The present disclosure relates to medicinal chemistry, small molecule compounds, pharmaceutical compositions, and their therapeutic use."
        use_text = ""
    summary = (
        f"The present disclosure relates to a family of small molecules represented by {n} specifically disclosed compounds and by the generalized Formula (I). "
        + summary_use
        + "The disclosure also provides pharmaceutically acceptable salts of the compounds, pharmaceutical compositions containing them, and methods of use."
    )
    xs, rs = variables_in(markush_lines)
    structure = ""
    if xs or rs:
        parts = []
        if xs:
            parts.append(f"{len(xs)} variable ring atom{'s' if len(xs) > 1 else ''} ({_join(xs)})")
        if rs:
            parts.append(f"{len(set(rs))} substituent position{'s' if len(set(rs)) > 1 else ''} ({_join(sorted(set(rs), key=lambda v: (int(re.sub(r'[^0-9]', '', v)), v)))})")
        structure = ("Formula (I) contains " + " and ".join(parts) + ". Each variable is defined independently of the others, "
                     "and the compounds of the disclosure include every combination of the definitions given above.")
    detailed = "\n\n".join(x for x in (
        "As used herein, the term compound refers to a specific chemical structure supplied in the structure file. "
        f"The compounds are numbered consecutively from Compound 1 through Compound {n}.",
        "A generalized Markush representation (Formula (I)) and its variable positions are defined below.",
        FORMULA_MARK,
        structure,
        "A pharmaceutically acceptable salt includes a salt that retains the desired biological activity of the parent compound and is suitable for pharmaceutical use, "
        "for example an acid addition salt or a base addition salt.",
        "The compounds of the disclosure may be formulated as pharmaceutical compositions comprising a compound of Formula (I), or a pharmaceutically acceptable salt thereof, "
        "and one or more pharmaceutically acceptable carriers, diluents or excipients. The compositions may be adapted for oral, parenteral or other suitable routes of administration.",
        use_text,
    ) if x)
    examples = (
        f"Synthesis procedures and analytical data are provided for {n_syn} of the {n} compounds; the remaining compounds are prophetic examples."
    )
    return {
        "TECHNICAL FIELD": field_text,
        "BACKGROUND": background,
        "SUMMARY": summary,
        "DETAILED DESCRIPTION": detailed,
        "EXAMPLES": examples,
        "CLAIMS": assemble_claims(cfg, n, dependents or []),
    }


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", text.lower().replace("\u00a0", " ")).strip()


def infer_case_config(client: "LLMClient | None", texts: list[str], base: "cc.CaseConfig | None" = None
                      ) -> tuple["cc.CaseConfig", list[dict[str, str]]]:
    """Если case_config.json не задан: просит LLM найти мишень и заболевание в материалах проекта (протоколы, названия тестов,
    указания). Принимается только то, что дословно встречается в исходных текстах: выдуманное отбрасывается. Каждое принятое
    значение попадает в замечания для обязательной проверки человеком (оно пойдёт в формулу изобретения)."""
    cfg = base or cc.default_config()
    notes: list[dict[str, str]] = []
    if client is None or cfg.configured or not texts:
        return cfg, notes
    source = "\n".join(texts)[:30000]
    system = ("You extract facts from laboratory documents of a drug discovery project. Reply with one JSON object only. "
              "Use only what the text explicitly states. If something is not stated, use an empty string. Never guess.")
    prompt = ('Find: the biological target the compounds act on (target_name, and target_short = abbreviation if used), '
              'the type of action (inhibitor, agonist, antagonist or modulator), and the disease the project is meant to treat '
              '(disease; disease_detail only if stated). Also give "evidence": a short exact quote from the text for the target and for the disease.\n'
              'JSON keys: target_name, target_short, action, disease, disease_detail, evidence_target, evidence_disease.\n\nTEXT:\n' + source)
    try:
        raw = _llm_call(client, system, prompt)
        data = json.loads(re.search(r"\{.*\}", raw, re.S).group(0))
    except Exception as exc:
        return cfg, [{"severity": "review", "message": f"Мишень и заболевание автоматически определить не удалось ({exc}): пункты формулы о применении не созданы."}]
    hay = _norm(source)
    def grounded(*values: str) -> bool:
        return any(v and _norm(v) in hay for v in values)
    name, short = str(data.get("target_name") or "").strip(), str(data.get("target_short") or "").strip()
    disease, detail = str(data.get("disease") or "").strip(), str(data.get("disease_detail") or "").strip()
    action = str(data.get("action") or "").strip().lower()
    out = cc.CaseConfig(configured=False, title=cfg.title, assays=cfg.assays)
    for attr in ("ic50_a", "ic50_b", "ic50_c", "herg_low", "herg_high"):
        setattr(out, attr, getattr(cfg, attr))
    if grounded(name, short):
        out.target_name, out.target_short = (name if grounded(name) else ""), (short if grounded(short) else "")
        if action not in cc.VERBS or not re.search(action[:6], hay):
            action = "modulator"
        out.action = action
        base_title = (out.target_short or out.target_name).upper()
        out.title = f"SMALL MOLECULE {action.upper()}S OF {base_title} AND USES THEREOF"
        notes.append({"severity": "review", "message": f"Мишень определена автоматически по материалам проекта: «{out.target}», действие: {action}. "
                      "Она попала в название, текст и пункты формулы: подтвердите или замените (case_config.json)."})
        if disease and grounded(disease):
            out.disease = disease
            out.disease_detail = detail if grounded(detail) else ""
            notes.append({"severity": "review", "message": f"Заболевание определено автоматически: «{disease}»: проверьте пункт формулы о лечении."})
        else:
            notes.append({"severity": "review", "message": "Заболевание в материалах проекта явно не названо: пункт формулы о лечении не создан."})
    else:
        notes.append({"severity": "review", "message": "Мишень в материалах проекта явно не названа: текст нейтральный, пункты формулы о применении не созданы."})
    return out, notes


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


def _collapse_refs(items: list) -> list[str]:
    """Подряд идущие ссылки на общие промежуточные продукты сливаются в одно предложение:
    «Intermediates A, B and C were prepared as described in Preparation of Intermediates.»"""
    out: list[str] = []
    run: list[str] = []

    def flush():
        if run:
            if len(run) == 1:
                out.append(f"Intermediate {run[0]} was prepared as described in Preparation of Intermediates.")
            else:
                out.append(f"Intermediates {_join(run)} were prepared as described in Preparation of Intermediates.")
            run.clear()

    for it in items:
        if isinstance(it, tuple):
            run.append(it[1])
        else:
            flush()
            out.append(it)
    flush()
    return out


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
                out.append(("ref", label))
                i = j
            else:
                out.append(ps[i])
                i += 1
        result[cid] = _collapse_refs(out)
    return blocks, result


def clean_note_text(paragraph: str) -> str:
    """Служебные обороты записок химиков, которые не должны попасть в заявку: «По аналогии:» (процедура уже описана ниже явно),
    «Количества, выход и аналитика не указаны» и пометки о записях по аналогии."""
    p = paragraph.strip()
    if re.match(r"^По некоторым стадиям остались записи", p):
        return ""
    p = re.sub(r"^По аналогии:\s*", "", p)
    p = re.sub(r"\s*(?:Количества|Количество|Выход|Аналитика)[^.]*?не указан[а-я]*\.", "", p)
    return p.strip()


def with_heading(heading: str, text: str) -> str:
    """Единый заголовок блока: собственный заголовок модели (если она его написала) заменяется нашим."""
    lines = text.strip().splitlines()
    while lines and not lines[0].strip():
        lines.pop(0)
    key = re.sub(r"\W+", " ", heading.lower()).strip()
    if lines:
        first = re.sub(r"\W+", " ", lines[0].lower()).strip()
        if len(lines[0]) < 110 and not lines[0].rstrip().endswith(".") and (first == key or first.startswith(key.split(":")[0] + " ") or first == key.split(":")[0]):
            lines.pop(0)
    return heading + "\n\n" + "\n".join(lines).strip()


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
        "Express every unit in English SI notation (nM, µM, mM, min, h, s, mg, mL, µL, mg/mL, mg/kg, ng/mL, nm, rpm, °C) and use a decimal point, not a decimal comma. "
        "Never use the words 'analogy' or 'analogously': describe each step explicitly using the reagents, solvents and conditions given. "
        "Do not add remarks about missing quantities, yields or analytical data. "
        "Return plain text paragraphs separated by blank lines, no Markdown."
    )
    notes: list[dict[str, str]] = []
    import dataclasses
    compounds = [dataclasses.replace(c, synthesis=[t for t in (clean_note_text(x) for x in c.synthesis) if t]) for c in compounds]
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
                out.append(with_heading(title, convert(f"Write the section '{title}' from the notes below. State no results.", "\n\n".join(paras), title)))
        return "\n\n".join(out)

    general_text = titled(general)
    assays_text = titled(assays)
    intermediates: list[str] = []
    for idx, block in enumerate(blocks):
        label = chr(ord("A") + idx) if idx < 26 else str(idx + 1)
        intermediates.append(with_heading(f"Intermediate {label}", convert(
            f"Write the procedure for 'Intermediate {label}' from the notes below. Preserve all steps and analytical data. Do not write a heading.",
            "\n\n".join(block), f"Intermediate {label}")))
    intro = ""
    if intermediates:
        intro = "Preparation of Intermediates\n\n" + "\n\n".join(intermediates)

    by_compound: dict[int, str] = {}
    for c in compounds:
        if not c.synthesis:
            continue
        source = "\n\n".join(per_compound[c.patent_id])
        heading = f"Example {c.patent_id}: Synthesis of Compound {c.patent_id}"
        by_compound[c.patent_id] = with_heading(heading, convert(
            f"Write the procedure for Example {c.patent_id}, the synthesis of Compound {c.patent_id}, from the notes below. Use the patent compound number {c.patent_id} "
            f"for the final product. Preserve all steps and analytical data. Do not write a heading. Keep sentences of the form 'Intermediate(s) X was (were) prepared as described in Preparation of Intermediates' unchanged.",
            source, heading))
    bio = ""
    if bio_paragraphs:
        source = "\n\n".join(bio_paragraphs)
        bio = with_heading("Biological Assays", convert("Write the section 'Biological Assays' (enzymatic and cellular assay protocols) from the notes below. "
                      "Do not state any results: none were provided. Do not write a heading.", source, "Biological Assays"))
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
    text = normalize_units(text)
    text, analogy_notes = strip_analogy(text)
    notes.extend(analogy_notes)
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
    if title in ("SUMMARY", "DETAILED DESCRIPTION") and re.search(r"\b\d+(?:\.\d+)?\s*(?:mg|g|nM|µM|mM|mL|%|mg/kg)\b", text):
        problems.append("числовые значения с единицами (дозы, концентрации) без источника")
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


def llm_fact_review(client: "LLMClient", sections: dict[str, str], compounds: list["CompoundRecord"], cfg: "cc.CaseConfig | None" = None) -> list[dict[str, str]]:
    """Второй проход LLM: ищет в тексте утверждения, не следующие из фактов. Результат только для ручной проверки."""
    elements: set[str] = set()
    for c in compounds:
        elements |= molblock_elements(c.molblock)
    facts = {
        "number_of_compounds": len(compounds),
        "compounds_with_synthesis": [c.patent_id for c in compounds if c.synthesis],
        "prophetic_compounds": [c.patent_id for c in compounds if not c.synthesis],
        "elements_in_final_structures": sorted(elements),
        "target": (cfg.target if cfg else "") or "not specified",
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
                      compounds: list[CompoundRecord] | None = None, notes: list[dict[str, str]] | None = None,
                      cfg: "cc.CaseConfig | None" = None, markush_lines: list[str] | None = None) -> dict[str, str]:
    """Technical Field и вступление к Examples формируются по фактам (без LLM). LLM пишет Background, Summary, Detailed Description
    (подробно, включая заместители формулы) и зависимые пункты формулы изобретения. Каждый текст проходит проверку по фактам и по
    определениям формулы (I); при нарушении берётся шаблонный текст, а причина попадает в список замечаний."""
    result = dict(fallback)
    if client is None:
        return result
    compounds = compounds or []
    notes = notes if notes is not None else []
    cfg = cfg or cc.default_config()
    tgt = cfg.target
    system = (
        "You draft PCT-style patent text from supplied evidence. Write entirely in formal English. "
        "Never invent a structure, value, yield, assay, target, disease, citation or legal conclusion. "
        "Do not mention the evidence, notes, documentation, drafts or missing information; do not repeat the section heading; "
        "do not describe experiments or assay results. Do not claim elements or classes (e.g. boron-containing) that are not in the final structures. "
        "Return the section body only, without Markdown and without placeholders in square brackets."
    )
    payload = json.dumps(facts, ensure_ascii=False, default=str)
    if tgt:
        payload = payload  # мишень и заболевание заданы заявителем и передаются в факты ниже
        facts = dict(facts, target=tgt, disease=cfg.disease or None, applicant_background=cfg.background or None)
        payload = json.dumps(facts, ensure_ascii=False, default=str)
    markush_lines = markush_lines or []
    if markush_lines:
        facts = dict(facts, formula_definitions=markush_lines)
        payload = json.dumps(facts, ensure_ascii=False, default=str)
    use = (f"as {cfg.action}s of {tgt}" + (f" and in the treatment of {cfg.disease}" if cfg.disease else "")) if tgt else "for therapeutic use"
    common = ("Use only the facts in the evidence. State no numbers with units (no doses, concentrations, percentages) and no biological results. "
              "Mention variables (X1, R1, ...) only if they appear in formula_definitions, and name only substituents listed there. "
              "Do not enumerate compound numbers except as the range from 1 to the total. ")
    instructions = {
        "BACKGROUND": (f"Describe in 2-4 sentences the role of {tgt} and the need for {cfg.action}s of {cfg.short}, using only what the evidence states about it, without citing literature or experiments."
                       if tgt else "Describe in 2-3 sentences the general need for new small molecule therapeutic compounds, without naming any target or disease and without citing literature or experiments."),
        "SUMMARY": (f"Write the Summary in 3 short paragraphs: (1) the invention and the disclosed family of small molecule compounds of Formula (I); (2) the structural features of the compounds "
                    f"in general terms (core, variable ring atoms and substituent positions from formula_definitions); (3) pharmaceutical compositions and use {use}. "
                    "The Markush formula (Formula (I)) and its definitions are inserted automatically right after your text: refer to it as Formula (I) but do not write the definitions. " + common),
        "DETAILED DESCRIPTION": ("Write the Detailed Description in two parts separated by a line containing only " + FORMULA_MARK + ". "
                                 "Part 1 (2 paragraphs): the disclosed series, the consecutive numbering of compounds, and the general structure (Formula (I) is inserted automatically after part 1; do not write it or the term definitions). "
                                 "Part 2 (one paragraph per topic): (a) the variable ring atoms and substituent positions, describing in turn what each variable may be, using only the options listed in formula_definitions; "
                                 "(b) pharmaceutically acceptable salts; (c) pharmaceutical compositions, carriers and routes of administration in general terms without any dose; "
                                 + (f"(d) use {use} in general terms. " if tgt else "(d) therapeutic use in general terms. ") + common),
    }
    for title, task in instructions.items():
        prompt = f"SECTION: {title}\nTASK: {task}\nEVIDENCE JSON:\n{payload}"
        text = strip_heading(title, _llm_call(client, system, prompt))
        text = normalize_units(text)
        if title == "DETAILED DESCRIPTION" and text.count(FORMULA_MARK) != 1:
            # модель не поставила разделитель ровно один раз: формула вставляется после первых двух абзацев
            parts = [x for x in text.replace(FORMULA_MARK, "").split("\n\n") if x.strip()]
            text = "\n\n".join(parts[:2] + [FORMULA_MARK] + parts[2:]) if len(parts) > 2 else "\n\n".join(parts)
        problems = check_section_text(title, text.replace(FORMULA_MARK, ""), compounds) if text else ["пустой ответ"]
        problems += check_formula_mentions(text, markush_lines) if markush_lines else []
        if problems:
            notes.append({"severity": "review", "message": f"Раздел {title}: текст модели отклонён и заменён шаблонным ({'; '.join(sorted(set(problems)))})."})
        else:
            result[title] = text
    # зависимые пункты формулы: предлагает модель, принимаются только прошедшие проверку по определениям формулы
    if markush_lines:
        proposal = _llm_call(client, system + " Reply with a JSON array of strings only.",
                             "Propose up to 8 dependent claims that narrow Formula (I). Each must begin with 'The compound of claim 1, wherein' and restrict "
                             "one or more variables to a subset of the options listed in formula_definitions. Mention only variables and substituents that appear "
                             "there; no numbers with units; no references to other claims.\nEVIDENCE JSON:\n" + payload)
        accepted, rejected = [], []
        try:
            items = json.loads(re.search(r"\[.*\]", proposal, re.S).group(0))
        except Exception:
            items = []
        for item in items:
            text = clean_text(str(item))
            reason = validate_dependent_claim(text, markush_lines)
            (rejected if reason else accepted).append((text, reason))
        if accepted:
            result["CLAIMS"] = assemble_claims(cfg, len(compounds), [t for t, _ in accepted][:8])
            notes.append({"severity": "review", "message": f"Зависимые пункты формулы предложены моделью и проверены по определениям: принято {len(accepted)}, отклонено {len(rejected)}. Проверьте юридически."})
        elif items:
            notes.append({"severity": "review", "message": "Зависимые пункты, предложенные моделью, отклонены проверкой (варианты вне определений формулы): использованы пункты по шаблону."})
    return result


def check_formula_mentions(text: str, markush_lines: list[str]) -> list[str]:
    """Переменные X/R в тексте раздела должны существовать в формуле (I)."""
    xs, rs = variables_in(markush_lines)
    known = set(xs) | set(rs)
    return [f"упомянута переменная {v}, которой нет в формуле" for v in set(re.findall(r"\b([RX]\d+'*)(?![\w])", text)) if v not in known and v.rstrip("'") not in known]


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


TERM_DEFINITIONS = [
    # (ключ термина, regex по тексту определений формулы, определение). Порядок = порядок в тексте заявки.
    ("halo", r"\bhalo(?!alkyl)|halogen", "The terms \"halo\" and \"halogen\" refer to fluoro, chloro, bromo or iodo."),
    ("alkyl", r"\balkyl\b|\balkyl,", "The term \"alkyl\" refers to a saturated straight-chain or branched hydrocarbon group having the indicated number of carbon atoms, for example C1-6 alkyl refers to an alkyl group having from 1 to 6 carbon atoms."),
    ("haloalkyl", r"haloalkyl", "The term \"haloalkyl\" refers to an alkyl group in which one or more hydrogen atoms are replaced by halo."),
    ("alkoxy", r"alkoxy|-OR\b", "The term \"alkoxy\" refers to a group of the formula -OR, wherein R is alkyl as defined herein."),
    ("alkenyl", r"alkenyl", "The term \"alkenyl\" refers to a straight-chain or branched hydrocarbon group having the indicated number of carbon atoms and at least one carbon-carbon double bond."),
    ("alkynyl", r"alkynyl", "The term \"alkynyl\" refers to a straight-chain or branched hydrocarbon group having the indicated number of carbon atoms and at least one carbon-carbon triple bond."),
    ("heteroalkyl", r"heteroalkyl", "The term \"heteroalkyl\" refers to a straight-chain or branched saturated group having the indicated total number of carbon and heteroatom chain members, in which one or more carbon atoms are replaced by a heteroatom independently selected from N, O and S."),
    ("cycloalkyl", r"(?<!hetero)cycloalkyl", "The term \"cycloalkyl\" refers to a saturated monocyclic carbocyclic group having the indicated number of ring carbon atoms, for example C3-6 cycloalkyl refers to a cycloalkyl group having from 3 to 6 ring carbon atoms."),
    ("heterocycloalkyl", r"heterocycloalkyl", "The term \"heterocycloalkyl\" refers to a saturated monocyclic group having the indicated number of ring members, in which one or more ring members are heteroatoms independently selected from N, O and S."),
    ("aryl", r"(?<!hetero)aryl|phenyl", "The term \"aryl\" refers to an aromatic carbocyclic group, for example phenyl."),
    ("heteroaryl", r"heteroaryl", "The term \"heteroaryl\" refers to a monocyclic or bicyclic aromatic group having one or more ring heteroatoms independently selected from N, O and S, the remaining ring members being carbon."),
    ("cage", r"cage", "The term \"cage carbocycle\" refers to a saturated polycyclic bridged carbocyclic group, which may be used as a bioisostere of a phenyl ring."),
    ("cyano", r"\bcyano\b|-CN", "The term \"cyano\" refers to the group -CN."),
    ("optionally_substituted", r"optionally substituted", "The term \"optionally substituted\" means that one or more hydrogen atoms of the indicated group are optionally replaced by substituents independently selected from halo, cyano, hydroxy, C1-6 alkyl, C1-6 alkoxy and amino."),
]


def term_definitions(markush_lines: list[str], overrides: dict[str, str] | None = None) -> list[str]:
    """Определения терминов, которые реально встречаются в определениях переменных формулы (I).
    overrides: свои формулировки из case_config.json (term_definitions), ключ = термин."""
    text = " ".join(markush_lines)
    overrides = overrides or {}
    return [overrides.get(key, definition) for key, pattern, definition in TERM_DEFINITIONS if re.search(pattern, text, re.I)]


def extract_markush_lines(path: Path | None, with_flags: bool = False) -> list[str]:
    """Определения переменных формулы (I) из DOCX со структурами. Метка расширения без примеров из текста убирается
    (о таких определениях сообщает unsupported_definitions), варианты записываются по-патентному: «C1-2 alkyl»."""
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
            lines.append(value if with_flags else value.replace(" *", ""))
    if with_flags:
        return lines
    lines = [value.replace(" [unsupported extension]", "") for value in lines]
    return [format_definition_line(v) for v in lines]


def unsupported_definitions(path: Path | None) -> list[str]:
    """Определения без экспериментальных примеров (расширения широкого варианта): для списка замечаний."""
    out = []
    for line in extract_markush_lines(path, with_flags=True):
        var = re.match(r"^(?:each\s+)?([RX]\d+'*)", line)
        for opt in line.split(";"):
            opt = opt.strip()
            if opt.endswith(" *"):
                out.append(f"{var.group(1) if var else '?'}: {opt[:-2].split(':')[-1].strip()}")
    return out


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


def is_subheading(block: str) -> bool:
    """Короткая строка без точки и без глагола - подзаголовок (Intermediate A, General Methods: LC-MS, Example 3: ...)."""
    return ("\n" not in block and 2 <= len(block) <= 90 and not re.search(r"[.;,:]$", block)
            and not re.search(r"\b(was|were|is|are|has|have|can|may)\b", block) and block[:1].isalnum())  # hERG assay - тоже заголовок


def subheading(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(8)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(text)
    run.bold = True
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)


def numbered_patent_body(doc: Document, text: str, counter: list[int]) -> None:
    last_heading = ""
    for block in re.split(r"\n\s*\n", text.strip()):
        block = clean_text(block)
        if not block or block.upper() in SECTION_TITLES:
            continue
        if is_subheading(block):
            if block.lower() != last_heading.lower():   # задвоенный заголовок пропускается
                subheading(doc, block)
            last_heading = block
            continue
        last_heading = ""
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


def table_caption(doc: Document, number: int, text: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(8)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(f"Table {number}. {text}")
    run.bold = True
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)


def add_activity_tables(doc: Document, activity: dict[str, Any], counter: list[int]) -> None:
    """Результаты испытаний: категории по соединениям серии, цифры только для контролей и PK. У каждой таблицы номер и подпись."""
    n = 1
    numbered_patent_body(doc, "Biological Activity\n\n" + f"The activity of the compounds is summarized in Table {n}. " + activity["legend"], counter)
    table_caption(doc, n, "Activity of the compounds of Formula (I)")
    add_table(doc, activity["header"], activity["rows"])
    if activity["ctrl_rows"]:
        n += 1
        numbered_patent_body(doc, f"Reference compounds were tested in the same assays (Table {n}).", counter)
        table_caption(doc, n, "Activity of reference compounds")
        add_table(doc, activity["ctrl_header"], activity["ctrl_rows"])
    if activity["pk_rows"]:
        n += 1
        numbered_patent_body(doc, f"Pharmacokinetic parameters of selected compounds are shown in Table {n}.", counter)
        table_caption(doc, n, "Pharmacokinetic parameters")
        add_table(doc, activity["pk_header"], activity["pk_rows"])


def write_docx(
    path: Path,
    sections: dict[str, str],
    compounds: list[CompoundRecord],
    sources: list[Path],
    structures_docx: Path | None = None,
    examples: dict[str, Any] | None = None,
    activity: dict[str, Any] | None = None,
    cfg: "cc.CaseConfig | None" = None,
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
    title_run = title.add_run((cfg or cc.default_config()).title)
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
    if structure_images or markush_lines:
        numbered_patent_body(doc, "In one aspect, the disclosure provides a compound of Formula (I), or a pharmaceutically acceptable salt thereof, shown below.", counter)
        add_formula_block()

    patent_heading(doc, "Detailed Description")
    before, _, after = sections.get("DETAILED DESCRIPTION", "[DATA NOT PROVIDED]").partition(FORMULA_MARK)
    numbered_patent_body(doc, before, counter)
    if markush_lines:
        defs = term_definitions(markush_lines, getattr(cfg, "term_overrides", None))
        if defs:
            numbered_patent_body(doc, "As used herein, the following terms have the meanings indicated below.\n\n" + "\n\n".join(defs), counter)
    if structure_images or markush_lines:
        numbered_patent_body(doc, "The compounds of the disclosure are represented by Formula (I), in which the variable atoms and substituents have the following definitions.", counter)
        add_formula_block()
    numbered_patent_body(doc, after, counter)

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
    parser.add_argument("--config", help="case_config.json: название, мишень, заболевание, тесты и пороги активности")
    parser.add_argument("--max-context-chars", type=int, default=50000)
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        sources = expand_inputs(args.inputs)
        fragments, rows, structures = parse_inputs(sources)
        compounds = build_compounds(structures, rows)
        cfg = cc.load_config(args.config or cc.find_config(sources))
        structures_docx = find_structures_docx(sources, args.structures_docx)
        mctx = markush_context(structures_docx)
        fallback = deterministic_sections(fragments, compounds, cfg, mctx["lines"], mctx["dependents"])
        client = None if args.no_llm else LLMClient(args.provider, args.model)
        facts = compact_facts(fragments, compounds, args.max_context_chars)
        review_notes: list[dict[str, str]] = []
        sections = generate_sections(client, facts, fallback, compounds, review_notes, cfg, mctx["lines"])
        output = Path(args.output).expanduser().resolve()
        output.parent.mkdir(parents=True, exist_ok=True)
        write_docx(output, sections, compounds, sources, structures_docx, cfg=cfg)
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
