"""Сборка набора для оценки из принятого патента: чистая логика без RDKit (удобно тестировать).

Вход: текст патента (HTML Google Patents или обычный текст) и массы структур из BindingDB.
Выход: блоки примеров синтеза, описание биологических методов, соответствие «пример -> структура» по массе.
"""
import re
from html.parser import HTMLParser

from docx import Document

EXAMPLE_START = re.compile(r"^\s*(?:EXAMPLE|Example|Compound|COMPOUND|Synthesis of Compound|Preparation of Compound)\s+(\d+)\b\s*[:.\-–—]?\s*(.*)$", re.S)
BIO_HEAD = re.compile(r"biolog|assay|pharmacolog|inhibition of|cell viability|enzym", re.I)
RESULT_PARA = re.compile(r"\bTable\s+\d|\b(?:IC|EC)\s?50\s*(?:values?)?\s*(?:of|=|:|<|>|≤|≥)\s*\d|\b(?:IC|EC)\s?50[^.]{0,40}\b\d+(?:\.\d+)?\s*(?:nM|µM|μM)\b", re.I)


class _GoogleHTML(HTMLParser):
    """Собирает заголовки, абзацы описания и пункты формулы со страницы Google Patents."""

    def __init__(self):
        super().__init__()
        self.blocks, self.claims, self._buf, self._kind, self._depth = [], [], [], None, 0

    def handle_starttag(self, tag, attrs):
        cls = dict(attrs).get("class", "") or ""
        if tag == "heading":
            self._kind, self._buf = "heading", []
        elif tag in ("div", "p") and "description-paragraph" in cls:
            self._kind, self._buf = "p", []
        elif tag in ("div", "p") and "claim-text" in cls and self._kind is None:
            self._kind, self._buf = "claim", []

    def handle_data(self, data):
        if self._kind:
            self._buf.append(data)

    def handle_endtag(self, tag):
        if self._kind and tag in ("heading", "div", "p"):
            text = re.sub(r"\s+", " ", "".join(self._buf)).strip()
            if text:
                (self.claims if self._kind == "claim" else self.blocks).append(text if self._kind == "claim" else (self._kind, text))
            self._kind = None


def parse_google_html(html):
    p = _GoogleHTML()
    p.feed(html)
    return {"blocks": p.blocks, "claims": p.claims}


def parse_plain_text(text):
    """Текст, скопированный из PatentScope/PDF: абзацы через пустую строку; короткие строки без точки считаются заголовками."""
    blocks = []
    for chunk in re.split(r"\n\s*\n", text):
        chunk = re.sub(r"\s+", " ", chunk).strip()
        if not chunk:
            continue
        is_head = len(chunk) < 90 and not chunk.endswith(".") and (chunk.isupper() or EXAMPLE_START.match(chunk) or BIO_HEAD.search(chunk))
        blocks.append(("heading" if is_head else "p", chunk))
    return {"blocks": blocks, "claims": []}


def split_examples(blocks):
    """-> ({номер примера: [абзацы]}, [абзацы биологических методов])."""
    examples, bio, mode, cur = {}, [], None, None
    for kind, text in blocks:
        m = EXAMPLE_START.match(text) if (kind == "heading" or len(text) < 160) else None
        if m and not BIO_HEAD.search(text[:60]):
            cur, mode = int(m.group(1)), "syn"
            examples.setdefault(cur, [])
            rest = m.group(2).strip()
            if rest and kind != "heading":
                examples[cur].append(text)
            continue
        if kind == "heading":
            mode = "bio" if BIO_HEAD.search(text) else (mode if re.match(r"^\s*examples?\s*$", text, re.I) else None)
            continue
        if mode == "syn" and cur is not None:
            examples[cur].append(text)
        elif mode == "bio":
            bio.append(text)
    return examples, bio


def strip_results(paragraphs):
    """Из биологического раздела убираются абзацы с результатами: инструмент их получать не должен."""
    keep = [p for p in paragraphs if not RESULT_PARA.search(p)]
    return keep, len(paragraphs) - len(keep)


def example_final_mass(paragraphs, parse_paragraph):
    """Последняя найденная в примере масса [M+H]+ и признак наличия ЯМР."""
    mh, has_nmr, facts = None, False, {}
    for t in paragraphs:
        d = parse_paragraph(t)
        if d["lcms"]:
            mh = d["lcms"][-1]
        if d.get("nmr"):
            has_nmr, facts["nmr_integral"] = True, d["nmr"]["integral_sum"]
        if "yield_pct" in d:
            facts["yield_pct"] = d["yield_pct"]
    facts["mh"] = mh
    return mh, has_nmr, facts


def match_by_mass(example_mh, struct_mh, tol=0.6):
    """Сопоставление примеров со структурами по [M+H]+. Неоднозначные (изомеры) не сопоставляются.
    -> (assign {пример: структура}, ambiguous {пример: [структуры]}, unmatched_examples, unmatched_structures)"""
    assign, used = {}, set()
    changed = True
    while changed:
        changed = False
        for n, mh in sorted(example_mh.items()):
            if n in assign or mh is None:
                continue
            cands = [i for i, m in struct_mh.items() if i not in used and abs(m - mh) <= tol]
            if len(cands) == 1:
                assign[n] = cands[0]
                used.add(cands[0])
                changed = True
    ambiguous = {}
    for n, mh in example_mh.items():
        if n not in assign and mh is not None:
            c = [i for i, m in struct_mh.items() if i not in used and abs(m - mh) <= tol]
            if c:
                ambiguous[n] = c
    unmatched_ex = sorted(n for n in example_mh if n not in assign)
    unmatched_st = sorted(i for i in struct_mh if i not in used)
    return assign, ambiguous, unmatched_ex, unmatched_st


def write_notes(out_dir, examples, bio, numbering=None):
    """synthesis.docx: заголовок «Compound N» и абзацы примера; bio.docx: протоколы испытаний без результатов."""
    from pathlib import Path
    out_dir = Path(out_dir)
    d = Document()
    for n in sorted(examples):
        d.add_heading(f"Compound {(numbering or {}).get(n, n)}", level=1)
        for t in examples[n]:
            d.add_paragraph(t)
    d.save(out_dir / "synthesis.docx")
    b = Document()
    for t in bio:
        b.add_paragraph(t)
    b.save(out_dir / "bio.docx")
