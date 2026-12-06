"""Чтение итогового DOCX заявки и исходных записок."""
import re
from pathlib import Path

from docx import Document

SECTIONS = ["TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS"]
KNOWN_EXTRA = ["CROSS REFERENCE TO RELATED APPLICATIONS", "BRIEF DESCRIPTION OF THE DRAWINGS", "ABSTRACT", "SOURCE REGISTER", "COMPOUND DATA"]
MARK = re.compile(r"^\[\d{4}\]\s*")


def read_output(path, sections=None):
    """sections: дополнительные заголовки разделов (если у заявки нестандартный состав разделов)."""
    known = set(SECTIONS) | set(KNOWN_EXTRA) | set(sections or [])
    doc = Document(str(path))
    paras = [p.text.strip() for p in doc.paragraphs]
    headings, sections, current = [], {}, None
    for t in paras:
        if t in known:
            headings.append(t)
            current = t
            sections[current] = []
            continue
        if current and t:
            sections[current].append(MARK.sub("", t))
    n_images = len(doc.inline_shapes)
    tables = [[[c.text.strip() for c in row.cells] for row in t.rows] for t in doc.tables]
    extra = [p.text.strip() for sec in doc.sections for part in (sec.header, sec.footer) for p in part.paragraphs if p.text.strip()]
    # порядок блоков тела документа: ("p", текст) / ("t", индекс таблицы) - нужен для проверки подписей таблиц
    body, ti = [], 0
    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            text = "".join(x.text or "" for x in el.iter() if x.tag.rsplit("}", 1)[-1] == "t").strip()
            body.append(("p", text))
        elif tag == "tbl":
            body.append(("t", ti))
            ti += 1
    return {"paragraphs": [MARK.sub("", t) for t in paras if t], "raw_paragraphs": paras, "headings": headings, "sections": sections,
            "n_images": n_images, "n_tables": len(doc.tables), "tables": tables, "header_footer": extra, "body": body}


def example_blocks(examples_paragraphs):
    """EXAMPLES -> {id соединения: текст}. Границы блоков задают подписи «Compound N»."""
    blocks, cur = {}, None
    for t in examples_paragraphs:
        m = re.match(r"^Compound\s+(\d+)\b", t)
        if m and len(t) < 60:
            cur = int(m.group(1))
            blocks.setdefault(cur, [])
            blocks[cur].append(t)
            continue
        if cur is not None:
            blocks[cur].append(t)
    return {k: "\n".join(v) for k, v in blocks.items()}


def read_text(path):
    path = Path(path)
    if path.suffix.lower() == ".docx":
        d = Document(str(path))
        return "\n".join(p.text for p in d.paragraphs)
    return path.read_text(encoding="utf-8", errors="replace")
