"""Чтение итогового DOCX заявки и исходных записок."""
import re
from pathlib import Path

from docx import Document

SECTIONS = ["TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS"]
KNOWN_EXTRA = ["CROSS REFERENCE TO RELATED APPLICATIONS", "BRIEF DESCRIPTION OF THE DRAWINGS", "ABSTRACT", "SOURCE REGISTER", "COMPOUND DATA"]
MARK = re.compile(r"^\[\d{4}\]\s*")


def read_output(path):
    doc = Document(str(path))
    paras = [p.text.strip() for p in doc.paragraphs]
    headings, sections, current = [], {}, None
    for t in paras:
        if t in SECTIONS or t in KNOWN_EXTRA:
            headings.append(t)
            current = t
            sections[current] = []
            continue
        if current and t:
            sections[current].append(MARK.sub("", t))
    n_images = len(doc.inline_shapes)
    return {"paragraphs": [MARK.sub("", t) for t in paras if t], "headings": headings, "sections": sections,
            "n_images": n_images, "n_tables": len(doc.tables)}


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
