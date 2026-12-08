#!/usr/bin/env python3
"""
build_docx.py - собирает Word-документ: формула Маркуша (рисунок + определения заместителей)
и все соединения по порядку (рисунки с номерами 1..N).

Использование:
    python markush_builder.py "mols.sdf" --out out
    python build_docx.py "mols.sdf" --markush out --level broad --out patent_structures.docx

Параметры:
    --level narrow|medium|broad   какой вариант формулы считать итоговым (по умолчанию broad)
    --ids ids.csv                 CSV "номер записи SDF, патентный номер" - порядок и номера из него;
                                  без файла соединения нумеруются 1..N в порядке SDF
    --formula-last                формулу поставить после соединений (по умолчанию - перед ними)
    --cols 3                      число колонок в сетке соединений
    --bio bio.csv                 необязательно: CSV "номер записи SDF, категория активности" -> подпись под рисунком

Требуется: rdkit, python-docx. Не тестировалось на реальных данных RDKit (проверена только сборка DOCX на заглушках).
"""
import argparse
import csv
import io
import json
import os
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from rdkit import Chem
from rdkit.Chem import rdDepictor
from rdkit.Chem.Draw import rdMolDraw2D


# ----------------------------------------------------------------------------- рисунки

def _has_coords(m):
    if m.GetNumConformers() == 0:
        return False
    c = m.GetConformer()
    return any(abs(c.GetAtomPosition(i).x) + abs(c.GetAtomPosition(i).y) > 1e-6 for i in range(m.GetNumAtoms()))


def draw_mol_png(m, size=(420, 320)):
    m = Chem.Mol(m)
    if not _has_coords(m):
        rdDepictor.Compute2DCoords(m)
    d = rdMolDraw2D.MolDraw2DCairo(*size)
    d.drawOptions().padding = 0.08
    d.DrawMolecule(m)
    d.FinishDrawing()
    return d.GetDrawingText()


def draw_formula_png(ref_mol, core_to_atom, core_labels, size=(760, 520)):
    """Рисунок общей формулы: ядро опорной молекулы, переменные атомы -> X<n>, точки замещения -> R<n>."""
    rw = Chem.RWMol(ref_mol)
    keep = {mi: ci for ci, mi in enumerate(core_to_atom)}
    labels = {}  # mol idx -> label for dummy
    # метки переменных атомов
    for ci, mi in enumerate(core_to_atom):
        lab = core_labels.get(str(ci), {})
        if lab.get("x"):
            a = rw.GetAtomWithIdx(mi)
            a.SetProp("atomLabel", f"X{lab['x']}")
    # удаляем всё, что не ядро
    for idx in sorted((a.GetIdx() for a in rw.GetAtoms() if a.GetIdx() not in keep), reverse=True):
        rw.RemoveAtom(idx)
    # после удаления индексы сдвинулись: восстановим соответствие ядро -> новый индекс
    order = sorted(keep)  # старые индексы по возрастанию = новый порядок
    new_idx = {old: i for i, old in enumerate(order)}
    # добавляем точки R
    for ci, mi in enumerate(core_to_atom):
        lab = core_labels.get(str(ci), {})
        for r in lab.get("r", []):
            dummy = Chem.Atom(0)
            dummy.SetProp("atomLabel", r)
            j = rw.AddAtom(dummy)
            rw.AddBond(new_idx[mi], j, Chem.BondType.SINGLE)
    mol = rw.GetMol()
    mol.UpdatePropertyCache(False)
    Chem.FastFindRings(mol)
    rdDepictor.Compute2DCoords(mol)
    d = rdMolDraw2D.MolDraw2DCairo(*size)
    d.drawOptions().padding = 0.1
    d.DrawMolecule(mol)
    d.FinishDrawing()
    return d.GetDrawingText()


# ----------------------------------------------------------------------------- текст формулы

def formula_lines(mk, level):
    lv = mk["levels"][level]
    lines = []
    for x, els in mk["variable_atoms"].items():
        n = x[1:]
        has_r = f"R{n}" in lv["positions"]
        if set(els) == {"C", "N"} and has_r:
            lines.append(f"{x} is N or CR{n};")
        else:
            lines.append(f"{x} is {' or '.join(sorted(els))};")
    for pos, defs in lv["positions"].items():
        parts = []
        for d in defs:
            t = d["text"] + ("" if d["supported"] else " *")
            parts.append(t)
        lines.append(f"each {pos} is independently selected from: " + "; ".join(parts) + ";")
    return lines


# ----------------------------------------------------------------------------- вспомогательное

def load_map(path):
    out = {}
    if path:
        with open(path, newline="", encoding="utf-8") as f:
            for row in csv.reader(f):
                if len(row) >= 2 and row[0].strip().isdigit():
                    out[int(row[0])] = row[1].strip()
    return out


def read_sdf(path):
    res = []
    sup = Chem.SDMolSupplier()  # чтение через текст: RDKit на Windows не открывает пути с кириллицей
    sup.SetData(Path(path).read_text(encoding="utf-8", errors="replace"), removeHs=False, sanitize=True)
    for i, m in enumerate(sup, 1):
        if m is None:
            print(f"[warn] запись {i} не прочитана")
            continue
        res.append((i, Chem.RemoveHs(m)))
    return res


def set_margins(doc, cm=1.8):
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(cm)
        s.top_margin = s.bottom_margin = Cm(cm)


def add_formula_section(doc, mk, mols_by_idx, level, add_png, risk=None):
    doc.add_heading("Formula (I): обобщённая структура (формула Маркуша)", level=1)
    ref = mk["reference"]
    png = draw_formula_png(mols_by_idx[ref["sdf_index"]], ref["core_to_atom"], mk["core_labels"])
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_png(p, png, Cm(12))
    cap = doc.add_paragraph("Formula (I)")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("wherein:")
    for line in formula_lines(mk, level):
        doc.add_paragraph(line, style="List Bullet")
    if any(not d["supported"] for defs in mk["levels"][level]["positions"].values() for d in defs):
        note = doc.add_paragraph("* определение не подтверждено экспериментальными примерами (только гипотетические соединения или расширение).")
        note.runs[0].italic = True
    if risk:
        doc.add_paragraph(f"Выбранный уровень риска формулы: {risk['band']} ({risk['score']}/100).")
    m = mk["levels"][level]["metrics"]
    t = doc.add_table(rows=1, cols=4)
    t.style = "Light Grid Accent 1"
    for c, h in zip(t.rows[0].cells, ["Вариант", "Покрытие", "Определений", "Подтверждено примерами"]):
        c.text = h
    row = t.add_row().cells
    row[0].text = level
    row[1].text = f"{m['coverage']:.0%}"
    row[2].text = str(m["definitions"])
    row[3].text = f"{m['supported_share']:.0%}"


def add_compounds_section(doc, items, cols, add_png):
    doc.add_heading("Compounds", level=1)
    rows = (len(items) + cols - 1) // cols
    table = doc.add_table(rows=rows, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    width = Cm(17.4 / cols)
    for n, (label, caption, png) in enumerate(items):
        cell = table.cell(n // cols, n % cols)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_png(p, png, width - Cm(0.3))
        c = cell.add_paragraph(f"Compound {label}" + (f" ({caption})" if caption else ""))
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in c.runs:
            r.font.size = Pt(10)
            r.bold = True


def default_add_png(paragraph, png, width):
    paragraph.add_run().add_picture(io.BytesIO(png), width=width)


def build(sdf, markush_dir, level, ids_path, out, formula_last, cols, bio_path, add_png=default_add_png, selection_path=None):
    with open(os.path.join(markush_dir, "markush.json"), encoding="utf-8") as f:
        mk = json.load(f)
    if "reference" not in mk or "core_labels" not in mk:
        raise SystemExit(
            "В markush.json нет данных для рисунка формулы: он создан старой версией markush_builder.py.\n"
            "Замените markush_builder.py новой версией и запустите его заново, затем повторите build_docx.py."
        )
    sel = None
    if selection_path:
        with open(selection_path, encoding="utf-8") as f:
            sel = json.load(f)
        mk["variable_atoms"] = sel.get("variable_atoms", mk["variable_atoms"])
        mk["levels"]["custom"] = {"metrics": sel["metrics"], "positions": sel["positions"]}
        level = "custom"
    mols = read_sdf(sdf)
    by_idx = dict(mols)
    ids = load_map(ids_path)
    bio = load_map(bio_path)

    # порядок: по номеру патента, если дан, иначе по порядку SDF; сквозная нумерация 1..N
    order = [i for i, _ in mols]
    if ids:
        def keyf(i):
            v = ids.get(i, "")
            return (0, int(v)) if v.isdigit() else (1, i)
        order.sort(key=keyf)
    items = []
    cstat = (sel or {}).get("compound_status", {})
    for n, i in enumerate(order, 1):
        cap = bio.get(i, "")
        if cstat.get(str(i)) == "prophetic":
            cap = (cap + ", " if cap else "") + "prophetic"
        items.append((str(n), cap, draw_mol_png(by_idx[i])))

    doc = Document()
    set_margins(doc)
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading("Structures of the claimed compounds", level=0)
    if not formula_last:
        add_formula_section(doc, mk, by_idx, level, add_png, risk=(sel or {}).get("risk"))
        doc.add_page_break()
    add_compounds_section(doc, items, cols, add_png)
    if formula_last:
        doc.add_page_break()
        add_formula_section(doc, mk, by_idx, level, add_png, risk=(sel or {}).get("risk"))

    # таблица соответствия нумерации
    doc.add_page_break()
    doc.add_heading("Соответствие номеров", level=1)
    t = doc.add_table(rows=1, cols=2)
    t.style = "Light Grid Accent 1"
    t.rows[0].cells[0].text = "Номер в документе"
    t.rows[0].cells[1].text = "Запись SDF"
    for n, i in enumerate(order, 1):
        r = t.add_row().cells
        r[0].text = str(n)
        r[1].text = str(i)
    doc.save(out)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("sdf")
    ap.add_argument("--markush", default="markush_out", help="папка с результатом markush_builder.py")
    ap.add_argument("--level", default="broad", choices=["narrow", "medium", "broad"])
    ap.add_argument("--ids")
    ap.add_argument("--bio")
    ap.add_argument("--out", default="patent_structures.docx")
    ap.add_argument("--cols", type=int, default=3)
    ap.add_argument("--formula-last", action="store_true")
    ap.add_argument("--selection", help="selection.json из конструктора (constructor.html): переопределяет --level")
    a = ap.parse_args()
    print("Сохранено:", build(a.sdf, a.markush, a.level, a.ids, a.out, a.formula_last, a.cols, a.bio, selection_path=a.selection))


if __name__ == "__main__":
    main()
