#!/usr/bin/env python3
"""
extract_experimental.py - достаёт из записки синтетика и документа биолога данные о подтверждённых
экспериментально соединениях и сопоставляет их с записями SDF.

Что делает:
  1. Записка синтетика (.docx): делит на разделы "Соединение N", разбирает каждый абзац
     (масса и выход продуктов, LC-MS, ЯМР, предупреждения), вынимает схемы (картинки) по порядку.
  2. Документ биолога (.docx): вынимает параметры ферментативного и клеточного анализов
     (реагенты с каталожными номерами, концентрации, время, приборы) и проверяет,
     есть ли в нём результаты (IC50 и т.п.).
  3. SDF: считает [M+H]+ и число H своим парсером (RDKit не нужен), сопоставляет номера
     соединений в записке с записями SDF (порядок + проверка по массе) и проверяет сумму
     интегралов в 1H ЯМР.
  4. Статус: confirmed = есть раздел синтеза с LC-MS и ЯМР и масса сходится; иначе prophetic.

Запуск:
    python extract_experimental.py --synthesis "Записка Синтетика.docx" --bio "Записка биолога.docx" \
        --sdf "ISM mols (2).sdf" --out extracted

Результат в папке --out:
    status.csv               - sdf_index,status  (для build_constructor.py --status)
    compounds_summary.csv    - сводка по соединениям
    experimental.json        - все извлечённые данные (стадии, LC-MS, ЯМР, схемы, флаги)
    bio_protocols.json       - параметры анализов
    review_report.md         - что проверить вручную (пропуски, противоречия, нет данных активности)
    schemes/                 - картинки схем синтеза c01_1.png ...
"""
import argparse
import csv
import json
import os
import re
from collections import defaultdict

import docx
from docx.text.paragraph import Paragraph

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
MONO = {"H": 1.00782503, "C": 12.0, "N": 14.0030740, "O": 15.9949146, "F": 18.9984032,
        "S": 31.9720707, "Cl": 34.9688527, "Br": 78.9183376, "I": 126.904473, "P": 30.973762}
VAL = {"C": 4, "N": 3, "O": 2, "F": 1, "Cl": 1, "Br": 1, "I": 1, "S": 2, "P": 3}
PROTON = 1.00728

FLAG_PATTERNS = [
    ("не указано в записи", r"не указан\w*"),
    ("неоднозначность исходной записи", r"в исходной записи[^.;]*"),
    ("приведённый (не пересчитанный) выход", r"приведённый выход[^.;]*"),
    ("использовано без очистки", r"(?:без дополнительной очистки|дополнительно не очищал[^.;]*|неочищенн\w+)"),
    ("выход с поправкой на чистоту", r"выход с учётом чистоты[^.;]*"),
]


def num(s):
    return float(s.replace(",", ".").replace("−", "-"))


# ----------------------------------------------------------------------------- SDF

def sdf_masses(path):
    """-> {index: {'mh': [M+H]+, 'h': число H, 'formula': 'C26H22...', 'title': первая строка записи}} (индексы с 1).
    С RDKit читаются и V2000, и V3000 (ChemDraw); без RDKit - только V2000."""
    out = {}
    recs = open(path, encoding="utf-8", errors="ignore").read().split("$$$$")
    try:
        from rdkit import Chem
        from rdkit.Chem import Descriptors, rdMolDescriptors
    except ImportError:
        Chem = None
    i = 0
    for rec in recs:
        if not rec.strip():
            continue
        lines = rec.strip("\n").split("\n")
        if len(lines) < 5:
            continue
        i += 1
        title = lines[0].strip()
        if Chem is not None:
            block = rec.lstrip("\n")
            end = block.find("M  END")
            if end < 0:
                continue
            mol = Chem.MolFromMolBlock(block[: end + 6] + "\n", sanitize=True, removeHs=False)
            if mol is None:
                continue
            h = sum(1 for a in Chem.AddHs(mol).GetAtoms() if a.GetSymbol() == "H")
            out[i] = {"mh": Descriptors.ExactMolWt(mol) + PROTON, "h": h,
                      "formula": rdMolDescriptors.CalcMolFormula(mol), "title": title}
            continue
        try:
            n, m = int(lines[3][:3]), int(lines[3][3:6])
        except ValueError:
            i -= 1
            continue
        atoms = [lines[4 + k].split()[3] for k in range(n)]
        bo = [0] * n
        for k in range(m):
            b = lines[4 + n + k]
            a1, a2, o = int(b[:3]) - 1, int(b[3:6]) - 1, int(b[6:9])
            o = 1.5 if o == 4 else o
            bo[a1] += o
            bo[a2] += o
        h = 0
        counts = defaultdict(int)
        for k, a in enumerate(atoms):
            counts[a] += 1
            h += max(0, round(VAL.get(a, 0) - bo[k]))
        counts["H"] = h
        mass = sum(MONO[a] * c for a, c in counts.items() if a in MONO)
        order = ["C", "H", "Br", "Cl", "F", "I", "N", "O", "P", "S"]
        formula = "".join(f"{a}{counts[a]}" for a in order if counts.get(a))
        out[i] = {"mh": mass + PROTON, "h": h, "formula": formula, "title": title}
    return out


# ----------------------------------------------------------------------------- записка синтетика

EN_LCMS = [
    r"\[M\s*\+\s*H\]\+?\s*(?:found|calcd\.?|calculated)?\s*[:=]?\s*(\d{2,4}\.\d+)",
    r"m/z\s*[:=]?\s*(?:found\s*)?(\d{2,4}\.\d+)\s*[\[(]?M\s*\+\s*H",
    r"(?:LC-?MS|MS|ESI)[^.\n]{0,40}?m/z\s*[:=]?\s*(\d{2,4}\.\d+)",
]


def parse_paragraph(text):
    """Разбор абзаца записки. Поддерживаются русский формат записки и английский формат патентных примеров."""
    d = {"text": text}
    lcms = re.findall(r"\[M\+H\]⁺\s*([\d]+(?:,\d+)?)", text)
    d["lcms"] = [num(x) for x in lcms]
    if not d["lcms"]:
        for pat in EN_LCMS:
            found = re.findall(pat, text)
            if found:
                d["lcms"] = [num(x) for x in found]
                break
    m = re.search(r"Получил\s+([\d,]+)\s*(мг|г)\s+(?:неочищенн\w+\s+)?(.+?)\s+в виде\s+([^,;.]+)", text)
    if m:
        d["amount"] = f"{m.group(1)} {m.group(2)}"
        d["product"] = m.group(3).strip()
        d["appearance"] = m.group(4).strip()
    else:
        m = re.search(r"\((\d+(?:\.\d+)?)\s*(mg|g)\b[^)]*\)", text)
        if m and re.search(r"yield|obtained|afford|gave", text, re.I):
            d["amount"] = f"{m.group(1)} {m.group(2)}"
    m = re.search(r"выход\s*(?:с учётом чистоты\s*)?(?:—\s*)?(\d+)\s*%", text, re.I)
    if m:
        d["yield_pct"] = int(m.group(1))
    else:
        m = re.search(r"(\d+(?:\.\d+)?)\s*%\s*(?:yield|isolated)|yield\s*(?:of|[:=])?\s*(\d+(?:\.\d+)?)\s*%", text, re.I)
        if m:
            d["yield_pct"] = int(round(float(m.group(1) or m.group(2))))
    m = re.search(r"приведённый выход\s*(?:—\s*)?(\d+)\s*%", text)
    if m:
        d["yield_pct"] = int(m.group(1))
        d["yield_reported_not_recalculated"] = True
    m = re.search(r"¹H\s*ЯМР\s*\((\d+)\s*МГц,\s*([^)]+)\):\s*δ\s*(.+)$", text, re.S)
    if not m:
        m = re.search(r"(?:¹|1)H\s*NMR\s*\((\d+)\s*MHz,\s*([^)]+)\)\s*:?\s*δ?\s*(.+)$", text, re.S)
    if m:
        peaks = m.group(3)
        d["nmr"] = {"mhz": int(m.group(1)), "solvent": m.group(2).strip(), "peaks": peaks.strip(),
                    "integral_sum": sum(int(x) for x in re.findall(r"(\d+)H\)", peaks))}
    d["flags"] = [{"kind": k, "quote": mm.group(0).strip()} for k, pat in FLAG_PATTERNS for mm in re.finditer(pat, text)]
    return d


def parse_synthesis(path, scheme_dir):
    doc = docx.Document(path)
    os.makedirs(scheme_dir, exist_ok=True)
    sections, cur = {}, None
    for el in doc.element.body.iterchildren():
        if not el.tag.endswith("}p"):
            continue
        p = Paragraph(el, doc)
        if p.style.name.lower().startswith("heading"):
            m = re.search(r"(\d+)", p.text)
            if not m:
                cur = None
                continue
            cur = int(m.group(1))
            sections[cur] = {"title": p.text.strip(), "paragraphs": [], "schemes": []}
            continue
        if cur is None:
            continue
        for k, blip in enumerate(el.findall(".//a:blip", NS)):
            rid = blip.get("{%s}embed" % NS["r"])
            part = doc.part.related_parts[rid]
            ext = part.content_type.split("/")[-1].replace("jpeg", "jpg").replace("x-emf", "emf").replace("x-wmf", "wmf")
            idx = len(sections[cur]["schemes"]) + 1
            fn = f"c{cur:02d}_{idx}.{ext}"
            with open(os.path.join(scheme_dir, fn), "wb") as f:
                f.write(part.blob)
            sections[cur]["schemes"].append({"file": fn, "after_paragraph": len(sections[cur]["paragraphs"])})
        if p.text.strip():
            sections[cur]["paragraphs"].append(parse_paragraph(p.text.strip()))
    return sections


def summarize_compound(no, sec):
    ps = sec["paragraphs"]
    final_lcms = nmr = None
    for p in reversed(ps):
        if final_lcms is None and p["lcms"]:
            final_lcms = p["lcms"][-1]
        if nmr is None and "nmr" in p:
            nmr = p["nmr"]
    final_yield, final_amount = None, None
    for p in reversed(ps):
        if re.search(rf"соединени[яе]\s+{no}\b", p["text"]) and re.search(r"Получил|выход", p["text"]):
            final_yield = p.get("yield_pct")
            m = re.search(r"Получил\s+([\d,]+)\s*(мг|г)", p["text"])
            final_amount = f"{m.group(1)} {m.group(2)}" if m else None
            break
    if final_yield is None:
        for p in reversed(ps):
            if "yield_pct" in p:
                final_yield = p["yield_pct"]
                break
    steps = [{"product": p.get("product"), "amount": p.get("amount"), "appearance": p.get("appearance"),
              "yield_pct": p.get("yield_pct"), "lcms": p["lcms"], "flags": [f["kind"] for f in p["flags"]]}
             for p in ps if "product" in p or p["lcms"]]
    return {"title": sec["title"], "final_lcms": final_lcms, "final_yield_pct": final_yield,
            "final_amount": final_amount, "nmr": nmr, "n_steps_with_product": len(steps),
            "steps": steps, "schemes": sec["schemes"],
            "flags": [dict(f, paragraph=i) for i, p in enumerate(ps) for f in p["flags"]]}


# ----------------------------------------------------------------------------- документ биолога

def parse_bio(path):
    doc = docx.Document(path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    text = "\n".join(paras)
    reagents = [{"name": m.group(1).strip(), "supplier": m.group(2).strip(), "catalog": m.group(3).strip()}
                for m in re.finditer(r"([^.;(]{3,60}?)\s*\(([^,()]+),\s*([A-Z]?-?[A-Z0-9\-]{3,})\)", text)]
    g = lambda pat, flags=0: (re.search(pat, text, flags).group(1).strip() if re.search(pat, text, flags) else None)
    enzyme = {
        "target": g(r"комплекс\w*\s+([A-Z0-9]+/[A-Z0-9]+)"),
        "expression_system": g(r"полученн\w+ в клетках ([^\s,]+)"),
        "buffer_ph": g(r"pH\s*([\d,]+)"),
        "enzyme_conc": g(r"концентрация комплекса составляла\s+([\d,]+\s*\w+)"),
        "preincubation": g(r"инкубировал с ферментом\s+([\d,]+\s*\w+)"),
        "substrate": g(r"субстрат\s+([A-Za-z ]+\d*)\s*\("),
        "substrate_conc": g(r"до концентрации\s+([\d,]+\s*\w+)"),
        "excitation_nm": g(r"возбуждения\s+([\d]+)\s*нм"),
        "emission_nm": g(r"эмиссии\s+([\d]+)\s*нм"),
        "readout": "скорость изменения интенсивности флуоресценции" if "скорость изменения интенсивности" in text else None,
        "reference_inhibitor": g(r"Референсным ингибитором служил\s+([A-Za-z0-9\-]+)"),
        "curve_fitting": "нелинейная регрессия, GraphPad Prism" if "GraphPad" in text else None,
    }
    cell = {
        "cell_line": g(r"на линии\s+([A-Za-z0-9\-]+)"),
        "medium": g(r"в среде\s+([^\s]+(?: [A-Z]-\d+)?)"),
        "supplements": g(r"добавлением\s+(.+?)\. "),
        "conditions": g(r"Культуру поддерживал при\s+(.+?)\."),
        "plate_format": g(r"в\s+(\d+)-луночные") and g(r"в\s+(\d+)-луночные") + "-well",
        "attach_time": g(r"оставлял на\s+([\d,]+\s*ч)"),
        "compound_dosing": "ECHO" if "ECHO" in text else None,
        "treatment_time": g(r"инкубировал клетки ещё\s+([\d,]+\s*\w+)"),
        "viability_assay": g(r"с помощью набора\s+([A-Za-z\-]+ [A-Za-z ]+Assay)"),
        "readout_instrument": g(r"измерял люминесценцию на приборе\s+([A-Za-z]+)"),
    }
    has_results = bool(re.search(r"IC\s?50|EC\s?50|\bKi\b|\bнМ\b\s*[:=]\s*\d", text)) and bool(re.search(r"IC\s?50", text))
    return {"raw_paragraphs": paras, "enzyme_assay": enzyme, "cell_assay": cell,
            "reagents": reagents, "contains_numeric_results": has_results}


# ----------------------------------------------------------------------------- сопоставление

def map_to_sdf(summaries, masses, tol=0.6):
    assign, used, conf = {}, set(), {}
    for no, s in summaries.items():
        if s["final_lcms"] is None:
            continue
        if no in masses and no not in used and abs(masses[no]["mh"] - s["final_lcms"]) <= tol:
            assign[no], conf[no] = no, "порядок + масса"
            used.add(no)
    for no, s in summaries.items():
        if no in assign or s["final_lcms"] is None:
            continue
        cand = [j for j, m in masses.items() if j not in used and abs(m["mh"] - s["final_lcms"]) <= tol]
        if cand:
            assign[no], conf[no] = cand[0], f"только масса (кандидатов: {len(cand)}, проверьте вручную)"
            used.add(cand[0])
    return assign, conf


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--synthesis", required=True)
    ap.add_argument("--bio")
    ap.add_argument("--sdf", required=True)
    ap.add_argument("--out", default="extracted")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)

    secs = parse_synthesis(a.synthesis, os.path.join(a.out, "schemes"))
    summ = {no: summarize_compound(no, s) for no, s in sorted(secs.items())}
    masses = sdf_masses(a.sdf)
    assign, conf = map_to_sdf(summ, masses)
    bio = parse_bio(a.bio) if a.bio else None

    # сводка и статусы
    rows, status = [], {}
    for j in sorted(masses):
        no = next((n for n, jj in assign.items() if jj == j), None)
        m = masses[j]
        if no is None:
            status[j] = "prophetic"
            rows.append([j, "", m["formula"], f"{m['mh']:.1f}", "", "", "", "", "", "prophetic", "нет раздела синтеза"])
            continue
        s = summ[no]
        ok = s["final_lcms"] is not None and s["nmr"] is not None
        status[j] = "confirmed" if ok else "prophetic"
        ns = s["nmr"]["integral_sum"] if s["nmr"] else ""
        note = []
        if ns != "" and ns > m["h"]:
            note.append(f"сумма интегралов ЯМР {ns} больше числа H в структуре {m['h']}")
        elif ns != "" and m["h"] - ns >= 3:
            note.append(f"в ЯМР не хватает {m['h'] - ns} H (обменивающиеся протоны?)")
        rows.append([j, no, m["formula"], f"{m['mh']:.1f}", s["final_lcms"], s["final_yield_pct"], s["final_amount"] or "",
                     ns, m["h"], status[j], "; ".join([conf[no]] + note)])
    unmatched = [n for n in summ if n not in assign]

    with open(os.path.join(a.out, "status.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for j, st in status.items():
            w.writerow([j, st])
    with open(os.path.join(a.out, "compounds_summary.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["sdf_index", "doc_no", "formula_from_sdf", "calc_[M+H]+", "found_[M+H]+", "final_yield_%",
                    "final_amount", "NMR_integral_sum", "H_in_structure", "status", "notes"])
        w.writerows(rows)
    with open(os.path.join(a.out, "experimental.json"), "w", encoding="utf-8") as f:
        json.dump({"compounds": {str(k): dict(v, sdf_index=assign.get(k), match=conf.get(k)) for k, v in summ.items()},
                   "sdf_masses": masses, "unmatched_doc_compounds": unmatched}, f, ensure_ascii=False, indent=2)
    if bio:
        with open(os.path.join(a.out, "bio_protocols.json"), "w", encoding="utf-8") as f:
            json.dump(bio, f, ensure_ascii=False, indent=2)

    # отчёт
    L = ["# Отчёт по извлечению экспериментальных данных\n"]
    n_conf = sum(1 for s in status.values() if s == "confirmed")
    L.append(f"Соединений в SDF: {len(masses)}; подтверждено экспериментально (есть синтез, LC-MS, ЯМР): **{n_conf}**; "
             f"гипотетических: **{len(masses) - n_conf}** (SDF: {', '.join(str(j) for j, s in status.items() if s == 'prophetic') or 'нет'}).\n")
    if unmatched:
        L.append(f"Разделы записки без пары в SDF: {unmatched}\n")
    L.append("## Сводка\n\n| SDF | Записка | Формула | Расч. [M+H]+ | LC-MS | Выход, % | Статус | Примечание |\n|---|---|---|---|---|---|---|---|")
    for r in rows:
        L.append(f"| {r[0]} | {r[1]} | {r[2]} | {r[3]} | {r[4]} | {r[5]} | {r[9]} | {r[10]} |")
    L.append("\n## Что проверить вручную в записке синтетика\n")
    grp = defaultdict(lambda: {"quote": "", "comps": set()})
    for no, s in summ.items():
        for fl in s["flags"]:
            g = grp[(fl["kind"], fl["quote"][:120])]
            g["comps"].add(no)
    by_kind = defaultdict(list)
    for (kind, quote), g in grp.items():
        by_kind[kind].append((quote, sorted(g["comps"])))
    for kind, items in by_kind.items():
        L.append(f"### {kind}\n")
        for quote, comps in items:
            L.append(f"- «{quote}» (соединения: {', '.join(map(str, comps))})")
        L.append("")
    L.append("Выходы, помеченные как «приведённый», не пересчитаны из масс и молярных масс: перед подачей их нужно проверить.\n")
    L.append("## Биологические данные\n")
    if bio:
        L.append(f"Протоколы найдены: ферментативный анализ ({bio['enzyme_assay'].get('target')}) и клеточный "
                 f"({bio['cell_assay'].get('cell_line')}). Параметры сохранены в bio_protocols.json.")
        if not bio["contains_numeric_results"]:
            L.append("\n**Числовых результатов (IC50 и т.п.) в документе биолога нет**: только методики. "
                     "Для раздела Examples и категорий активности нужна таблица результатов (Excel/CSV) с номерами соединений; "
                     "без неё соединения можно считать подтверждёнными только по химической характеризации, а не по биологии.")
    else:
        L.append("Документ биолога не передан.")
    with open(os.path.join(a.out, "review_report.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(L) + "\n")
    print(f"Готово: {a.out}/ (status.csv, compounds_summary.csv, experimental.json, review_report.md, schemes/)")
    print(f"Подтверждено: {n_conf} из {len(masses)}")


if __name__ == "__main__":
    main()
