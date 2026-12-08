#!/usr/bin/env python3
"""
markush_builder.py - построение формулы Маркуша из SDF-набора соединений.

Алгоритм:
  1. Общее "размытое" ядро (MCS, атомы и связи сравниваются как any).
  2. Для каждой молекулы - разложение на ядро и заместители; позиция = индекс атома ядра.
  3. Позиции, где у ядра встречаются разные элементы (C/N), - переменные атомы X.
  4. Классификация заместителей (H, halo, alkyl, cycloalkyl, alkoxy, heteroaryl, cage ...).
  5. Три варианта определений: narrow / medium / broad + метрики
     (покрытие, обоснованность примерами, индекс широты).

Запуск:
    python markush_builder.py mols.sdf --out out/ --min-support 2
    python markush_builder.py mols.sdf --ids ids.csv   # ids.csv: строка на запись SDF, колонки: sdf_index,patent_no

Требуется RDKit. НЕ тестировалось на ваших данных: проверьте результат глазами.
Известные ограничения: симметричное ядро может дать неверное сопоставление позиций;
заместители, соединённые с ядром в двух и более точках (мостики, переменное кольцо B),
выносятся в список unresolved_bridges и требуют ручного/LLM-обобщения.
"""
import argparse
import csv
import json
from pathlib import Path
import math
import os
from collections import Counter, defaultdict
from dataclasses import dataclass, field

try:
    from rdkit import Chem
    from rdkit.Chem import AllChem, rdFMCS
    from rdkit.Chem.Draw import rdMolDraw2D
except ImportError:  # pragma: no cover
    raise SystemExit("Нужен RDKit: conda install -c conda-forge rdkit  (или pip install rdkit)")

HALO = {"F", "Cl", "Br", "I"}

# Условные веса классов для "индекса широты" (относительные, не химически строгие).
CLASS_WEIGHT = {
    "H": 1, "halo": 4, "cyano": 1, "alkyl": 6, "haloalkyl": 6, "alkoxy": 6,
    "alkenyl": 4, "alkynyl": 4, "amino": 5, "carbonyl": 5, "heteroalkyl": 6,
    "cycloalkyl": 4, "heterocycloalkyl": 8, "aryl": 3, "heteroaryl": 10,
    "cage": 3, "other": 3,
}

# Обобщённые (патентные) определения для широкого варианта.
BROAD_RULES = {
    "alkyl": ("optionally substituted C1-6 alkyl", 1, 6),
    "haloalkyl": ("C1-6 haloalkyl", 1, 6),
    "alkoxy": ("-OR (R = optionally substituted C1-6 alkyl)", None, None),
    "alkenyl": ("optionally substituted C2-6 alkenyl", None, None),
    "alkynyl": ("optionally substituted C2-6 alkynyl", None, None),
    "heteroalkyl": ("optionally substituted C1-6 heteroalkyl", None, None),
    "cycloalkyl": ("optionally substituted C3-6 cycloalkyl", None, None),
    "heterocycloalkyl": ("optionally substituted 3- to 6-membered heterocycloalkyl", None, None),
    "aryl": ("optionally substituted phenyl", None, None),
    "heteroaryl": ("optionally substituted monocyclic or bicyclic heteroaryl", None, None),
    "cage": ("optionally substituted cage carbocycle (phenyl isostere)", None, None),
    "amino": ("-N(R')2", None, None),
    "carbonyl": ("-C(O)R'", None, None),
    "halo": ("halo", None, None),
    "cyano": ("-CN", None, None),
}
# Расширения "по умолчанию" для позиции, где есть хоть один не-H заместитель (помечаются как не подтверждённые).
BROAD_EXTENSIONS = ["halo", "cyano", "alkoxy", "alkyl"]

COMMON_NAMES = {
    "*F": "fluoro", "*Cl": "chloro", "*Br": "bromo", "*I": "iodo", "*C#N": "cyano",
    "*C": "methyl", "*CC": "ethyl", "*C(C)C": "isopropyl", "*C(F)(F)F": "trifluoromethyl",
    "*OC": "methoxy", "*OCC": "ethoxy", "*C1CC1": "cyclopropyl", "*OCC1CC1": "cyclopropylmethoxy",
    "*N": "amino", "*O": "hydroxy",
}


# ----------------------------------------------------------------------------- ввод

def _suppl(path):
    """RDKit на Windows не открывает файлы с кириллицей в пути: читаем текст сами и передаём его в SDMolSupplier."""
    text = Path(path).read_text(encoding="utf-8", errors="replace")
    sup = Chem.SDMolSupplier()
    sup.SetData(text, removeHs=False, sanitize=True)
    return sup


def load_mols(path):
    mols = []
    sup = _suppl(path)
    for i, m in enumerate(sup, 1):
        if m is None:
            print(f"[warn] запись {i} не прочитана, пропускаю")
            continue
        mols.append((i, Chem.RemoveHs(m)))
    return mols


def load_ids(path):
    if not path:
        return {}
    out = {}
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.reader(f):
            if len(row) >= 2 and row[0].isdigit():
                out[int(row[0])] = row[1]
    return out


# ----------------------------------------------------------------------------- ядро

def find_core(mols, timeout=60):
    res = rdFMCS.FindMCS(
        [m for _, m in mols],
        atomCompare=rdFMCS.AtomCompare.CompareAny,
        bondCompare=rdFMCS.BondCompare.CompareAny,
        ringMatchesRingOnly=True,
        completeRingsOnly=True,
        threshold=1.0,
        timeout=timeout,
    )
    if res.canceled:
        print("[warn] MCS остановлен по таймауту, ядро может быть неполным")
    core = Chem.MolFromSmarts(res.smartsString)
    if core is None or core.GetNumAtoms() < 6:
        raise SystemExit("Общее ядро слишком мало: разбейте набор на серии (кластеризация) и запустите по каждой.")
    return core, res


def pick_matches(core, mols):
    """Для каждой молекулы выбираем одно сопоставление ядра, согласованное с первой молекулой."""
    ref_id, ref = mols[0]
    ref_match = ref.GetSubstructMatches(core, uniquify=False, maxMatches=2000)[0]
    ref_el = [ref.GetAtomWithIdx(i).GetSymbol() for i in ref_match]
    ref_deg = [ref.GetAtomWithIdx(i).GetDegree() for i in ref_match]
    out = {}
    for mid, m in mols:
        ms = m.GetSubstructMatches(core, uniquify=False, maxMatches=2000)
        if not ms:
            raise SystemExit(f"Ядро не найдено в молекуле {mid}")

        def score(match):
            s = 0
            for ci, mi in enumerate(match):
                a = m.GetAtomWithIdx(mi)
                s += (a.GetSymbol() == ref_el[ci]) + (a.GetDegree() == ref_deg[ci])
            return s

        out[mid] = max(ms, key=score)
    return out


# ----------------------------------------------------------------------------- разложение

def fragment_smiles(m, comp, core_atom):
    """SMILES заместителя; атом ядра, к которому он присоединён, заменяется на '*'."""
    rw = Chem.RWMol(m)
    ca = rw.GetAtomWithIdx(core_atom)
    ca.SetAtomicNum(0)
    ca.SetIsAromatic(False)
    ca.SetNoImplicit(True)
    ca.SetNumExplicitHs(0)
    ca.SetFormalCharge(0)
    keep = set(comp) | {core_atom}
    for idx in sorted((a.GetIdx() for a in rw.GetAtoms() if a.GetIdx() not in keep), reverse=True):
        rw.RemoveAtom(idx)
    frag = rw.GetMol()
    try:
        Chem.SanitizeMol(frag)
    except Exception:
        pass
    return Chem.MolToSmiles(frag)


def decompose(m, match):
    core_set = set(match)
    pos_of = {mi: ci for ci, mi in enumerate(match)}
    seen = set()
    singles = defaultdict(list)   # core_idx -> [smiles]
    bridges = []                  # (tuple(core_idx), smiles of whole component with * at each link)
    for ci, mi in enumerate(match):
        for nb in m.GetAtomWithIdx(mi).GetNeighbors():
            j = nb.GetIdx()
            if j in core_set or j in seen:
                continue
            comp, stack = set(), [j]
            while stack:
                x = stack.pop()
                if x in comp:
                    continue
                comp.add(x)
                for y in m.GetAtomWithIdx(x).GetNeighbors():
                    k = y.GetIdx()
                    if k not in core_set and k not in comp:
                        stack.append(k)
            seen |= comp
            links = [(pos_of[y.GetIdx()], x, y.GetIdx())
                     for x in comp for y in m.GetAtomWithIdx(x).GetNeighbors() if y.GetIdx() in core_set]
            if len(links) == 1:
                singles[links[0][0]].append(fragment_smiles(m, comp, links[0][2]))
            else:
                bridges.append((tuple(sorted(l[0] for l in links)), Chem.MolFragmentToSmiles(m, atomsToUse=sorted(comp))))
    return singles, bridges


# ----------------------------------------------------------------------------- классификация

def _ring_systems(m):
    rings = [set(r) for r in m.GetRingInfo().AtomRings()]
    systems = []
    for r in rings:
        merged = [s for s in systems if s & r]
        for s in merged:
            systems.remove(s)
            r |= s
        systems.append(r)
    return systems


def classify(smi):
    """-> (класс, размер n). n = число атомов углерода для цепей / число атомов в кольцевой системе."""
    if smi == "H":
        return "H", 0
    m = Chem.MolFromSmiles(smi)
    if m is None:
        return "other", 0
    dummy = next(a for a in m.GetAtoms() if a.GetAtomicNum() == 0)
    root = dummy.GetNeighbors()[0]
    heavy = [a for a in m.GetAtoms() if a.GetIdx() != dummy.GetIdx()]
    syms = [a.GetSymbol() for a in heavy]
    n_heavy = len(heavy)
    n_c = syms.count("C")
    if n_heavy == 1 and syms[0] in HALO:
        return "halo", 1
    has_triple = any(b.GetBondType() == Chem.BondType.TRIPLE for b in m.GetBonds())
    if n_heavy == 2 and sorted(syms) == ["C", "N"] and has_triple:
        return "cyano", 1
    if root.GetSymbol() == "O" and root.GetDegree() == 2:
        return "alkoxy", n_c
    if root.GetSymbol() == "N":
        return "amino", n_c
    if root.GetSymbol() == "C" and any(
        b.GetBondType() == Chem.BondType.DOUBLE and b.GetOtherAtom(root).GetSymbol() == "O"
        for b in root.GetBonds()
    ):
        return "carbonyl", n_c
    ri = m.GetRingInfo()
    if ri.NumRings() == 0:
        unsat_d = any(b.GetBondType() == Chem.BondType.DOUBLE for b in m.GetBonds())
        if set(syms) <= {"C"}:
            return ("alkenyl" if unsat_d else "alkynyl" if has_triple else "alkyl"), n_c
        if set(syms) <= {"C"} | HALO:
            return "haloalkyl", n_c
        return "heteroalkyl", n_c
    # есть кольца: берём кольцевую систему, ближайшую к корню
    systems = _ring_systems(m)
    sysm = next((s for s in systems if root.GetIdx() in s), None)
    if sysm is None:  # кольцо через линкер
        sysm = max(systems, key=len)
    atoms = [m.GetAtomWithIdx(i) for i in sysm]
    n_rings = sum(1 for r in ri.AtomRings() if set(r) <= sysm)
    all_c = all(a.GetSymbol() == "C" for a in atoms)
    aromatic = all(a.GetIsAromatic() for a in atoms)
    if n_rings >= 4 and all_c and not aromatic:
        return "cage", len(sysm)
    if aromatic:
        return ("aryl" if all_c else "heteroaryl"), len(sysm)
    if any(a.GetIsAromatic() for a in atoms):
        return "heteroaryl", len(sysm)
    return ("cycloalkyl" if all_c else "heterocycloalkyl"), len(sysm)


def human(smi):
    if smi == "H":
        return "hydrogen"
    return COMMON_NAMES.get(smi, smi.replace("*", "", 1) or smi)


# ----------------------------------------------------------------------------- определения

@dataclass
class Definition:
    text: str
    kind: str                   # exact | class
    cls: str = ""
    smiles: set = field(default_factory=set)
    nmin: int = None
    nmax: int = None
    examples: list = field(default_factory=list)   # номера соединений-примеров
    supported: bool = True

    def accepts(self, smi, cls, n):
        if self.kind == "exact":
            return smi in self.smiles
        if cls != self.cls:
            return False
        return self.nmin is None or (n is not None and self.nmin <= n <= self.nmax)


def effective_rules(rules=None):
    """Стандартные формулировки широкого варианта + переопределения из case_config.json: {класс: (текст, мин., макс.)}."""
    merged = dict(BROAD_RULES)
    merged.update(rules or {})
    return merged


def build_defs(stats, level, min_support, rules=None, extensions=None):
    """stats: {smiles: set(mol_id)} для одной позиции R. -> список Definition.
    rules / extensions: переопределения широкого варианта (по умолчанию BROAD_RULES и BROAD_EXTENSIONS)."""
    R = effective_rules(rules)
    EXT = BROAD_EXTENSIONS if extensions is None else extensions
    defs = []
    by_cls = defaultdict(lambda: {"ids": set(), "ns": [], "smiles": set()})
    for smi, ids in stats.items():
        cls, n = classify(smi)
        d = by_cls[cls]
        d["ids"] |= ids
        d["ns"].append(n)
        d["smiles"].add(smi)

    def exact(cls_data):
        for smi in sorted(cls_data["smiles"]):
            defs.append(Definition(human(smi), "exact", smiles={smi}, examples=sorted(stats[smi])))

    for cls, d in sorted(by_cls.items()):
        if cls == "H" or level == "narrow":
            exact(d)
        elif level == "medium":
            if len(d["ids"]) >= min_support and cls not in ("other",):
                lo, hi = min(d["ns"]), max(d["ns"])
                if cls in ("alkyl", "haloalkyl", "alkoxy"):
                    txt = f"{cls} C{lo}-{hi}" if lo != hi else f"{cls} C{lo}"
                    defs.append(Definition(txt, "class", cls=cls, nmin=lo, nmax=hi, examples=sorted(d["ids"])))
                else:
                    defs.append(Definition(cls, "class", cls=cls, nmin=None, nmax=None, examples=sorted(d["ids"])))
            else:
                exact(d)
        else:  # broad
            text, lo, hi = R.get(cls, (cls, None, None))
            defs.append(Definition(text, "class", cls=cls, nmin=lo, nmax=hi, examples=sorted(d["ids"])))
    if level == "broad" and any(c != "H" for c in by_cls):
        have = {d.cls for d in defs if d.kind == "class"}
        for cls in EXT:
            if cls not in have and cls in R:
                text, lo, hi = R[cls]
                defs.append(Definition(text, "class", cls=cls, nmin=lo, nmax=hi, examples=[], supported=False))
    return defs


# ----------------------------------------------------------------------------- сборка

def build(mols, min_support):
    core, mcs = find_core(mols)
    matches = pick_matches(core, mols)

    # элементы по позициям ядра
    elems = defaultdict(set)
    for mid, m in mols:
        for ci, mi in enumerate(matches[mid]):
            elems[ci].add(m.GetAtomWithIdx(mi).GetSymbol())

    # заместители по позициям (слот = ci или ci.k для нескольких заместителей на одном атоме)
    per_mol = {}
    bridges_all = defaultdict(list)
    for mid, m in mols:
        singles, bridges = decompose(m, matches[mid])
        slots = {}
        for ci, lst in singles.items():
            for k, smi in enumerate(sorted(lst)):
                slots[(ci, k)] = smi
        per_mol[mid] = slots
        for pos, smi in bridges:
            bridges_all[pos].append((mid, smi))

    slot_keys = sorted({k for s in per_mol.values() for k in s})
    var_atoms = {ci for ci, e in elems.items() if len(e) > 1}
    # R нумеруются подряд (R1, R2, ...) только по позициям, где есть заместитель; X (переменные атомы) - отдельно, тоже подряд
    r_positions = sorted({k[0] for k in slot_keys})
    label_idx = {ci: i + 1 for i, ci in enumerate(r_positions)}

    stats = {}  # slot -> {smiles: set(ids)}
    for key in slot_keys:
        st = defaultdict(set)
        for mid, _ in mols:
            st[per_mol[mid].get(key, "H")].add(mid)
        stats[key] = st

    return core, mcs, matches, elems, var_atoms, label_idx, slot_keys, stats, per_mol, bridges_all


def evaluate(level_defs, mols, per_mol, slot_keys):
    """Покрытие: все ли соединения укладываются в определения уровня."""
    ok = 0
    failed = []
    for mid, _ in mols:
        good = True
        for key in slot_keys:
            smi = per_mol[mid].get(key, "H")
            cls, n = classify(smi)
            if not any(d.accepts(smi, cls, n) for d in level_defs[key]):
                good = False
                failed.append((mid, key, smi))
        ok += good
    allds = [d for defs in level_defs.values() for d in defs]
    supported = sum(1 for d in allds if d.supported)
    log_breadth = sum(math.log10(max(1, sum(
        1 if d.kind == "exact" else CLASS_WEIGHT.get(d.cls, 3) for d in defs))) for defs in level_defs.values())
    return {
        "coverage": ok / len(mols),
        "definitions": len(allds),
        "supported_share": supported / len(allds) if allds else 1.0,
        "breadth_log10": round(log_breadth, 2),
        "uncovered": failed,
    }


def x_labels(var_atoms):
    """Номера переменных атомов: X1, X2, ... подряд, независимо от нумерации R."""
    return {ci: i + 1 for i, ci in enumerate(sorted(var_atoms))}


def render_text(level, level_defs, elems, var_atoms, label_idx, slot_keys, ids):
    lines = []
    xl = x_labels(var_atoms)
    for ci in sorted(var_atoms):
        n = xl[ci]
        els = sorted(elems[ci], key=lambda e: (e != "N", e))
        has_r = any(k[0] == ci for k in slot_keys)
        if set(els) == {"C", "N"} and has_r:
            lines.append(f"X{n} is N or CR{label_idx[ci]};")
        else:
            lines.append(f"X{n} is {' or '.join(els)};")
    for key in slot_keys:
        ci, k = key
        n = label_idx[ci]
        tag = f"R{n}" + (f"'" * k)
        parts = []
        for d in level_defs[key]:
            ex = ""
            if level != "narrow" and d.examples:
                ex = " [" + ",".join(ids.get(e, str(e)) for e in d.examples) + "]"
            flag = "" if d.supported else " (расширение без примеров)"
            parts.append(d.text + ex + flag)
        lines.append(f"each {tag} is independently selected from: " + "; ".join(parts) + ";")
    return "\n".join(lines)


def draw_core(core, var_atoms, label_idx, slot_keys, path):
    try:
        c = Chem.Mol(core)
        c.UpdatePropertyCache(False)
        xl = x_labels(var_atoms)
        for ci in sorted(set(label_idx) | set(var_atoms)):
            note = []
            if ci in var_atoms:
                note.append(f"X{xl[ci]}")
            if ci in label_idx:
                note.append(f"R{label_idx[ci]}")
            c.GetAtomWithIdx(ci).SetProp("atomNote", "/".join(note))
        AllChem.Compute2DCoords(c)
        d = rdMolDraw2D.MolDraw2DSVG(650, 480)
        d.DrawMolecule(c)
        d.FinishDrawing()
        with open(path, "w", encoding="utf-8") as f:
            f.write(d.GetDrawingText())
    except Exception as e:  # рисунок - не критично
        print(f"[warn] рисунок ядра не построен: {e}")


def compute_json(mols, min_support=2, ids=None, rules=None, extensions=None):
    """То же, что main(), но без файлов: возвращает словарь формата markush.json
    + 'substituents' ({sdf_index: {R-метка: SMILES}}) и 'bridges' (нерешённые мостики)."""
    ids = ids or {}
    core, mcs, matches, elems, var_atoms, label_idx, slot_keys, stats, per_mol, bridges = build(mols, min_support)
    levels = {}
    for level in ("narrow", "medium", "broad"):
        level_defs = {key: build_defs(stats[key], level, min_support, rules, extensions) for key in slot_keys}
        metrics = evaluate(level_defs, mols, per_mol, slot_keys)
        text = render_text(level, level_defs, elems, var_atoms, label_idx, slot_keys, ids)
        levels[level] = (level_defs, metrics, text)
    lab = lambda k: f"R{label_idx[k[0]]}{chr(39) * k[1]}"
    return {
        "core_smarts": mcs.smartsString,
        "reference": {"sdf_index": mols[0][0], "core_to_atom": list(matches[mols[0][0]])},
        "core_labels": {
            str(ci): {
                "x": x_labels(var_atoms).get(ci),
                "r": [lab(k) for k in slot_keys if k[0] == ci],
            } for ci in sorted(set(label_idx) | set(var_atoms))
        },
        "variable_atoms": {f"X{x_labels(var_atoms)[c]}": sorted(elems[c]) for c in sorted(var_atoms)},
        "levels": {
            lv: {
                "metrics": {k: v for k, v in mt.items() if k != "uncovered"},
                "positions": {
                    lab(k): [
                        {"text": d.text, "kind": d.kind, "class": d.cls, "n": [d.nmin, d.nmax],
                         "examples": d.examples, "supported": d.supported}
                        for d in defs[k]
                    ] for k in slot_keys
                },
            } for lv, (defs, mt, _) in levels.items()
        },
        "substituents": {str(mid): {lab(k): per_mol[mid].get(k, "H") for k in slot_keys} for mid, _ in mols},
        "bridges": {",".join(map(str, pos)): [[m, smi] for m, smi in lst] for pos, lst in bridges.items()},
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("sdf")
    ap.add_argument("--out", default="markush_out")
    ap.add_argument("--min-support", type=int, default=2, help="мин. число соединений для класса в среднем варианте")
    ap.add_argument("--ids", help="CSV: номер записи SDF, патентный номер")
    ap.add_argument("--config", help="case_config.json: свои определения и диапазоны заместителей для широкого варианта")
    a = ap.parse_args()
    rules = ext = None
    if a.config:
        import case_config
        _cfg = case_config.load_config(a.config)
        rules, ext = _cfg.markush_rules or None, _cfg.markush_extensions

    os.makedirs(a.out, exist_ok=True)
    mols = load_mols(a.sdf)
    ids = load_ids(a.ids)
    core, mcs, matches, elems, var_atoms, label_idx, slot_keys, stats, per_mol, bridges = build(mols, a.min_support)

    levels = {}
    for level in ("narrow", "medium", "broad"):
        level_defs = {key: build_defs(stats[key], level, a.min_support, rules, ext) for key in slot_keys}
        metrics = evaluate(level_defs, mols, per_mol, slot_keys)
        text = render_text(level, level_defs, elems, var_atoms, label_idx, slot_keys, ids)
        levels[level] = (level_defs, metrics, text)

    # --- файлы
    with open(os.path.join(a.out, "compound_table.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["sdf_index", "patent_no"] + [f"R{label_idx[k[0]]}{chr(39) * k[1]}" for k in slot_keys])
        for mid, _ in mols:
            w.writerow([mid, ids.get(mid, "")] + [per_mol[mid].get(k, "H") for k in slot_keys])

    with open(os.path.join(a.out, "markush.md"), "w", encoding="utf-8") as f:
        f.write(f"# Формула Маркуша (черновик)\n\nЯдро (SMARTS): `{mcs.smartsString}`\n\n")
        f.write("| Вариант | Покрытие | Определений | Доля подтверждённых | log10 индекса широты |\n|---|---|---|---|---|\n")
        for lv, (_, mt, _) in levels.items():
            f.write(f"| {lv} | {mt['coverage']:.0%} | {mt['definitions']} | {mt['supported_share']:.0%} | {mt['breadth_log10']} |\n")
        for lv, (_, mt, text) in levels.items():
            f.write(f"\n## {lv}\n\n```\n{text}\n```\n")
            if mt["uncovered"]:
                f.write(f"\nНе покрыто: {mt['uncovered']}\n")
        if bridges:
            f.write("\n## Нерешённые мостики / переменные кольца (нужно обобщить вручную или через LLM)\n\n")
            for pos, lst in bridges.items():
                f.write(f"- позиции ядра {pos}: " + "; ".join(f"{ids.get(m, m)}: `{s}`" for m, s in lst) + "\n")

    with open(os.path.join(a.out, "markush.json"), "w", encoding="utf-8") as f:
        json.dump({
            "core_smarts": mcs.smartsString,
            "reference": {"sdf_index": mols[0][0], "core_to_atom": list(matches[mols[0][0]])},
            "core_labels": {
                str(ci): {
                    "x": x_labels(var_atoms).get(ci),
                    "r": [f"R{label_idx[k[0]]}{chr(39) * k[1]}" for k in slot_keys if k[0] == ci],
                } for ci in sorted(set(label_idx) | set(var_atoms))
            },
            "variable_atoms": {f"X{x_labels(var_atoms)[c]}": sorted(elems[c]) for c in sorted(var_atoms)},
            "levels": {
                lv: {
                    "metrics": {k: v for k, v in mt.items() if k != "uncovered"},
                    "positions": {
                        f"R{label_idx[k[0]]}{chr(39) * k[1]}": [
                            {"text": d.text, "kind": d.kind, "class": d.cls, "n": [d.nmin, d.nmax],
                             "examples": d.examples, "supported": d.supported}
                            for d in defs[k]
                        ] for k in slot_keys
                    },
                } for lv, (defs, mt, _) in levels.items()
            },
        }, f, ensure_ascii=False, indent=2)

    draw_core(core, var_atoms, label_idx, slot_keys, os.path.join(a.out, "core.svg"))
    print(f"Готово: {a.out}/markush.md, markush.json, compound_table.csv, core.svg")
    for lv, (_, mt, _) in levels.items():
        print(f"  {lv:7s} покрытие {mt['coverage']:.0%}, определений {mt['definitions']}, подтверждено {mt['supported_share']:.0%}")


if __name__ == "__main__":
    main()
