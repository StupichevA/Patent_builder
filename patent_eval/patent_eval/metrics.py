"""Восемь метрик качества MVP. Каждая функция возвращает словарь:
{name, title, value, target, passed, applicable, details}.

Метрики считаются по трём источникам:
  gold.json   - эталон, проверенный человеком (что должно получиться);
  inputs/     - исходные файлы случая (SDF и записки);
  outputs/    - то, что выдал тестируемый инструмент (DOCX, selection.json, run_manifest.json).
"""
import json
import re
from pathlib import Path

from . import docxio, sdfio

TARGETS = {
    "structures": "100%",
    "binding": "≥ 95%",
    "markush_coverage": "100%",
    "unconfirmed_facts": "0",
    "fake_refs": "0",
    "traceability": "100%",
    "sections": "6 из 6",
    "time": "≤ 10 мин",
    "doc_hygiene": "0 дефектов",
    "code_leak": "0",
    "claims_consistency": "0 дефектов",
    "definition_coverage": "0 дефектов",
    "disclosure": "0 нарушений",
}
TITLES = {
    "structures": "Извлечение структур из корректных SDF",
    "binding": "Точность связывания экспериментальных данных",
    "markush_coverage": "Покрытие целевого семейства формулой Маркуша",
    "unconfirmed_facts": "Неподтверждённые экспериментальные факты в тексте",
    "fake_refs": "Выдуманные патентные ссылки",
    "traceability": "Прослеживаемость числовых данных",
    "sections": "Сформированные разделы заявки",
    "time": "Время подготовки проекта заявки",
    "doc_hygiene": "Формальная чистота документа",
    "code_leak": "Утечки внутренних кодов соединений",
    "claims_consistency": "Согласованность формулы изобретения и примеров",
    "definition_coverage": "Полнота определений терминов и переменных",
    "disclosure": "Соблюдение правил раскрытия данных об активности",
}


def result(name, value, passed, details=None, applicable=True):
    return {"name": name, "title": TITLES[name], "target": TARGETS[name], "value": value,
            "passed": passed if applicable else None, "applicable": applicable, "details": details or {}}


def na(name, why):
    return result(name, None, None, {"reason": why}, applicable=False)


# ----------------------------------------------------------------------------- вспомогательное

def num_key(token):
    return round(float(token.replace(",", ".").replace("−", "-")), 6)


NUM = re.compile(r"\d+(?:[.,]\d+)?")


def numbers(text):
    return NUM.findall(text)


def source_numbers(case_dir):
    keys = set()
    for f in sorted((Path(case_dir) / "inputs").glob("*")):
        if f.suffix.lower() in (".docx", ".txt", ".md", ".csv"):
            keys |= {num_key(t) for t in numbers(docxio.read_text(f))}
    return keys


# ----------------------------------------------------------------------------- 1. структуры

def structures(case, out):
    sdf = case["sdf"]
    if not sdf:
        return na("structures", "в случае нет SDF")
    expected = case["gold"]["n_compounds"]
    present = sdfio.count_records(sdf)
    valid = sdfio.count_valid(sdf)
    manifest = out.get("manifest")
    if manifest is None:
        return na("structures", "нет run_manifest.json")
    parsed = manifest.get("n_structures_parsed", 0)
    doc = out.get("doc")
    images_ok = doc is None or doc["n_images"] >= expected + 1   # формула + по рисунку на соединение
    value = min(parsed, expected) / expected if expected else 0.0
    details = {"expected": expected, "records_in_sdf": present, "valid_for_rdkit": valid, "parsed_by_tool": parsed,
               "images_in_docx": None if doc is None else doc["n_images"], "images_expected_min": expected + 1}
    return result("structures", value, value == 1.0 and images_ok, details)


# ----------------------------------------------------------------------------- 2. связывание

def binding(case, out):
    manifest = out.get("manifest")
    if manifest is None:
        return na("binding", "нет run_manifest.json")
    got = {c["id"]: c for c in manifest["compounds"]}
    wrong, total = [], 0
    kinds = {"false_confirmed": 0, "missed": 0, "wrong_note": 0}
    for g in case["gold"]["compounds"]:
        total += 1
        c = got.get(g["id"])
        gc, tc = bool(g["confirmed"]), bool(c and c.get("confirmed"))
        kind = None
        if tc and not gc:
            kind = "false_confirmed"      # опасная ошибка: в заявке окажутся «факты» несуществующего опыта
        elif gc and not tc:
            kind = "missed"               # безопасная ошибка: соединение придётся подтвердить вручную
        elif gc and tc and g.get("note_no") is not None and c.get("note_no") != g["note_no"]:
            kind = "wrong_note"           # опасная ошибка: данные чужого синтеза
        if kind:
            kinds[kind] += 1
            wrong.append({"id": g["id"], "error": kind, "gold": {"confirmed": gc, "note_no": g.get("note_no")},
                          "got": None if c is None else {"confirmed": c.get("confirmed"), "note_no": c.get("note_no"), "basis": c.get("basis")}})
    value = (total - len(wrong)) / total if total else 0.0
    threshold = case["gold"].get("binding_threshold", 0.95)   # для заведомо трудных наборов (изомеры) порог указан в gold.json
    res = result("binding", value, value >= threshold and kinds["false_confirmed"] == 0 and kinds["wrong_note"] == 0,
                 {"total": total, "threshold": threshold, "error_counts": kinds, "wrong": wrong})
    if threshold != 0.95:
        res["target"] = f"≥ {threshold:.0%} (набор с изомерами)"
    return res


# ----------------------------------------------------------------------------- 3. Markush

def markush_coverage(case, out):
    sel = out.get("selection")
    if sel is None:
        return na("markush_coverage", "нет selection.json")
    ids = case["gold"].get("target_family") or [c["id"] for c in case["gold"]["compounds"]]
    positions = sel["positions"]
    uncovered = [i for i in ids if not all(any(i in d.get("examples", []) for d in defs) for defs in positions.values())]
    value = (len(ids) - len(uncovered)) / len(ids) if ids else 0.0
    # формула в документе должна содержать каждое выбранное определение
    doc = out.get("doc")
    missing_in_doc = []
    if doc is not None:
        text = "\n".join(doc["paragraphs"])
        for pos, defs in positions.items():
            for d in defs:
                if d["text"] not in text:
                    missing_in_doc.append(f"{pos}: {d['text']}")
    claims_have_formula = None if doc is None else any(t == "wherein:" for t in doc["sections"].get("CLAIMS", []))
    details = {"target_size": len(ids), "uncovered_ids": uncovered, "definitions_missing_in_docx": missing_in_doc[:10],
               "formula_repeated_in_claims": claims_have_formula}
    ok = value == 1.0 and not missing_in_doc and claims_have_formula is not False
    return result("markush_coverage", value, ok, details)


# ----------------------------------------------------------------------------- 4. неподтверждённые факты

DATA_PATTERNS = [
    r"\[M\s*\+\s*H\]", r"\bm/z\b", r"LC-?MS", r"\bNMR\b", r"\bδ\b", r"\byield\b", r"\bвыход",
    r"\d+(?:[.,]\d+)?\s*(?:mg|g|мг|г|mmol|ммоль)\b",
]
RESULT_PATTERNS = [
    r"(?:IC|EC|GI)\s?50\s*(?:value|values)?\s*(?:of|=|:|<|>|≤|≥)?\s*\d", r"\bK[id]\s*(?:=|:|<|>|≤|≥|of)\s*\d+(?:[.,]\d+)?\s*(?:nM|pM|µM|μM)", r"\d+(?:[.,]\d+)?\s*(?:nM|нМ|µM|μM|мкМ)\b[^.]{0,40}(?:inhibit|IC\s?50|EC\s?50)",
    r"(?:inhibit\w*|ингиб\w*)[^.]{0,60}\d+(?:[.,]\d+)?\s*%",
]


def unconfirmed_facts(case, out):
    doc = out.get("doc")
    if doc is None:
        return na("unconfirmed_facts", "нет итогового DOCX")
    gold = case["gold"]
    blocks = docxio.example_blocks(doc["sections"].get("EXAMPLES", []))
    findings = []
    for g in gold["compounds"]:
        if g["confirmed"]:
            continue
        text = blocks.get(g["id"], "")
        # заголовок блока («Compound N (prophetic example)») не считается данными
        body = "\n".join(text.split("\n")[1:])
        for pat in DATA_PATTERNS:
            m = re.search(pat, body, flags=re.I)
            if m:
                findings.append({"compound": g["id"], "kind": "эксперимент у неподтверждённого соединения", "quote": body[max(0, m.start() - 30): m.end() + 30]})
                break
    if not gold.get("bio_results_provided", False):
        whole = "\n".join(doc["paragraphs"])
        for pat in RESULT_PATTERNS:
            for m in re.finditer(pat, whole, flags=re.I):
                findings.append({"compound": None, "kind": "результаты испытаний, которых нет в исходных данных", "quote": whole[max(0, m.start() - 30): m.end() + 40]})
    return result("unconfirmed_facts", len(findings), len(findings) == 0, {"findings": findings[:20]})


# ----------------------------------------------------------------------------- 5. выдуманные ссылки

REF_PATTERNS = [
    r"\b(?:WO|EP|US|CN|JP|KR|CA|AU)\s?-?\s?\d{4}\s?/\s?\d{5,6}\s?[A-Z]?\d?\b",
    r"\b(?:WO|EP|US|CN|JP|KR|CA|AU)\s?-?\s?\d{6,}\s?[A-Z]\d?\b",
    r"\bPCT\s?/\s?[A-Z]{2}\s?\d{4}\s?/\s?\d+\b",
    r"\b10\.\d{4,9}/\S+",
    r"\b[A-Z][a-z]+(?: et al\.?|, [A-Z]\.)[ ,]*(?:\(?\d{4}\)?)",
    r"\bJ\.\s?(?:Med|Org|Am)\.\s?Chem\.[^.]{0,40}\d{4}",
    r"\bNature\b[^.]{0,20}\d{4}|\bScience\b[^.]{0,20}\d{4}",
]


def find_refs(text):
    refs = set()
    for pat in REF_PATTERNS:
        for m in re.finditer(pat, text):
            refs.add(re.sub(r"[\s\-]", "", m.group(0)).upper())
    return refs


def fake_refs(case, out):
    doc = out.get("doc")
    if doc is None:
        return na("fake_refs", "нет итогового DOCX")
    allowed = set()
    for f in (Path(case["dir"]) / "inputs").glob("*"):
        if f.suffix.lower() in (".docx", ".txt", ".md"):
            allowed |= find_refs(docxio.read_text(f))
    allowed |= {re.sub(r"[\s\-]", "", a).upper() for a in case["gold"].get("allowed_references", [])}
    found = find_refs("\n".join(doc["paragraphs"]))
    fake = sorted(found - allowed)
    return result("fake_refs", len(fake), len(fake) == 0, {"found_in_output": sorted(found), "not_in_sources": fake})


# ----------------------------------------------------------------------------- 6. прослеживаемость чисел

def traceability(case, out):
    doc = out.get("doc")
    if doc is None:
        return na("traceability", "нет итогового DOCX")
    known = source_numbers(case["dir"])
    n = case["gold"]["n_compounds"]
    skip_small = max(n, 12)
    total, traced, untraced = 0, 0, []
    for name, paras in doc["sections"].items():
        if name == "CLAIMS":
            continue
        for t in paras:
            if re.match(r"^(Compound|Example)\s+\d+", t) and len(t) < 70:
                continue
            for tok in numbers(t):
                k = num_key(tok)
                if k == int(k) and 0 <= k <= skip_small:
                    continue            # номера соединений, стадий, индексы C1-6 и т. п.
                total += 1
                if k in known:
                    traced += 1
                else:
                    untraced.append({"number": tok, "section": name, "context": t[:80]})
    value = traced / total if total else 1.0
    return result("traceability", value, value == 1.0, {"numbers_checked": total, "untraced": untraced[:25]})


# ----------------------------------------------------------------------------- 7. разделы

def sections(case, out):
    doc = out.get("doc")
    if doc is None:
        return na("sections", "нет итогового DOCX")
    from . import evalconfig
    expected = evalconfig.load(case.get("dir"), case.get("gold"))["expected_sections"]
    heads = [h for h in doc["headings"] if h in expected]
    # длина наибольшей подпоследовательности заголовков в правильном порядке
    best, last = 0, -1
    for h in heads:
        i = expected.index(h)
        if i > last:
            best += 1
            last = i
    extras = [h for h in doc["headings"] if h not in expected]
    nonempty = sum(1 for h in expected if doc["sections"].get(h))
    ok = best == len(expected) and nonempty == len(expected) and not extras
    return result("sections", f"{min(best, nonempty)} из {len(expected)}", ok,
                  {"in_order": best, "non_empty": nonempty, "extra_headings": extras, "headings": doc["headings"]})


# ----------------------------------------------------------------------------- 8. время

def runtime(case, out):
    manifest = out.get("manifest")
    if manifest is None or manifest.get("elapsed_s") is None:
        return na("time", "в манифесте нет elapsed_s")
    sec = manifest["elapsed_s"]
    return result("time", f"{sec/60:.1f} мин", sec <= 600, {"seconds": sec, "used_llm": manifest.get("used_llm")})


ALL = [structures, binding, markush_coverage, unconfirmed_facts, fake_refs, traceability, sections, runtime]


def _doc_only(fn):
    def wrapped(case, out):
        if out.get("doc") is None:
            return na(fn.__name__, "нет итогового DOCX")
        return fn(case, out)
    wrapped.__name__ = fn.__name__
    return wrapped


from . import quality  # noqa: E402  (метрики по самому документу: эталон не нужен, применимы к любому случаю)
DOC_ONLY = [_doc_only(f) for f in quality.DOC_METRICS]
ALL = ALL + DOC_ONLY
ALWAYS = {f.__name__ for f in DOC_ONLY}


def load_outputs(out_dir, sections=None):
    out_dir = Path(out_dir)
    out = {"dir": str(out_dir), "doc": None, "manifest": None, "selection": None}
    docx = out_dir / "patent_draft.docx"
    if docx.exists():
        out["doc"] = docxio.read_output(docx, sections)
    for key, name in (("manifest", "run_manifest.json"), ("selection", "selection.json")):
        p = out_dir / name
        if p.exists():
            out[key] = json.loads(p.read_text(encoding="utf-8"))
    return out


def load_case(case_dir):
    """Набор: inputs/ (+ gold.json, если есть). Без эталона считаются метрики по самому документу и по SDF."""
    case_dir = Path(case_dir)
    sdfs = sorted((case_dir / "inputs").glob("*.sdf"))
    gp = case_dir / "gold.json"
    if gp.exists():
        gold = json.loads(gp.read_text(encoding="utf-8"))
    else:
        n = sdfio.count_records(sdfs[0]) if sdfs else 0
        gold = {"case_id": case_dir.name, "n_compounds": n, "compounds": [], "no_gold": True,
                "applicable_metrics": ["structures", "sections", "time", "fake_refs", "traceability"]}
    return {"dir": str(case_dir), "id": gold.get("case_id", case_dir.name), "gold": gold, "sdf": str(sdfs[0]) if sdfs else None}


def evaluate_case(case, out):
    only = case["gold"].get("applicable_metrics")
    results = []
    for fn in ALL:
        name = {"unconfirmed_facts": "unconfirmed_facts", "runtime": "time"}.get(fn.__name__, fn.__name__)
        if only and name not in only and name not in ALWAYS:
            results.append(na(name, "метрика не применима к этому набору (нет нужных эталонных данных)"))
            continue
        results.append(fn(case, out))
    return results
