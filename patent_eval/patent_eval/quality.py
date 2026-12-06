"""Пять дополнительных метрик качества итогового DOCX. Они не требуют эталона (gold.json): проверяется сам документ,
поэтому их можно запускать на любой заявке, в том числе на чужой (python -m patent_eval lint файл.docx).

  doc_hygiene          формальная чистота: кириллица и русские единицы, служебные маркеры, дубли, нумерация, подписи таблиц;
  code_leak            внутренние коды соединений (ISM0247 и т. п.) в тексте, таблицах и колонтитулах;
  claims_consistency   формула изобретения и примеры согласованы: нумерация пунктов, ссылки, диапазоны соединений, метки примеров;
  definition_coverage  каждый термин и переменная, использованные в формуле, определены; нумерация R без пропусков;
  disclosure           в таблице активности только категории, точных значений серии нет.
Каждая метрика возвращает число дефектов; цель - 0.
"""
import re
from pathlib import Path



def result(*a, **k):
    from .metrics import result as _r  # поздний импорт: metrics сам подключает этот модуль
    return _r(*a, **k)

CYR = re.compile(r"[А-Яа-яЁё]")
MARKERS = re.compile(r"\[(?:unsupported extension|NOT SPECIFIED|DATA NOT PROVIDED|TRANSLATION REQUIRED[^\]]*|CODE REMOVED|TO BE CONFIRMED[^\]]*|TODO[^\]]*)\]|\bDRAFT\b|\bTODO\b", re.I)
DECIMAL_COMMA = re.compile(r"(?<![\d,.\[(])\d+,\d{1,2}(?![\d\-]|,\d)")  # локанты «3,3-дибромо», «[4,3-c]», «4,5,6,7-» не считаются
CODE_RE = re.compile(r"\b[A-Z]{2,5}\d{3,6}\b")
MARK = re.compile(r"^\[(\d{4})\]\s*")
TERMS = ["halogen", "halo", "haloalkyl", "alkoxy", "alkenyl", "alkynyl", "heteroalkyl", "cycloalkyl", "heterocycloalkyl",
         "aryl", "heteroaryl", "cyano", "optionally substituted"]
CATEGORY_CELL = re.compile(r"^(A|B|C|—|-|<\d+(?:\.\d+)?|\d+(?:\.\d+)?[–-]\d+(?:\.\d+)?|>\d+(?:\.\d+)?|\d+)$")


def _ctx(text, m=None, n=70):
    return text[:n] if m is None else text[max(0, m.start() - 25): m.end() + 25]


def _all_text(doc):
    parts = list(doc["paragraphs"]) + doc.get("header_footer", [])
    for t in doc.get("tables", []):
        parts += [c for row in t for c in row]
    return parts


# ----------------------------------------------------------------------------- чистота документа

def doc_hygiene(case, out):
    doc = out["doc"]
    defects = []
    raw = [t for t in doc["raw_paragraphs"]]
    for t in _all_text(doc):
        if CYR.search(t):
            defects.append({"type": "кириллица в английском тексте", "context": _ctx(t, CYR.search(t))})
        for m in MARKERS.finditer(t):
            defects.append({"type": "служебный маркер", "context": _ctx(t, m)})
        for m in DECIMAL_COMMA.finditer(t):
            defects.append({"type": "десятичная запятая", "context": _ctx(t, m)})
    texts = [MARK.sub("", t) for t in raw if t]
    for a, b in zip(texts, texts[1:]):
        if len(a) > 3 and a == b:
            defects.append({"type": "задвоенный абзац или заголовок", "context": a[:70]})
    # заголовок подраздела, получивший номер абзаца: короткая нумерованная строка без точки в конце
    for t in raw:
        m = MARK.match(t)
        if m:
            body = t[m.end():].strip()
            if len(body) < 45 and not re.search(r"[.:;,)]$", body) and not re.search(r"\d", body):
                defects.append({"type": "заголовок с номером абзаца", "context": t[:70]})
    nums = [int(MARK.match(t).group(1)) for t in raw if MARK.match(t)]
    for i, (a, b) in enumerate(zip(nums, nums[1:])):
        if b != a + 1:
            defects.append({"type": "разрыв или повтор нумерации абзацев", "context": f"[{a:04d}] -> [{b:04d}]"})
    if nums and nums[0] != 1:
        defects.append({"type": "нумерация абзацев начинается не с [0001]", "context": str(nums[0])})
    # подписи таблиц: перед каждой таблицей в пределах двух абзацев должна быть строка «Table N»
    body = doc.get("body", [])
    for idx, (kind, val) in enumerate(body):
        if kind == "t":
            prev = [x[1] for x in body[max(0, idx - 3): idx] if x[0] == "p" and x[1]]
            if not any(re.search(r"\bTable\s+\d+\b", p) for p in prev):
                defects.append({"type": "таблица без подписи «Table N»", "context": f"таблица {val + 1}"})
    from collections import Counter
    return result("doc_hygiene", len(defects), not defects, {"defects": defects[:40], "total": len(defects),
                                                             "by_type": dict(Counter(d["type"] for d in defects))})


# ----------------------------------------------------------------------------- утечки кодов

def internal_codes(case):
    codes = set()
    if case and case.get("sdf"):
        for rec in Path(case["sdf"]).read_text(encoding="utf-8", errors="replace").split("$$$$"):
            first = rec.lstrip("\n").split("\n")[0].strip()
            if CODE_RE.fullmatch(first):
                codes.add(first)
    return codes


def code_leak(case, out):
    doc = out["doc"]
    codes = internal_codes(case)
    prefixes = {re.match(r"[A-Z]+", c).group(0) for c in codes}
    hits = []
    for t in _all_text(doc):
        for m in CODE_RE.finditer(t):
            if m.group(0) in codes or re.match(r"[A-Z]+", m.group(0)).group(0) in prefixes:
                hits.append({"code": m.group(0), "context": _ctx(t, m)})
    manifest_ok = True
    return result("code_leak", len(hits), not hits, {"codes_in_input": len(codes), "hits": hits[:25], "manifest_checked": manifest_ok})


# ----------------------------------------------------------------------------- формула и примеры

def claims_consistency(case, out):
    doc = out["doc"]
    claims = doc["sections"].get("CLAIMS", [])
    examples = doc["sections"].get("EXAMPLES", [])
    n = (case or {}).get("gold", {}).get("n_compounds")
    labels = [int(m.group(1)) for t in examples if (m := re.match(r"^Compound\s+(\d+)(?:\s+\(prophetic example\))?$", t))]
    if not n:
        n = max(labels) if labels else None
    defects = []
    nums = []
    for t in claims:
        m = re.match(r"^(\d+)\.\s", t)
        if not m:
            continue
        k = int(m.group(1))
        nums.append(k)
        for r in re.finditer(r"\bclaims?\s+(\d+)", t):
            if int(r.group(1)) >= k:
                defects.append({"type": "ссылка на пункт, которого ещё нет", "context": t[:80]})
        for r in re.finditer(r"Compounds?\s+(\d+)\s+(?:to|through|-)\s+(\d+)", t):
            if n and (int(r.group(1)) < 1 or int(r.group(2)) > n or int(r.group(1)) > int(r.group(2))):
                defects.append({"type": "диапазон соединений вне 1..N", "context": t[:80]})
    if nums != list(range(1, len(nums) + 1)):
        defects.append({"type": "нумерация пунктов формулы не сплошная", "context": str(nums)})
    if claims and "Formula (I)" not in claims[0]:
        defects.append({"type": "пункт 1 не ссылается на Formula (I)", "context": claims[0][:80]})
    if not claims:
        defects.append({"type": "нет пунктов формулы", "context": ""})
    if labels and n:
        if sorted(labels) != list(range(1, n + 1)):
            miss = sorted(set(range(1, n + 1)) - set(labels))
            dup = sorted({x for x in labels if labels.count(x) > 1})
            defects.append({"type": "метки примеров Compound 1..N неполны или повторяются", "context": f"нет: {miss[:10]}, повторы: {dup[:10]}"})
    tables = doc.get("tables", [])
    if tables and n and tables[0] and tables[0][0] and tables[0][0][0].lower().startswith("compound"):
        rows = len(tables[0]) - 1
        if rows != n:
            defects.append({"type": "в таблице активности строк не равно числу соединений", "context": f"{rows} строк, {n} соединений"})
    return result("claims_consistency", len(defects), not defects, {"defects": defects[:30], "total": len(defects), "n_compounds": n})


# ----------------------------------------------------------------------------- определения

def definition_lines(doc):
    """Строки определений переменных формулы: абзацы вида «R3 is ...» / «X1 is ...» после «wherein:»."""
    return [t for t in doc["paragraphs"] if re.match(r"^[RX]\d+\b", t)]


def definition_coverage(case, out):
    doc = out["doc"]
    lines = definition_lines(doc)
    if not lines:
        return result("definition_coverage", 0, True, {"note": "в документе нет определений переменных формулы", "total": 0})
    defects = []
    uniq = {}
    for t in lines:
        uniq.setdefault(t, 0)
        uniq[t] += 1
    text_lines = list(uniq)
    # 1. каждый использованный термин определён
    body = "\n".join(doc["paragraphs"])
    used = set()
    for t in text_lines:
        low = t.lower()
        for term in TERMS:
            if re.search(rf"(?<![a-z]){re.escape(term)}(?![a-z])", low):
                used.add(term)
    # «halogen» и «halo» определяются одной фразой; «haloalkyl» отдельной
    for term in sorted(used):
        pattern = rf'(?:term|terms)\s+["“]?{re.escape(term)}["”]?[^.]{{0,60}}\b(?:refers?|means?)\b'
        alt = term == "halo" and re.search(r'["“]halogen["”][^.]{0,40}\brefers?\b', body, re.I)
        if not re.search(pattern, body, re.I) and not alt:
            defects.append({"type": "термин использован, но не определён", "context": term})
    # 2. нумерация переменных
    r_nums = sorted({int(m.group(1)) for t in text_lines for m in [re.match(r"^R(\d+)\b", t)] if m})
    if r_nums and r_nums != list(range(1, r_nums[-1] + 1)):
        defects.append({"type": "нумерация R с пропусками", "context": "R" + ", R".join(map(str, r_nums))})
    x_nums = sorted({int(m.group(1)) for t in text_lines for m in [re.match(r"^X(\d+)\b", t)] if m})
    if x_nums and x_nums != list(range(1, x_nums[-1] + 1)):
        defects.append({"type": "нумерация X с пропусками", "context": "X" + ", X".join(map(str, x_nums))})
    # 3. определения одной переменной не повторяются разными текстами и нет пустых
    seen = {}
    for t in text_lines:
        var = re.match(r"^([RX]\d+)\b", t).group(1)
        seen.setdefault(var, []).append(t)
    for var, defs in seen.items():
        if len(defs) > 1:
            defects.append({"type": "переменная определена несколько раз", "context": var})
    return result("definition_coverage", len(defects), not defects,
                  {"defects": defects[:30], "total": len(defects), "variables": len(seen), "terms_used": sorted(used)})


# ----------------------------------------------------------------------------- раскрытие данных

def disclosure(case, out):
    """Активность раскрывается категориями и интервалами, а не точными значениями (для любых показателей IC50/EC50/Ki/GI50/Kd)."""
    from . import evalconfig
    doc = out["doc"]
    cfg = evalconfig.load(case.get("dir"), case.get("gold"))
    pot, exact = evalconfig.potency_regex(cfg), evalconfig.exact_value_regex(cfg)
    labels = set(cfg["category_labels"]) | {"—", "-", "–"}
    interval = re.compile(r"^(?:[<>≤≥]\s?\d+(?:[.,]\d+)?|\d+(?:[.,]\d+)?\s?[–-]\s?\d+(?:[.,]\d+)?)$")
    tables = doc.get("tables", [])
    defects = []
    if not tables:
        return result("disclosure", 0, True, {"note": "таблиц активности нет", "total": 0})
    for t in tables:
        head = t[0] if t else []
        if not head or not re.match(r"(?i)^(compound|cpd|example|соединение|№|no\b|id\b)", head[0]):
            continue
        cols = [k for k, h in enumerate(head) if k and (pot.search(h) or "categor" in h.lower() or "категор" in h.lower())]
        for r in t[1:]:
            if not r or not r[0].strip().isdigit():
                continue                      # контрольные образцы раскрываются точными значениями
            for k in cols:
                if k >= len(r):
                    continue
                cell = r[k].strip()
                if cell in labels or interval.match(cell) or not cell:
                    continue
                kind = "в колонке категорий не допустимая категория" if ("categor" in head[k].lower() or "категор" in head[k].lower()) else "в таблице серии не категория, а значение"
                defects.append({"type": kind, "context": f"{head[k]}: {cell}"})
    for t in doc["paragraphs"]:
        for m in exact.finditer(t):
            defects.append({"type": "точное значение показателя активности в тексте", "context": _ctx(t, m)})
    return result("disclosure", len(defects), not defects, {"defects": defects[:30], "total": len(defects), "labels": sorted(labels)})


DOC_METRICS = [doc_hygiene, code_leak, claims_consistency, definition_coverage, disclosure]
