"""Результаты испытаний (необязательный файл XLSX/CSV/TSV) и их представление в заявке.

Правила раскрытия данных:
  * IC50 по каждому тесту активности (нМ): категории A, B, C с порогами из case_config.json (по умолчанию 50 / 1000 / 10000); нет замера - прочерк;
  * hERG (мкМ): три интервала с порогами из case_config.json (по умолчанию <10, 10-20 включительно, >20); точные цифры по серии не раскрываются;
  * контрольные образцы (строки, где вместо номера соединения стоит название) и PK: цифры с единицами как в файле.
Точные значения IC50/hERG по соединениям серии никогда не попадают ни в документ, ни в запросы к LLM.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

DASH = "—"
import case_config as cc

POTENCY_RE = re.compile(r"ic\s*50|ec\s*50|gi\s*50|\bki\b|\bkd\b|potency|активност|ингиб", re.I)


def category_legend(cfg: "cc.CaseConfig | None" = None) -> str:
    cfg = cfg or cc.default_config()
    a, b, c = (cc.fmt_num(x) for x in (cfg.ic50_a, cfg.ic50_b, cfg.ic50_c))
    return (f"A: IC50 up to and including {a} nM (greater than 0); B: IC50 greater than {a} nM and up to and including {b} nM; "
            f"C: IC50 greater than {b} nM and up to and including {c} nM; —: not determined.")


def herg_legend(cfg: "cc.CaseConfig | None" = None) -> str:
    cfg = cfg or cc.default_config()
    lo, hi = cc.fmt_num(cfg.herg_low), cc.fmt_num(cfg.herg_high)
    return f"hERG IC50 (µM): <{lo}, {lo}–{hi} (inclusive), >{hi}; —: not determined."


CATEGORY_LEGEND = category_legend()
HERG_LEGEND = herg_legend()

ID_RE = re.compile(r"^(compound|cpd|соединение|номер|№|no\.?|id|n)\b|^(compound|соединение)", re.I)
PK_RE = re.compile(r"^pk\b|\b(cmax|auc|t1/2|t½|clearance|bioavailab|half-life)\b|фармакокин", re.I)
MISSING = {"", "-", "–", "—", "n/d", "nd", "n.d.", "n/a", "na", "n.a.", "н/о", "нет", "none", "null", "nan"}


def slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_") or "assay"


def is_potency(kind: str) -> bool:
    return kind not in ("herg", "pk")


def match_assay(text: str, cfg: "cc.CaseConfig | None") -> str | None:
    """Ключ теста из настроек заявки по ключевым словам; иначе None."""
    low = text.lower()
    for spec in (cfg.assays if cfg else []):
        if any(k in low for k in spec.keywords):
            return spec.key
    return None


def classify_column(header: str, cfg: "cc.CaseConfig | None" = None) -> str | None:
    """herg | pk | ключ теста активности (по настройкам или по названию колонки с IC50/EC50/Ki) | None."""
    h = header.lower().strip()
    if "herg" in h:
        return "herg"
    if PK_RE.search(h):
        return "pk"
    key = match_assay(h, cfg)
    if key:
        return key
    if POTENCY_RE.search(h):
        return slug(re.sub(r"ic\s*50|ec\s*50|gi\s*50|\(.*?\)|[,;:]", " ", h, flags=re.I)) or "potency"
    return None


def parse_value(raw: Any) -> tuple[str, float] | None:
    """('', 12.0), ('<', 5.0) ... или None, если значения нет."""
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return ("", float(raw))
    text = str(raw).strip().replace(",", ".").replace(" ", " ")
    if text.lower() in MISSING:
        return None
    m = re.match(r"^(<=|>=|≤|≥|<|>|~|=|≈)?\s*([0-9]*\.?[0-9]+)", text)
    if not m:
        return None
    op = {"<=": "≤", ">=": "≥", "~": "", "=": "", "≈": ""}.get(m.group(1) or "", m.group(1) or "")
    return (op, float(m.group(2)))


def bin_ic50(raw: Any, cfg: "cc.CaseConfig | None" = None) -> tuple[str, str | None]:
    """Категория A/B/C или прочерк. Второй элемент - причина, если значение есть, но в категорию не попало."""
    cfg = cfg or cc.default_config()
    value = parse_value(raw)
    if value is None:
        return DASH, None
    op, x = value
    if op == "":
        if x <= 0:
            return DASH, "IC50: значение не больше нуля"
        if x <= cfg.ic50_a:
            return "A", None
        if x <= cfg.ic50_b:
            return "B", None
        if x <= cfg.ic50_c:
            return "C", None
        return DASH, f"IC50: больше {cc.fmt_num(cfg.ic50_c)} нМ, вне заданных интервалов"
    if op in ("<", "≤") and 0 < x <= cfg.ic50_a:
        return "A", None
    return DASH, "IC50: неоднозначное значение с оператором (<, >), категория не определена"


def bin_herg(raw: Any, cfg: "cc.CaseConfig | None" = None) -> tuple[str, str | None]:
    cfg = cfg or cc.default_config()
    lo, hi = cc.fmt_num(cfg.herg_low), cc.fmt_num(cfg.herg_high)
    value = parse_value(raw)
    if value is None:
        return DASH, None
    op, x = value
    if op == "":
        if x < cfg.herg_low:
            return f"<{lo}", None
        if x <= cfg.herg_high:
            return f"{lo}–{hi}", None
        return f">{hi}", None
    if op in ("<", "≤") and x <= cfg.herg_low:
        return f"<{lo}", None
    if op in (">", "≥") and x >= cfg.herg_high:
        return f">{hi}", None
    return DASH, "hERG: неоднозначное значение с оператором (<, >), интервал не определён"


HEADER_WORDS = [("Введение", "Route"), ("Доза", "Dose"), ("Мозг/плазма", "Brain/plasma ratio"), ("нг·ч/мл", "ng·h/mL"),
                ("нг/мл", "ng/mL"), ("мг/кг", "mg/kg"), ("мл/г", "mL/g"), (", ч", ", h")]


def english_header(text: str) -> str:
    for ru, en in HEADER_WORDS:
        text = text.replace(ru, en)
    import patent_builder as pb
    return pb.normalize_units(text)


def _fmt(raw: Any) -> str:
    if raw is None or str(raw).strip().lower() in MISSING:
        return DASH
    if isinstance(raw, float) and raw.is_integer():
        return str(int(raw))
    return str(raw).strip()


def load_results(path: Path, cfg: "cc.CaseConfig | None" = None) -> dict[str, Any] | None:
    """Читает файл результатов. Возвращает None, если файл не похож на таблицу результатов
    (нужна колонка с номером соединения и хотя бы одна колонка теста активности (IC50/EC50/Ki или из настроек заявки) или hERG)."""
    import patent_builder as pb
    try:
        _, rows = pb.parse_sheet(path)
    except Exception:
        return None
    if not rows:
        return None
    headers = [h for h in rows[0].keys() if not h.startswith("__")]
    id_col = next((h for h in headers if ID_RE.search(h.strip())), None)
    kinds = {h: classify_column(h, cfg) for h in headers if h != id_col}
    if id_col is None or not any(k and k != "pk" for k in kinds.values()):
        return None
    cols: dict[str, str] = {}
    for h, k in kinds.items():
        if k and k != "pk" and k not in cols:
            cols[k] = h
    pk_cols = [h for h, k in kinds.items() if k == "pk"]
    warnings: list[str] = []
    compounds: dict[int, dict[str, Any]] = {}
    controls: list[dict[str, Any]] = []
    if cols.get("herg") and not re.search(r"µm|μm|um|мкм", cols["herg"].lower()):
        warnings.append(f"В заголовке колонки hERG «{cols['herg']}» не указаны единицы: принято, что значения в мкМ.")
    for row in rows:
        label = str(row.get(id_col) if row.get(id_col) is not None else "").strip()
        if not label:
            continue
        number = re.fullmatch(r"(?:compound\s*|cpd\s*|№\s*)?(\d+)(?:\.0)?", label, re.I)
        record: dict[str, Any] = {k: row.get(c) for k, c in cols.items() if c}
        record["pk"] = {h: row.get(h) for h in pk_cols if str(row.get(h) or "").strip().lower() not in MISSING}
        if number:
            compounds[int(number.group(1))] = record
        else:
            record["name"] = label
            controls.append(record)
    return {"cols": cols, "pk_cols": pk_cols, "compounds": compounds, "controls": controls, "warnings": warnings}


def assay_order(keys) -> list[str]:
    """Тесты активности в порядке появления, затем hERG, затем PK."""
    keys = list(dict.fromkeys(keys))
    return [k for k in keys if is_potency(k)] + [k for k in ("herg", "pk") if k in keys]


def assay_title(key: str, results: dict[str, Any], cfg: "cc.CaseConfig | None") -> str:
    if key == "herg":
        return "hERG assay"
    if key == "pk":
        return "Pharmacokinetics"
    t = cfg.assay_title(key, "") if cfg else ""
    return t or results.get("titles", {}).get(key) or key.replace("_", " ")


def build_tables(results: dict[str, Any], n_compounds: int, cfg: "cc.CaseConfig | None" = None) -> dict[str, Any]:
    """Готовит таблицы для заявки: только категории по соединениям, цифры только для контролей и PK."""
    cfg = cfg or cc.default_config()
    warnings: list[str] = list(results["warnings"])
    cols = results["cols"]
    potency = [k for k in assay_order(cols) if is_potency(k) and cols.get(k)]
    has_herg = bool(cols.get("herg"))
    main_rows: list[list[str]] = []
    for cid in range(1, n_compounds + 1):
        rec = results["compounds"].get(cid, {})
        cells = [str(cid)]
        for kind in potency:
            cat, why = bin_ic50(rec.get(kind), cfg)
            if why:
                warnings.append(f"Соединение {cid} ({assay_title(kind, results, cfg)}): {why}.")
            cells.append(cat)
        if has_herg:
            cat, why = bin_herg(rec.get("herg"), cfg)
            if why:
                warnings.append(f"Соединение {cid}: {why}.")
            cells.append(cat)
        main_rows.append(cells)
    header = ["Compound"] + [f"{assay_title(k, results, cfg)} IC50 category" for k in potency] + (["hERG IC50 (µM)"] if has_herg else [])
    missing_ids = sorted(set(results["compounds"]) - set(range(1, n_compounds + 1)))
    if missing_ids:
        warnings.append("В файле результатов есть номера, которых нет в SDF: " + ", ".join(map(str, missing_ids)) + ".")
    ctrl_keys = potency + (["herg"] if has_herg else [])
    ctrl_header = ["Reference compound"] + [f"{assay_title(k, results, cfg)} IC50 ({'µM' if k == 'herg' else 'nM'})" for k in ctrl_keys]
    ctrl_rows = [[rec["name"]] + [_fmt(rec.get(k)) for k in ctrl_keys] for rec in results["controls"]]
    pk_rows = []
    for cid in range(1, n_compounds + 1):
        pk = results["compounds"].get(cid, {}).get("pk", {})
        if pk:
            pk_rows.append([str(cid)] + [_fmt(pk.get(h)) for h in results["pk_cols"]])
    return {"header": header, "rows": main_rows, "ctrl_header": ctrl_header, "ctrl_rows": ctrl_rows,
            "pk_header": ["Compound"] + [english_header(h) for h in results["pk_cols"]], "pk_rows": pk_rows, "warnings": warnings, "note": None,
            "legend": (category_legend(cfg) if potency else "") + (" " + herg_legend(cfg) if has_herg else "")}


# ---------- рабочий формат: отдельный файл на каждый тест (лист «Записи» + лист с результатами) ----------
CODE_RE = re.compile(r"\b[A-Z]{2,5}\d{3,6}\b")
PROTOCOL_SKIP = ("данные", "по выгрузке")  # служебные комментарии про файл, в заявку не идут


def _sheet_rows(path: Path) -> dict[str, list[tuple]]:
    if path.suffix.lower() in (".csv", ".tsv"):
        import csv
        delim = "\t" if path.suffix.lower() == ".tsv" else ","
        with path.open(encoding="utf-8-sig", newline="") as fh:
            return {path.stem: [tuple(r) for r in csv.reader(fh, delimiter=delim)]}
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    return {ws.title: list(ws.iter_rows(values_only=True)) for ws in wb.worksheets}


def assay_kind(path: Path, sheets: dict[str, list[tuple]], cfg: "cc.CaseConfig | None" = None) -> str | None:
    """herg | pk | ключ теста активности. Тест активности узнаётся по настройкам заявки либо по IC50/EC50/Ki в заголовке."""
    probe = (path.stem + " " + " ".join(sheets)).lower()
    key = match_assay(probe, cfg)
    if key:
        return key
    if "herg" in probe:
        return "herg"
    if re.search(r"(^|[^a-z])pk([^a-z]|$)", probe):
        return "pk"
    for rows in sheets.values():
        head = " ".join(str(v or "") for v in (rows[0] if rows else ())[:3])
        if POTENCY_RE.search(head) or POTENCY_RE.search(path.stem):
            return slug(path.stem)
    return None


def load_assay_file(path: Path, cfg: "cc.CaseConfig | None" = None) -> dict[str, Any] | None:
    """Файл одного теста. Результаты: лист, где первая колонка - образец, остальные - значения.
    Протокол: лист «Записи» (две колонки: что / запись)."""
    try:
        sheets = _sheet_rows(path)
    except Exception:
        return None
    kind = assay_kind(path, sheets, cfg)
    if kind is None:
        return None
    protocol: list[str] = []
    data_rows: list[tuple] | None = None
    for name, rows in sheets.items():
        rows = [r for r in rows if r and any(v is not None and str(v).strip() for v in r)]
        if not rows:
            continue
        head = [str(v or "").strip().lower() for v in rows[0]]
        if name.lower() in ("записи", "protocol", "notes") or head[:2] == ["что", "запись"]:
            for r in rows[1:]:
                if len(r) >= 2 and r[0] and r[1] and str(r[0]).strip().lower() not in PROTOCOL_SKIP:
                    protocol.append(f"{str(r[0]).strip()}: {str(r[1]).strip()}")
        elif len(rows[0]) >= 2:
            data_rows = rows
    if not data_rows:
        return None
    header = [str(v or "").strip() for v in data_rows[0]]
    warnings: list[str] = []
    values: dict[str, Any] = {}
    if kind == "pk":
        for r in data_rows[1:]:
            code = str(r[0]).strip()
            values[code] = {header[i]: r[i] for i in range(1, len(header)) if i < len(r) and r[i] is not None and str(r[i]).strip().lower() not in MISSING}
        return {"kind": kind, "protocol": protocol, "values": values, "pk_cols": header[1:], "warnings": warnings, "file": path.name}
    unit = "\u00b5M" if re.search(r"\u00b5m|\u03bcm|um\b|\u043c\u043a\u043c", header[1].lower()) else "nM"
    factor = 1.0
    expected = "\u00b5M" if kind == "herg" else "nM"
    if unit != expected:
        factor = 1000.0 if (unit == "\u00b5M" and expected == "nM") else 0.001
        warnings.append(f"{path.name}: значения в {unit}, пересчитаны в {expected}.")
    for r in data_rows[1:]:
        code = str(r[0]).strip()
        raw = r[1] if len(r) > 1 else None
        if factor != 1.0 and isinstance(raw, (int, float)):
            raw = raw * factor
        values[code] = raw
    return {"kind": kind, "protocol": protocol, "values": values, "header": header[1], "warnings": warnings, "file": path.name,
            "title": re.sub(r"[_\-]+", " ", path.stem).strip()}


def merge_assays(assays: list[dict[str, Any]]) -> dict[str, Any]:
    """Сводка по всем файлам тестов; ключи - коды образцов (ещё не номера соединений)."""
    results: dict[str, Any] = {"cols": {}, "titles": {}, "pk_cols": [], "by_code": {}, "protocols": {}, "warnings": [], "controls": [], "compounds": {}}
    for a in assays:
        kind = a["kind"]
        results["cols"][kind] = a.get("header") or kind
        results["titles"][kind] = a.get("title") or kind
        results["protocols"][kind] = a["protocol"]
        results["warnings"].extend(a["warnings"])
        if kind == "pk":
            results["pk_cols"] = a["pk_cols"]
        for code, val in a["values"].items():
            rec = results["by_code"].setdefault(code, {"pk": {}})
            if kind == "pk":
                rec["pk"] = val
            else:
                rec[kind] = val
    results["cols"].pop("pk", None)
    return results


def resolve_codes(results: dict[str, Any], code_to_no: dict[str, int]) -> dict[str, Any]:
    """Коды образцов -> номера соединений серии. Название без внутреннего кода = контрольный образец (цифры сохраняются).
    Код, которого нет в SDF, НЕ считается контролем: его значения не раскрываются."""
    out = dict(results)
    out["compounds"] = dict(results.get("compounds", {}))
    out["controls"] = list(results.get("controls", []))
    out["warnings"] = list(results["warnings"])
    for code, rec in results.get("by_code", {}).items():
        if code in code_to_no:
            out["compounds"][code_to_no[code]] = rec
        elif CODE_RE.fullmatch(code):
            out["warnings"].append(f"В файлах результатов есть образец {code}, которого нет в SDF: его данные не использованы.")
        else:
            out["controls"].append({"name": code, **{k: v for k, v in rec.items() if k != "pk"}, "pk": rec.get("pk", {})})
    return out
