"""Результаты испытаний (необязательный файл XLSX/CSV/TSV) и их представление в заявке.

Правила раскрытия данных:
  * IC50 по USP1 и по клеткам (нМ): категории A (>0 и <=50), B (>50 и <=1000), C (>1000 и <=10000); нет замера - прочерк;
  * hERG (мкМ): <10, 10-20 (включительно), >20; точные цифры по нашей серии не раскрываются;
  * контрольные образцы (строки, где вместо номера соединения стоит название) и PK: цифры с единицами как в файле.
Точные значения IC50/hERG по соединениям серии никогда не попадают ни в документ, ни в запросы к LLM.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

DASH = "—"
CATEGORY_LEGEND = "A: IC50 up to and including 50 nM (greater than 0); B: IC50 greater than 50 nM and up to and including 1000 nM; C: IC50 greater than 1000 nM and up to and including 10000 nM; —: not determined."
HERG_LEGEND = "hERG IC50 (µM): <10, 10–20 (inclusive), >20; —: not determined."

ID_RE = re.compile(r"^(compound|cpd|соединение|номер|№|no\.?|id|n)\b|^(compound|соединение)", re.I)
PK_RE = re.compile(r"^pk\b|\b(cmax|auc|t1/2|t½|clearance|bioavailab|half-life)\b|фармакокин", re.I)
MISSING = {"", "-", "–", "—", "n/d", "nd", "n.d.", "n/a", "na", "n.a.", "н/о", "нет", "none", "null", "nan"}


def classify_column(header: str) -> str | None:
    h = header.lower().strip()
    if "herg" in h:
        return "herg"
    if PK_RE.search(h):
        return "pk"
    if "usp1" in h or "uaf1" in h:
        return "usp1"
    if "mda" in h or "cell" in h or "клет" in h or "prolifer" in h:
        return "cell"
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


def bin_ic50(raw: Any) -> tuple[str, str | None]:
    """Категория A/B/C или прочерк. Второй элемент - причина, если значение есть, но в категорию не попало."""
    value = parse_value(raw)
    if value is None:
        return DASH, None
    op, x = value
    if op == "":
        if x <= 0:
            return DASH, "IC50: значение не больше нуля"
        if x <= 50:
            return "A", None
        if x <= 1000:
            return "B", None
        if x <= 10000:
            return "C", None
        return DASH, "IC50: больше 10000 нМ, вне заданных интервалов"
    if op in ("<", "≤") and 0 < x <= 50:
        return "A", None
    return DASH, "IC50: неоднозначное значение с оператором (<, >), категория не определена"


def bin_herg(raw: Any) -> tuple[str, str | None]:
    value = parse_value(raw)
    if value is None:
        return DASH, None
    op, x = value
    if op == "":
        if x < 10:
            return "<10", None
        if x <= 20:
            return "10–20", None
        return ">20", None
    if op in ("<", "≤") and x <= 10:
        return "<10", None
    if op in (">", "≥") and x >= 20:
        return ">20", None
    return DASH, "hERG: неоднозначное значение с оператором (<, >), интервал не определён"


HEADER_WORDS = [("Введение", "Route"), ("Доза", "Dose"), ("Мозг/плазма", "Brain/plasma ratio"), ("нг·ч/мл", "ng·h/mL"),
                ("нг/мл", "ng/mL"), ("мг/кг", "mg/kg"), ("мл/г", "mL/g"), (", ч", ", h")]


def english_header(text: str) -> str:
    for ru, en in HEADER_WORDS:
        text = text.replace(ru, en)
    return text


def _fmt(raw: Any) -> str:
    if raw is None or str(raw).strip().lower() in MISSING:
        return DASH
    if isinstance(raw, float) and raw.is_integer():
        return str(int(raw))
    return str(raw).strip()


def load_results(path: Path) -> dict[str, Any] | None:
    """Читает файл результатов. Возвращает None, если файл не похож на таблицу результатов
    (нужна колонка с номером соединения и хотя бы одна колонка USP1 / клетки / hERG)."""
    import patent_builder as pb
    try:
        _, rows = pb.parse_sheet(path)
    except Exception:
        return None
    if not rows:
        return None
    headers = [h for h in rows[0].keys() if not h.startswith("__")]
    id_col = next((h for h in headers if ID_RE.search(h.strip())), None)
    kinds = {h: classify_column(h) for h in headers if h != id_col}
    if id_col is None or not any(k in ("usp1", "cell", "herg") for k in kinds.values()):
        return None
    cols = {k: next((h for h, kk in kinds.items() if kk == k), None) for k in ("usp1", "cell", "herg")}
    pk_cols = [h for h, k in kinds.items() if k == "pk"]
    warnings: list[str] = []
    compounds: dict[int, dict[str, Any]] = {}
    controls: list[dict[str, Any]] = []
    if cols["herg"] and not re.search(r"µm|μm|um|мкм", cols["herg"].lower()):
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


def build_tables(results: dict[str, Any], n_compounds: int) -> dict[str, Any]:
    """Готовит таблицы для заявки: только категории по соединениям, цифры только для контролей и PK."""
    warnings: list[str] = list(results["warnings"])
    cols = results["cols"]
    main_rows: list[list[str]] = []
    for cid in range(1, n_compounds + 1):
        rec = results["compounds"].get(cid, {})
        cells = [str(cid)]
        for kind in ("usp1", "cell"):
            if kind in cols and cols[kind]:
                cat, why = bin_ic50(rec.get(kind))
                if why:
                    warnings.append(f"Соединение {cid}: {why}.")
                cells.append(cat)
        if cols.get("herg"):
            cat, why = bin_herg(rec.get("herg"))
            if why:
                warnings.append(f"Соединение {cid}: {why}.")
            cells.append(cat)
        main_rows.append(cells)
    header = ["Compound"]
    if cols.get("usp1"):
        header.append("USP1/UAF1 IC50 category")
    if cols.get("cell"):
        header.append("MDA-MB-436 IC50 category")
    if cols.get("herg"):
        header.append("hERG IC50 (µM)")
    missing_ids = sorted(set(results["compounds"]) - set(range(1, n_compounds + 1)))
    if missing_ids:
        warnings.append("В файле результатов есть номера, которых нет в SDF: " + ", ".join(map(str, missing_ids)) + ".")
    ctrl_header = ["Reference compound"] + [h for k, h in (("usp1", "USP1/UAF1 IC50 (nM)"), ("cell", "MDA-MB-436 IC50 (nM)"), ("herg", "hERG IC50 (µM)")) if cols.get(k)]
    ctrl_rows = []
    for rec in results["controls"]:
        ctrl_rows.append([rec["name"]] + [_fmt(rec.get(k)) for k in ("usp1", "cell", "herg") if cols.get(k)])
    pk_rows = []
    for cid in range(1, n_compounds + 1):
        pk = results["compounds"].get(cid, {}).get("pk", {})
        if pk:
            pk_rows.append([str(cid)] + [_fmt(pk.get(h)) for h in results["pk_cols"]])
    n_proph_note = None
    return {"header": header, "rows": main_rows, "ctrl_header": ctrl_header, "ctrl_rows": ctrl_rows,
            "pk_header": ["Compound"] + [english_header(h) for h in results["pk_cols"]], "pk_rows": pk_rows, "warnings": warnings, "note": n_proph_note,
            "legend": CATEGORY_LEGEND + (" " + HERG_LEGEND if cols.get("herg") else "")}


# ---------- рабочий формат: отдельный файл на каждый тест (лист «Записи» + лист с результатами) ----------
CODE_RE = re.compile(r"\b[A-Z]{2,5}\d{3,6}\b")
ASSAY_TITLES = {"usp1": "USP1/UAF1 enzymatic assay", "cell": "MDA-MB-436 cell proliferation assay",
                "herg": "hERG assay", "pk": "Pharmacokinetics"}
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


def assay_kind(path: Path, sheets: dict[str, list[tuple]]) -> str | None:
    probe = (path.stem + " " + " ".join(sheets)).lower()
    if "usp1" in probe or "uaf1" in probe:
        return "usp1"
    if "mda" in probe or "436" in probe:
        return "cell"
    if "herg" in probe:
        return "herg"
    if re.search(r"(^|[^a-z])pk([^a-z]|$)", probe):
        return "pk"
    return None


def load_assay_file(path: Path) -> dict[str, Any] | None:
    """Файл одного теста. Результаты: лист, где первая колонка - образец, остальные - значения.
    Протокол: лист «Записи» (две колонки: что / запись)."""
    try:
        sheets = _sheet_rows(path)
    except Exception:
        return None
    kind = assay_kind(path, sheets)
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
    return {"kind": kind, "protocol": protocol, "values": values, "header": header[1], "warnings": warnings, "file": path.name}


def merge_assays(assays: list[dict[str, Any]]) -> dict[str, Any]:
    """Сводка по всем файлам тестов; ключи - коды образцов (ещё не номера соединений)."""
    results: dict[str, Any] = {"cols": {}, "pk_cols": [], "by_code": {}, "protocols": {}, "warnings": [], "controls": [], "compounds": {}}
    for a in assays:
        kind = a["kind"]
        results["cols"][kind] = a.get("header") or kind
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
