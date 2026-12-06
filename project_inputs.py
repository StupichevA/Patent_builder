"""Материалы проекта в «рабочем» формате: по одной записке на соединение (файл ISM0247.docx), файлы результатов
по каждому тесту, отдельные методики (LC-MS, hERG, PK).

Внутренние коды (ISM0247) нужны только для сопоставления файлов со структурами. В публичный текст они не попадают:
соединения нумеруются заново по порядку записей SDF, а любой код в тексте заменяется на «Compound N»."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

CODE_RE = re.compile(r"\b[A-Z]{2,5}\d{3,6}\b")
STEP_RE = re.compile(r"^\s*Стадия\s*(\d+)\s*[.:]?\s*(.*)$", re.I)
CROSSREF_RE = re.compile(r"\s*\((?:продукт|продукта|продуктом)\s+стадии\s+\d+(?:\s*[,и]\s*\d+)*\)", re.I)
MH_RES = [re.compile(r"\(\s*M\s*\+\s*H\s*\)\s*\+?\s*=?\s*(\d{2,4}(?:[.,]\d+)?)", re.I),
          re.compile(r"\[\s*M\s*\+\s*H\s*\]\s*\+?\s*=?\s*(\d{2,4}(?:[.,]\d+)?)", re.I),
          re.compile(r"m/z\s*[:=]?\s*(\d{2,4}(?:[.,]\d+)?)", re.I)]
GRADIENT_RE = re.compile(r"старт градиента:\s*(\d+)\s*%", re.I)


def _paragraphs(path: Path) -> list[tuple[str, str]]:
    import docx
    d = docx.Document(str(path))
    return [(p.style.name, p.text.strip()) for p in d.paragraphs if p.text.strip()]


def classify_docx(path: Path, codes: set[str], cfg=None) -> dict[str, Any]:
    """kind: compound_note | lcms | herg | pk | instructions | unknown."""
    try:
        paras = _paragraphs(path)
    except Exception:
        return {"kind": "unknown"}
    title = paras[0][1] if paras else ""
    stem = path.stem
    for cand in (title, stem):
        if cand in codes:
            return {"kind": "compound_note", "code": cand}
    low = (title + " " + stem).lower()
    if "lc-ms" in low or "lcms" in low:
        return {"kind": "lcms", "title": title}
    if "herg" in low:
        return {"kind": "herg", "title": title}
    if re.search(r"\bpk\b", low):
        return {"kind": "pk", "title": title}
    for spec in (cfg.assays if cfg else []):  # методика теста активности: по ключевым словам из настроек заявки
        if any(k in low for k in spec.keywords):
            return {"kind": spec.key, "title": title}
    if "руководител" in low or "по заявке" in low:
        return {"kind": "instructions", "title": title}
    return {"kind": "unknown", "title": title}


def method_paragraphs(path: Path) -> list[str]:
    paras = _paragraphs(path)
    return [t for s, t in paras if s.lower() != "title"]


def _mh(text: str) -> float | None:
    for rx in MH_RES:
        m = rx.search(text)
        if m:
            return float(m.group(1).replace(",", "."))
    return None


def _nmr_integral(text: str) -> int | None:
    m = re.search(r"(?:¹H|1H|\^1H)\s*(?:ЯМР|NMR)", text)
    if not m:
        return None
    seg = text[m.start():]
    vals = re.findall(r"[,(]\s*(\d+)\s*H\s*\)", seg)
    return sum(int(v) for v in vals) if vals else None


def parse_compound_note(path: Path) -> dict[str, Any]:
    """Записка по одному соединению: этапы «Стадия N. Получение …», под каждым описание и «Аналитика: …»."""
    paras = _paragraphs(path)
    title = paras[0][1] if paras else path.stem
    steps: list[dict[str, Any]] = []
    name = None
    for style, text in paras[1:]:
        if text.lower().startswith("название:"):
            name = text.split(":", 1)[1].strip()
            continue
        m = STEP_RE.match(text) if style.lower().startswith("heading") else None
        if m:
            steps.append({"n": int(m.group(1)), "title": m.group(2).strip(), "body": [], "analytics": []})
            continue
        if not steps:
            continue
        if text.lower().startswith("аналитика:"):
            steps[-1]["analytics"].append(text.split(":", 1)[1].strip())
        elif re.match(r"^(?:¹H|1H|\^1H)\s*(?:ЯМР|NMR)", text):
            steps[-1]["analytics"].append(text)
        else:
            steps[-1]["body"].append(text)
    paragraphs: list[str] = []
    gradients: set[int] = set()
    for st in steps:
        body = CROSSREF_RE.sub("", " ".join(st["body"]))
        analytics = " ".join(st["analytics"])
        gradients.update(int(g) for g in GRADIENT_RE.findall(analytics))
        text = f"{st['title']}. {body}".strip()
        if analytics:
            text += f" Аналитика: {analytics}"
        paragraphs.append(text)
    final = steps[-1] if steps else None
    f_an = " ".join(final["analytics"]) if final else ""
    codes_in_text = sorted(set(CODE_RE.findall(" ".join(t for _, t in paras))))
    yields = re.findall(r"(\d+(?:\.\d+)?)\s*%", " ".join(final["body"])) if final else []
    return {
        "code": title, "name": name, "steps": steps, "paragraphs": paragraphs,
        "no_data": not steps,
        "final_lcms": _mh(f_an) if final else None,
        "final_has_nmr": bool(re.search(r"ЯМР|NMR", f_an)),
        "nmr_integral": _nmr_integral(f_an) if final else None,
        "final_yield_pct": float(yields[-1]) if yields else None,
        "final_heading_code": (CODE_RE.findall(final["title"]) or [None])[0] if final else None,
        "codes_in_text": codes_in_text, "gradients": sorted(gradients),
    }


def _code_regex(code_to_no: dict[str, int] | None) -> re.Pattern:
    """Внутренний код = известный префикс из SDF (ISM) + цифры. Так названия приборов вроде LC-MS2020 не задеваются."""
    prefixes = sorted({m.group(0) for k in (code_to_no or {}) for m in [re.match(r"[A-Z]+", k)] if m})
    if not prefixes:
        return CODE_RE
    return re.compile(r"(?<![A-Za-z0-9-])(?:" + "|".join(prefixes) + r")\d{3,6}\b")


def scrub_codes(text: str, code_to_no: dict[str, int]) -> str:
    """Внутренний код -> «Compound N». Неизвестный код с тем же префиксом -> [CODE REMOVED] (виден при проверке)."""
    def rep(m: re.Match) -> str:
        n = code_to_no.get(m.group(0))
        return f"Compound {n}" if n else "[CODE REMOVED]"
    return _code_regex(code_to_no).sub(rep, text)


def find_leaks(text: str, code_to_no: dict[str, int] | None = None) -> list[str]:
    return sorted(set(_code_regex(code_to_no).findall(text)))


def evaluate_notes(notes: dict[str, dict[str, Any]], masses: dict[int, dict[str, Any]], props: dict[int, dict[str, str]],
                   code_to_no: dict[str, int]) -> dict[str, Any]:
    """Сопоставление записок со структурами по коду и проверка записок. Подтверждено, если у последнего этапа есть
    LC-MS (масса совпадает со структурой) и ЯМР. Номера соединений = порядок записей SDF."""
    status: dict[int, bool] = {}
    match: dict[int, dict[str, Any]] = {}
    data: dict[int, dict[str, Any]] = {}
    warnings: list[dict[str, str]] = []

    def warn(sev: str, msg: str) -> None:
        warnings.append({"severity": sev, "message": msg})

    for j, p in props.items():
        idn = p.get("IDNUMBER")
        title = masses.get(j, {}).get("title")
        if idn and title and idn != title:
            warn("warning", f"Структура {j}: заголовок записи SDF ({title}) не совпадает с полем IDNUMBER ({idn}). Проверьте, какой код верный.")
    for code, nd in sorted(notes.items()):
        j = code_to_no.get(code)
        if j is None:
            warn("warning", f"Записка {code}: такого кода нет среди структур SDF, записка не использована.")
            continue
        if nd["no_data"]:
            warn("review", f"Соединение {j}: в записке нет данных о синтезе, соединение остаётся гипотетическим.")
            continue
        if nd["code"] != code:
            warn("warning", f"Соединение {j}: имя файла ({code}) и заголовок записки ({nd['code']}) различаются.")
        if nd["final_heading_code"] and nd["final_heading_code"] != code:
            warn("warning", f"Соединение {j}: последний этап в записке {code} описывает {nd['final_heading_code']}. Проверьте, что записка относится к этому соединению.")
        others = [c for c in nd["codes_in_text"] if c not in (code, nd["final_heading_code"])]
        if others:
            warn("warning", f"Соединение {j}: в записке упомянуты другие коды: {', '.join(others)}.")
        ok = nd["final_lcms"] is not None and nd["final_has_nmr"]
        reason = None
        if not ok:
            reason = "у последнего этапа нет LC-MS или ЯМР"
        elif j in masses and abs(masses[j]["mh"] - nd["final_lcms"]) > 0.6:
            ok = False
            reason = f"масса LC-MS ({nd['final_lcms']}) не совпадает с расчётной по структуре ({masses[j]['mh']:.1f})"
        if reason:
            warn("warning", f"Соединение {j}: синтез не подтверждён: {reason}.")
        elif j in masses and nd["nmr_integral"] is not None and nd["nmr_integral"] != masses[j]["h"]:
            warn("review", f"Соединение {j}: сумма интегралов ЯМР ({nd['nmr_integral']}H) не совпадает с числом H в структуре ({masses[j]['h']}H); проверьте обменные протоны.")
        status[j] = ok
        match[j] = {"note_no": j, "basis": "по коду в имени файла", "final_lcms": nd["final_lcms"],
                    "yield_pct": nd["final_yield_pct"], "nmr_integral": nd["nmr_integral"]}
        if not ok:
            match[j]["basis"] += " (не подтверждено)"
        data[j] = {"paragraphs": [scrub_codes(t, code_to_no) for t in nd["paragraphs"]], "final_lcms": nd["final_lcms"],
                   "yield_pct": nd["final_yield_pct"], "nmr_integral": nd["nmr_integral"]}
    for code, j in code_to_no.items():
        if code not in notes:
            warn("review", f"Соединение {j}: записки о синтезе нет среди загруженных файлов.")
    return {"status": status, "match": match, "data": data, "warnings": warnings}
