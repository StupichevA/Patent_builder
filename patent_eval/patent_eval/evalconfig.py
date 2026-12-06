"""Настройки оценки конкретного набора. Всё необязательно: без настроек работают общие правила.

Источники (поздние перекрывают ранние):
  1. значения по умолчанию;
  2. inputs/case_config.json (тот же файл, что читает Patent Builder: ic50_categories, assays);
  3. gold.json, ключ "eval": {"category_labels": [...], "expected_sections": [...], "potency_terms": [...]}.
"""
import json
import re
from pathlib import Path

DEFAULT_SECTIONS = ["TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS"]
DEFAULT_POTENCY = ["IC50", "EC50", "GI50", "Ki", "Kd"]
DEFAULT_LABELS = ["A", "B", "C"]
UNITS = r"(?:nM|µM|μM|uM|pM|нМ|мкМ)"


def load(case_dir=None, gold=None):
    cfg = {"category_labels": list(DEFAULT_LABELS), "expected_sections": list(DEFAULT_SECTIONS),
           "potency_terms": list(DEFAULT_POTENCY)}
    p = Path(case_dir or ".") / "inputs" / "case_config.json"
    if p.exists():
        try:
            raw = json.loads(p.read_text(encoding="utf-8"))
            cats = raw.get("ic50_categories")
            if isinstance(cats, dict) and cats:
                cfg["category_labels"] = [str(k) for k in cats]
            for a in raw.get("assays", []) or []:
                for kw in a.get("keywords", []) or []:
                    pass  # ключевые слова испытаний нужны сборщику; метрики опираются на названия показателей
        except (OSError, ValueError):
            pass
    for k, v in ((gold or {}).get("eval") or {}).items():
        if k in cfg and isinstance(v, list) and v:
            cfg[k] = [str(x) for x in v]
    return cfg


def potency_regex(cfg):
    names = "|".join(re.escape(t).replace(r"\ ", r"\s*") for t in cfg["potency_terms"])
    return re.compile(rf"(?<![A-Za-z])(?:{names})(?![A-Za-z])", re.I)


def exact_value_regex(cfg):
    names = "|".join(re.escape(t) for t in cfg["potency_terms"])
    return re.compile(rf"(?:{names})[^.;]{{0,30}}?(?:=|of|was|is)\s*(\d+(?:[.,]\d+)?)\s*{UNITS}", re.I)
