"""Параметры заявки, зависящие от конкретного проекта: название, мишень, заболевание, список тестов, пороги категорий.

Файл case_config.json кладётся вместе с остальными материалами проекта (или передаётся в CLI через --config).
Если файла нет, текст заявки строится без упоминания мишени и заболевания (нейтральные формулировки), пункты
формулы изобретения о применении не создаются, а в отчёт попадает замечание. Ничего про конкретную мишень в коде не зашито.

Пример (см. examples/case_config_usp1.json):
{
  "title": "SMALL MOLECULE INHIBITORS OF USP1 AND USES THEREOF",
  "target": {"name": "ubiquitin specific protease 1", "short": "USP1"},
  "action": "inhibitor",
  "disease": {"name": "cancer", "detail": "associated with impaired DNA repair"},
  "background": "USP1 participates in DNA damage repair.",
  "assays": [{"key": "usp1", "title": "USP1/UAF1 enzymatic assay", "keywords": ["usp1", "uaf1"]}],
  "ic50_categories": {"A": 50, "B": 1000, "C": 10000},
  "herg_intervals_uM": [10, 20],
  "markush": {
    "rules": {"alkyl": {"text": "optionally substituted C1-8 alkyl", "min": 1, "max": 8},
              "cycloalkyl": "optionally substituted C3-8 cycloalkyl"},
    "extensions": ["halo", "alkyl"],
    "class_sizes": {"alkyl": 20}
  },
  "term_definitions": {"cycloalkyl": "The term \\"cycloalkyl\\" refers to a saturated monocyclic or bicyclic carbocyclic group ..."}
}

markush.rules: формулировки широкого варианта по классам заместителей (текст, для alkyl/haloalkyl/alkoxy ещё min/max);
markush.extensions: какие классы добавлять в широкий вариант без примеров ([] = не добавлять);
markush.class_sizes: приблизительное число вариантов класса для оценки «комбинаций» в интерфейсе;
term_definitions: свои формулировки определений терминов в Detailed Description (ключ = термин).
Всё необязательно; без этих полей работают стандартные формулировки.
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

CONFIG_NAME = "case_config.json"
# Классы заместителей, для которых можно переопределить формулировку широкого варианта, и слова, которые в ней обязаны быть
# (иначе определение термина в Detailed Description перестанет соответствовать формуле).
RULE_CLASSES = {
    "alkyl": r"alkyl", "haloalkyl": r"haloalkyl", "alkoxy": r"alkoxy|-OR", "alkenyl": r"alkenyl", "alkynyl": r"alkynyl",
    "heteroalkyl": r"heteroalkyl", "cycloalkyl": r"(?<!hetero)cycloalkyl", "heterocycloalkyl": r"heterocycloalkyl",
    "aryl": r"aryl|phenyl", "heteroaryl": r"heteroaryl", "cage": r"cage", "amino": r".", "carbonyl": r".", "halo": r"halo",
    "cyano": r"cyano|-CN",
}
RANGE_CLASSES = {"alkyl", "haloalkyl", "alkoxy"}
# Термины, определения которых можно заменить: ключ -> как термин записан в кавычках
TERM_NAMES = {"halo": "halo", "alkyl": "alkyl", "haloalkyl": "haloalkyl", "alkoxy": "alkoxy", "alkenyl": "alkenyl",
              "alkynyl": "alkynyl", "heteroalkyl": "heteroalkyl", "cycloalkyl": "cycloalkyl",
              "heterocycloalkyl": "heterocycloalkyl", "aryl": "aryl", "heteroaryl": "heteroaryl",
              "cage": "cage carbocycle", "cyano": "cyano", "optionally_substituted": "optionally substituted"}
VERBS = {"inhibitor": "inhibiting", "agonist": "activating", "antagonist": "antagonizing",
         "modulator": "modulating", "activator": "activating", "degrader": "degrading"}


@dataclass
class AssaySpec:
    key: str
    title: str
    keywords: list[str] = field(default_factory=list)


@dataclass
class CaseConfig:
    title: str = "COMPOUNDS AND USES THEREOF"
    target_name: str = ""
    target_short: str = ""
    action: str = "inhibitor"
    disease: str = ""
    disease_detail: str = ""
    background: str = ""
    assays: list[AssaySpec] = field(default_factory=list)
    ic50_a: float = 50.0
    ic50_b: float = 1000.0
    ic50_c: float = 10000.0
    herg_low: float = 10.0
    herg_high: float = 20.0
    markush_rules: dict = field(default_factory=dict)        # класс -> (текст, мин., макс.)
    markush_extensions: list | None = None                   # None = стандартные расширения
    class_sizes: dict = field(default_factory=dict)
    term_overrides: dict = field(default_factory=dict)       # термин -> текст определения
    configured: bool = False

    # ---- производные формулировки
    @property
    def target(self) -> str:
        """Как мишень называется в тексте: «ubiquitin specific protease 1 (USP1)» или то, что задано."""
        if self.target_name and self.target_short and self.target_short.lower() not in self.target_name.lower():
            return f"{self.target_name} ({self.target_short})"
        return self.target_name or self.target_short

    @property
    def short(self) -> str:
        return self.target_short or self.target_name

    @property
    def verb(self) -> str:
        return VERBS.get(self.action.lower(), "modulating")

    def assay_title(self, key: str, fallback: str = "") -> str:
        for a in self.assays:
            if a.key == key:
                return a.title
        return fallback

    def to_dict(self) -> dict[str, Any]:
        return {"title": self.title, "target": self.target, "action": self.action, "disease": self.disease,
                "configured": self.configured, "custom_markush": bool(self.markush_rules or self.markush_extensions is not None),
                "custom_terms": sorted(self.term_overrides)}


def default_config() -> CaseConfig:
    return CaseConfig()


def _num(d: dict, key: str, default: float) -> float:
    try:
        return float(d.get(key, default))
    except (TypeError, ValueError):
        raise ValueError(f"case_config.json: значение «{key}» должно быть числом")


def parse_config(data: dict[str, Any]) -> CaseConfig:
    if not isinstance(data, dict):
        raise ValueError("case_config.json: ожидается JSON-объект")
    cfg = CaseConfig(configured=True)
    cfg.title = str(data.get("title") or cfg.title).strip().upper()
    t = data.get("target") or {}
    if isinstance(t, str):
        t = {"name": t}
    cfg.target_name = str(t.get("name") or "").strip()
    cfg.target_short = str(t.get("short") or "").strip()
    cfg.action = str(data.get("action") or cfg.action).strip().lower()
    d = data.get("disease") or {}
    if isinstance(d, str):
        d = {"name": d}
    cfg.disease = str(d.get("name") or "").strip()
    cfg.disease_detail = str(d.get("detail") or "").strip()
    cfg.background = str(data.get("background") or "").strip()
    for a in data.get("assays") or []:
        key = re.sub(r"[^a-z0-9]+", "_", str(a.get("key") or a.get("title") or "").lower()).strip("_")
        if key and a.get("title"):
            cfg.assays.append(AssaySpec(key, str(a["title"]).strip(), [str(k).lower() for k in a.get("keywords") or []]))
    ic = data.get("ic50_categories") or {}
    cfg.ic50_a, cfg.ic50_b, cfg.ic50_c = _num(ic, "A", 50), _num(ic, "B", 1000), _num(ic, "C", 10000)
    if not 0 < cfg.ic50_a < cfg.ic50_b < cfg.ic50_c:
        raise ValueError("case_config.json: пороги ic50_categories должны возрастать (A < B < C)")
    hl = data.get("herg_intervals_uM") or [10, 20]
    if len(hl) != 2 or not 0 < float(hl[0]) < float(hl[1]):
        raise ValueError("case_config.json: herg_intervals_uM = [нижний, верхний], нижний < верхний")
    cfg.herg_low, cfg.herg_high = float(hl[0]), float(hl[1])
    _parse_markush(data, cfg)
    return cfg


def _parse_markush(data: dict[str, Any], cfg: "CaseConfig") -> None:
    mk = data.get("markush") or {}
    if not isinstance(mk, dict):
        raise ValueError("case_config.json: «markush» должен быть объектом")
    for cls, raw in (mk.get("rules") or {}).items():
        if cls not in RULE_CLASSES:
            raise ValueError(f"case_config.json: markush.rules: неизвестный класс «{cls}» (допустимы: {', '.join(sorted(RULE_CLASSES))})")
        raw = {"text": raw} if isinstance(raw, str) else raw
        text = str((raw or {}).get("text") or "").strip()
        if not text or len(text) > 200 or "\n" in text or "{{" in text:
            raise ValueError(f"case_config.json: markush.rules.{cls}: нужен непустой текст в одну строку до 200 знаков")
        if not re.search(RULE_CLASSES[cls], text, re.I):
            raise ValueError(f"case_config.json: markush.rules.{cls}: в тексте должно быть слово класса ({RULE_CLASSES[cls]}), иначе определение не совпадёт с формулой")
        lo, hi = raw.get("min"), raw.get("max")
        if (lo is None) != (hi is None):
            raise ValueError(f"case_config.json: markush.rules.{cls}: задайте и min, и max, либо ни одного")
        if lo is not None:
            if cls not in RANGE_CLASSES:
                raise ValueError(f"case_config.json: markush.rules.{cls}: диапазон поддерживается только для {', '.join(sorted(RANGE_CLASSES))}")
            if not (isinstance(lo, int) and isinstance(hi, int) and 1 <= lo <= hi <= 30):
                raise ValueError(f"case_config.json: markush.rules.{cls}: min и max — целые, 1 ≤ min ≤ max ≤ 30")
            if cls in ("alkyl", "haloalkyl") and f"C{lo}-{hi}" not in text:
                raise ValueError(f"case_config.json: markush.rules.{cls}: в тексте должен быть диапазон C{lo}-{hi}")
        cfg.markush_rules[cls] = (text, lo, hi)
    ext = mk.get("extensions")
    if ext is not None:
        if not isinstance(ext, list) or any(e not in RULE_CLASSES for e in ext):
            raise ValueError("case_config.json: markush.extensions — список классов из: " + ", ".join(sorted(RULE_CLASSES)))
        cfg.markush_extensions = list(ext)
    for cls, n in (mk.get("class_sizes") or {}).items():
        if cls not in RULE_CLASSES or not isinstance(n, int) or not 1 <= n <= 1000:
            raise ValueError(f"case_config.json: markush.class_sizes.{cls}: известный класс и целое число 1-1000")
        cfg.class_sizes[cls] = n
    for term, text in (data.get("term_definitions") or {}).items():
        if term not in TERM_NAMES:
            raise ValueError(f"case_config.json: term_definitions: неизвестный термин «{term}» (допустимы: {', '.join(sorted(TERM_NAMES))})")
        text = str(text or "").strip()
        name = TERM_NAMES[term]
        if not re.search(rf'(?:term|terms)\s+["“]{re.escape(name)}["”][^.]{{0,80}}\b(?:refers?|means?)\b', text, re.I):
            raise ValueError(f"case_config.json: term_definitions.{term}: текст должен начинаться как The term \"{name}\" refers to …")
        if len(text) > 600 or "\n" in text:
            raise ValueError(f"case_config.json: term_definitions.{term}: одна строка до 600 знаков")
        cfg.term_overrides[term] = text


def load_config(path: str | Path | None) -> CaseConfig:
    if not path:
        return default_config()
    return parse_config(json.loads(Path(path).read_text(encoding="utf-8-sig")))


def find_config(paths) -> Path | None:
    return next((Path(p) for p in paths if Path(p).name.lower() == CONFIG_NAME), None)


def fmt_num(x: float) -> str:
    return str(int(x)) if float(x).is_integer() else str(x)
