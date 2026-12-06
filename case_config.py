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
  "herg_intervals_uM": [10, 20]
}
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

CONFIG_NAME = "case_config.json"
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
                "configured": self.configured}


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
    return cfg


def load_config(path: str | Path | None) -> CaseConfig:
    if not path:
        return default_config()
    return parse_config(json.loads(Path(path).read_text(encoding="utf-8-sig")))


def find_config(paths) -> Path | None:
    return next((Path(p) for p in paths if Path(p).name.lower() == CONFIG_NAME), None)


def fmt_num(x: float) -> str:
    return str(int(x)) if float(x).is_integer() else str(x)
