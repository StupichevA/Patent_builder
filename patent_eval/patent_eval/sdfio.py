"""Минимальный разбор SDF без RDKit (RDKit используется, если установлен, только для проверки валидности)."""
from pathlib import Path


def read_records(path):
    text = Path(path).read_text(encoding="utf-8", errors="replace")
    return [b.strip("\n") for b in text.split("$$$$") if b.strip()]


def count_records(path):
    return len(read_records(path))


def count_valid(path):
    """Число структур, которые читает RDKit; None, если RDKit не установлен."""
    try:
        from rdkit import Chem
        from rdkit import RDLogger
        RDLogger.DisableLog("rdApp.*")
    except ImportError:
        return None
    ok = 0
    for rec in read_records(path):
        if Chem.MolFromMolBlock(rec.split("\n> <")[0] if "\n> <" in rec else rec) is not None:
            ok += 1
    return ok
