"""Нумерация переменных формулы: R1..Rn и X1..Xm подряд, без пропусков (RDKit подменяется заглушкой: проверяется только логика меток)."""
import sys
import types
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))


def _stub_rdkit():
    if "rdkit" in sys.modules and hasattr(sys.modules["rdkit"], "__file__"):
        return
    names = ["rdkit", "rdkit.Chem", "rdkit.Chem.AllChem", "rdkit.Chem.rdFMCS", "rdkit.Chem.Draw", "rdkit.Chem.Draw.rdMolDraw2D"]
    mods = {n: types.ModuleType(n) for n in names}
    mods["rdkit"].Chem = mods["rdkit.Chem"]
    mods["rdkit.Chem"].AllChem = mods["rdkit.Chem.AllChem"]
    mods["rdkit.Chem"].rdFMCS = mods["rdkit.Chem.rdFMCS"]
    mods["rdkit.Chem"].Draw = mods["rdkit.Chem.Draw"]
    mods["rdkit.Chem.Draw"].rdMolDraw2D = mods["rdkit.Chem.Draw.rdMolDraw2D"]
    mods["rdkit.Chem"].Mol = object
    sys.modules.update(mods)


_stub_rdkit()
import markush_builder as mb  # noqa: E402


class D:
    def __init__(self, text, examples=(1,), supported=True):
        self.text, self.examples, self.supported = text, list(examples), supported


class LabelTests(unittest.TestCase):
    def test_x_labels_contiguous(self):
        self.assertEqual(mb.x_labels({2, 9, 5}), {2: 1, 5: 2, 9: 3})

    def test_render_text_contiguous(self):
        # позиции ядра: 1 (только X), 3, 5, 6 (R), 4 (X и R) -> R1..R4, X1..X2
        var_atoms = {1, 4}
        slot_keys = [(3, 0), (4, 0), (5, 0), (6, 0)]
        label_idx = {ci: i + 1 for i, ci in enumerate(sorted({k[0] for k in slot_keys}))}
        elems = {1: {"C", "N"}, 4: {"C", "N"}}
        level_defs = {k: [D("hydrogen")] for k in slot_keys}
        text = mb.render_text("narrow", level_defs, elems, var_atoms, label_idx, slot_keys, {})
        lines = text.splitlines()
        self.assertTrue(lines[0].startswith("X1 is"))
        self.assertEqual(lines[1], "X2 is N or CR2;")  # R позиции 4 - второй по порядку
        rs = [l.split()[1] for l in lines if l.startswith("each R")]
        self.assertEqual(rs, ["R1", "R2", "R3", "R4"])


if __name__ == "__main__":
    unittest.main()
