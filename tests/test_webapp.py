import io
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "webapp"))
sys.path.insert(0, str(ROOT))

import app as web  # noqa: E402


def _d(text, kind, ex, cls=""):
    return {"text": text, "kind": kind, "class": cls, "n": [None, None], "examples": ex, "supported": True}


MK = {
    "core_smarts": "*", "reference": {"sdf_index": 1, "core_to_atom": [0]}, "core_labels": {}, "variable_atoms": {},
    "levels": {lv: {"metrics": {"coverage": 1, "definitions": 2, "supported_share": 1, "breadth_log10": 0},
                    "positions": {"R1": [_d("hydrogen", "exact", [1]), _d("fluoro", "exact", [2])]}}
               for lv in ("narrow", "medium", "broad")},
    "substituents": {"1": {"R1": "H"}, "2": {"R1": "*F"}}, "bridges": {},
}


class FakeMB:
    @staticmethod
    def load_mols(path):
        return [(1, object()), (2, object())]

    @staticmethod
    def compute_json(mols, *a, **kw):
        return MK


class FakeBD:
    @staticmethod
    def draw_mol_png(*a, **k):
        return b"\x89PNG"

    draw_formula_png = draw_mol_png

    @staticmethod
    def build(sdf, mk_dir, level, ids, out, fl, cols, bio, selection_path=None):
        import docx
        d = docx.Document()
        d.add_paragraph("wherein:")
        d.add_paragraph("each R1 is hydrogen;")
        d.add_paragraph("* note")
        d.save(out)


SDF = "Mol 1\n  t\n\n  0  0  0  0  0  0  0  0  0  0  0 V2000\nM  END\n> <ID>\nA\n\n$$$$\nMol 2\n  t\n\n  0  0  0  0  0  0  0  0  0  0  0 V2000\nM  END\n> <ID>\nB\n\n$$$$\n"


class WebAppTests(unittest.TestCase):
    def setUp(self):
        self._chem = web.chem
        web.chem = lambda: (FakeMB, FakeBD)
        self.client = web.app.test_client()

    def tearDown(self):
        web.chem = self._chem

    def test_analyze_and_build(self):
        r = self.client.post("/api/analyze", data={"files": (io.BytesIO(SDF.encode()), "mols.sdf")}, content_type="multipart/form-data")
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True))
        j = r.get_json()
        self.assertEqual(len(j["compounds"]), 2)
        self.assertIn("R1", j["positions"])
        sel = {"variable_atoms": {}, "positions": {"R1": [{"text": "hydrogen", "supported": True, "examples": [1]}]},
               "metrics": {"coverage": 0.5, "definitions": 1, "supported_share": 1, "breadth_log10": 0},
               "risk": {"score": 5, "band": "Низкий"}, "compound_status": {"1": "confirmed", "2": "prophetic"}}
        r = self.client.post("/api/build", data=json.dumps({"token": j["token"], "selection": sel}), content_type="application/json")
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True))
        out = r.get_json()
        self.assertEqual(list(out["sections"]), list(web.pb.SECTION_TITLES))
        self.assertTrue(any("не все соединения" in w["message"] for w in out["warnings"]))
        self.assertEqual(self.client.get(out["downloads"]["docx"]).status_code, 200)

    def test_real_notes_build_examples_and_layout(self):
        from docx import Document
        files = [("ISM mols (2).sdf", ROOT / "ISM mols (2).sdf"), ("synth.docx", ROOT / "Записка Синтетика (2).docx"),
                 ("bio.docx", ROOT / "Записка Биолога (2).docx"), ("acts.xlsx", ROOT / "Insilico_USP1_structures_activities.xlsx")]
        if not all(f.exists() for _, f in files):
            self.skipTest("исходные файлы репозитория не найдены")
        data = {"files": [(io.BytesIO(f.read_bytes()), n) for n, f in files]}
        j = self.client.post("/api/analyze", data=data, content_type="multipart/form-data").get_json()
        self.assertEqual(len(j["compounds"]), 2)                      # xlsx принят, но соединений не добавляет
        self.assertNotIn("activities", j["compounds"][0])
        sel = {"variable_atoms": {}, "positions": {"R1": [{"text": "hydrogen", "supported": True, "examples": [1]}]},
               "metrics": {"coverage": 1, "definitions": 1, "supported_share": 1, "breadth_log10": 0},
               "risk": {"score": 5, "band": "Низкий"}, "compound_status": {}}
        out = self.client.post("/api/build", data=json.dumps({"token": j["token"], "selection": sel}), content_type="application/json").get_json()
        doc = Document(str(web.WORK / j["token"] / "out" / "patent_draft.docx"))
        texts = [p.text for p in doc.paragraphs]
        heads = [t for t in texts if t in ("TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS")]
        self.assertEqual(heads, ["TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS"])
        for banned in ("COMPOUND DATA", "ABSTRACT", "SOURCE REGISTER", "BRIEF DESCRIPTION OF THE DRAWINGS", "CROSS REFERENCE TO RELATED APPLICATIONS"):
            self.assertNotIn(banned, texts)
        self.assertTrue(any("Synthesis of Compound 1" in t for t in texts))
        self.assertTrue(any("Biological Assays" in t for t in texts))
        claims_at = texts.index("CLAIMS")
        self.assertTrue(any("wherein:" == t for t in texts[claims_at:]))   # формула Маркуша повторена в Claims
        self.assertEqual(len(doc.tables), 0)

    def test_mol_files_and_context_formats(self):
        mol = "Mol\n  t\n\n  0  0  0  0  0  0  0  0  0  0  0 V2000\nM  END\n"
        data = {"files": [(io.BytesIO(mol.encode()), "a.mol"), (io.BytesIO(mol.encode()), "b.mol"),
                          (io.BytesIO(b"background text"), "ref.md"), (io.BytesIO(b"x"), "bad.exe")]}
        r = self.client.post("/api/analyze", data=data, content_type="multipart/form-data")
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True))
        j = r.get_json()
        self.assertTrue(any("MOL" in n for n in j["notes"]))
        self.assertTrue(any("bad.exe" in n for n in j["notes"]))
        self.assertIn("ref.md", j["files"])

    def test_manual_note_assignment(self):
        from docx import Document
        files = [("ISM mols (2).sdf", ROOT / "ISM mols (2).sdf"), ("synth.docx", ROOT / "Записка Синтетика (2).docx"),
                 ("bio.docx", ROOT / "Записка Биолога (2).docx")]
        if not all(f.exists() for _, f in files):
            self.skipTest("исходные файлы репозитория не найдены")
        j = self.client.post("/api/analyze", data={"files": [(io.BytesIO(f.read_bytes()), n) for n, f in files]},
                             content_type="multipart/form-data").get_json()
        self.assertEqual(j["compounds"][0]["note_no"], 1)
        sel = {"variable_atoms": {}, "positions": {"R1": [{"text": "hydrogen", "supported": True, "examples": [1]}]},
               "metrics": {"coverage": 1, "definitions": 1, "supported_share": 1, "breadth_log10": 0},
               "risk": {"score": 5, "band": "Низкий"}, "compound_status": {"1": "prophetic"}}
        body = {"token": j["token"], "selection": sel, "assignments": {"1": "", "2": "1"}}
        self.client.post("/api/build", data=json.dumps(body), content_type="application/json")
        doc = Document(str(web.WORK / j["token"] / "out" / "patent_draft.docx"))
        texts = [p.text for p in doc.paragraphs]
        self.assertIn("Compound 1 (prophetic example)", texts)   # раздел снят у соединения 1
        manifest = json.loads((web.WORK / j["token"] / "out" / "run_manifest.json").read_text(encoding="utf-8"))
        self.assertEqual({c["id"]: c.get("note_no") for c in manifest["compounds"]}[2], 1)   # назначен вручную

    def test_requires_sdf(self):
        r = self.client.post("/api/analyze", data={"files": (io.BytesIO(b"x"), "note.txt")}, content_type="multipart/form-data")
        self.assertEqual(r.status_code, 400)


if __name__ == "__main__":
    unittest.main()


class ProjectFormatTests(unittest.TestCase):
    """Рабочий формат: SDF с кодами в заголовках, записка на каждое соединение, файл на каждый тест, отдельные методики."""

    ETHANOL = ("{code}\n  t\n\n  3  2  0  0  0  0  0  0  0  0999 V2000\n    0.0000    0.0000    0.0000 C   0  0\n"
               "    1.0000    0.0000    0.0000 C   0  0\n    2.0000    0.0000    0.0000 O   0  0\n  1  2  1  0\n  2  3  1  0\nM  END\n"
               "> <IDNUMBER>\n{code}\n\n$$$$\n")

    @staticmethod
    def docx_bytes(paras):
        import docx
        d = docx.Document()
        for style, text in paras:
            d.add_paragraph(text, style=style)
        b = io.BytesIO()
        d.save(b)
        return b.getvalue()

    @staticmethod
    def xlsx_bytes(sheets):
        from openpyxl import Workbook
        wb = Workbook()
        wb.remove(wb.active)
        for title, rows in sheets.items():
            ws = wb.create_sheet(title)
            for r in rows:
                ws.append(r)
        b = io.BytesIO()
        wb.save(b)
        return b.getvalue()

    def setUp(self):
        self._chem = web.chem
        web.chem = lambda: (FakeMB, FakeBD)
        self.client = web.app.test_client()

    def tearDown(self):
        web.chem = self._chem

    def test_project_format_end_to_end(self):
        sdf = (self.ETHANOL.format(code="ISM0001") + self.ETHANOL.format(code="ISM0002")).encode()
        step = [("Heading 1", "Стадия 1. Получение ISM0001: этанол"), ("Normal", "Смешали (продукт стадии 1) 10 г, 20 мл, 3 ч, 4 °C. Получено 5 г."),
                ("Normal", "Аналитика: LC-MS: tR: 1.2 мин, (M+H)+ = 47.0, старт градиента: 70% водной фазы. ¹H ЯМР (400 МГц, DMSO-d6) δ = 3.6 (q, 2 H), 1.2 (t, 3 H), 4.3 (s, 1 H)")]
        files = {
            "mols.sdf": sdf,
            "ISM0001.docx": self.docx_bytes([("Title", "ISM0001")] + step),
            "ISM0002.docx": self.docx_bytes([("Title", "ISM0002"), ("Normal", "Записей о синтезе пока не нашёл.")]),
            "LCMS.docx": self.docx_bytes([("Title", "LC-MS — настройки"), ("Normal", "Прибор Shimadzu LC-MS2020, колонка C18.")]),
            "hERG_методика.docx": self.docx_bytes([("Title", "hERG — запись"), ("Normal", "Клетки hERG-HEK, patch clamp. Образцы ISM0001.")]),
            "Руководитель проекта.docx": self.docx_bytes([("Title", "По заявке USP1"), ("Normal", "Не раскрываем цифры.")]),
            "USP1_UAF1.xlsx": self.xlsx_bytes({"Записи": [("Что", "Запись"), ("Белок", "USP1/UAF1 рекомбинантный")],
                                               "Результаты": [("Код образца", "IC50, nM"), ("ISM0001", 7.7), ("ISM0002", 5000)]}),
            "hERG_результаты.xlsx": self.xlsx_bytes({"hERG": [("Образец", "IC50, мкМ"), ("ISM0001", 12.3), ("Ref-A", 3.4)]}),
        }
        data = {"files": [(io.BytesIO(v), k) for k, v in files.items()]}
        r = self.client.post("/api/analyze", data=data, content_type="multipart/form-data")
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True))
        j = r.get_json()
        status = {c["id"]: c["status"] for c in j["compounds"]}
        self.assertEqual(status, {1: "confirmed", 2: "prophetic"})
        self.assertEqual({c["id"]: c["code"] for c in j["compounds"]}, {1: "ISM0001", 2: "ISM0002"})
        sel = {"variable_atoms": {}, "positions": {"R1": [{"text": "hydrogen", "supported": True, "examples": [1, 2]}]},
               "metrics": {"coverage": 1, "definitions": 1, "supported_share": 1, "breadth_log10": 0},
               "risk": {"score": 5, "band": "Низкий"}, "compound_status": {"1": "confirmed", "2": "prophetic"}}
        r = self.client.post("/api/build", data=json.dumps({"token": j["token"], "selection": sel}), content_type="application/json")
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True))
        from docx import Document
        doc = Document(str(web.WORK / j["token"] / "out" / "patent_draft.docx"))
        text = "\n".join(p.text for p in doc.paragraphs) + "\n".join(c.text for t in doc.tables for row in t.rows for c in row.cells)
        self.assertNotIn("ISM00", text)
        self.assertIn("General Methods: LC-MS", text)
        self.assertIn("Compound 1", text)
        self.assertIn("Ref-A", text)
        self.assertNotIn("7.7", text)      # точное значение IC50 серии не раскрывается
        self.assertNotIn("12.3", text)
        self.assertNotIn("5000", text)
        usp = [row for t in doc.tables for row in [[c.text for c in r.cells] for r in t.rows] if row[:1] == ["1"]]
        self.assertEqual(usp[0][1], "A")
