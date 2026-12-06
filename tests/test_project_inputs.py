import tempfile
import unittest
from pathlib import Path

import docx
from openpyxl import Workbook

import activity_results as ar
import patent_builder as pb
import project_inputs as pi


def make_note(path, code, steps, final_extra=""):
    d = docx.Document()
    d.add_paragraph(code, style="Title")
    d.add_paragraph("Название: тест")
    for n, (title, body, analytics) in enumerate(steps, 1):
        d.add_paragraph(f"Стадия {n}. {title}", style="Heading 1")
        d.add_paragraph(body)
        d.add_paragraph("Аналитика: " + analytics)
    d.save(str(path))


FINAL = ("Получение ISM0001: продукт", "К раствору A (продукт стадии 1) (10 мг, 0.1 ммоль) добавили B. Получено 5 мг (0.05 ммоль, 50%).",
         "LC-MS: tR: 1.2 мин, (M+H)+ = 300.1, старт градиента: 70% водной фазы. ¹H ЯМР (400 МГц, DMSO-d6) δ = 8.5 (s, 1 H), 3.9 (s, 3 H), 2.1 (m, 2 H)")


class ProjectInputsTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_note_parsing_and_confirmation(self):
        make_note(self.dir / "ISM0001.docx", "ISM0001", [FINAL])
        nd = pi.parse_compound_note(self.dir / "ISM0001.docx")
        self.assertEqual(nd["final_lcms"], 300.1)
        self.assertEqual(nd["nmr_integral"], 6)
        self.assertEqual(nd["gradients"], [70])
        self.assertNotIn("продукт стадии", nd["paragraphs"][0])
        masses = {1: {"mh": 300.2, "h": 6, "title": "ISM0001"}}
        ev = pi.evaluate_notes({"ISM0001": nd}, masses, {1: {"IDNUMBER": "ISM0001"}}, {"ISM0001": 1})
        self.assertTrue(ev["status"][1])
        masses[1]["mh"] = 350.0  # масса не совпала со структурой
        ev = pi.evaluate_notes({"ISM0001": nd}, masses, {}, {"ISM0001": 1})
        self.assertFalse(ev["status"][1])
        self.assertTrue(any("не совпадает с расчётной" in w["message"] for w in ev["warnings"]))

    def test_empty_note_and_foreign_code(self):
        d = docx.Document()
        d.add_paragraph("ISM0002", style="Title")
        d.add_paragraph("Записи о синтезе по этому соединению пока не нашёл.")
        d.save(str(self.dir / "ISM0002.docx"))
        make_note(self.dir / "ISM0003.docx", "ISM0003", [FINAL])  # последний этап описывает ISM0001
        notes = {c: pi.parse_compound_note(self.dir / f"{c}.docx") for c in ("ISM0002", "ISM0003")}
        masses = {1: {"mh": 1, "h": 1, "title": "ISM0002"}, 2: {"mh": 300.1, "h": 6, "title": "ISM0003"}}
        ev = pi.evaluate_notes(notes, masses, {}, {"ISM0002": 1, "ISM0003": 2})
        self.assertNotIn(1, ev["status"])
        self.assertTrue(any("описывает ISM0001" in w["message"] for w in ev["warnings"]))

    def test_scrub_and_leaks(self):
        m = {"ISM0001": 1, "ISM0002": 2}
        text = "ISM0001 и ISM0002, прибор LC-MS2020, ISM0999"
        out = pi.scrub_codes(text, m)
        self.assertEqual(out, "Compound 1 и Compound 2, прибор LC-MS2020, [CODE REMOVED]")
        self.assertEqual(pi.find_leaks("ISM0001 LC-MS2020", m), ["ISM0001"])

    def test_classify_docx(self):
        for name, title in (("LCMS.docx", "LC-MS — настройки"), ("hERG_методика.docx", "hERG — запись"),
                            ("PK_методика.docx", "PK — крысы"), ("Руководитель проекта.docx", "По заявке USP1"), ("x.docx", "Что-то")):
            d = docx.Document()
            d.add_paragraph(title, style="Title")
            d.save(str(self.dir / name))
        make_note(self.dir / "ISM0001.docx", "ISM0001", [FINAL])
        kinds = {p.name: pi.classify_docx(p, {"ISM0001"})["kind"] for p in self.dir.glob("*.docx")}
        self.assertEqual(kinds, {"LCMS.docx": "lcms", "hERG_методика.docx": "herg", "PK_методика.docx": "pk",
                                 "Руководитель проекта.docx": "instructions", "x.docx": "unknown", "ISM0001.docx": "compound_note"})

    def write_xlsx(self, name, sheets):
        wb = Workbook()
        wb.remove(wb.active)
        for title, rows in sheets.items():
            ws = wb.create_sheet(title)
            for r in rows:
                ws.append(r)
        wb.save(str(self.dir / name))
        return self.dir / name

    def test_assay_files_to_tables(self):
        usp = self.write_xlsx("USP1_UAF1.xlsx", {"Записи": [("Что", "Запись"), ("Белок", "USP1/UAF1"), ("Данные", "ISM0001 на соседнем листе")],
                                                   "Результаты": [("Код образца", "IC50, nM"), ("ISM0001", 50), ("ISM0002", 50.01), ("ISM0099", 5)]})
        herg = self.write_xlsx("hERG_результаты.xlsx", {"hERG": [("Образец", "IC50, мкМ"), ("ISM0001", 9.9), ("Ref-A", 3.4), ("ISM0002", None)]})
        pk = self.write_xlsx("PK_результаты.xlsx", {"PK": [("Образец", "Введение", "Cmax, нг/мл"), ("ISM0002", "PO", 968)]})
        import case_config as cc
        cfg = cc.load_config(Path(__file__).resolve().parent.parent / "examples" / "case_config_usp1.json")
        assays = [ar.load_assay_file(p, cfg) for p in (usp, herg, pk)]
        self.assertEqual([a["kind"] for a in assays], ["usp1", "herg", "pk"])
        self.assertEqual(assays[0]["protocol"], ["Белок: USP1/UAF1"])  # служебная строка «Данные» не попала
        res = ar.resolve_codes(ar.merge_assays(assays), {"ISM0001": 1, "ISM0002": 2})
        t = ar.build_tables(res, 2, cfg)
        self.assertEqual(t["header"][1], "USP1/UAF1 enzymatic assay IC50 category")
        self.assertEqual(t["rows"], [["1", "A", "<10"], ["2", "B", "—"]])
        self.assertEqual(t["ctrl_rows"], [["Ref-A", "—", "3.4"]])
        self.assertEqual(t["pk_rows"], [["2", "PO", "968"]])
        self.assertEqual(t["pk_header"], ["Compound", "Route", "Cmax, ng/mL"])
        self.assertTrue(any("ISM0099" in w for w in t["warnings"]))  # код не из SDF не раскрывается как контроль
        self.assertNotIn("ISM0099", str(t["ctrl_rows"]))

    def test_unit_conversion(self):
        herg = self.write_xlsx("hERG_nM.xlsx", {"hERG": [("Образец", "IC50, nM"), ("ISM0001", 9000)]})
        a = ar.load_assay_file(herg)
        self.assertEqual(a["values"]["ISM0001"], 9.0)
        self.assertTrue(a["warnings"])

    def test_examples_with_general_methods_and_assays(self):
        comps = [pb.CompoundRecord(patent_id=1, synthesis=["Шаг. Взяли 1 г, 2 мл, 3 ч, 4 °C."])]
        ex = pb.build_examples(None, comps, [], [("General Methods: LC-MS", ["Прибор."])], [("hERG assay", ["Клетки."])])
        self.assertIn("General Methods: LC-MS", ex["general"])
        self.assertIn("hERG assay", ex["bio"])
        self.assertTrue(ex["text"].index("General Methods") < ex["text"].index("Example 1"))


class UniversalityTest(unittest.TestCase):
    """Код не должен знать про конкретную мишень: другая мишень, другие тесты и пороги."""

    def setUp(self):
        import tempfile
        self.dir = Path(tempfile.mkdtemp())

    def xlsx(self, name, rows):
        wb = Workbook()
        ws = wb.active
        for r in rows:
            ws.append(r)
        wb.save(str(self.dir / name))
        return self.dir / name

    def test_other_target_no_usp1_leak(self):
        import case_config as cc
        cfg = cc.parse_config({"title": "KINASE X INHIBITORS", "target": {"name": "kinase X", "short": "KX"},
                               "disease": {"name": "psoriasis"}, "assays": [], "ic50_categories": {"A": 10, "B": 100, "C": 1000},
                               "herg_intervals_uM": [5, 30]})
        sec = pb.deterministic_sections([], [pb.CompoundRecord(patent_id=1, synthesis=["x"])], cfg)
        text = " ".join(sec.values())
        self.assertNotIn("USP1", text)
        self.assertNotIn("ubiquitin", text.lower())
        self.assertNotIn("cancer", text.lower())
        self.assertIn("kinase X (KX)", text)
        self.assertIn("treating psoriasis", sec["CLAIMS"])
        t = ar.bin_ic50(10, cfg), ar.bin_ic50(100.5, cfg), ar.bin_ic50(2000, cfg)
        self.assertEqual([x[0] for x in t], ["A", "C", "—"])
        self.assertEqual([ar.bin_herg(v, cfg)[0] for v in (4, 5, 30, 31)], ["<5", "5–30", "5–30", ">30"])

    def test_no_config_neutral_text(self):
        sec = pb.deterministic_sections([], [pb.CompoundRecord(patent_id=1)], None)
        text = " ".join(sec.values())
        for word in ("USP1", "ubiquitin", "cancer", "DNA repair"):
            self.assertNotIn(word, text)
        self.assertEqual(sec["CLAIMS"].count("\n"), 2)  # только пункты 1-3: о применении нет мишени

    def test_generic_assay_from_file(self):
        f = self.xlsx("Kinase_X_biochem.xlsx", [("Образец", "IC50, nM"), ("C001", 7)])
        a = ar.load_assay_file(f)
        self.assertEqual(a["kind"], "kinase_x_biochem")
        res = ar.resolve_codes(ar.merge_assays([a]), {"C001": 1})
        t = ar.build_tables(res, 1)
        self.assertEqual(t["rows"], [["1", "A"]])
        self.assertIn("Kinase X biochem", t["header"][1])

    def test_bad_config(self):
        import case_config as cc
        with self.assertRaises(ValueError):
            cc.parse_config({"ic50_categories": {"A": 100, "B": 10, "C": 1}})


class InferConfigTest(unittest.TestCase):
    class Fake:
        def __init__(self, answer):
            self.answer = answer
            self.model = "fake"

        def generate(self, system, prompt):
            return self.answer

    def run_infer(self, answer, texts):
        return pb.infer_case_config(self.Fake(answer), texts)

    def test_grounded_target_accepted_ungrounded_disease_rejected(self):
        ans = '{"target_name": "kinase X", "target_short": "KX", "action": "inhibitor", "disease": "psoriasis", "disease_detail": ""}'
        cfg, notes = self.run_infer(ans, ["Assay: recombinant kinase X (KX), ATP 10 uM, 30 min."])
        self.assertEqual(cfg.target, "kinase X (KX)")
        self.assertEqual(cfg.disease, "")  # в тексте нет слова psoriasis: выдумка отброшена
        self.assertIn("KX", cfg.title)
        sec = pb.deterministic_sections([], [pb.CompoundRecord(patent_id=1)], cfg)
        self.assertNotIn("psoriasis", " ".join(sec.values()))
        self.assertTrue(all(n["severity"] == "review" for n in notes) and len(notes) == 2)

    def test_invented_target_rejected(self):
        ans = '{"target_name": "BRAF", "target_short": "", "action": "inhibitor", "disease": "melanoma"}'
        cfg, notes = self.run_infer(ans, ["Cell proliferation assay, 72 h."])
        self.assertEqual(cfg.target, "")
        self.assertNotIn("BRAF", pb.deterministic_sections([], [pb.CompoundRecord(patent_id=1)], cfg)["CLAIMS"])

    def test_bad_json_and_no_client(self):
        cfg, notes = self.run_infer("not json", ["x"])
        self.assertEqual(cfg.target, "")
        self.assertTrue(notes)
        cfg, notes = pb.infer_case_config(None, ["x"])
        self.assertEqual(notes, [])
