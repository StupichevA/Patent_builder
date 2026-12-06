import tempfile
import unittest
from pathlib import Path

import patent_builder as pb


class PatentBuilderTests(unittest.TestCase):
    def test_sdf_parser_and_numbering(self):
        sample = "Mol 7\n  test\n\n  0  0  0  0  0  0  0  0  0  0  0 V2000\nM  END\n> <ID>\nABC-7\n\n$$$$\n"
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "sample.sdf"
            path.write_text(sample, encoding="utf-8")
            _, structures = pb.parse_sdf(path)
            compounds = pb.build_compounds(structures, [])
        self.assertEqual(len(compounds), 1)
        self.assertEqual(compounds[0].patent_id, 1)
        self.assertEqual(compounds[0].properties["ID"], "ABC-7")

    def test_deterministic_sections_are_complete(self):
        sections = pb.deterministic_sections([], [])
        self.assertEqual(set(sections), set(pb.SECTION_TITLES))
        self.assertTrue(all(sections.values()))

    def test_number_check_flags_invented_values(self):
        compounds = [pb.CompoundRecord(patent_id=1)]
        sections = pb.deterministic_sections([], compounds)
        warnings = pb.validate(sections, compounds, source_text="yield 65 % m/z 507.2", generated_text="yield 65 %, m/z 507.2, mp 188")
        self.assertTrue(any("188" in w["message"] for w in warnings))
        self.assertFalse(any("507.2" in w["message"] for w in warnings))

    def test_claims_must_contain_formula(self):
        compounds = [pb.CompoundRecord(patent_id=1)]
        sections = pb.deterministic_sections([], compounds)
        sections["CLAIMS"] = "1. A compound selected from Compounds 1 to 3."
        messages = [w["message"] for w in pb.validate(sections, compounds)]
        self.assertTrue(any("Formula (I)" in m for m in messages))
        self.assertTrue(any("до 3" in m for m in messages))


if __name__ == "__main__":
    unittest.main()


MOL_NO_BORON = "\n  fake\n\n  2  1  0  0  0  0  0  0  0  0999 V2000\n    0.0000    0.0000    0.0000 C   0  0\n    1.0000    0.0000    0.0000 N   0  0\n  1  2  1  0\nM  END\n"


class FakeLLM:
    provider, model = "fake", "fake"

    def __init__(self, answers):
        self.answers = answers

    def generate(self, system, prompt):
        for key, val in self.answers.items():
            if key in prompt:
                return val
        return "OK"


class ReviewFixesTest(unittest.TestCase):
    def comps(self, n=3):
        return [pb.CompoundRecord(patent_id=i + 1, molblock=MOL_NO_BORON) for i in range(n)]

    def test_boron_claim_and_service_text_fall_back(self):
        client = FakeLLM({
            "SECTION: TECHNICAL FIELD": "x",
            "SECTION: BACKGROUND": "BACKGROUND\nBoron-containing compounds are described in the precursor documentation.",
            "SECTION: SUMMARY": "The disclosure concerns compounds 1, 2, 3, 4, 5 and 6.",
            "SECTION: DETAILED DESCRIPTION": "Compounds 1 to 3 are disclosed as a series.",
        })
        notes = []
        comps = self.comps(3)
        fallback = pb.deterministic_sections([], comps)
        out = pb.generate_sections(client, {}, fallback, comps, notes)
        self.assertEqual(out["BACKGROUND"], fallback["BACKGROUND"])
        self.assertEqual(out["SUMMARY"], fallback["SUMMARY"])
        self.assertEqual(out["DETAILED DESCRIPTION"], "Compounds 1 to 3 are disclosed as a series.")
        self.assertEqual(out["CLAIMS"], fallback["CLAIMS"])
        self.assertEqual(len(notes), 2)
        self.assertNotIn("REVIEW REQUIRED", out["CLAIMS"])

    def test_boron_text_is_detected_even_without_service_words(self):
        problems = pb.check_section_text("TECHNICAL FIELD", "Boron-containing compounds for USP1.", self.comps(2))
        self.assertTrue(any("B" in p for p in problems))

    def test_sanitize_example(self):
        text = "It was quenched with water (0.5 mL); the quenching temperature was [NOT SPECIFIED]. After 30 min it was filtered. A total of 3.02 g of product, referred to in the original notes as methyl ester, was obtained."
        out, notes = pb.sanitize_example(text)
        self.assertNotIn("NOT SPECIFIED", out)
        self.assertNotIn("original notes", out)
        self.assertIn("After 30 min it was filtered.", out)
        self.assertEqual(len(notes), 2)

    def test_common_intermediates_are_written_once(self):
        shared = "A solution of the starting material (150.00 g) in dioxane (1500 mL) was stirred at 100 °C for 16 h, yield 80%."
        comps = self.comps(3)
        comps[0].synthesis = ["Intro one.", shared, "Final step 5 mg."]
        comps[1].synthesis = ["Intro two.", shared, "Other final step 7 mg."]
        comps[2].synthesis = []
        ex = pb.build_examples(None, comps, [])
        self.assertIn("Preparation of Intermediates", ex["intermediates"])
        self.assertEqual(ex["text"].count("150.00 g"), 1)
        self.assertIn("Intermediate A was prepared as described", ex["by_compound"][1])
        self.assertIn("Intermediate A was prepared as described", ex["by_compound"][2])

    def test_docx_has_no_draft_header_or_duplicate_headings(self):
        import tempfile, docx
        comps = self.comps(2)
        sections = pb.deterministic_sections([], comps)
        sections["BACKGROUND"] = "BACKGROUND\n\nUSP1 is a protease."
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "x.docx"
            pb.write_docx(path, sections, comps, [])
            doc = docx.Document(str(path))
        header = " ".join(p.text for s in doc.sections for p in s.header.paragraphs)
        self.assertNotIn("DRAFT", header)
        texts = [p.text for p in doc.paragraphs]
        self.assertFalse(any(t.strip().endswith("BACKGROUND") and t.startswith("[") for t in texts))
        self.assertFalse(any("draft" in t.lower() for t in texts))


class ActivityResultsTest(unittest.TestCase):
    CSV = ("Compound,USP1 IC50 (nM),MDA-MB-436 IC50 (nM),hERG IC50 (uM),PK Cmax (ng/mL)\n"
           "1,50,50.1,9.9,\n2,1000,1000.01,10,1234\n3,10000,n/d,20,\n4,12345,,25.5,\n5,0.3,5,<5,\n"
           "ML-323,12.5,300,45.2,\n")

    def build(self, n=6):
        import activity_results as ar
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "res.csv"
            path.write_text(self.CSV, encoding="utf-8")
            res = ar.load_results(path)
        return ar, res, ar.build_tables(res, n)

    def test_intervals_and_dashes(self):
        ar, res, t = self.build()
        rows = {r[0]: r for r in t["rows"]}
        self.assertEqual(rows["1"][1:], ["A", "B", "<10"])
        self.assertEqual(rows["2"][1:], ["B", "C", "10–20"])
        self.assertEqual(rows["3"][1:], ["C", "—", "10–20"])
        self.assertEqual(rows["4"][1:], ["—", "—", ">20"])      # >10000 вне интервалов, нет замера
        self.assertEqual(rows["5"][1:], ["A", "A", "<10"])
        self.assertEqual(rows["6"][1:], ["—", "—", "—"])   # нет строки в файле
        self.assertTrue(any("10000" in w for w in t["warnings"]))

    def test_controls_and_pk_keep_numbers_but_series_does_not(self):
        ar, res, t = self.build()
        self.assertEqual(t["ctrl_rows"], [["ML-323", "12.5", "300", "45.2"]])
        self.assertEqual(t["pk_rows"], [["2", "1234"]])
        flat = " ".join(" ".join(r) for r in t["rows"])
        for exact in ("50.1", "1000.01", "9.9", "12345", "0.3"):
            self.assertNotIn(exact, flat)

    def test_docx_contains_tables_without_exact_series_values(self):
        import docx
        ar, res, t = self.build()
        comps = [pb.CompoundRecord(patent_id=i + 1, molblock=MOL_NO_BORON) for i in range(6)]
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "x.docx"
            pb.write_docx(path, pb.deterministic_sections([], comps), comps, [],
                          examples={"by_compound": {}, "bio": "Biological Assays\n\nMethods.", "text": ""}, activity=t)
            doc = docx.Document(str(path))
        self.assertEqual(len(doc.tables), 3)
        text = "\n".join(c.text for tb in doc.tables for r in tb.rows for c in r.cells)
        self.assertIn("ML-323", text)
        self.assertNotIn("1000.01", text)

    def test_file_without_result_columns_is_not_results(self):
        import activity_results as ar
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "other.csv"
            path.write_text("Name,Mass\nA,100\nB,200\n", encoding="utf-8")
            self.assertIsNone(ar.load_results(path))


class TermDefinitionsTest(unittest.TestCase):
    def test_only_used_terms_defined(self):
        import patent_builder as pb
        lines = ["R3 is selected from H, halo, optionally substituted C1-6 heteroalkyl and optionally substituted C3-6 cycloalkyl"]
        defs = pb.term_definitions(lines)
        joined = " ".join(defs)
        self.assertIn('"halo"', joined)
        self.assertIn('"heteroalkyl"', joined)
        self.assertIn('"cycloalkyl"', joined)
        self.assertIn('"optionally substituted"', joined)
        self.assertNotIn('"alkynyl"', joined)
        self.assertNotIn('"heterocycloalkyl"', joined)
        self.assertNotIn("[", joined)

    def test_no_markush_no_definitions(self):
        import patent_builder as pb
        self.assertEqual(pb.term_definitions([]), [])
