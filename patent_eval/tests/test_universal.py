"""Универсальность метрик: другие показатели (EC50/Ki), свои категории, свой состав разделов, набор без эталона."""
import json
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from patent_eval import cli, docxio, evalconfig, metrics, quality  # noqa: E402


def doc_with_table(path, table, extra_paras=(), heads=("TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS")):
    d = Document()
    for h in heads:
        d.add_paragraph(h)
        d.add_paragraph("[0001]  Text.")
    for t in extra_paras:
        d.add_paragraph(t)
    d.add_paragraph("Table 1. Activity.")
    tb = d.add_table(rows=len(table), cols=len(table[0]))
    for i, row in enumerate(table):
        for j, c in enumerate(row):
            tb.cell(i, j).text = c
    d.save(str(path))


class DisclosureUniversal(unittest.TestCase):
    def run_disc(self, table, paras=(), case_dir=None, gold=None):
        with tempfile.TemporaryDirectory() as t:
            p = Path(t) / "x.docx"
            doc_with_table(p, table, paras)
            return quality.disclosure({"dir": case_dir or t, "gold": gold or {}}, {"doc": docxio.read_output(p)})

    def test_ec50_categories_ok(self):
        r = self.run_disc([["Compound", "EC50 category"], ["1", "A"], ["2", "C"]])
        self.assertTrue(r["passed"], r["details"])

    def test_ec50_exact_value_flagged(self):
        r = self.run_disc([["Compound", "EC50 (nM)"], ["1", "12.5"]])
        self.assertFalse(r["passed"])

    def test_integer_exact_value_flagged(self):
        r = self.run_disc([["Compound", "Ki (nM)"], ["1", "12"]])
        self.assertFalse(r["passed"])

    def test_intervals_and_controls_ok(self):
        r = self.run_disc([["Compound", "hERG IC50 (µM)"], ["1", "<10"], ["2", "10–20"], ["3", ">20"], ["Ref-A", "3.2"]])
        self.assertTrue(r["passed"], r["details"])

    def test_exact_value_in_text_for_ki(self):
        r = self.run_disc([["Compound", "Ki category"], ["1", "A"]], paras=["The Ki was 4.2 nM for compound 1."])
        self.assertFalse(r["passed"])

    def test_custom_labels_from_case_config(self):
        with tempfile.TemporaryDirectory() as t:
            case = Path(t)
            (case / "inputs").mkdir()
            (case / "inputs" / "case_config.json").write_text(json.dumps({"ic50_categories": {"High": 10, "Mid": 100, "Low": 1000}}), encoding="utf-8")
            r = self.run_disc([["Compound", "IC50 category"], ["1", "High"], ["2", "Low"]], case_dir=str(case))
            self.assertTrue(r["passed"], r["details"])
            r = self.run_disc([["Compound", "IC50 category"], ["1", "A"]], case_dir=str(case))
            self.assertFalse(r["passed"])


class SectionsAndGold(unittest.TestCase):
    def test_custom_sections(self):
        with tempfile.TemporaryDirectory() as t:
            case = Path(t) / "c"
            (case / "inputs").mkdir(parents=True)
            heads = ["TECHNICAL FIELD", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS"]
            (case / "gold.json").write_text(json.dumps({"case_id": "c", "n_compounds": 2, "compounds": [],
                                                        "applicable_metrics": ["sections"], "eval": {"expected_sections": heads}}), encoding="utf-8")
            out = Path(t) / "o"
            out.mkdir()
            doc_with_table(out / "patent_draft.docx", [["Compound", "IC50 category"], ["1", "A"]], heads=heads)
            c = metrics.load_case(case)
            o = metrics.load_outputs(out, evalconfig.load(case, c["gold"])["expected_sections"])
            sec = [r for r in metrics.evaluate_case(c, o) if r["name"] == "sections"][0]
            self.assertTrue(sec["passed"], sec["details"])

    def test_case_without_gold(self):
        with tempfile.TemporaryDirectory() as t:
            case = Path(t) / "c"
            (case / "inputs").mkdir(parents=True)
            (case / "inputs" / "a.sdf").write_text("m1\n\n\n  0  0  0  0  0  0  0  0  0  0999 V2000\nM  END\n$$$$\nm2\n\n\n  0  0  0  0  0  0  0  0  0  0999 V2000\nM  END\n$$$$\n", encoding="utf-8")
            self.assertEqual(cli.find_cases(Path(t)), [case])
            c = metrics.load_case(case)
            self.assertEqual(c["gold"]["n_compounds"], 2)
            res = metrics.evaluate_case(c, metrics.load_outputs(Path(t) / "none"))
            self.assertTrue(all(r["passed"] in (True, None) for r in res))  # ничего не падает, не применимое помечено


class ResultPatterns(unittest.TestCase):
    def test_generic_potency_flagged(self):
        import re
        for text in ("The EC50 value of 12 nM was observed.", "GI50 = 5 µM", "Ki: 3 nM"):
            self.assertTrue(any(re.search(p, text, re.I) for p in metrics.RESULT_PATTERNS), text)


if __name__ == "__main__":
    unittest.main()
