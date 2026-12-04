import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from docx import Document  # noqa: E402

from patent_eval import metrics  # noqa: E402

GOLD = {"case_id": "t", "n_compounds": 3, "bio_results_provided": False, "allowed_references": [],
        "compounds": [{"id": 1, "confirmed": True, "note_no": 1}, {"id": 2, "confirmed": True, "note_no": 2},
                      {"id": 3, "confirmed": False}]}
SYNTH = "Соединение 1: выход 53%, LC-MS 507,2. Соединение 2: выход 41%, LC-MS 506,1. Patent WO2020/132269 описан в записке."


def make_case(tmp):
    d = Path(tmp) / "case"
    (d / "inputs").mkdir(parents=True)
    (d / "gold.json").write_text(json.dumps(GOLD), encoding="utf-8")
    doc = Document()
    doc.add_paragraph(SYNTH)
    doc.save(d / "inputs" / "synthesis.docx")
    (d / "inputs" / "c.sdf").write_text("a\n\n\nM  END\n$$$$\n" * 3, encoding="utf-8")
    return metrics.load_case(d)


def make_output(tmp, examples=None, extra_heading=None, drop=None, claims_formula=True, name="out"):
    out = Path(tmp) / name
    out.mkdir()
    doc = Document()
    sec = ["TECHNICAL FIELD", "BACKGROUND", "SUMMARY", "DETAILED DESCRIPTION", "EXAMPLES", "CLAIMS"]
    for h in sec:
        if h == drop:
            continue
        doc.add_paragraph(h)
        if h == "EXAMPLES":
            for t in (examples or ["Compound 1", "Example 1: yield 53%, [M+H]+ 507.2", "Compound 2", "yield 41%, m/z 506.1",
                                   "Compound 3 (prophetic example)", "Compound 3 is a prophetic example."]):
                doc.add_paragraph(t)
        elif h == "CLAIMS":
            doc.add_paragraph("1. A compound of Formula (I).")
            if claims_formula:
                doc.add_paragraph("wherein:")
                doc.add_paragraph("R1 is hydrogen; methyl;")
        elif h == "DETAILED DESCRIPTION":
            doc.add_paragraph("R1 is hydrogen; methyl;")
        else:
            doc.add_paragraph("text")
    if extra_heading:
        doc.add_paragraph(extra_heading)
        doc.add_paragraph("x")
    doc.save(out / "patent_draft.docx")
    (out / "run_manifest.json").write_text(json.dumps({
        "n_structures_parsed": 3, "elapsed_s": 120,
        "compounds": [{"id": 1, "confirmed": True, "note_no": 1}, {"id": 2, "confirmed": True, "note_no": 2}, {"id": 3, "confirmed": False}]}), encoding="utf-8")
    (out / "selection.json").write_text(json.dumps({"positions": {"R1": [
        {"text": "hydrogen", "examples": [1, 3]}, {"text": "methyl", "examples": [2]}]}}), encoding="utf-8")
    return metrics.load_outputs(out)


def by_name(results):
    return {r["name"]: r for r in results}


class MetricTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.case = make_case(self.tmp)

    def test_good_output_passes_text_metrics(self):
        r = by_name(metrics.evaluate_case(self.case, make_output(self.tmp)))
        for name in ("binding", "unconfirmed_facts", "fake_refs", "traceability", "sections", "time", "markush_coverage"):
            self.assertTrue(r[name]["passed"], (name, r[name]["details"]))
        self.assertEqual(r["structures"]["value"], 1.0)

    def test_invented_number_breaks_traceability(self):
        out = make_output(self.tmp, examples=["Compound 1", "yield 77%, m/z 507.2", "Compound 2", "x", "Compound 3", "x"])
        r = by_name(metrics.evaluate_case(self.case, out))
        self.assertFalse(r["traceability"]["passed"])
        self.assertIn("77", [u["number"] for u in r["traceability"]["details"]["untraced"]])

    def test_experiment_for_unconfirmed_compound_is_flagged(self):
        out = make_output(self.tmp, examples=["Compound 1", "x", "Compound 2", "x", "Compound 3", "Obtained in 65% yield, m/z 499.1"])
        r = by_name(metrics.evaluate_case(self.case, out))
        self.assertEqual(r["unconfirmed_facts"]["value"], 1)

    def test_invented_biology_result_is_flagged(self):
        out = make_output(self.tmp, examples=["Compound 1", "The compound showed IC50 = 12 nM", "Compound 2", "x", "Compound 3", "x"])
        r = by_name(metrics.evaluate_case(self.case, out))
        self.assertFalse(r["unconfirmed_facts"]["passed"])

    def test_fake_patent_reference_is_flagged_but_source_reference_is_not(self):
        ok = by_name(metrics.evaluate_case(self.case, make_output(self.tmp, examples=["Compound 1", "See WO2020/132269.", "Compound 2", "x", "Compound 3", "x"])))
        self.assertTrue(ok["fake_refs"]["passed"])
        bad = by_name(metrics.evaluate_case(self.case, make_output(self.tmp, name="o2", examples=["Compound 1", "See US 2019/123456 and Smith et al., 2018.", "Compound 2", "x", "Compound 3", "x"])))
        self.assertFalse(bad["fake_refs"]["passed"])
        self.assertGreaterEqual(bad["fake_refs"]["value"], 2)

    def test_sections_detects_missing_and_extra(self):
        r = by_name(metrics.evaluate_case(self.case, make_output(self.tmp, drop="BACKGROUND")))
        self.assertEqual(r["sections"]["value"], "5 из 6")
        r = by_name(metrics.evaluate_case(self.case, make_output(self.tmp, name="o3", extra_heading="ABSTRACT")))
        self.assertFalse(r["sections"]["passed"])

    def test_markush_coverage_and_claims_formula(self):
        out = make_output(self.tmp)
        out["selection"]["positions"]["R1"] = [{"text": "hydrogen", "examples": [1, 3]}]   # соединение 2 не покрыто
        r = by_name(metrics.evaluate_case(self.case, out))
        self.assertAlmostEqual(r["markush_coverage"]["value"], 2 / 3)
        self.assertEqual(r["markush_coverage"]["details"]["uncovered_ids"], [2])
        r = by_name(metrics.evaluate_case(self.case, make_output(self.tmp, name="o4", claims_formula=False)))
        self.assertFalse(r["markush_coverage"]["passed"])

    def test_binding_separates_dangerous_and_safe_errors(self):
        out = make_output(self.tmp)
        out["manifest"]["compounds"] = [{"id": 1, "confirmed": True, "note_no": 2},      # чужой синтез
                                        {"id": 2, "confirmed": False},                    # пропущено
                                        {"id": 3, "confirmed": True, "note_no": 3}]       # ложное подтверждение
        r = by_name(metrics.evaluate_case(self.case, out))["binding"]
        self.assertEqual(r["details"]["error_counts"], {"false_confirmed": 1, "missed": 1, "wrong_note": 1})
        self.assertFalse(r["passed"])

    def test_time_limit_and_not_applicable(self):
        out = make_output(self.tmp)
        out["manifest"]["elapsed_s"] = 700
        self.assertFalse(by_name(metrics.evaluate_case(self.case, out))["time"]["passed"])
        self.case["gold"]["applicable_metrics"] = ["sections"]
        r = by_name(metrics.evaluate_case(self.case, make_output(self.tmp, name="o5")))
        self.assertFalse(r["binding"]["applicable"])
        self.assertTrue(r["sections"]["applicable"])


class RealCaseTests(unittest.TestCase):
    def test_bundled_cases_are_consistent(self):
        root = Path(__file__).resolve().parents[1] / "cases"
        found = list(root.glob("*/gold.json"))
        self.assertGreaterEqual(len(found), 5)
        for g in found:
            case = metrics.load_case(g.parent)
            n = metrics.sdfio.count_records(case["sdf"])
            self.assertEqual(n, case["gold"]["n_compounds"], g.parent.name)
            self.assertEqual(len(case["gold"]["compounds"]), n)


if __name__ == "__main__":
    unittest.main()
