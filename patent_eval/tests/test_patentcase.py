import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from patent_eval import patentcase as pc  # noqa: E402

HTML = """<html><body>
<div class="description">
<heading>EXAMPLES</heading>
<heading>Example 1: Synthesis of Compound 1</heading>
<div class="description-paragraph">The title compound (120 mg, 45% yield) was obtained as a white solid. LCMS (ESI): m/z 507.2 [M+H]+.
1H NMR (400 MHz, DMSO-d6) δ 8.52 (s, 1H), 7.10 (d, J = 8.0 Hz, 2H), 2.40 (s, 3H).</div>
<heading>Example 2</heading>
<div class="description-paragraph">Prepared analogously. LCMS (ESI): m/z 521.3 [M+H]+. 1H NMR (400 MHz, CDCl3) δ 8.4 (s, 1H), 3.1 (s, 3H).</div>
<heading>Example 3</heading>
<div class="description-paragraph">Prepared analogously. LCMS (ESI): m/z 507.3 [M+H]+.</div>
<heading>Biological Assays</heading>
<div class="description-paragraph">USP1 activity was measured in a Ub-Rho110 assay using 1 nM enzyme.</div>
<div class="description-paragraph">Table 2 lists IC50 values of 12 nM for compound 1.</div>
<heading>CLAIMS</heading>
</div>
<div class="claim-text">1. A compound of Formula (I)</div>
</body></html>"""


class PatentCaseTests(unittest.TestCase):
    def setUp(self):
        self.doc = pc.parse_google_html(HTML)
        self.examples, self.bio = pc.split_examples(self.doc["blocks"])

    def test_examples_bio_and_claims_are_split(self):
        self.assertEqual(sorted(self.examples), [1, 2, 3])
        self.assertEqual(len(self.examples[1]), 1)
        self.assertEqual(len(self.bio), 2)
        self.assertEqual(self.doc["claims"][0], "1. A compound of Formula (I)")

    def test_results_are_removed_from_bio(self):
        keep, dropped = pc.strip_results(self.bio)
        self.assertEqual(dropped, 1)
        self.assertIn("Ub-Rho110", keep[0])

    def test_plain_text_input(self):
        text = "EXAMPLES\n\nExample 1\n\nObtained 10 mg (30% yield). m/z 400.2 [M+H]+. 1H NMR (400 MHz, DMSO-d6) δ 8.0 (s, 1H).\n\nBiological Assays\n\nAssay used 1 nM enzyme."
        ex, bio = pc.split_examples(pc.parse_plain_text(text)["blocks"])
        self.assertEqual(sorted(ex), [1])
        self.assertEqual(len(bio), 1)

    def test_mass_matching_skips_isomers(self):
        assign, amb, un_ex, un_st = pc.match_by_mass({1: 507.2, 2: 521.3, 3: 507.3}, {10: 507.25, 11: 521.3, 12: 507.2})
        self.assertEqual(assign, {2: 11})
        self.assertEqual(sorted(amb), [1, 3])      # два изомера с массой 507: автоматически не сопоставляем
        self.assertEqual(un_st, [10, 12])

    def test_notes_roundtrip_through_tool_parser(self):
        repo = Path(os.environ.get("PATENT_BUILDER_REPO", "/home/claude/stupicheva/patent_builder"))
        if not (repo / "extract_experimental.py").exists():
            self.skipTest("Patent_builder не найден (PATENT_BUILDER_REPO)")
        sys.path.insert(0, str(repo))
        import extract_experimental as ee
        with tempfile.TemporaryDirectory() as tmp:
            pc.write_notes(tmp, {1: self.examples[1], 2: self.examples[2]}, ["Assay text."], {1: 4, 2: 5})
            secs = ee.parse_synthesis(str(Path(tmp) / "synthesis.docx"), tmp + "/s")
        self.assertEqual(sorted(secs), [4, 5])
        s = ee.summarize_compound(4, secs[4])
        self.assertEqual(s["final_lcms"], 507.2)
        self.assertEqual(s["nmr"]["integral_sum"], 6)
        self.assertEqual(s["final_yield_pct"], 45)
        mh, has_nmr, facts = pc.example_final_mass(self.examples[2], ee.parse_paragraph)
        self.assertTrue(has_nmr and mh == 521.3)


if __name__ == "__main__":
    unittest.main()
