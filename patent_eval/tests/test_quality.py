"""Тесты новых метрик: на чистом документе все проходят, на документе с внесённым дефектом падает именно нужная."""
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from patent_eval import docxio, quality  # noqa: E402


def build(mod=None, n=2):
    """Минимальная корректная заявка; mod(doc_parts) вносит дефект."""
    P = {"pre": [], "defs": [
        "R1 is selected from hydrogen, halo and optionally substituted C1-6 alkyl;",
        "R2 is optionally substituted C3-6 cycloalkyl;",
        "X1 is CH or N;"],
        "terms": ['The term "halo" refers to fluoro, chloro, bromo or iodo.', 'The term "alkyl" refers to a saturated hydrocarbon group.',
                  'The term "cycloalkyl" refers to a saturated monocyclic carbocyclic group.',
                  'The term "optionally substituted" means that hydrogen atoms are optionally replaced by substituents.'],
        "claims": ["1. A compound of Formula (I) shown below, or a salt thereof,", f"2. The compound of claim 1, selected from Compounds 1 to {n}.",
                   "3. A composition comprising the compound of claim 1."],
        "table_caption": "Table 1. Activity categories.", "table": [["Compound", "Assay IC50 category"], ["1", "A"], ["2", "B"]],
        "examples": [f"Compound {i}" for i in range(1, n + 1)], "extra": []}
    if mod:
        mod(P)
    d = Document()
    c = [1]

    def num(text):
        d.add_paragraph(f"[{c[0]:04d}]  {text}")
        c[0] += 1
    for h in ("TECHNICAL FIELD", "BACKGROUND", "SUMMARY"):
        d.add_paragraph(h)
        num("The disclosure relates to compounds.")
    d.add_paragraph("DETAILED DESCRIPTION")
    for t in P["terms"]:
        num(t)
    for t in P["defs"]:
        d.add_paragraph(t)
    d.add_paragraph("EXAMPLES")
    for e in P["examples"]:
        d.add_paragraph(e)
        num(f"{e} was prepared.")
    for t in P["extra"]:
        num(t) if not t.startswith("RAW:") else d.add_paragraph(t[4:])
    if P["table_caption"]:
        num(P["table_caption"])
    tb = d.add_table(rows=len(P["table"]), cols=len(P["table"][0]))
    for i, row in enumerate(P["table"]):
        for j, v in enumerate(row):
            tb.cell(i, j).text = v
    d.add_paragraph("CLAIMS")
    for cl in P["claims"]:
        d.add_paragraph(cl)
    f = Path(tempfile.mkdtemp()) / "x.docx"
    d.save(f)
    return docxio.read_output(f)


CASE = {"dir": ".", "sdf": None, "gold": {"n_compounds": 2}}


def run(fn, doc, case=CASE):
    return fn(case, {"doc": doc})


class CleanDocument(unittest.TestCase):
    def test_all_pass(self):
        doc = build()
        for fn in quality.DOC_METRICS:
            r = run(fn, doc)
            self.assertTrue(r["passed"], (fn.__name__, r["details"]))


class Hygiene(unittest.TestCase):
    def fails(self, mod, kind):
        r = run(quality.doc_hygiene, build(mod))
        self.assertFalse(r["passed"])
        self.assertIn(kind, {d["type"] for d in r["details"]["defects"]})

    def test_cyrillic(self):
        self.fails(lambda P: P["extra"].append("Incubated for 20 мин at 25 °C."), "кириллица в английском тексте")

    def test_marker(self):
        self.fails(lambda P: P["extra"].append("R3 is cyano [unsupported extension]."), "служебный маркер")

    def test_decimal_comma(self):
        self.fails(lambda P: P["extra"].append("Buffer at pH 8,0 was used."), "десятичная запятая")

    def test_locants_are_not_decimal_commas(self):
        r = run(quality.doc_hygiene, build(lambda P: P["extra"].append("tert-butyl 3,3-dibromo-4,5,6,7-tetrahydro-pyrazolo[4,3-c]pyridine was used.")))
        self.assertTrue(r["passed"], r["details"])

    def test_duplicate_heading(self):
        self.fails(lambda P: P["extra"].extend(["General Methods", "General Methods"]), "задвоенный абзац или заголовок")

    def test_heading_with_number(self):
        self.fails(lambda P: P["extra"].append("General Methods"), "заголовок с номером абзаца")

    def test_numbering_gap(self):
        self.fails(lambda P: P["extra"].extend(["RAW:[0099]  Jump."]), "разрыв или повтор нумерации абзацев")

    def test_table_without_caption(self):
        self.fails(lambda P: P.__setitem__("table_caption", ""), "таблица без подписи «Table N»")


class Leaks(unittest.TestCase):
    def test_code_in_text_and_table(self):
        sdf = Path(tempfile.mkdtemp()) / "m.sdf"
        sdf.write_text("ISM0247\n  t\n\n  0  0  0  0  0  0  0  0  0  0  0 V2000\nM  END\n$$$$\n", encoding="utf-8")
        case = {"dir": ".", "sdf": str(sdf), "gold": {"n_compounds": 2}}
        r = run(quality.code_leak, build(lambda P: P["extra"].append("Obtained from ISM0247 and ISM0999.")), case)
        self.assertFalse(r["passed"])
        self.assertEqual({h["code"] for h in r["details"]["hits"]}, {"ISM0247", "ISM0999"})  # и неизвестный код того же префикса
        r = run(quality.code_leak, build(lambda P: P["table"].append(["ISM0247", "C"])), case)
        self.assertFalse(r["passed"])

    def test_instrument_name_is_not_a_leak(self):
        self.assertTrue(run(quality.code_leak, build(lambda P: P["extra"].append("Shimadzu LC-MS2020 was used.")))["passed"])


class Claims(unittest.TestCase):
    def test_forward_reference(self):
        r = run(quality.claims_consistency, build(lambda P: P["claims"].__setitem__(1, "2. The compound of claim 3.")))
        self.assertFalse(r["passed"])

    def test_range_out_of_bounds(self):
        r = run(quality.claims_consistency, build(lambda P: P["claims"].__setitem__(1, "2. The compound of claim 1, selected from Compounds 1 to 9.")))
        self.assertFalse(r["passed"])

    def test_missing_example_label(self):
        r = run(quality.claims_consistency, build(lambda P: P["examples"].pop()))
        self.assertFalse(r["passed"])

    def test_duplicate_example_label(self):
        r = run(quality.claims_consistency, build(lambda P: P["examples"].append("Compound 1")))
        self.assertFalse(r["passed"])

    def test_table_rows_mismatch(self):
        r = run(quality.claims_consistency, build(lambda P: P["table"].append(["3", "A"])))
        self.assertFalse(r["passed"])

    def test_prophetic_label_counts_once(self):
        r = run(quality.claims_consistency, build(lambda P: P["examples"].__setitem__(1, "Compound 2 (prophetic example)")))
        self.assertTrue(r["passed"], r["details"])


class Definitions(unittest.TestCase):
    def test_undefined_term(self):
        r = run(quality.definition_coverage, build(lambda P: P["terms"].pop(2)))
        self.assertFalse(r["passed"])
        self.assertIn("cycloalkyl", str(r["details"]["defects"]))

    def test_r_gap(self):
        r = run(quality.definition_coverage, build(lambda P: P["defs"].__setitem__(1, "R5 is hydrogen;")))
        self.assertFalse(r["passed"])
        self.assertIn("нумерация R", str(r["details"]["defects"]))

    def test_duplicate_variable(self):
        r = run(quality.definition_coverage, build(lambda P: P["defs"].append("R1 is hydrogen;")))
        self.assertFalse(r["passed"])

    def test_no_formula_is_not_a_failure(self):
        r = run(quality.definition_coverage, build(lambda P: P["defs"].clear()))
        self.assertTrue(r["passed"])


class Disclosure(unittest.TestCase):
    def test_raw_value_in_series_table(self):
        r = run(quality.disclosure, build(lambda P: P["table"].__setitem__(1, ["1", "12.5"])))
        self.assertFalse(r["passed"])

    def test_wrong_category(self):
        r = run(quality.disclosure, build(lambda P: P["table"].__setitem__(1, ["1", "D"])))
        self.assertFalse(r["passed"])

    def test_exact_ic50_in_text(self):
        r = run(quality.disclosure, build(lambda P: P["extra"].append("Compound 1 had IC50 = 12.5 nM in the assay.")))
        self.assertFalse(r["passed"])

    def test_intervals_and_dash_ok(self):
        r = run(quality.disclosure, build(lambda P: P["table"].__setitem__(1, ["1", "—"])))
        self.assertTrue(r["passed"])


if __name__ == "__main__":
    unittest.main()
