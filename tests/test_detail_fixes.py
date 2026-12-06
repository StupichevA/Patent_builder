"""Единицы, «по аналогии», ссылки на промежуточные продукты, заголовки и подписи таблиц, определения формулы, зависимые пункты."""
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import case_config as cc  # noqa: E402
import patent_builder as pb  # noqa: E402
from docx import Document  # noqa: E402


class Fake:
    model = "fake"

    def __init__(self, *answers):
        self.answers = list(answers)
        self.prompts = []

    def generate(self, system, prompt):
        self.prompts.append(prompt)
        return self.answers.pop(0) if self.answers else ""


class Units(unittest.TestCase):
    def test_units(self):
        t = pb.normalize_units("2 нМ, 20 мин при 485/535 нм, 1 мг/мл, 10 мг/кг, 24 ч, Cmax (нг/мл), T1/2 (ч), 100 °С, 5 мкл, 3 мкМ")
        self.assertEqual(t, "2 nM, 20 min при 485/535 nm, 1 mg/mL, 10 mg/kg, 24 h, Cmax (ng/mL), T1/2 (h), 100 °C, 5 µL, 3 µM")

    def test_decimal_comma_but_not_locants(self):
        t = pb.normalize_units("pH 8,0, 0,5% HPMC, 507,2; 4,5,6,7-tetrahydro, 3,3-dibromo, [4,3-c]pyridine")
        self.assertEqual(t, "pH 8.0, 0.5% HPMC, 507.2; 4,5,6,7-tetrahydro, 3,3-dibromo, [4,3-c]pyridine")

    def test_russian_words_untouched(self):
        self.assertIn("с водой", pb.normalize_units("смесь с водой"))

    def test_sanitize_applies_units(self):
        text, _ = pb.sanitize_example("Stirred for 2 ч at 25 °С in 0,5 мл.")
        self.assertEqual(text, "Stirred for 2 h at 25 °C in 0.5 mL.")


class Analogy(unittest.TestCase):
    def test_removed_and_explicit(self):
        text, notes = pb.strip_analogy("Preparation of X. By analogy, tert-butyl 3-iodo-ester and Y were heated at 100 °C. "
                                       "Quantities, yield and analytical data were not specified. Compound 13 was prepared analogously from A and B. "
                                       "Compound 16 was prepared by analogy using C.")
        self.assertNotRegex(text.lower(), r"analog")
        self.assertIn("tert-Butyl 3-iodo-ester and Y were heated", text)
        self.assertIn("Compound 13 was prepared from A and B.", text)
        self.assertIn("Compound 16 was prepared using C.", text)
        self.assertNotIn("not specified", text)
        self.assertEqual(notes, [])

    def test_leftover_flagged(self):
        _, notes = pb.strip_analogy("The procedure is analogous to Example 1.")
        self.assertTrue(notes)

    def test_russian_source_clean(self):
        self.assertEqual(pb.clean_note_text("По аналогии: A и B, 100 °C, 16 ч. Количества, выход и аналитика не указаны."), "A и B, 100 °C, 16 ч.")
        self.assertEqual(pb.clean_note_text("По некоторым стадиям остались записи о синтезе по аналогии; точных навесок и выходов нет."), "")

    def test_end_to_end_with_llm_and_no_llm(self):
        comp = [pb.CompoundRecord(patent_id=1, synthesis=["По аналогии: реагент A (2 г) и B, 100 °C, 16 ч. Количества не указаны."])]
        client = Fake("By analogy, reagent A (2 g) and B were heated at 100 °C for 16 ч. Quantities were not specified.")
        ex = pb.build_examples(client, comp, [])
        self.assertNotRegex(ex["text"].lower(), r"analog|ч\b|not specified")
        self.assertTrue(ex["text"].startswith("Example 1: Synthesis of Compound 1"))
        self.assertNotIn("По аналогии", "".join(client.prompts))  # в запрос служебная фраза не уходит


class Intermediates(unittest.TestCase):
    def test_refs_collapsed(self):
        out = pb._collapse_refs([("ref", "A"), ("ref", "B"), ("ref", "C"), "Step.", ("ref", "D")])
        self.assertEqual(out, ["Intermediates A, B and C were prepared as described in Preparation of Intermediates.", "Step.",
                               "Intermediate D was prepared as described in Preparation of Intermediates."])

    def test_no_long_repeated_phrase(self):
        shared = ["Добавили 1.0 г реагента A, 2.5 мл ТГФ, 3 ч при 25 °C, выход 78%.", "Промыли 5 мл воды, 10 мл EtOAc, 20 г Na2SO4, 40 °C, 2 ч."]
        comps = [pb.CompoundRecord(patent_id=i, synthesis=shared + [f"Финал {i}: {i}.3 г, {i}.7 мл, 4 ч, 5 °C."]) for i in (1, 2, 3)]
        _, per = pb.split_common_intermediates(comps)
        for lines in per.values():
            self.assertTrue(all("(Intermediate" not in x for x in lines))
            self.assertEqual(sum(x.startswith("Intermediate") for x in lines), 1)   # подряд идущие общие этапы дают одну строку

    def test_headings_consistent(self):
        comps = [pb.CompoundRecord(patent_id=i, synthesis=["Добавили 1.0 г реагента A, 2.5 мл ТГФ, 3 ч при 25 °C, выход 78%.", f"Финал {i}: {i}.3 г, {i}.7 мл, 4 ч, 5 °C."]) for i in (1, 2)]
        client = Fake("Intermediate A: Synthesis\n\nReagent A was added.", "Reagent B.", "Reagent C.")
        ex = pb.build_examples(client, comps, [])
        self.assertIn("Intermediate A\n\nReagent A was added.", ex["intermediates"])


class Layout(unittest.TestCase):
    def doc_text(self, fn):
        d = Document()
        fn(d)
        f = Path(tempfile.mkdtemp()) / "x.docx"
        d.save(f)
        return [p.text for p in Document(f).paragraphs]

    def test_headings_unnumbered_and_deduped(self):
        def build(d):
            c = [1]
            pb.numbered_patent_body(d, "General Methods: LC-MS\n\nGeneral Methods: LC-MS\n\nThe instrument was calibrated daily.", c)
        t = self.doc_text(build)
        self.assertEqual(t[0], "General Methods: LC-MS")
        self.assertEqual(len([x for x in t if x == "General Methods: LC-MS"]), 1)
        self.assertTrue(t[1].startswith("[0001]"))

    def test_table_captions(self):
        act = {"legend": "A: up to 50 nM.", "header": ["Compound", "Assay IC50 category"], "rows": [["1", "A"]],
               "ctrl_rows": [["Ref", "3"]], "ctrl_header": ["Reference compound", "Assay IC50 (nM)"],
               "pk_rows": [["1", "PO"]], "pk_header": ["Compound", "Route"]}
        t = self.doc_text(lambda d: pb.add_activity_tables(d, act, [1]))
        caps = [x for x in t if x.startswith("Table ")]
        self.assertEqual([c.split(".")[0] for c in caps], ["Table 1", "Table 2", "Table 3"])
        self.assertFalse(any(x.strip().endswith("Pharmacokinetic parameters.") for x in t))

    def test_with_heading(self):
        self.assertEqual(pb.with_heading("Example 3: Synthesis of Compound 3", "Example 3: Synthesis of Compound 3\n\nText."),
                         "Example 3: Synthesis of Compound 3\n\nText.")
        self.assertEqual(pb.with_heading("Intermediate B", "Intermediate B: prep\n\nText."), "Intermediate B\n\nText.")
        self.assertEqual(pb.with_heading("Intermediate B", "Text only."), "Intermediate B\n\nText only.")


def markush_docx(lines):
    d = Document()
    d.add_paragraph("wherein:")
    for t in lines:
        d.add_paragraph(t)
    f = Path(tempfile.mkdtemp()) / "s.docx"
    d.save(f)
    return f


class Definitions(unittest.TestCase):
    RAW = ["X1 is C or N;", "each R1 is independently selected from: hydrogen; alkyl C1-2; heteroalkyl;",
           "each R2 is independently selected from: cyano *; hydroxy; alkoxy C1;"]

    def test_lines_clean_and_formatted(self):
        lines = pb.extract_markush_lines(markush_docx(self.RAW))
        self.assertEqual(lines[1], "each R1 is independently selected from hydrogen, C1-2 alkyl and heteroalkyl;")
        self.assertNotIn("*", " ".join(lines))
        self.assertNotIn("unsupported", " ".join(lines))
        self.assertEqual(pb.unsupported_definitions(markush_docx(self.RAW)), ["R2: cyano"])

    def test_deterministic_dependents_only_narrowing(self):
        ctx = pb.markush_context(markush_docx(self.RAW))
        self.assertEqual(ctx["dependents"], ["The compound of claim 1, wherein each R2 is independently selected from hydroxy and C1 alkoxy."])

    def test_validate_dependent(self):
        lines = pb.extract_markush_lines(markush_docx(self.RAW))
        ok = "The compound of claim 1, wherein each R1 is independently selected from hydrogen and C1-2 alkyl."
        self.assertIsNone(pb.validate_dependent_claim(ok, lines))
        for bad, why in (("The compound of claim 2, wherein R1 is hydrogen.", "claim 1"),
                         ("The compound of claim 1, wherein R9 is hydrogen.", "R9"),
                         ("The compound of claim 1, wherein R1 is nitro.", "nitro"),
                         ("The compound of claim 1, wherein R1 is hydrogen at 5 mg.", "единиц"),
                         ("The compound of claim 1, wherein the ring is aromatic.", "переменной")):
            self.assertIn(why, pb.validate_dependent_claim(bad, lines) or "", bad)

    def test_claims_numbering(self):
        cfg = cc.parse_config({"target": {"name": "kinase X", "short": "KX"}, "disease": {"name": "asthma", "detail": "driven by KX"}})
        txt = pb.assemble_claims(cfg, 5, ["The compound of claim 1, wherein R1 is hydrogen.", "The compound of claim 1, wherein R2 is hydroxy."])
        lines = txt.splitlines()
        self.assertEqual([l.split(".")[0] for l in lines], [str(i) for i in range(1, 9)])
        self.assertIn("Compounds 1 to 5", lines[3])
        self.assertIn("claim 7", lines[-1])  # зависимый от пункта о лечении


class LlmSections(unittest.TestCase):
    LINES = ["X1 is C or N;", "each R1 is independently selected from hydrogen, C1-2 alkyl and heteroalkyl;"]

    def run_llm(self, summary, detailed, claims):
        client = Fake("Background text.", summary, detailed, claims)
        notes = []
        cfg = cc.parse_config({"target": {"name": "kinase X", "short": "KX"}})
        comps = [pb.CompoundRecord(patent_id=i + 1) for i in range(3)]
        fb = pb.deterministic_sections([], comps, cfg, self.LINES)
        out = pb.generate_sections(client, {"n": 3}, fb, comps, notes, cfg, self.LINES)
        return out, notes, client

    def test_good_answers_accepted(self):
        out, notes, client = self.run_llm("The disclosure provides compounds of Formula (I).",
                                          "Part one.\n\nSecond paragraph.\n\n{{FORMULA}}\n\nX1 may be C or N. R1 may be hydrogen.",
                                          json.dumps(["The compound of claim 1, wherein each R1 is independently selected from hydrogen and C1-2 alkyl.",
                                                      "The compound of claim 1, wherein R1 is nitro."]))
        self.assertIn("{{FORMULA}}", out["DETAILED DESCRIPTION"])
        self.assertEqual(out["DETAILED DESCRIPTION"].count("{{FORMULA}}"), 1)
        self.assertIn("2. The compound of claim 1, wherein each R1", out["CLAIMS"])
        self.assertNotIn("nitro", out["CLAIMS"])  # отклонён проверкой
        self.assertIn("принято 1, отклонено 1", " ".join(n["message"] for n in notes))
        self.assertTrue(any("formula_definitions" in p for p in client.prompts))  # определения формулы переданы модели

    def test_unknown_variable_and_doses_rejected(self):
        out, notes, _ = self.run_llm("Compounds with R7 are provided.", "Dose is 50 mg daily.\n\nB.\n\nC.", "[]")
        msg = " ".join(n["message"] for n in notes)
        self.assertIn("R7", msg)
        self.assertIn("числовые значения с единицами", msg)
        self.assertNotIn("R7", out["SUMMARY"])
        self.assertNotIn("50 mg", out["DETAILED DESCRIPTION"])

    def test_marker_inserted_when_model_forgets(self):
        out, _, _ = self.run_llm("S.", "One.\n\nTwo.\n\nThree.", "[]")
        self.assertEqual(out["DETAILED DESCRIPTION"].count("{{FORMULA}}"), 1)
        self.assertTrue(out["DETAILED DESCRIPTION"].index("Two.") < out["DETAILED DESCRIPTION"].index("{{FORMULA}}") < out["DETAILED DESCRIPTION"].index("Three."))


if __name__ == "__main__":
    unittest.main()
