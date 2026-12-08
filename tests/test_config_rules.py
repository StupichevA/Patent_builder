"""Определения и диапазоны заместителей из case_config.json: проверка ввода и применение (RDKit подменяется заглушкой)."""
import sys
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tests"))
import test_markush_labels  # noqa: F401,E402  (подменяет rdkit заглушкой)
import case_config as cc  # noqa: E402
import markush_builder as mb  # noqa: E402
import patent_builder as pb  # noqa: E402

FAKE = {"*C": ("alkyl", 1), "*CC": ("alkyl", 2), "*F": ("halo", None), "*Cl": ("halo", None), "*C1CC1": ("cycloalkyl", 3)}


def cfg(**kw):
    return cc.parse_config({"title": "x", **kw})


class Parse(unittest.TestCase):
    def test_defaults_untouched(self):
        c = cfg()
        self.assertEqual(c.markush_rules, {})
        self.assertIsNone(c.markush_extensions)
        self.assertEqual(c.term_overrides, {})

    def test_valid_rules(self):
        c = cfg(markush={"rules": {"alkyl": {"text": "optionally substituted C1-8 alkyl", "min": 1, "max": 8},
                                   "cycloalkyl": "optionally substituted C3-8 cycloalkyl"},
                         "extensions": ["halo"], "class_sizes": {"alkyl": 20}})
        self.assertEqual(c.markush_rules["alkyl"], ("optionally substituted C1-8 alkyl", 1, 8))
        self.assertEqual(c.markush_rules["cycloalkyl"], ("optionally substituted C3-8 cycloalkyl", None, None))
        self.assertEqual(c.markush_extensions, ["halo"])
        self.assertEqual(c.class_sizes["alkyl"], 20)
        self.assertTrue(c.to_dict()["custom_markush"])

    def test_empty_extensions_means_none(self):
        self.assertEqual(cfg(markush={"extensions": []}).markush_extensions, [])

    def test_invalid_inputs(self):
        bad = [
            {"markush": {"rules": {"foo": "x alkyl"}}},                                           # неизвестный класс
            {"markush": {"rules": {"alkyl": {"text": "optionally substituted alkane"}}}},        # нет слова класса
            {"markush": {"rules": {"alkyl": {"text": "C1-8 alkyl", "min": 1}}}},                  # только min
            {"markush": {"rules": {"alkyl": {"text": "C1-6 alkyl", "min": 1, "max": 8}}}},        # диапазон не в тексте
            {"markush": {"rules": {"aryl": {"text": "phenyl", "min": 1, "max": 2}}}},             # диапазон не для aryl
            {"markush": {"rules": {"alkyl": {"text": "a\nC1-6 alkyl"}}}},                         # перенос строки
            {"markush": {"extensions": ["zzz"]}},
            {"markush": {"class_sizes": {"alkyl": 0}}},
            {"term_definitions": {"alkyl": "alkyl is a chain."}},                                 # не по форме
            {"term_definitions": {"zzz": 'The term "zzz" refers to x.'}},
            {"term_definitions": {"cycloalkyl": 'The term "alkyl" refers to x.'}},                # не тот термин
        ]
        for b in bad:
            with self.assertRaises(ValueError, msg=str(b)):
                cfg(**b)


class Apply(unittest.TestCase):
    STATS = {"*C": {1, 2}, "*CC": {3}, "*C1CC1": {4}, "*F": {1}}

    def defs(self, level, **kw):
        with mock.patch.object(mb, "classify", lambda smi: FAKE[smi]):
            return mb.build_defs(self.STATS, level, 2, **kw)

    def texts(self, level, **kw):
        return [d.text for d in self.defs(level, **kw)]

    def test_broad_default_and_custom(self):
        self.assertIn("optionally substituted C1-6 alkyl", self.texts("broad"))
        rules = cfg(markush={"rules": {"alkyl": {"text": "optionally substituted C1-8 alkyl", "min": 1, "max": 8},
                                       "cycloalkyl": "optionally substituted C3-8 cycloalkyl"}}).markush_rules
        t = self.texts("broad", rules=rules)
        self.assertIn("optionally substituted C1-8 alkyl", t)
        self.assertIn("optionally substituted C3-8 cycloalkyl", t)
        self.assertNotIn("optionally substituted C1-6 alkyl", t)
        d = [x for x in self.defs("broad", rules=rules) if x.cls == "alkyl"][0]
        self.assertEqual((d.nmin, d.nmax), (1, 8))

    def test_extensions(self):
        d0 = self.defs("broad")
        self.assertTrue(any(not d.supported for d in d0))
        d1 = self.defs("broad", extensions=[])
        self.assertTrue(all(d.supported for d in d1))
        d2 = self.defs("broad", extensions=["cyano"])
        self.assertEqual([d.cls for d in d2 if not d.supported], ["cyano"])

    def test_narrow_and_medium_not_affected(self):
        rules = {"alkyl": ("optionally substituted C1-9 alkyl", 1, 9)}
        self.assertEqual(self.texts("narrow"), self.texts("narrow", rules=rules))
        self.assertEqual(self.texts("medium"), self.texts("medium", rules=rules))


class Terms(unittest.TestCase):
    LINES = ["R1 is selected from halo and optionally substituted C3-6 cycloalkyl;"]

    def test_default(self):
        d = pb.term_definitions(self.LINES)
        self.assertTrue(any('"cycloalkyl"' in x and "monocyclic carbocyclic" in x for x in d))

    def test_override_replaces_only_that_term(self):
        c = cfg(term_definitions={"cycloalkyl": 'The term "cycloalkyl" refers to a saturated mono- or bicyclic carbocyclic group.'})
        d = pb.term_definitions(self.LINES, c.term_overrides)
        self.assertTrue(any("mono- or bicyclic" in x for x in d))
        self.assertEqual(len(d), len(pb.term_definitions(self.LINES)))
        self.assertTrue(any('"halo"' in x for x in d))


if __name__ == "__main__":
    unittest.main()
