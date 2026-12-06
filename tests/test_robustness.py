"""Тесты устойчивости и свойств (не примеры из одного кейса, а правила, которые должны выполняться всегда):
  * мусорные и повреждённые входные файлы дают понятную ошибку 4xx, а не падение 500;
  * сборка детерминирована: два запуска на одних данных дают одинаковый текст;
  * границы категорий активности: монотонность, разбиение без дыр, значение на пороге попадает в нижнюю категорию;
  * внутренние коды: после замены не остаётся ни одного кода, замена идемпотентна и не зависит от префикса;
  * общие промежуточные продукты не зависят от порядка соединений;
  * формула изобретения для любого N корректна и не содержит чужой мишени."""
import io
import json
import random
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "webapp"))
sys.path.insert(0, str(ROOT))

import activity_results as ar  # noqa: E402
import case_config as cc  # noqa: E402
import patent_builder as pb  # noqa: E402
import project_inputs as pi  # noqa: E402
sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_webapp import SDF, FakeBD, FakeMB, web  # noqa: E402


class WebRobustness(unittest.TestCase):
    def setUp(self):
        self._chem = web.chem
        web.chem = lambda: (FakeMB, FakeBD)
        self.client = web.app.test_client()

    def tearDown(self):
        web.chem = self._chem

    def post(self, files):
        return self.client.post("/api/analyze", data={"files": [(io.BytesIO(b), n) for n, b in files]}, content_type="multipart/form-data")

    def assert_clean(self, r):
        self.assertLess(r.status_code, 500, r.get_data(as_text=True)[:300])
        if r.status_code >= 400:
            self.assertIn("error", r.get_json())  # понятное сообщение, а не HTML-страница ошибки

    def test_no_files(self):
        r = self.client.post("/api/analyze", data={}, content_type="multipart/form-data")
        self.assert_clean(r)

    def test_empty_and_garbage_files(self):
        for name, blob in (("a.sdf", b""), ("a.sdf", b"\x00\xff" * 100), ("a.docx", b"not a docx"), ("a.xlsx", b"PK\x03\x04garbage"),
                           ("a.csv", b""), ("case_config.json", b"{not json")):
            with self.subTest(name=name, blob=blob[:10]):
                self.assert_clean(self.post([("mols.sdf", SDF.encode()), (name, blob)] if name != "a.sdf" else [(name, blob)]))

    def test_one_molecule_only(self):
        one = SDF.split("$$$$")[0] + "$$$$\n"
        self.assert_clean(self.post([("one.sdf", one.encode())]))

    def test_bad_config_values(self):
        for cfg in ({"ic50_categories": {"A": 100, "B": 10, "C": 1}}, {"herg_intervals_uM": [20, 10]}, ["list"], {"ic50_categories": {"A": "x"}}):
            with self.subTest(cfg=cfg):
                r = self.post([("mols.sdf", SDF.encode()), ("case_config.json", json.dumps(cfg).encode())])
                self.assertEqual(r.status_code, 400)
                self.assertIn("case_config.json", r.get_json()["error"])

    def test_unknown_extensions_and_cyrillic_names(self):
        r = self.post([("Структуры_ISM.sdf", SDF.encode()), ("файл.exe", b"MZ"), ("заметки.txt", "Текст".encode())])
        self.assertEqual(r.status_code, 200, r.get_data(as_text=True)[:300])

    def test_build_with_bad_token(self):
        r = self.client.post("/api/build", data=json.dumps({"token": "nope", "selection": {}}), content_type="application/json")
        self.assertLess(r.status_code, 500)

    def test_determinism(self):
        texts = []
        for _ in range(2):
            j = self.post([("mols.sdf", SDF.encode())]).get_json()
            sel = {"variable_atoms": {}, "positions": {"R1": [{"text": "hydrogen", "supported": True, "examples": [1]}]},
                   "metrics": {"coverage": 1, "definitions": 1, "supported_share": 1, "breadth_log10": 0},
                   "risk": {"score": 5, "band": "Низкий"}, "compound_status": {}}
            out = self.client.post("/api/build", data=json.dumps({"token": j["token"], "selection": sel}), content_type="application/json").get_json()
            from docx import Document
            doc = Document(str(web.WORK / j["token"] / "out" / "patent_draft.docx"))
            texts.append([p.text for p in doc.paragraphs])
            self.assertEqual(out["sections"].keys(), set(pb.SECTION_TITLES) | set() or out["sections"].keys())
        self.assertEqual(texts[0], texts[1])


class ActivityProperties(unittest.TestCase):
    ORDER = {"A": 1, "B": 2, "C": 3}

    def test_thresholds_random_configs(self):
        rnd = random.Random(7)
        for _ in range(200):
            a = rnd.uniform(1, 100)
            b = a + rnd.uniform(1, 2000)
            c = b + rnd.uniform(1, 20000)
            cfg = cc.parse_config({"ic50_categories": {"A": a, "B": b, "C": c}})
            self.assertEqual(ar.bin_ic50(a, cfg)[0], "A")     # порог включается в нижнюю категорию
            self.assertEqual(ar.bin_ic50(b, cfg)[0], "B")
            self.assertEqual(ar.bin_ic50(c, cfg)[0], "C")
            self.assertEqual(ar.bin_ic50(a + 1e-6, cfg)[0], "B")
            self.assertEqual(ar.bin_ic50(c + 1e-6, cfg)[0], ar.DASH)
            self.assertEqual(ar.bin_ic50(0, cfg)[0], ar.DASH)
            self.assertEqual(ar.bin_ic50(-5, cfg)[0], ar.DASH)

    def test_monotonic_and_total(self):
        cfg = cc.default_config()
        prev = 0
        for x in [0.001 * 1.05 ** i for i in range(400)]:
            cat = ar.bin_ic50(x, cfg)[0]
            if cat != ar.DASH:
                self.assertGreaterEqual(self.ORDER[cat], prev)
                prev = self.ORDER[cat]

    def test_herg_partition(self):
        cfg = cc.parse_config({"herg_intervals_uM": [5, 30]})
        for x, want in ((0.1, "<5"), (4.99, "<5"), (5, "5–30"), (30, "5–30"), (30.01, ">30")):
            self.assertEqual(ar.bin_herg(x, cfg)[0], want)

    def test_never_returns_raw_value(self):
        rnd = random.Random(3)
        for _ in range(300):
            x = round(rnd.uniform(0.01, 50000), 3)
            cat = ar.bin_ic50(x)[0]
            self.assertIn(cat, ("A", "B", "C", ar.DASH))
            self.assertNotIn(str(x), cat)

    def test_ambiguous_operators(self):
        for raw in ("<100", ">5", "≥1000", "~"):
            cat, why = ar.bin_ic50(raw)
            if cat == ar.DASH and raw != "~":
                self.assertTrue(why)  # причина должна быть показана пользователю


class CodeScrubProperties(unittest.TestCase):
    def test_random_texts(self):
        rnd = random.Random(11)
        codes = {f"ISM{n:04d}": i for i, n in enumerate(rnd.sample(range(1, 9999), 30), 1)}
        for _ in range(100):
            words = [rnd.choice(list(codes) + ["Compound", "mass", "LC-MS2020", "ISM9999", "of", "12.5"]) for _ in range(20)]
            text = " ".join(words)
            once = pi.scrub_codes(text, codes)
            self.assertEqual(pi.find_leaks(once, codes), [])
            self.assertEqual(pi.scrub_codes(once, codes), once)  # идемпотентность

    def test_prefix_independent(self):
        a = {"ISM0001": 1, "ISM0002": 2}
        b = {"XYZ0001": 1, "XYZ0002": 2}
        self.assertEqual(pi.scrub_codes("ISM0001 and ISM0002", a), pi.scrub_codes("XYZ0001 and XYZ0002", b))

    def test_instrument_names_untouched(self):
        self.assertIn("LC-MS2020", pi.scrub_codes("Shimadzu LC-MS2020 for ISM0001", {"ISM0001": 1}))


class IntermediateProperties(unittest.TestCase):
    def _comps(self, order):
        shared = ["Добавили 1.0 г реагента A, 2.5 мл ТГФ, 3 ч при 25 °C, выход 78%.", "Промыли 5 мл воды, 10 мл EtOAc, 20 г Na2SO4, 40 °C, 2 ч."]
        out = []
        for i in order:
            out.append(pb.CompoundRecord(patent_id=i, synthesis=shared + [f"Финальная стадия {i}: {i}.3 г, {i}.7 мл, 4 ч."]))
        return out

    def test_order_independent(self):
        blocks1, per1 = pb.split_common_intermediates(self._comps([1, 2, 3]))
        blocks2, per2 = pb.split_common_intermediates(self._comps([3, 1, 2]))
        self.assertEqual(len(blocks1), len(blocks2))
        self.assertEqual({k: len(v) for k, v in per1.items()}, {k: len(v) for k, v in per2.items()})

    def test_no_sharing_for_single_compound(self):
        blocks, per = pb.split_common_intermediates(self._comps([1]))
        self.assertEqual(blocks, [])


class ClaimsProperties(unittest.TestCase):
    def test_any_n(self):
        cfg = cc.parse_config({"target": {"name": "kinase X", "short": "KX"}, "disease": {"name": "asthma", "detail": "driven by KX"}})
        for n in (1, 2, 7, 32, 150):
            sec = pb.deterministic_sections([], [pb.CompoundRecord(patent_id=i + 1) for i in range(n)], cfg)
            claims = sec["CLAIMS"].splitlines()
            self.assertEqual([c.split(".")[0] for c in claims], [str(i) for i in range(1, len(claims) + 1)])
            self.assertIn(f"Compounds 1 to {n}", claims[1])
            for k, c in enumerate(claims, 1):
                for ref in __import__("re").findall(r"claim (\d+)", c):
                    self.assertLess(int(ref), k)
            self.assertNotIn("USP1", " ".join(sec.values()))


if __name__ == "__main__":
    unittest.main()
