import copy
import os
import sys
import unittest
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import acc_common as C  # noqa: E402

GROW_RATIO = 40.0 / 55.0  # SPEC: 55 図形中 40 以上(テンプレごとの比率で検査)


def mult(role, density):
    body, other = C.DENSITY_MULT[density]
    return body if role in C.BODY_ROLES else other


def non_sg_xml(data):
    out = {}
    prs = C.prs_of(data)
    for si, slide in enumerate(prs.slides):
        for i, sh in enumerate(C.iter_shapes(slide.shapes)):
            if sh.shape_type == 6 or sh.name.startswith("sg:"):
                continue
            out[(si, i, sh.name)] = etree.tostring(sh._element)
    return out


def spacing(sh):
    ls = sh.text_frame.paragraphs[0].line_spacing
    return ls


class DensityTests(C.AccTestCase):
    def test_sizes(self):
        for tid in C.theme_ids():
            with self.subTest(template=tid):
                tmpl = C.prs_file(tid)
                orig = C.sg_sizes(tmpl)
                std_bytes = C.gen(tid, design={"density": "standard"})
                std = C.sg_sizes(C.prs_of(std_bytes))
                self.assertEqual(std, C.sg_sizes(C.prs_of(C.gen(tid))))
                comp_bytes = C.gen(tid, design={"density": "compact"})
                comp = C.sg_sizes(C.prs_of(comp_bytes))
                rel_bytes = C.gen(tid, design={"density": "relaxed"})
                rel = C.sg_sizes(C.prs_of(rel_bytes))
                self.assertEqual(set(orig), set(std))
                self.assertEqual(set(orig), set(comp))
                self.assertEqual(set(orig), set(rel))
                grown = 0
                for key, o in orig.items():
                    role = C.role_of(key[1])
                    self.assertIsNotNone(o, key)
                    hc = C.H(o * mult(role, "compact"))
                    hr = C.H(o * mult(role, "relaxed"))
                    floor = min(10, o)  # §9 E
                    if std[key] == o:  # 標準で縮小されていない図形は倍率どおり(下限 min(10, T))
                        self.assertEqual(comp[key], max(hc, floor), key)
                    else:
                        self.assertLessEqual(comp[key], max(hc, floor), key)
                    self.assertGreaterEqual(rel[key], std[key], key)
                    self.assertLessEqual(rel[key], hr, key)
                    if rel[key] > std[key]:
                        grown += 1
                self.assertGreaterEqual(grown / float(len(orig)), GROW_RATIO)
                # sg: 以外の図形は不変
                base = non_sg_xml(C.gen(tid))
                self.assertEqual(non_sg_xml(comp_bytes), base)
                self.assertEqual(non_sg_xml(rel_bytes), base)

    def test_line_spacing(self):
        for tid in C.theme_ids():
            with self.subTest(template=tid):
                tmpl = C.sg_shapes(C.prs_file(tid))
                std = C.sg_shapes(C.prs_of(C.gen(tid, design={"density": "standard"})))
                rel = C.sg_shapes(C.prs_of(C.gen(tid, design={"density": "relaxed"})))
                comp = C.sg_shapes(C.prs_of(C.gen(tid, design={"density": "compact"})))
                n = 0
                for key, sh in tmpl.items():
                    if C.role_of(key[1]) not in C.BODY_ROLES:
                        continue
                    n += 1
                    self.assertAlmostEqual(float(spacing(sh)), 1.05, places=3, msg=key)  # 同梱品の実測期待値
                    self.assertEqual(spacing(std[key]), spacing(sh), key)  # 元の行間を保持
                    self.assertAlmostEqual(float(spacing(rel[key])), 1.2, places=3, msg=key)
                    self.assertAlmostEqual(float(spacing(comp[key])), 1.0, places=3, msg=key)
                self.assertGreater(n, 0)

    def test_hard_limit_content_ordering_and_floor(self):
        mc = C.max_content()
        for tid in C.theme_ids():
            with self.subTest(template=tid):
                s = C.sg_sizes(C.prs_of(C.gen(tid, mc, design={"density": "standard"})))
                c = C.sg_sizes(C.prs_of(C.gen(tid, mc, design={"density": "compact"})))
                r = C.sg_sizes(C.prs_of(C.gen(tid, mc, design={"density": "relaxed"})))
                orig = C.sg_sizes(C.prs_file(tid))
                for key in s:
                    floor = min(10, orig[key])  # §9 E: min(10, T) 以上
                    self.assertLessEqual(c[key], s[key], key)
                    self.assertLessEqual(s[key], r[key], key)
                    self.assertGreaterEqual(c[key], floor, key)
                    self.assertGreaterEqual(s[key], floor, key)
                    self.assertGreaterEqual(r[key], floor, key)

    def test_compact_floor_on_small_template_sizes(self):
        import tempfile
        from pptx.util import Pt
        want = {11: (10, 10.5), 10: (10, 10), 9: (9, 9)}  # T -> (card_desc, card_title)
        for T, (w_desc, w_title) in want.items():
            with self.subTest(T=T), tempfile.TemporaryDirectory() as td:
                prs = C.prs_file("02_corporate_navy")
                for (si, name), sh in C.sg_shapes(prs).items():
                    if C.role_of(name) in ("card_desc", "card_title"):
                        for p in sh.text_frame.paragraphs:
                            for r in p.runs:
                                r.font.size = Pt(T)
                path = os.path.join(td, "02_corporate_navy.pptx")
                prs.save(path)
                content = C.sample()
                content["sections"][1]["slides"][0]["cards"] = [["あい", "うえ"] for _ in range(4)]
                sizes = C.sg_sizes(C.prs_of(C.gen(path, content, design={"density": "compact"})))
                got = {C.role_of(n): v for (si, n), v in sizes.items() if C.role_of(n) in ("card_desc", "card_title")}
                for (si, n), v in sizes.items():
                    role = C.role_of(n)
                    if role == "card_desc":
                        self.assertEqual(v, w_desc, n)
                    elif role == "card_title":
                        self.assertEqual(v, w_title, n)
                self.assertEqual(set(got), {"card_desc", "card_title"})
                self.assertEqual(max(C.H(T * 0.88), min(10, T)), w_desc)
                self.assertEqual(max(C.H(T * 0.94), min(10, T)), w_title)

    def test_warning_thresholds(self):
        from web_app import collect_warnings, validate_payload

        def content(density, desc=None, title_top=None):
            c = C.sample()
            c["design"] = {"density": density}
            if desc is not None:
                c["sections"][1]["slides"][0]["cards"][0][1] = desc
            if title_top is not None:
                c["title_top"] = title_top
            return c

        def card_warn(c):
            return [w for w in collect_warnings(c) if w["path"] == "sections.1.slides.0.cards.0.1"]

        w = card_warn(content("standard", "あ" * 17))
        self.assertEqual(len(w), 1)
        self.assertIn("15文字", w[0]["message"])
        self.assertEqual(card_warn(content("compact", "あ" * 17)), [])
        w = card_warn(content("compact", "あ" * 20))
        self.assertEqual(len(w), 1)
        self.assertIn("19文字", w[0]["message"])
        w = card_warn(content("relaxed", "あ" * 12))
        self.assertEqual(len(w), 1)
        self.assertIn("11文字", w[0]["message"])
        for d in C_DENS:
            with self.subTest(density=d):
                with self.assertRaises(ValueError):
                    validate_payload(content(d, title_top="あ" * 7))


C_DENS = ("relaxed", "standard", "compact")

if __name__ == "__main__":
    unittest.main()
