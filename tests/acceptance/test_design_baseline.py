import json
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import acc_common as C  # noqa: E402


def load_golden():
    if not os.path.isfile(C.GOLDEN):
        raise AssertionError("golden が無い(make_golden.py で生成が必要): " + C.GOLDEN)
    with open(C.GOLDEN, encoding="utf-8") as f:
        return json.load(f)


ALL_DEFAULT = {"variant": "default", "accent": None, "density": "standard", "animation": "none"}


class BaselineTests(C.AccTestCase):
    def test_default_parts_identical(self):
        g = load_golden()
        self.assertTrue(g.get("tree_hash"), "golden に TREE_HASH が無い")
        for tid in C.theme_ids():
            self.assertIn(tid, g["generated"], "golden に %s が無い(再生成が必要)" % tid)
            want = g["generated"][tid]
            for label, kw in (("none", {}), ("empty", {"design": {}}), ("explicit", {"design": dict(ALL_DEFAULT)})):
                with self.subTest(template=tid, design=label):
                    self.assertEqual(C.parts(C.gen(tid, **kw)), want)

    def test_default_via_content_design_key(self):
        g = load_golden()
        for tid in C.theme_ids():
            content = C.sample()
            content["design"] = {}
            with self.subTest(template=tid):
                self.assertEqual(C.parts(C.gen(tid, content)), g["generated"][tid])

    def test_prepare_template_none_matches_bundled(self):
        import design
        for tid in C.theme_ids():
            with self.subTest(template=tid):
                prs, adjusted = design.prepare_template(C.tpath(tid), None)
                self.assertEqual(adjusted, {})
                self.assertEqual(C.parts(C.prs_bytes(prs)), C.parts(C.tpath(tid)))

    def test_build_theme_matches_bundled_and_golden(self):
        import build_templates
        g = load_golden()
        for th in build_templates.THEMES:
            tid = th["id"]
            with self.subTest(template=tid):
                got = C.parts(C.prs_bytes(build_templates.build_theme(th)))
                self.assertEqual(got, C.parts(C.tpath(tid)))
                self.assertIn(tid, g["build_theme"])
                self.assertEqual(got, g["build_theme"][tid])


if __name__ == "__main__":
    unittest.main()
