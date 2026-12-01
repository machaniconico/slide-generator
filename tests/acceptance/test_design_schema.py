import json
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import acc_common as C  # noqa: E402

EXPECTED_DEFAULT = {"variant": "default", "accent": None, "density": "standard", "animation": "none"}

BAD = [
    ([], "design"),
    ({"variant": "alt9"}, "design.variant"),
    ({"density": "dense"}, "design.density"),
    ({"animation": 1}, "design.animation"),
    ({"foo": 1}, "design"),
    ({"accent": "red"}, "design.accent"),
    ({"accent": "#12345"}, "design.accent"),
    ({"accent": "#1234567"}, "design.accent"),
    ({"accent": "1B4E96"}, "design.accent"),
    ({"accent": "#1B4E9G"}, "design.accent"),
    ({"accent": "#1B4E96\n"}, "design.accent"),
    ({"accent": "#１２３４５６"}, "design.accent"),
    ({"accent": 123}, "design.accent"),
    ({"accent": True}, "design.accent"),
]


class DesignSchemaTests(C.AccTestCase):
    def test_normalize_defaults(self):
        import design
        self.assertEqual(design.DEFAULT_DESIGN, EXPECTED_DEFAULT)
        for given in (None, {}, {"accent": None}):
            with self.subTest(given=given):
                self.assertEqual(design.normalize_design(given), design.DEFAULT_DESIGN)
        out = design.normalize_design({"accent": "#1b4e96"})
        self.assertEqual(out["accent"], "#1B4E96")
        self.assertEqual({k: v for k, v in out.items() if k != "accent"},
                         {k: v for k, v in EXPECTED_DEFAULT.items() if k != "accent"})

    def test_schema_enums_match_constants(self):
        import design
        with open(os.path.join(C.ROOT, "content_schema.json"), encoding="utf-8") as f:
            schema = json.load(f)
        self.assertIn("design", schema["properties"])
        self.assertNotIn("design", schema.get("required", []))
        d = schema["properties"]["design"]
        self.assertIs(d.get("additionalProperties"), False)
        self.assertEqual(set(d["properties"]["variant"]["enum"]), set(design.VARIANT_IDS))
        self.assertEqual(set(d["properties"]["density"]["enum"]), set(design.DENSITIES))
        self.assertEqual(set(d["properties"]["animation"]["enum"]), set(design.ANIMATIONS))

    def test_schema_accent_pattern_and_length(self):
        import re
        with open(os.path.join(C.ROOT, "content_schema.json"), encoding="utf-8") as f:
            acc = json.load(f)["properties"]["design"]["properties"]["accent"]
        self.assertEqual(acc["maxLength"], 7)
        self.assertEqual(acc.get("minLength"), 7)

        def ok(sv):
            return (re.search(acc["pattern"], sv) is not None
                    and acc.get("minLength", 0) <= len(sv) <= acc["maxLength"])
        for bad in ("red", "#12345", "#1234567", "1B4E96", "#1B4E9G", "#1B4E96\n", "#１２３４５６"):
            with self.subTest(accent=bad):
                self.assertFalse(ok(bad))
        self.assertTrue(ok("#1b4e96"))

    def test_normalize_rejects_invalid(self):
        import design
        from native_templates import validate_content
        for bad, path in BAD:
            with self.subTest(design=bad):
                with self.assertRaises(ValueError) as cm:
                    design.normalize_design(bad)
                self.assertEqual(cm.exception.details[0]["path"], path)
                content = C.sample()
                content["design"] = bad
                with self.assertRaises(ValueError):
                    validate_content(content)

    def test_null_design_is_same_as_omitted(self):
        import design
        from native_templates import validate_content
        content = C.sample()
        content["design"] = None
        validate_content(content)
        self.assertEqual(design.normalize_design(content["design"]), design.DEFAULT_DESIGN)


if __name__ == "__main__":
    unittest.main()
