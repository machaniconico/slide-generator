"""End-to-end checks for every editable template deck in templates/catalog.json.

Run: python -m unittest discover -s tests -v
"""

import contextlib
import copy
import io
import json
from pathlib import Path
import tempfile
import unittest

from pptx import Presentation

from generate_from_template import generate_presentation, list_templates, pick_template


ROOT = Path(__file__).resolve().parents[1]
# 件数と ID は catalog.json から導く(テンプレートを増減しても固定値を直さずに済む)。
IDS = tuple(e["id"] for e in json.loads((ROOT / "templates" / "catalog.json").read_text(encoding="utf-8")))


def texts(deck):
    return [shape.text for slide in deck.slides for shape in slide.shapes
            if shape.has_text_frame and shape.text]


def content_values(value):
    if isinstance(value, dict):
        for key, item in value.items():
            if key not in ("type", "style", "color"):
                yield from content_values(item)
    elif isinstance(value, (list, tuple)):
        for item in value:
            yield from content_values(item)
    elif isinstance(value, str):
        yield value


def maximum_content():
    """Exercise schema maxima and the documented card/stat/timeline lengths."""
    data = json.loads((ROOT / "content.json").read_text(encoding="utf-8"))
    data.update(title_top="構" * 6, title_mid="想" * 8, title_bottom="案" * 8,
                subtitle="副" * 30, closing_quote="結" * 30)
    for section in data["sections"]:
        section["name"] = "章" * 10
        for slide in section["slides"]:
            for key, length in {"title_top": 4, "title_bottom": 8, "subtitle": 15,
                                "detail": 50, "body": 40, "title": 15}.items():
                if key in slide:
                    slide[key] = "説" * length
            if "cards" in slide:
                slide["cards"] = [["項" * 6, "文" * 15] for _ in range(4)]
            if "stats" in slide:
                slide["stats"] = [["9999%", "数" * 10] for _ in range(3)]
            if "timeline" in slide:
                slide["timeline"] = [["2026", "計" * 8, "画" * 12] for _ in range(3)]
    return data


class TemplateTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.content = json.loads((ROOT / "content.json").read_text(encoding="utf-8"))

    def generate(self, template_id, data=None, **kwargs):
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "result.pptx"
            with contextlib.redirect_stdout(io.StringIO()):
                result = generate_presentation(
                    str(ROOT / "templates" / f"{template_id}.pptx"),
                    copy.deepcopy(self.content if data is None else data),
                    str(output), **kwargs)
            self.assertEqual(Path(result), output)
            return Presentation(output)

    def test_catalog_matches_builder_themes(self):
        from build_templates import THEMES, THEME_EN
        self.assertEqual(IDS, tuple(t["id"] for t in THEMES))
        self.assertTrue({"21_swiss_bauhaus_3d", "22_obsidian_fintech_3d",
                         "23_terracotta_monolith_3d", "24_botanical_crystal_3d",
                         "25_cyber_lattice_3d"}.issubset(IDS))
        self.assertEqual(set(IDS), set(THEME_EN))
        self.assertEqual(len(IDS), len(set(IDS)))
        self.assertEqual(len(IDS), len(THEMES))
        for template_id in IDS:
            with self.subTest(template=template_id):
                self.assertTrue((ROOT / "templates" / f"{template_id}.pptx").is_file())
                self.assertTrue((ROOT / "templates" / "previews" / f"{template_id}.png").is_file())
                self.assertTrue((ROOT / "web" / "static" / "previews" / f"{template_id}.png").is_file())

    def test_all_templates_are_selectable(self):
        available = list_templates()
        for template_id in IDS:
            with self.subTest(template=template_id):
                filename = f"{template_id}.pptx"
                self.assertIn(filename, available)
                self.assertEqual(Path(pick_template(filename)).name, filename)
                self.assertEqual(Path(pick_template(template_id)).name, filename)
        self.assertNotIn("One Page Business Case Report.pptx", available)

    def test_every_content_value_reaches_each_generated_deck(self):
        for template_id in IDS:
            with self.subTest(template=template_id):
                deck = self.generate(template_id)
                self.assertEqual(len(deck.slides), 10)
                self.assertAlmostEqual(deck.slide_width / deck.slide_height, 16 / 9, places=4)
                self.assertTrue(set(content_values(self.content)).issubset(set(texts(deck))))
                for slide in deck.slides:
                    for shape in slide.shapes:
                        self.assertGreaterEqual(shape.left, 0)
                        self.assertGreaterEqual(shape.top, 0)
                        self.assertLessEqual(shape.left + shape.width, deck.slide_width + 10)
                        self.assertLessEqual(shape.top + shape.height, deck.slide_height + 10)

    def test_native_defaults_keep_design_after_styled_generation(self):
        self.generate(IDS[0], style_name="ボールド", color_name="ボルドー")
        for template_id in IDS:
            with self.subTest(template=template_id):
                original = Presentation(ROOT / "templates" / f"{template_id}.pptx")
                generated = self.generate(template_id)
                for before, after in zip(original.slides, generated.slides):
                    self.assertEqual(len(before.shapes), len(after.shapes))
                    for old, new in zip(before.shapes, after.shapes):
                        self.assertEqual((old.left, old.top, old.width, old.height),
                                         (new.left, new.top, new.width, new.height))
                        if old.has_text_frame and old.text and old.text_frame.paragraphs[0].runs:
                            a = old.text_frame.paragraphs[0].runs[0].font
                            b = new.text_frame.paragraphs[0].runs[0].font
                            self.assertEqual(a.name, b.name)
                            self.assertEqual(a.color.rgb, b.color.rgb)

    def test_schema_maximum_strings_are_preserved_and_readable(self):
        data = maximum_content()
        for template_id in IDS:
            with self.subTest(template=template_id):
                deck = self.generate(template_id, data)
                self.assertTrue(set(content_values(data)).issubset(set(texts(deck))))
                for slide in deck.slides:
                    for shape in slide.shapes:
                        if shape.has_text_frame and shape.name.startswith("sg:"):
                            for paragraph in shape.text_frame.paragraphs:
                                for run in paragraph.runs:
                                    self.assertGreaterEqual(run.font.size.pt, 14,
                                                            f"{template_id}: {shape.name}")

    def test_bad_content_fails_without_leaving_stale_template_text(self):
        cases = []
        missing = copy.deepcopy(self.content)
        del missing["subtitle"]
        cases.append(missing)
        extra_card = copy.deepcopy(self.content)
        extra_card["sections"][1]["slides"][0]["cards"].append(["追加", "説明"])
        cases.append(extra_card)
        bad_type = copy.deepcopy(self.content)
        bad_type["sections"][0]["slides"][0]["type"] = "timeline"
        cases.append(bad_type)
        numeric = copy.deepcopy(self.content)
        numeric["sections"][1]["slides"][1]["stats"][0][0] = 120
        cases.append(numeric)
        for index, content in enumerate(cases):
            with self.subTest(case=index), self.assertRaises(ValueError):
                self.generate(IDS[0], content)

    # Canva 由来の第三者テンプレートは販売物から外す。ファイルが無い環境では一覧に出ないことを検証する
    def test_legacy_seo_generation_still_works(self):
        legacy = "Bold Isometric SEO Strategy Marketing Presentation.pptx"
        if not (ROOT / "templates" / legacy).exists():
            self.assertNotIn(legacy, list_templates())
            with self.assertRaises(FileNotFoundError):
                pick_template(legacy)
            return
        deck = self.generate("Bold Isometric SEO Strategy Marketing Presentation",
                             style_name="シンプル", color_name="ネイビー")
        self.assertEqual(len(deck.slides), 10)
        self.assertIn(self.content["closing_quote"], texts(deck))

    def test_unknown_native_style_does_not_randomize(self):
        for kwargs in ({"style_name": "存在しない書体"}, {"color_name": "存在しない配色"}):
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                self.generate(IDS[0], **kwargs)

    def test_editable_templates_keep_fixed_text_boxes(self):
        from pptx.enum.text import MSO_AUTO_SIZE
        for template_id in IDS:
            deck = Presentation(ROOT / "templates" / f"{template_id}.pptx")
            for slide in deck.slides:
                for shape in slide.shapes:
                    if shape.has_text_frame and shape.name.startswith("sg:"):
                        self.assertEqual(shape.text_frame.auto_size, MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE)


if __name__ == "__main__":
    unittest.main()
