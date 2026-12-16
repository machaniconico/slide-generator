"""発表者ノート(content.notes)の検証・/api/validate・/api/generate・PPTX の「ノート」欄。"""
import copy
import io
import json
import os
import tempfile
import unittest

from pptx import Presentation

import generate_from_template as gft
import web_app
from build_templates import SAMPLE
from native_templates import validate_content

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATE_ID = "01_minimal_white"


def _with_notes(notes):
    content = copy.deepcopy(SAMPLE)
    content["notes"] = notes
    return content


def _template_notes():
    index = web_app._catalog_index()
    prs = Presentation(web_app._safe_template_path(index[TEMPLATE_ID]["file"]))
    return [s.notes_slide.notes_text_frame.text if s.has_notes_slide else None for s in prs.slides]


def _deck_notes(blob):
    prs = Presentation(io.BytesIO(blob))
    return [s.notes_slide.notes_text_frame.text if s.has_notes_slide else None for s in prs.slides]


class SchemaTests(unittest.TestCase):
    def test_notes_is_optional_and_bounded(self):
        with open(os.path.join(ROOT, "content_schema.json"), encoding="utf-8") as f:
            schema = json.load(f)
        notes = schema["properties"]["notes"]
        self.assertNotIn("notes", schema["required"])
        self.assertEqual(["array", "null"], notes["type"])
        self.assertEqual(10, notes["maxItems"])
        self.assertEqual({"type": "string", "maxLength": 2000}, notes["items"])

    def test_validate_content_accepts_omitted_null_short_and_full(self):
        validate_content(copy.deepcopy(SAMPLE))
        for notes in (None, [], [""], ["a"] * 10, ["あ" * 2000]):
            with self.subTest(notes=str(notes)[:20]):
                validate_content(_with_notes(notes))

    def test_validate_content_rejects_bad_notes_in_japanese(self):
        bad = ["str", 5, {"0": "a"}, True, [123], [None], [True], [{}], [["a"]], ["a"] * 11, ["a" * 2001]]
        for notes in bad:
            with self.subTest(notes=str(notes)[:30]):
                with self.assertRaisesRegex(ValueError, "発表者ノート"):
                    validate_content(_with_notes(notes))


class LegacyPathTests(unittest.TestCase):
    def test_legacy_template_path_keeps_notes(self):
        # 従来 SEO テンプレートは販売物に無いので、legacy 経路に入る 17 枚の白紙デッキで代用する
        notes = ["表紙のメモ\n2行目 🎉", ""] + ["メモ%d" % i for i in range(3, 11)]
        with tempfile.TemporaryDirectory() as tmp:
            source = Presentation()
            for _ in range(17):
                source.slides.add_slide(source.slide_layouts[6])
            template = os.path.join(tmp, "legacy.pptx")
            source.save(template)
            self.assertFalse(gft._is_native_file(template))
            out = gft.generate_presentation(template, _with_notes(notes), os.path.join(tmp, "out.pptx"))
            with open(out, "rb") as f:
                got = _deck_notes(f.read())
        self.assertEqual([note or None for note in notes], got)

    def test_legacy_template_path_rejects_invalid_notes(self):
        # generate_presentation() を直に呼んでも、native と同じ検証で不正な notes を弾く(PPTX は書かない)
        bad = (["🎉" * 2001], [123], ["x"] * 11)
        with tempfile.TemporaryDirectory() as tmp:
            source = Presentation()
            for _ in range(17):
                source.slides.add_slide(source.slide_layouts[6])
            template = os.path.join(tmp, "legacy.pptx")
            source.save(template)
            self.assertFalse(gft._is_native_file(template))
            for notes in bad:
                with self.subTest(notes=str(notes)[:30]):
                    out = os.path.join(tmp, "bad.pptx")
                    with self.assertRaisesRegex(ValueError, "発表者ノート"):
                        gft.generate_presentation(template, _with_notes(notes), out)
                    self.assertFalse(os.path.exists(out))


class ApiTests(unittest.TestCase):
    def setUp(self):
        self.client = web_app.app.test_client()

    def _validate(self, content):
        return self.client.post("/api/validate", json={"content": content})

    def _generate(self, content):
        return self.client.post("/api/generate", json={"template_id": TEMPLATE_ID, "content": content})

    def test_valid_notes_reach_the_pptx_including_multiline_japanese(self):
        notes = ["冒頭のあいさつ。\n2行目：自己紹介\n\n4行目", "", "  \n\t ", "短い\tメモ <b>&amp;</b>"]
        notes += [""] * 5 + ["最後のお礼 🎉"]
        self.assertEqual(200, self._validate(_with_notes(notes)).status_code)
        res = self._generate(_with_notes(notes))
        self.assertEqual(200, res.status_code, res.data[:300])
        got, original = _deck_notes(res.data), _template_notes()
        self.assertEqual(10, len(got))
        for i, note in enumerate(notes):
            with self.subTest(slide=i + 1):
                # 空白だけの要素はテンプレートのノートを変えない
                self.assertEqual(note if note.strip() else original[i], got[i])

    def test_short_array_only_touches_leading_slides(self):
        res = self._generate(_with_notes(["1枚目だけ"]))
        self.assertEqual(200, res.status_code)
        self.assertEqual(["1枚目だけ"] + _template_notes()[1:], _deck_notes(res.data))

    def test_omitted_null_and_blank_notes_keep_the_previous_output(self):
        original = _template_notes()
        for content in (copy.deepcopy(SAMPLE), _with_notes(None), _with_notes([]), _with_notes([""] * 10)):
            with self.subTest(notes=content.get("notes", "omitted")):
                self.assertEqual(200, self._validate(content).status_code)
                res = self._generate(content)
                self.assertEqual(200, res.status_code)
                self.assertEqual(original, _deck_notes(res.data))

    def test_control_characters_and_carriage_returns_are_cleaned(self):
        res = self._generate(_with_notes(["a\x00b\x01c\r\nd\re￿g\ud800h"]))
        self.assertEqual(200, res.status_code, res.data[:300])
        self.assertEqual("abc\nd\negh", _deck_notes(res.data)[0])

    def test_invalid_notes_are_400_on_both_endpoints(self):
        cases = {"str": "str", "int": [123], "null item": [None], "bool item": [False], "dict item": [{}],
                 "list item": [["a"]], "eleven": [""] * 11, "too long": ["a" * 2001], "object": {"a": "b"}}
        for name, notes in cases.items():
            for call in (self._validate, self._generate):
                with self.subTest(case=name, call=call.__name__):
                    res = call(_with_notes(notes))
                    self.assertEqual(400, res.status_code)
                    self.assertTrue(res.get_json()["details"][0]["message"])

    def test_draft_validation_also_rejects_wrong_types(self):
        res = self.client.post("/api/validate", json={"content": _with_notes([1]), "draft": True})
        self.assertEqual(400, res.status_code)
        self.assertEqual("notes.0", res.get_json()["details"][0]["path"])


if __name__ == "__main__":
    unittest.main()
