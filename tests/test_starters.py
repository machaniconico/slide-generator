"""Contract and export coverage for the purpose specific content starters."""

import copy
import io
import json
from pathlib import Path
import unittest
from zipfile import ZipFile

from pptx import Presentation

from web_app import app, validate_payload


ROOT = Path(__file__).resolve().parents[1]
STARTERS_PATH = ROOT / "web" / "static" / "starters.json"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
PURPOSE_IDS = {"proposal", "report", "training", "pitch", "product", "tech_design", "brand_story"}


def _shape_tree(shapes):
    """Yield top-level and grouped shapes without depending on app internals."""
    for shape in shapes:
        yield shape
        children = getattr(shape, "shapes", None)
        if children is not None:
            yield from _shape_tree(children)


def _resolve(content, path):
    value = content
    for part in path.split("."):
        value = value[int(part)] if part.isdigit() else value[part]
    return value


def _strings(value):
    if isinstance(value, dict):
        for key, item in value.items():
            if key not in {"type", "style", "color"}:
                yield from _strings(item)
    elif isinstance(value, (list, tuple)):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, str):
        yield value


class StarterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not STARTERS_PATH.is_file():
            raise AssertionError("missing starter catalog: %s" % STARTERS_PATH)
        raw = json.loads(STARTERS_PATH.read_text(encoding="utf-8"))
        cls.starters = raw["starters"] if isinstance(raw, dict) else raw
        cls.client = app.test_client()
        catalog = cls.client.get("/api/templates")
        if catalog.status_code != 200:
            raise AssertionError("template catalog request failed: %s" % catalog.status_code)
        cls.template_ids = {item["id"] for item in catalog.get_json()["templates"]}

    def test_seven_purposes_are_unique_and_validate_without_warnings(self):
        self.assertEqual({item["id"] for item in self.starters}, PURPOSE_IDS)
        self.assertEqual(len(self.starters), 7)
        for starter in self.starters:
            with self.subTest(purpose=starter.get("id")):
                self.assertIn(starter["templateId"], self.template_ids)
                content = starter["content"]
                self.assertEqual(validate_payload(copy.deepcopy(content)), [])
                self.assertTrue(all(value.strip() for value in _strings(content)))

    def test_each_purpose_generates_all_templates_with_every_binding_filled(self):
        for starter in self.starters:
            content = starter["content"]
            for template_id in sorted(self.template_ids):
                with self.subTest(purpose=starter["id"], template=template_id):
                    response = self.client.post(
                        "/api/generate",
                        json={"template_id": template_id, "content": copy.deepcopy(content)},
                    )
                    self.assertEqual(response.status_code, 200, response.data[:300])
                    self.assertEqual(response.mimetype, PPTX_MIME)
                    with ZipFile(io.BytesIO(response.data)) as archive:
                        self.assertIsNone(archive.testzip())
                    deck = Presentation(io.BytesIO(response.data))
                    self.assertEqual(len(deck.slides), 10)
                    bindings = []
                    for slide in deck.slides:
                        for shape in _shape_tree(slide.shapes):
                            name = shape.name or ""
                            if name.startswith("sg:"):
                                path, _role = name[3:].split("|", 1)
                                bindings.append((path, shape.text))
                    self.assertTrue(bindings)
                    for path, text in bindings:
                        with self.subTest(binding=path):
                            self.assertEqual(text, _resolve(content, path))
                    for slide in deck.slides:
                        for shape in _shape_tree(slide.shapes):
                            if not (shape.name or "").startswith("sg:"):
                                continue
                            for paragraph in shape.text_frame.paragraphs:
                                for run in paragraph.runs:
                                    with self.subTest(binding=shape.name):
                                        self.assertGreaterEqual(run.font.size.pt, 14)


if __name__ == "__main__":
    unittest.main()
