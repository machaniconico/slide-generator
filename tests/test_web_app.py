"""HTTP integration checks for the local Slide Studio application."""

import copy
from concurrent.futures import ThreadPoolExecutor
import io
import json
from pathlib import Path
import unittest
from zipfile import ZipFile

from pptx import Presentation

from build_templates import SAMPLE
from web_app import app


ROOT = Path(__file__).resolve().parents[1]
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


class WebAppTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def payload(self, template_id="01_minimal_white"):
        return {"template_id": template_id, "content": copy.deepcopy(SAMPLE)}

    def test_catalog_and_all_cover_images(self):
        response = self.client.get("/api/templates")
        self.assertEqual(response.status_code, 200)
        data = response.get_json()
        expected = len(json.loads((ROOT / "templates" / "catalog.json").read_text(encoding="utf-8")))
        self.assertEqual(len(data["templates"]), expected)
        self.assertEqual(len({t["id"] for t in data["templates"]}), expected)
        for template in data["templates"]:
            with self.subTest(template=template["id"]):
                self.assertEqual(template["slides"], 10)
                cover = self.client.get(template["cover"])
                self.assertEqual(cover.status_code, 200)
                self.assertEqual(cover.mimetype, "image/png")
                self.assertTrue(cover.data.startswith(b"\x89PNG"))
                cover.close()
                scene = self.client.get(f'/api/templates/{template["id"]}/scene')
                self.assertEqual(scene.status_code, 200)
                scene_data = scene.get_json()
                self.assertEqual(len(scene_data["slides"]), 10)
                self.assertAlmostEqual(scene_data["width"] / scene_data["height"], 16 / 9, places=3)
                self.assertTrue(all(s["elements"] for s in scene_data["slides"]))

    def test_ui_and_health_are_served_without_repo_files(self):
        with self.client.get("/") as response:
            self.assertEqual(response.status_code, 200)
        self.assertEqual(self.client.get("/api/health").get_json()["status"], "ok")
        for path in ("/.git/config", "/content.json", "/web_app.py", "/static/../../content.json"):
            with self.subTest(path=path):
                self.assertEqual(self.client.get(path).status_code, 404)

    def test_real_export_contains_edited_content_and_leaves_no_output(self):
        payload = self.payload()
        payload["content"]["title_top"] = "UI検証"
        payload["content"]["closing_quote"] = "ブラウザから資料を作成"
        before = set(ROOT.glob("*.pptx"))
        response = self.client.post("/api/generate", json=payload)
        self.assertEqual(response.status_code, 200, response.get_data(as_text=False)[:300])
        self.assertEqual(response.mimetype, PPTX_MIME)
        self.assertIn("attachment", response.headers["Content-Disposition"])
        with ZipFile(io.BytesIO(response.data)) as archive:
            self.assertIsNone(archive.testzip())
        deck = Presentation(io.BytesIO(response.data))
        self.assertEqual(len(deck.slides), 10)
        all_text = [shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame]
        self.assertIn("UI検証", all_text)
        self.assertIn("ブラウザから資料を作成", all_text)
        self.assertEqual(set(ROOT.glob("*.pptx")), before)

    def test_bad_content_returns_controlled_json_errors(self):
        malformed = [None, [], {}, {"sections": [None, None, None]}]
        missing = copy.deepcopy(SAMPLE)
        del missing["title_top"]
        malformed.append(missing)
        long_title = copy.deepcopy(SAMPLE)
        long_title["title_top"] = "表" * 7
        malformed.append(long_title)
        invalid_style = copy.deepcopy(SAMPLE)
        invalid_style["style"] = "不明なスタイル"
        malformed.append(invalid_style)
        for data in malformed:
            for endpoint in ("/api/validate", "/api/generate"):
                with self.subTest(endpoint=endpoint, content=data):
                    response = self.client.post(endpoint, json={"template_id": "01_minimal_white", "content": data})
                    self.assertEqual(response.status_code, 400)
                    self.assertIn("error", response.get_json())
        response = self.client.post("/api/generate", data="{bad", content_type="application/json")
        self.assertEqual(response.status_code, 400)
        self.assertIn("error", response.get_json())

    def test_foreign_origin_and_unknown_templates_are_rejected(self):
        response = self.client.post("/api/generate", json=self.payload(),
                                    headers={"Origin": "https://unrelated.example"})
        self.assertEqual(response.status_code, 403)
        for template_id in ("../../content", "One Page Business Case Report", "not-a-template"):
            with self.subTest(template=template_id):
                response = self.client.post("/api/generate", json=self.payload(template_id))
                self.assertIn(response.status_code, (400, 404))
                self.assertIn("error", response.get_json())
        self.assertEqual(self.client.get("/api/templates/not-a-template/scene").status_code, 404)

    def test_oversized_upload_is_rejected(self):
        response = self.client.post("/api/validate", data=b" " * (1024 * 1024 + 10),
                                    content_type="application/json")
        self.assertEqual(response.status_code, 413)
        self.assertIn("error", response.get_json())

    def test_draft_allows_unfinished_text_but_export_remains_strict(self):
        payload = self.payload()
        payload["content"]["title_top"] = "編集中の長いタイトル"
        response = self.client.post("/api/validate", json={"content": payload["content"], "draft": True})
        self.assertEqual(response.status_code, 200)
        self.assertEqual(self.client.post("/api/validate", json=payload).status_code, 400)
        payload["draft"] = True
        self.assertEqual(self.client.post("/api/generate", json=payload).status_code, 400)
        payload["content"]["sections"] = []
        self.assertEqual(self.client.post("/api/validate", json=payload).status_code, 400)

    def test_concurrent_downloads_keep_content_and_style_separate(self):
        def export(index):
            payload = self.payload()
            payload["content"]["title_top"] = f"資料{index}"
            if index % 2:
                payload["content"]["style"] = "ボールド"
                payload["content"]["color"] = "ボルドー"
            with app.test_client() as client:
                response = client.post("/api/generate", json=payload)
            self.assertEqual(response.status_code, 200)
            deck = Presentation(io.BytesIO(response.data))
            title = next(s for s in deck.slides[0].shapes if s.name == "sg:title_top|title_top")
            self.assertEqual(title.text, f"資料{index}")
            self.assertEqual(title.text_frame.paragraphs[0].runs[0].font.name,
                             "メイリオ" if index % 2 else "Yu Gothic")
        with ThreadPoolExecutor(max_workers=4) as pool:
            list(pool.map(export, range(8)))

    def test_scene_rejects_duplicate_query_keys(self):
        url = "/api/templates/01_minimal_white/scene"
        cases = [("?foo=1&foo=1", "design.foo"), ("?variant=alt1&variant=alt1", "design.variant"),
                 ("?animation=none&animation=none", "design.animation")]
        for query, path in cases:
            with self.subTest(query=query):
                response = self.client.get(url + query)
                self.assertEqual(response.status_code, 400)
                self.assertEqual(response.get_json()["details"][0]["path"], path)
        self.assertEqual(self.client.get(url + "?foo=1").status_code, 200)


if __name__ == "__main__":
    unittest.main()
