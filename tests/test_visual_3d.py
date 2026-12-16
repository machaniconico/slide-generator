"""Cross-check generated artwork, editable template bindings and Web scenes."""
import base64
import hashlib
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from PIL import Image, ImageStat
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

import design
from generate_from_template import generate_presentation
import visual_3d
import web_app
from build_templates import THEMES, SLIDE_KINDS

PREMIUM = [theme for theme in THEMES if theme.get("art3d")]
TEMPLATES = Path(__file__).resolve().parents[1] / "templates"


class StatsArtApiTests(unittest.TestCase):
    tid = "16_isometric_studio"
    url = f"/api/templates/{tid}/stats-art"

    def setUp(self):
        self.client = web_app.app.test_client()

    def test_catalog_art3d(self):
        response = self.client.get("/api/templates")
        self.assertEqual(response.status_code, 200)
        entries = response.get_json()["templates"]
        self.assertEqual({t["id"] for t in entries}, {t["id"] for t in THEMES})
        for entry in entries:
            self.assertIs(entry["art3d"], int(entry["id"][:2]) >= 16, entry["id"])

    def preview(self, stats, settings=None):
        response = self.client.post(self.url, json={"stats": stats, "design": settings})
        self.assertEqual(response.status_code, 200)
        data = response.get_json()
        self.assertIs(data["art3d"], True)
        self.assertEqual(data["slideIndex"], 6)
        ratios = visual_3d.parse_kpi_ratios(stats)
        self.assertEqual(data["ratios"], list(ratios))
        header, encoded = data["src"].split(",", 1)
        self.assertEqual(header, "data:image/png;base64")
        png = base64.b64decode(encoded, validate=True)
        self.assertEqual(Image.open(BytesIO(png)).format, "PNG")
        palette, _ = design.resolve_theme(self.tid, settings)
        self.assertEqual(png, visual_3d.render_slide_art(palette, 6, "stats", ratios))
        return png

    def test_live_preview(self):
        stats = ["85%", "120%", "4.8"]
        original = self.preview(stats)
        self.assertEqual(original, self.preview([[v, "label"] for v in stats]))
        self.assertNotEqual(original, self.preview(["25%", "120%", "4.8"]))
        self.assertNotEqual(original, self.preview(stats, {"variant": "alt3"}))
        self.assertNotEqual(original, self.preview(stats, {"accent": "#FF8822"}))

    def test_non_3d_template(self):
        response = self.client.post("/api/templates/01_minimal_white/stats-art", json={})
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.get_json(), {"art3d": False, "slideIndex": 6, "src": None})

    def test_stats_validation_error_path(self):
        response = self.client.post(
            self.url, json={"stats": ["x" * (web_app.MAX_FIELD_CHARS + 1), "1", "2"]})
        self.assertEqual(response.status_code, 400)
        details = response.get_json()["details"]
        self.assertTrue(details[0]["path"].startswith("stats."), details)
        response = self.client.post(
            self.url, json={"stats": [["x" * 2000] * 6] * 3})
        self.assertEqual(response.status_code, 400)
        details = response.get_json()["details"]
        self.assertEqual(details[0]["path"], "stats")

    def test_invalid_requests(self):
        response = self.client.post("/api/templates/unknown/stats-art", json={})
        self.assertEqual(response.status_code, 404)
        for kwargs in ({"json": {}}, {"json": []}, {"json": {"stats": "123"}},
                       {"json": {"stats": ["85%"]}}, {"data": "invalid"},
                       {"data": "{", "content_type": "application/json"},
                       {"json": {"stats": [1, 2, 3], "design": {"accent": "invalid"}}}):
            with self.subTest(kwargs=kwargs):
                response = self.client.post(self.url, **kwargs)
                self.assertEqual(response.status_code, 400)
                self.assertIn("error", response.get_json())
        response = self.client.post(self.url, json={"stats": [1, 2, 3]},
                                    headers={"Origin": "https://example.invalid"})
        self.assertEqual(response.status_code, 403)


class ArtworkTests(unittest.TestCase):
    def test_linked_picture_preserves_scene(self):
        source = TEMPLATES / "01_minimal_white.pptx"
        settings = design.normalize_design(None)
        original = web_app._build_scene_uncached(source, settings)
        prs = Presentation(source)
        slide = prs.slides[0]
        png = BytesIO()
        Image.new("RGB", (8, 8)).save(png, "PNG")
        picture = slide.shapes.add_picture(png, 0, 0)
        blip = picture.element.blipFill.blip
        slide.part.drop_rel(blip.attrib.pop(qn("r:embed")))
        link = slide.part.relate_to("https://example.invalid/image.png", RT.IMAGE, is_external=True)
        blip.set(qn("r:link"), link)
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / source.name
            prs.save(path)
            scene = web_app._build_scene_uncached(path, settings)
        self.assertEqual(scene["slides"], original["slides"])

    def test_scene_byte_lru(self):
        src = "data:image/png;base64," + "A" * 8192
        scene = {"design": {"animation": "none"}, "slides": [{"src": src}]}
        size = web_app._scene_bytes(scene)
        self.assertGreaterEqual(size, len(src))
        a, b, c = [t["id"] for t in PREMIUM[:3]]
        with patch.object(web_app, "_SCENE_CACHE", {}) as cache, \
                patch.object(web_app, "_SCENE_CACHE_MAX_BYTES", size*2), \
                patch.object(web_app, "_build_scene_uncached", return_value=scene) as build:
            first = web_app.build_scene(a)
            self.assertIs(first["slides"][0]["src"], src)
            first["slides"][0]["src"] = ""
            web_app.build_scene(b)
            hit = web_app.build_scene(a, {"animation": "subtle"})
            self.assertIs(hit["slides"][0]["src"], src)
            self.assertEqual(scene["design"]["animation"], "none")
            self.assertEqual(hit["design"]["animation"], "subtle")
            self.assertEqual([key[0] for key in cache], [b, a])
            web_app.build_scene(c)
            self.assertEqual(build.call_count, 3)
            self.assertEqual([key[0] for key in cache], [a, c])
            build.return_value = dict(scene, extra=src*3)
            self.assertIn("extra", web_app.build_scene(b))
            self.assertEqual([key[0] for key in cache], [a, c])
            with patch.object(web_app, "_SCENE_CACHE_MAX", 1):
                build.return_value = scene
                web_app.build_scene(b)
                self.assertEqual([key[0] for key in cache], [b])

    def test_kpi_ratios(self):
        parse = visual_3d.parse_kpi_ratios
        self.assertEqual(parse([["85%", "a"], ["120%", "b"], ["-12%", "c"]]), (.85, 1., .15))
        self.assertEqual(parse(["4.8", "3.2x", "非公開"]), (.96, .64, .5))
        self.assertEqual(parse(["1,250万円", "2,500万円", "５倍"]), (.25, .5, 1.))
        self.assertEqual(parse([]), (.5, .5, .5))
        self.assertEqual(parse(["120%", "3倍", "85%"]), (1., .6, .85))

    def test_kpi_ratio_suffixes(self):
        parse = visual_3d.parse_kpi_ratios
        self.assertEqual(parse(["120%増", "+15% YoY", "８５％達成"]), (1., .15, .85))
        self.assertEqual(parse(["3.2倍達成", "5倍"]), (.64, 1., .5))

    def test_kpi_ratio_scientific_notation(self):
        parse = visual_3d.parse_kpi_ratios
        self.assertEqual(parse(["1e-07", "1e16", "1e309"]), (.15, 1., .5))
        self.assertEqual(parse(["1e308"]), (1., .5, .5))
        self.assertEqual(parse([1e25, 9e24, 5e24]), (1.0, 0.9, 0.5))

    def test_kpi_ratio_multiplier_normalization(self):
        parse = visual_3d.parse_kpi_ratios
        self.assertEqual(parse(["３Ｘ達成", "10倍", "3×達成"]), (.3, 1., .3))
        self.assertEqual(parse(["3×4", "10倍", "3x4"]), (0.6, 1.0, 0.6))

    def test_dynamic_gauges_all_themes(self):
        index = SLIDE_KINDS.index("stats")
        for theme in PREMIUM:
            with self.subTest(theme=theme["id"]):
                scene = web_app.build_scene(theme["id"])
                values = [.15, .5, 1.]
                art = visual_3d.render_slide_art(theme, index, "stats", values)
                self.assertIs(art, visual_3d.render_slide_art(theme, index, "stats", tuple(values)))
                image = Image.open(BytesIO(art))
                self.assertGreater(len(image.getcolors(image.width * image.height)), 500)
                self.check_contrast(image, scene["slides"][index]["elements"], scene, theme)
                other = visual_3d.render_slide_art(theme, index, "stats", [.5, 1., .15])
                updated = Image.open(BytesIO(other))
                for x in visual_3d.CENTERS:
                    box = (x-210, 215, x+210, 635)
                    self.assertNotEqual(image.crop(box).tobytes(), updated.crop(box).tobytes())

    def test_high_contrast_markers_near_text_corners(self):
        index = SLIDE_KINDS.index("stats")
        for theme in PREMIUM:
            with self.subTest(theme=theme["id"]):
                accent = "#000000" if design._brightness(theme["bg"]) > .23 else "#FFFFFF"
                palette, _ = design.resolve_theme(theme["id"], {"accent": accent})
                scene = web_app.build_scene(theme["id"])
                art = visual_3d.render_slide_art(palette, index, "stats", [.267, .73, 1.])
                self.check_contrast(Image.open(BytesIO(art)), scene["slides"][index]["elements"],
                                    scene, palette)

    def test_generated_stats_art(self):
        tid = "16_isometric_studio"
        source = TEMPLATES / (tid + ".pptx")
        settings = {"variant": "alt3", "accent": "#FFAACC"}
        palette, _ = design.resolve_theme(tid, settings)
        scene = web_app.build_scene(tid, settings)
        index = SLIDE_KINDS.index("stats")
        content = web_app._load_sample()
        blobs = []
        with TemporaryDirectory() as tmp:
            output = Path(tmp) / "generated.pptx"
            for values in (("85%", "3.2x", "4.8"), ("-12%", "120%", "1,250万円")):
                stats = content["sections"][1]["slides"][1]["stats"]
                for item, value in zip(stats, values):
                    item[0] = value
                generate_presentation(source, content, output, design=settings)
                prs = Presentation(output)
                for i, kind in enumerate(SLIDE_KINDS):
                    pic = prs.slides[i].shapes[0]
                    self.assertEqual(pic.name, "deco:art3d")
                    ratios = visual_3d.parse_kpi_ratios(stats) if i == index else None
                    self.assertEqual(pic.image.blob, visual_3d.render_slide_art(palette, i, kind, ratios))
                art = prs.slides[index].shapes[0].image.blob
                blobs.append(art)
                image = Image.open(BytesIO(art))
                self.assertEqual(image.format, "PNG")
                self.assertGreater(max(ImageStat.Stat(image).stddev), 3)
                self.check_contrast(image, scene["slides"][index]["elements"], scene, palette)
            self.assertNotEqual(*blobs)

            # A pale legacy accent on the light studio background needs a fallback.
            generate_presentation(source, content, output, color_name="ミント")
            slide = Presentation(output).slides[index]
            for shape in slide.shapes:
                if shape.name.endswith("|stat_value"):
                    self.assertEqual(tuple(shape.text_frame.paragraphs[0].runs[0].font.color.rgb),
                                     PREMIUM[0]["ink"])

            minimal = TEMPLATES / "01_minimal_white.pptx"
            original = minimal.read_bytes()
            with patch.object(visual_3d, "render_slide_art") as render:
                generate_presentation(minimal, content, output)
                render.assert_not_called()
            self.assertEqual(original, minimal.read_bytes())
            self.assertFalse(any(s.name == "deco:art3d" for s in Presentation(output).slides[index].shapes))

    def test_unsupported_picture_preserves_scene(self):
        source = TEMPLATES / "01_minimal_white.pptx"
        settings = design.normalize_design(None)
        original = web_app._build_scene_uncached(source, settings)
        prs = Presentation(source)
        bmp = BytesIO()
        Image.new("RGB", (8, 8)).save(bmp, "BMP")
        prs.slides[0].shapes.add_picture(bmp, 0, 0)
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / source.name
            prs.save(path)
            scene = web_app._build_scene_uncached(path, settings)
        for slide in scene["slides"]:
            for el in slide["elements"]:
                self.assertFalse(el.get("src", "").lower().startswith("data:image/bmp"))
        self.assertEqual(scene["slides"], original["slides"])

    def test_stats_cache_isolation_and_quantization(self):
        class FakeScene:
            def __init__(self, *args):
                pass

            def compose(self, *args):
                pass

            def finish(self, kind):
                return b"fake"

        theme = PREMIUM[0]
        index = SLIDE_KINDS.index("stats")
        visual_3d._render.cache_clear()
        visual_3d._render_stats.cache_clear()
        backdrop = visual_3d.render_slide_art(theme, 0, "cover")
        self.assertEqual(visual_3d._render.cache_info().currsize, 1)
        with patch.object(visual_3d, "Scene", FakeScene):
            for i in range(70):
                visual_3d.render_slide_art(theme, index, "stats", [.15 + i / 100, .5, .5])
        self.assertEqual(visual_3d._render_stats.cache_info().currsize, 64)
        self.assertEqual(visual_3d._render.cache_info().currsize, 1)
        self.assertIs(backdrop, visual_3d.render_slide_art(theme, 0, "cover"))
        visual_3d._render_stats.cache_clear()
        first = visual_3d.render_slide_art(theme, index, "stats", [.501, .5, .5])
        second = visual_3d.render_slide_art(theme, index, "stats", [.502, .5, .5])
        self.assertIs(first, second)

    def test_cold_and_cached_determinism(self):
        for theme in PREMIUM:
            with self.subTest(theme=theme["id"]):
                first = visual_3d.render_slide_art(theme, 0, "cover")
                self.assertIs(first, visual_3d.render_slide_art(dict(theme), 0, "cover"))
                visual_3d._render.cache_clear()
                second = visual_3d.render_slide_art(theme, 0, "cover")
                self.assertEqual(hashlib.sha256(first).digest(), hashlib.sha256(second).digest())

    def test_all_artwork_and_scene_layers(self):
        self.assertEqual(len(PREMIUM), 10)
        for theme in PREMIUM:
            tid = theme["id"]
            prs = Presentation(TEMPLATES / (tid + ".pptx"))
            scene = web_app.build_scene(tid)
            seen = set()
            for i, kind in enumerate(SLIDE_KINDS):
                with self.subTest(theme=tid, index=i):
                    art = visual_3d.render_slide_art(theme, i, kind)
                    seen.add(hashlib.sha256(art).digest())
                    image = Image.open(BytesIO(art))
                    self.assertEqual(image.format, "PNG")
                    self.assertEqual(image.width * 9, image.height * 16)
                    self.assertFalse(image.info)
                    self.assertGreater(max(ImageStat.Stat(image).stddev), 3)
                    self.assertGreater(len(image.getcolors(image.width * image.height)), 500)
                    shapes = prs.slides[i].shapes
                    pic = shapes[0]
                    self.assertEqual(pic.name, "deco:art3d")
                    self.assertEqual((pic.left, pic.top, pic.width, pic.height),
                                     (0, 0, prs.slide_width, prs.slide_height))
                    self.assertEqual(pic.image.blob, art)
                    self.assertTrue(any(s.name.startswith("sg:") and s.has_text_frame for s in shapes))
                    elements = scene["slides"][i]["elements"]
                    self.assertEqual(elements[0]["kind"], "image")
                    header, data = elements[0]["src"].split(",", 1)
                    self.assertEqual(header, "data:image/png;base64")
                    self.assertEqual(base64.b64decode(data, validate=True), art)
                    self.check_contrast(image, elements, scene, theme)
            self.assertEqual(len(seen), 10)

    def check_contrast(self, image, elements, scene, theme):
        # Bound luminance over the entire textbox using per-channel extrema.
        sx, sy = image.width / scene["width"], image.height / scene["height"]
        for el in elements:
            if el["kind"] != "text":
                continue
            x, y = el["x"], el["y"]
            box = (round(x*sx), round(y*sy), round((x+el["w"])*sx), round((y+el["h"])*sy))
            bounds = image.crop(box).getextrema()
            if el.get("role") == "overview_subtitle":
                self.assertEqual(bytes.fromhex(el["color"][1:]), bytes(theme["ink"]))
            for key in ("ink", "muted"):
                fg = design._brightness(theme[key])
                dark = fg > design._brightness(theme["bg"])
                bg = design._brightness(tuple(pair[int(dark)] for pair in bounds))
                self.assertGreaterEqual(fg/bg if dark else bg/fg, 4.5, (el["text"], key, bounds))

    def test_palette_rebuilds(self):
        for theme, settings in zip(PREMIUM, [{"variant": "alt2"}, {"accent": "#FFA133"},
                                             {"variant": "alt3"}, {"accent": "#A0FF85"},
                                             {"variant": "alt1", "accent": "#FFAACC"}]):
            tid = theme["id"]
            with self.subTest(theme=tid):
                path = TEMPLATES / (tid + ".pptx")
                original = Presentation(path)
                updated, _ = design.prepare_template(path, settings)
                palette, _ = design.resolve_theme(tid, settings)
                for i, kind in enumerate(SLIDE_KINDS):
                    art = updated.slides[i].shapes[0].image.blob
                    self.assertNotEqual(original.slides[i].shapes[0].image.blob, art)
                    self.assertEqual(art, visual_3d.render_slide_art(palette, i, kind))
