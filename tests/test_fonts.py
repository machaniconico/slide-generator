"""書体セット(FONT_STYLES 16 種)の検査: PPTX の書体指定、同梱ファイル・ライセンス、Web プレビュー用 CSS、API、配布物。"""
import contextlib
import copy
import io
import json
from pathlib import Path
import re
import tempfile
import unittest
import zipfile

from pptx import Presentation
from pptx.oxml.ns import qn

import make_dist
from generate_from_template import FIELD_STYLE_ROLE, FONT_STYLES, generate_presentation
from web_app import app

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = "01_minimal_white"
LEGACY = ["シンプル", "アーティスティック", "コーポレート", "カジュアル", "フォーマル",
          "テック", "ナチュラル", "ボールド", "ソフト", "ミニマル"]
BUNDLED = ["モダン", "上品", "丸ゴシック", "ポップ", "インパクト", "読みやすさ(UD)"]
SOURCES = {"windows", "mac_windows", "bundled"}


def generate(style=None):
    content = json.loads((ROOT / "content.json").read_text(encoding="utf-8"))
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "r.pptx"
        with contextlib.redirect_stdout(io.StringIO()):
            generate_presentation(str(ROOT / "templates" / f"{TEMPLATE}.pptx"),
                                  copy.deepcopy(content), str(out), style)
        return Presentation(out)


def bound_runs(deck):
    """(フィールド種別, a:rPr) を返す。sg: 名の図形の run だけ。"""
    for slide in deck.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and shape.name.startswith("sg:"):
                role = shape.name.rsplit("|", 1)[1]
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text:
                            yield role, r._r.get_or_add_rPr()


class FontStyleDefinitionTests(unittest.TestCase):
    def test_sixteen_sets_in_order_with_unchanged_legacy_values(self):
        self.assertEqual([f["name"] for f in FONT_STYLES], LEGACY + BUNDLED)
        legacy = {f["name"]: f for f in FONT_STYLES[:10]}
        self.assertEqual((legacy["シンプル"]["heading"], legacy["シンプル"]["body"]), ("游ゴシック Medium", "游ゴシック"))
        self.assertEqual((legacy["コーポレート"]["heading"], legacy["コーポレート"]["heading_bold"]), ("BIZ UDPGothic", True))
        self.assertEqual(legacy["ソフト"]["heading"], "UDデジタル教科書体 NK-B")
        self.assertEqual(legacy["ボールド"]["body"], "游ゴシック Medium")

    def test_every_set_has_preview_metadata(self):
        for f in FONT_STYLES:
            with self.subTest(f["name"]):
                self.assertIn(f["source"], SOURCES)
                self.assertTrue(f["css_heading"] and f["css_body"])
                self.assertEqual(bool(f["files"]), f["source"] == "bundled")

    def test_pop_set_uses_bold_not_extrabold(self):
        pop = next(f for f in FONT_STYLES if f["name"] == "ポップ")
        self.assertEqual((pop["heading"], pop["body"], pop["heading_bold"]), ("Rounded Mplus 1c", "Rounded Mplus 1c", True))
        self.assertFalse(any("ExtraBold" in n for f in FONT_STYLES for n in f["files"]))
        self.assertFalse(list((ROOT / "fonts").glob("*ExtraBold*")))


class FontStyleOutputTests(unittest.TestCase):
    def test_all_sixteen_sets_generate_with_defined_latin_and_ea(self):
        for f in FONT_STYLES:
            with self.subTest(f["name"]):
                runs = list(bound_runs(generate(f["name"])))
                self.assertTrue(runs)
                seen_bold = set()
                for role, rPr in runs:
                    kind = FIELD_STYLE_ROLE.get(role)
                    if kind is None:
                        continue
                    heading = kind in ("heading", "accent")
                    want = f["heading"] if heading else f["body"]
                    want_bold = f["heading_bold"] if heading else f["body_bold"]
                    self.assertEqual(rPr.find(qn("a:latin")).get("typeface"), want)
                    self.assertEqual(rPr.find(qn("a:ea")).get("typeface"), want)
                    self.assertEqual(rPr.get("b"), "1" if want_bold else "0", (role, want))
                    seen_bold.add(want_bold)
                if f["heading_bold"]:
                    self.assertIn(True, seen_bold)

    def test_bold_sets_mark_headings_b1(self):
        for name in ("モダン", "上品", "丸ゴシック", "ポップ", "読みやすさ(UD)"):
            with self.subTest(name):
                heads = [r for role, r in bound_runs(generate(name)) if FIELD_STYLE_ROLE.get(role) == "heading"]
                self.assertTrue(heads)
                self.assertTrue(all(r.get("b") == "1" for r in heads))
        dela = [r for role, r in bound_runs(generate("インパクト")) if FIELD_STYLE_ROLE.get(role) == "heading"]
        self.assertTrue(all(r.get("b") == "0" for r in dela))

    def test_no_style_keeps_template_fonts(self):
        deck = generate()
        orig = Presentation(ROOT / "templates" / f"{TEMPLATE}.pptx")
        def faces(d):
            out = []
            for slide in d.slides:
                for shape in slide.shapes:
                    if shape.has_text_frame and shape.name.startswith("sg:"):
                        out.append([r.font.name for p in shape.text_frame.paragraphs for r in p.runs if r.text][:1])
            return out
        self.assertEqual(faces(deck), faces(orig))
        used = {r.font.name for slide in deck.slides for s in slide.shapes if s.has_text_frame
                for p in s.text_frame.paragraphs for r in p.runs}
        self.assertFalse(used & {"Noto Sans JP", "Shippori Mincho", "Zen Maru Gothic", "Rounded Mplus 1c", "Dela Gothic One"})


class BundledFilesTests(unittest.TestCase):
    def test_files_exist_with_licenses(self):
        licenses = {p.name for p in (ROOT / "fonts" / "licenses").glob("OFL-*.txt")}
        self.assertEqual(len(licenses), 6)
        for p in (ROOT / "fonts" / "licenses").glob("OFL-*.txt"):
            text = p.read_text(encoding="utf-8")
            self.assertTrue(text.startswith("Copyright"), p.name)
            self.assertIn("SIL OPEN FONT LICENSE Version 1.1", text)
        files = {n for f in FONT_STYLES for n in f["files"]}
        self.assertEqual(len(files), 11)
        for n in files:
            self.assertTrue((ROOT / "fonts" / n).is_file(), n)
        self.assertEqual({p.name for p in (ROOT / "fonts").glob("*.ttf")}, files)
        self.assertTrue((ROOT / "fonts" / "README.md").is_file())
        readme = (ROOT / "fonts" / "README.md").read_text(encoding="utf-8")
        for word in ("Windows", "macOS", "PDF", "OFL", "第 2 水準"):
            self.assertIn(word, readme)

    def test_woff2_are_referenced_from_css(self):
        css = (ROOT / "web" / "static" / "fonts.css").read_text(encoding="utf-8")
        refs = set(re.findall(r'url\("fonts/([^"]+\.woff2)"\)', css))
        on_disk = {p.name for p in (ROOT / "web" / "static" / "fonts").glob("*")}
        self.assertEqual(refs, on_disk)
        self.assertEqual(len(refs), 11)
        self.assertEqual(css.count("font-display: swap;"), 11)
        for f in FONT_STYLES:
            if f["source"] == "bundled":
                for stack in (f["css_heading"], f["css_body"]):
                    fam = re.match(r'"(SG [^"]+)"', stack)
                    self.assertTrue(fam and 'font-family: "%s"' % fam.group(1) in css, stack)
        html = (ROOT / "web" / "index.html").read_text(encoding="utf-8")
        self.assertIn("/static/fonts.css", html)

    def test_ui_font_is_not_overridden_by_bundled_faces(self):
        css = (ROOT / "web" / "static" / "fonts.css").read_text(encoding="utf-8")
        self.assertNotRegex(css, r'font-family: "(?!SG )')


class ApiTests(unittest.TestCase):
    def test_templates_api_returns_css_and_source_and_keeps_old_keys(self):
        data = app.test_client().get("/api/templates").get_json()
        self.assertEqual(data["styles"], [f["name"] for f in FONT_STYLES])
        self.assertIn("colors", data)
        by = {f["name"]: f for f in data["font_styles"]}
        self.assertEqual(len(by), 16)
        for f in FONT_STYLES:
            got = by[f["name"]]
            self.assertEqual(got["source"], f["source"])
            self.assertEqual(got["css_heading"], f["css_heading"])
            self.assertEqual(got["css_body"], f["css_body"])
            self.assertEqual(got["files"], f["files"])
        self.assertEqual(data["font_roles"]["title_top"], "heading")
        self.assertEqual(data["font_roles"]["card_title"], "heading")
        self.assertEqual(data["font_roles"]["body"], "body")

    def test_woff2_served(self):
        r = app.test_client().get("/static/fonts/NotoSansJP-Bold.subset.woff2")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.data[:4], b"wOF2")
        r.close()


class DistTests(unittest.TestCase):
    def test_zip_contains_fonts(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = make_dist.build(out_dir=tmp)
            with zipfile.ZipFile(path) as zf:
                names = {n.split("/", 1)[1] for n in zf.namelist()}
        for f in FONT_STYLES:
            for n in f["files"]:
                self.assertIn("fonts/" + n, names)
        self.assertIn("fonts/README.md", names)
        self.assertEqual(len([n for n in names if n.startswith("fonts/licenses/OFL-")]), 6)
        self.assertIn("web/static/fonts.css", names)
        self.assertEqual(len([n for n in names if n.startswith("web/static/fonts/") and n.endswith(".woff2")]), 11)


if __name__ == "__main__":
    unittest.main()
