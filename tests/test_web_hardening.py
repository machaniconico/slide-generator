"""Web サーバ堅牢化(B1〜B7)の回帰テスト。"""

import copy
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

import web_app
from build_templates import SAMPLE
from slidegen_version import __version__
from web_app import app

ROOT = Path(__file__).resolve().parents[1]
CANVA = (
    "Bold Isometric SEO Strategy Marketing Presentation.pptx",
    "One Page Business Case Report.pptx",
)


def payload(template_id="01_minimal_white"):
    return {"template_id": template_id, "content": copy.deepcopy(SAMPLE)}


def node_widths(texts, size=10):
    """web/static/width_table.js の estWidth を node で実行し、各テキストの幅を返す。"""
    node = shutil.which("node")
    if node is None:
        raise AssertionError("プレビュー幅の照合には node が必要です")
    script = (
        "const fs=require('fs');"
        "const src=fs.readFileSync(process.argv[1],'utf8');"
        "const texts=JSON.parse(fs.readFileSync(0,'utf8'));"
        "import('data:text/javascript,'+encodeURIComponent(src)).then(m=>"
        "process.stdout.write(JSON.stringify(texts.map(t=>m.estWidth(t,%s)))));" % json.dumps(size)
    )
    out = subprocess.run([node, "-e", script, str(ROOT / "web" / "static" / "width_table.js")],
                         input=json.dumps(texts), capture_output=True, text=True, timeout=120)
    if out.returncode != 0:
        raise AssertionError(out.stderr)
    return json.loads(out.stdout)


class HostGuardTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def test_b1_foreign_host_rejected(self):
        for host in ("evil.example.com", "evil.example.com:8765", "127.0.0.1.evil.com", "10.0.0.5:8765"):
            for path in ("/api/health", "/api/templates", "/"):
                with self.subTest(host=host, path=path):
                    r = self.client.get(path, headers={"Host": host})
                    self.assertIn(r.status_code, (403, 421))
                    r.close()

    def test_b1_local_hosts_allowed(self):
        for host in ("127.0.0.1", "127.0.0.1:8765", "localhost:8765", "[::1]:8765", "[::1]"):
            with self.subTest(host=host):
                r = self.client.get("/api/health", headers={"Host": host})
                self.assertEqual(r.status_code, 200)


class ErrorHandlingTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def test_r6_5xx_http_exception_keeps_status(self):
        from werkzeug.exceptions import ServiceUnavailable
        with mock.patch("web_app._load_sample", side_effect=ServiceUnavailable()):
            with self.assertLogs("slide_studio", level="ERROR") as cm:
                r = self.client.get("/api/templates")
        self.assertEqual(r.status_code, 503)
        data = r.get_json()
        self.assertTrue(data["error_id"])
        self.assertIn(data["error_id"], "\n".join(cm.output))

    def test_b2_unhandled_exception_has_error_id_and_log(self):
        with mock.patch("generate_from_template.generate_presentation", side_effect=RuntimeError("boom")):
            with self.assertLogs("slide_studio", level="ERROR") as cm:
                r = self.client.post("/api/generate", json=payload())
        self.assertEqual(r.status_code, 500)
        data = r.get_json()
        self.assertTrue(data["error_id"])
        self.assertIn(data["error_id"], data["error"])
        self.assertRegex(data["error"], "[ぁ-んァ-ヶ一-龥]")
        log_text = "\n".join(cm.output)
        self.assertIn(data["error_id"], log_text)
        self.assertIn("RuntimeError", log_text)
        self.assertIn("Traceback", log_text)

    def test_b2_error_id_is_unique(self):
        ids = set()
        with mock.patch("generate_from_template.generate_presentation", side_effect=RuntimeError("x")):
            with self.assertLogs("slide_studio", level="ERROR"):
                for _ in range(3):
                    ids.add(self.client.post("/api/generate", json=payload()).get_json()["error_id"])
        self.assertEqual(len(ids), 3)

    def test_b2_route_level_exception_also_gets_error_id(self):
        with mock.patch("web_app._load_sample", side_effect=RuntimeError("boom")):
            with self.assertLogs("slide_studio", level="ERROR") as cm:
                r = self.client.get("/api/templates")
        self.assertEqual(r.status_code, 500)
        self.assertIn(r.get_json()["error_id"], "\n".join(cm.output))


class ReviewFixTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def test_r1_http_5xx_exception_is_json_with_error_id_and_log(self):
        from werkzeug.exceptions import InternalServerError
        with mock.patch("web_app._load_catalog", side_effect=InternalServerError()):
            with self.assertLogs("slide_studio", level="ERROR") as cm:
                r = self.client.get("/api/templates")
        self.assertEqual(r.status_code, 500)
        self.assertEqual(r.mimetype, "application/json")
        data = r.get_json()
        self.assertIn(data["error_id"], "\n".join(cm.output))

    def test_r1_http_4xx_stays_json_not_found(self):
        r = self.client.get("/api/no-such")
        self.assertEqual(r.status_code, 404)
        self.assertEqual(r.mimetype, "application/json")

    def test_r2_deeply_nested_json_is_400(self):
        deep = "[" * 2000 + "]" * 2000
        for path in ("/api/validate", "/api/generate"):
            with self.subTest(path=path):
                r = self.client.post(path, data='{"template_id":"01_minimal_white","content":%s}' % deep,
                                     content_type="application/json")
                self.assertEqual(r.status_code, 400)
                self.assertIn("入れ子", r.get_json()["error"])

    def test_r2_brackets_inside_strings_not_counted(self):
        s = "[" * 500
        p = payload()
        p["content"]["title_top"] = s[:4]
        p["content"]["note"] = "{[" * 100
        r = self.client.post("/api/validate", json=p)
        self.assertEqual(r.status_code, 200)

    def test_r3_preview_min_size_matches_generator(self):
        js = (ROOT / "web" / "static" / "app.js").read_text(encoding="utf-8")
        self.assertIn("const MIN_FIT_SIZE = 10;", js)
        self.assertNotIn("return 6;", js)
        self.assertNotIn("s > 6;", js)

    def test_r4_preview_width_matches_generator(self):
        from generate_from_template import estimate_text_width
        samples = ["\u00e9", "e\u0301", "ABC abc", "日本語", "ｱｲｳ", "👍🏽", "a\u200db", "ｶﾞ", "한글", "A,B",
                   "\u1715", "\u0e31", "\u0903", "\u0e01\u0e31", "\uffa1\uffe8", "\u20a9", "\ufe19", "\u302e"]
        got = node_widths(samples)
        self.assertAlmostEqual(got[0], 5.5)
        self.assertAlmostEqual(got[1], 5.5)
        # 例外なしで全サンプルが生成側と一致する(半角カナ・Mn/Mc も含む)
        for text, g in zip(samples, got):
            with self.subTest(text=text):
                self.assertEqual(g, estimate_text_width(text, 10))
        # 規則: 半角カナ(EAW=H)は 0.5、Mn は幅0、Mc は EAW に従う(N なら 0.55、W なら 1.0)
        self.assertAlmostEqual(got[samples.index("ｱｲｳ")], 15)
        self.assertAlmostEqual(got[samples.index("\u0e31")], 0)
        self.assertAlmostEqual(got[samples.index("\u1715")], 5.5)
        self.assertAlmostEqual(got[samples.index("\u0903")], 5.5)
        # 縦書き記号 U+FE19(Po, EAW=W)と U+302E(Mc, EAW=W)は両側 1.0
        self.assertAlmostEqual(got[samples.index("\ufe19")], 10)
        self.assertAlmostEqual(got[samples.index("\u302e")], 10)

    def test_r5_body_limit_boundary_is_over_1mib(self):
        # 仕様: ちょうど MAX_BODY は通り、1 バイトでも超えると 413
        self.assertEqual(web_app.MAX_BODY, 1024 * 1024)
        head, tail = b'{"content":"', b'"}'
        pad = web_app.MAX_BODY - len(head) - len(tail)
        ok = self.client.post("/api/validate", data=head + b"a" * pad + tail, content_type="application/json")
        self.assertNotEqual(ok.status_code, 413)
        over = self.client.post("/api/validate", data=head + b"a" * (pad + 1) + tail, content_type="application/json")
        self.assertEqual(over.status_code, 413)


class InputLimitTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def _post_chunked(self, body):
        # Content-Length 無し・wsgi.input_terminated=True(チャンク転送相当)で送る
        env = {"wsgi.input": io.BytesIO(body), "wsgi.input_terminated": True,
               "CONTENT_TYPE": "application/json"}
        return self.client.post("/api/validate", environ_overrides=env)

    def test_r6_unsized_body_over_limit_is_413(self):
        # 正しい JSON の後ろを空白で埋め、切り詰めても JSON として通る形にする
        base = json.dumps(payload()).encode()
        self.assertEqual(self._post_chunked(base + b" " * (web_app.MAX_BODY - len(base))).status_code, 200)
        r = self._post_chunked(base + b" " * (web_app.MAX_BODY + 1 - len(base)))
        self.assertEqual(r.status_code, 413)
        self.assertIn("1MiB", r.get_json()["error"])

    def test_b3_field_too_long_names_field(self):
        p = payload()
        p["content"]["sections"][1]["slides"][0]["body"] = "あ" * (web_app.MAX_FIELD_CHARS + 1)
        r = self.client.post("/api/generate", json=p)
        self.assertEqual(r.status_code, 400)
        details = r.get_json()["details"]
        self.assertTrue(any("sections.1.slides.0.body" in d["message"] for d in details))

    def test_b3_too_many_list_items(self):
        p = payload()
        p["content"]["sections"][2]["slides"][0]["timeline"] = [["2020", "見出し", "説明"]] * (web_app.MAX_LIST_ITEMS + 1)
        r = self.client.post("/api/validate", json=p)
        self.assertEqual(r.status_code, 400)
        self.assertIn("件以内", json.dumps(r.get_json(), ensure_ascii=False))

    def test_b3_total_chars_limit(self):
        p = payload()
        p["content"]["extra"] = [["あ" * 1500] * 20] * 2
        r = self.client.post("/api/validate", json=p)
        self.assertEqual(r.status_code, 400)
        self.assertIn("全体の文字数", json.dumps(r.get_json(), ensure_ascii=False))

    def test_b3_oversized_body_is_413(self):
        r = self.client.post("/api/validate", data=b'{"content":"' + b"a" * (web_app.MAX_BODY + 10) + b'"}',
                             content_type="application/json")
        self.assertEqual(r.status_code, 413)
        self.assertIn("大きすぎ", r.get_json()["error"])

    def test_b3_limits_are_below_body_limit(self):
        self.assertLess(web_app.MAX_TOTAL_CHARS * 3, web_app.MAX_BODY)  # UTF-8 最大 3 バイト/文字


class CatalogTests(unittest.TestCase):
    def _with_templates(self, catalog, files=()):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        d = Path(tmp.name) / "templates"
        d.mkdir()
        for name in files:
            shutil.copy(ROOT / "templates" / name, d / name)
        (d / "catalog.json").write_text(json.dumps(catalog), encoding="utf-8")
        patches = [mock.patch.object(web_app, "TEMPLATES_DIR", str(d)),
                   mock.patch.object(web_app, "CATALOG_PATH", str(d / "catalog.json")),
                   mock.patch.object(web_app, "_SCENE_CACHE", {})]
        for p in patches:
            p.start()
            self.addCleanup(p.stop)
        return d

    def test_b4_traversal_in_catalog_rejected(self):
        catalog = [
            {"id": "01_minimal_white", "name": "x", "file": "../templates/01_minimal_white.pptx"},
            {"id": "02_corporate_navy", "name": "x", "file": "/etc/passwd"},
            {"id": "03_editorial_terracotta", "name": "x", "file": "sub/03_editorial_terracotta.pptx"},
            {"id": "04_botanical_sage", "name": "x", "file": "README.md"},
            {"id": "05_midnight_tech", "name": "x", "file": "..\\05_midnight_tech.pptx"},
            {"id": "06_bold_coral", "name": "x", "file": 123},
        ]
        self._with_templates(catalog, files=["01_minimal_white.pptx"])
        client = app.test_client()
        self.assertEqual(client.get("/api/templates").get_json()["templates"], [])
        for tid in ("01_minimal_white", "02_corporate_navy", "04_botanical_sage"):
            self.assertEqual(client.get("/api/templates/%s/scene" % tid).status_code, 404)
            self.assertEqual(client.post("/api/generate", json=payload(tid)).status_code, 400)
        self.assertIsNone(web_app._safe_template_path("../x.pptx"))

    def test_b4_valid_catalog_entry_is_accepted(self):
        catalog = [{"id": "01_minimal_white", "name": "x", "file": "01_minimal_white.pptx"}]
        self._with_templates(catalog, files=["01_minimal_white.pptx"])
        client = app.test_client()
        self.assertEqual([t["id"] for t in client.get("/api/templates").get_json()["templates"]], ["01_minimal_white"])
        self.assertEqual(client.post("/api/generate", json=payload()).status_code, 200)

    def test_b7_canva_templates_absent_is_fine(self):
        real = json.loads((ROOT / "templates" / "catalog.json").read_text(encoding="utf-8"))
        catalog = real + [{"id": "canva_%d" % i, "name": n, "file": n} for i, n in enumerate(CANVA)]
        files = [e["file"] for e in real if e["id"] in web_app.CATEGORY_MAP]
        self._with_templates(catalog, files=files)
        for name in CANVA:
            self.assertFalse((Path(web_app.TEMPLATES_DIR) / name).exists())
        client = app.test_client()
        with client.get("/") as top:
            self.assertEqual(top.status_code, 200)
        data = client.get("/api/templates").get_json()
        self.assertEqual(len(data["templates"]), len(files))
        self.assertFalse(any(t["file"] in CANVA for t in data["templates"]))
        self.assertEqual(client.get("/api/templates/10_japanese_ink/scene").status_code, 200)
        self.assertEqual(client.post("/api/generate", json=payload("10_japanese_ink")).status_code, 200)

    def test_b7_missing_template_file_not_listed(self):
        real = json.loads((ROOT / "templates" / "catalog.json").read_text(encoding="utf-8"))
        files = [e["file"] for e in real if e["id"] != "09_playful_lilac"]
        self._with_templates(real, files=files)
        ids = [t["id"] for t in app.test_client().get("/api/templates").get_json()["templates"]]
        self.assertNotIn("09_playful_lilac", ids)
        self.assertEqual(len(ids), len(real) - 1)


class VersionTests(unittest.TestCase):
    def test_b5_health_has_version(self):
        self.assertEqual(app.test_client().get("/api/health").get_json()["version"], __version__)

    def test_b5_index_shows_version_slot(self):
        html = (ROOT / "web" / "index.html").read_text(encoding="utf-8")
        self.assertIn('id="app-version"', html)
        js = (ROOT / "web" / "static" / "app.js").read_text(encoding="utf-8")
        self.assertIn('"v" + h.version', js)

    def test_b5_cli_version_flag(self):
        r = subprocess.run([sys.executable, str(ROOT / "web_app.py"), "--version"], cwd=ROOT,
                           capture_output=True, text=True, timeout=60)
        self.assertEqual(r.returncode, 0)
        self.assertIn(__version__, r.stdout)


class FrontendErrorTests(unittest.TestCase):
    def test_b6_no_swallowed_json_parse_errors(self):
        js = (ROOT / "web" / "static" / "app.js").read_text(encoding="utf-8")
        self.assertNotIn("/* noop */", js)
        for needle in ("httpErrorMessage", "NETWORK_ERROR_MESSAGE", "error_id", "413"):
            self.assertIn(needle, js)



class WidthTableTests(unittest.TestCase):
    """文字幅の単一情報源: generate_from_template.char_width_factor → tools/gen_width_table.py → width_table.js"""

    def test_w1_width_table_is_up_to_date(self):
        r = subprocess.run([sys.executable, str(ROOT / "tools" / "gen_width_table.py"), "--check"],
                           capture_output=True, text=True, timeout=300)
        self.assertEqual(r.returncode, 0, r.stderr)

    def test_w1_all_bmp_and_supplementary_samples_match(self):
        from generate_from_template import estimate_text_width
        cps = [cp for cp in range(0x10000) if not 0xD800 <= cp <= 0xDFFF]
        # 主要な補助面ブロック(全域または刻み)
        for lo, hi, step in ((0x10000, 0x1007F, 1), (0x11000, 0x1107F, 1),        # Linear B / Brahmi(Mc 含む)
                             (0x16FE0, 0x16FFF, 1), (0x1B000, 0x1B16F, 1),         # 西夏・かな補助
                             (0x1D400, 0x1D7FF, 1),                                 # 数学用英数字(大文字・小文字交互)
                             (0x1F000, 0x1FAFF, 1), (0x1FB00, 0x1FBFF, 1),         # 絵文字・記号
                             (0x20000, 0x2FFFD, 97), (0x30000, 0x3FFFD, 89),       # CJK 拡張 B〜
                             (0xE0000, 0xE01EF, 1),                                 # タグ・異体字セレクタ補助
                             (0xF0000, 0x10FFFF, 4099)):                            # 私用面・末尾
            cps += list(range(lo, hi + 1, step))
        cps += [0x10FFFF, 0x1F3FB, 0x1F3FF]
        texts = [chr(cp) for cp in cps]
        got = node_widths(texts)
        want = [estimate_text_width(t, 10) for t in texts]
        diff = ["U+%04X py=%s js=%s" % (cp, w, g) for cp, w, g in zip(cps, want, got) if w != g]
        self.assertEqual(diff[:20], [])
        self.assertGreater(len(cps), 63000)

    def test_w1_no_handwritten_ranges_on_either_side(self):
        js = (ROOT / "web" / "static" / "app.js").read_text(encoding="utf-8")
        self.assertIn('import { estWidth } from "./width_table.js";', js)
        self.assertNotRegex(js, r"function (estWidth|isCjk|isZeroWidth|isEmoji|isHalfwidthKana|isWideEaw)\b")
        import generate_from_template as gft
        for name in ("is_cjk", "_is_emoji", "_is_zero_width"):
            self.assertFalse(hasattr(gft, name), name)

    def test_w2_bundled_table_is_used_on_both_sides(self):
        # U+0897 は Unicode 16.0 で追加された Mn。実行時 unicodedata を引くと 15.x の Python では 5.5pt になっていた
        import generate_from_template as gft
        table = json.loads((ROOT / "data" / "width_table.json").read_text(encoding="utf-8"))
        js = (ROOT / "web" / "static" / "width_table.js").read_text(encoding="utf-8")
        self.assertRegex(table["unicode_version"], r"^\d+\.\d+\.\d+$")
        self.assertIn('export const UNICODE_VERSION = "%s";' % table["unicode_version"], js)
        texts = ["\u0897", "\u0897a", "\U0001FAE9", "\u1C89", "あ\u0897"]
        got = node_widths(texts)
        want = [gft.estimate_text_width(t, 10) for t in texts]
        self.assertEqual(got, want)
        self.assertEqual(gft.estimate_text_width("\u0897", 10), 0.0)

    def test_w2_runtime_unicodedata_does_not_change_width(self):
        import generate_from_template as gft
        texts = ["\u0897", "ｱ", "ア", "A", "a", " ", "\u200d", "\U0001F600", "\u0301", "漢字"]
        before = [gft.estimate_text_width(t, 10) for t in texts]
        fake = mock.Mock(unidata_version="15.0.0")
        fake.category.return_value = "Lo"
        fake.east_asian_width.return_value = "N"
        with mock.patch.object(gft, "unicodedata", fake), mock.patch.object(gft, "_width_table", None):
            after = [gft.estimate_text_width(t, 10) for t in texts]
            self.assertIsNotNone(gft._width_table)   # 表を読み直した上で
        self.assertEqual(after, before)
        fake.category.assert_not_called()
        fake.east_asian_width.assert_not_called()


class AllRoutes5xxTests(unittest.TestCase):
    """全ルートで HTTPException の 5xx は元のステータス + JSON + error_id + ログ(unhandled() 1 箇所)"""

    def setUp(self):
        self.client = app.test_client()

    def _cases(self):
        from werkzeug.exceptions import ServiceUnavailable
        real_jsonify = web_app.jsonify
        calls = {"n": 0}

        def jsonify_first_raises(*a, **kw):
            calls["n"] += 1
            if calls["n"] == 1:
                raise ServiceUnavailable()
            return real_jsonify(*a, **kw)

        boom = ServiceUnavailable()
        # endpoint → (メソッド, パス, 本体, 503 を送出させる内部関数のパッチ)
        return {
            "health": ("GET", "/api/health", None, lambda: mock.patch("web_app.jsonify", jsonify_first_raises)),
            "api_templates": ("GET", "/api/templates", None, lambda: mock.patch("web_app._load_catalog", side_effect=boom)),
            "api_scene": ("GET", "/api/templates/01_minimal_white/scene", None,
                          lambda: mock.patch("web_app.build_scene", side_effect=boom)),
            "api_stats_art": ("POST", "/api/templates/16_isometric_studio/stats-art",
                              {"stats": [["98%", "A"], ["2.4x", "B"], ["12ms", "C"]]},
                              lambda: mock.patch("visual_3d.render_slide_art", side_effect=boom)),
            "api_validate": ("POST", "/api/validate", payload(),
                             lambda: mock.patch("web_app.validate_payload", side_effect=boom)),
            "api_generate": ("POST", "/api/generate", payload(),
                             lambda: mock.patch("generate_from_template.generate_presentation", side_effect=boom)),
            "api_export_slides": ("POST", "/api/export-slides", {"format": "pdf", "slides": []},
                                  lambda: mock.patch("web_app._decode_export_slides", side_effect=boom)),
            "index": ("GET", "/", None, lambda: mock.patch("web_app.send_from_directory", side_effect=boom)),
            "static": ("GET", "/static/app.js", None,
                       lambda: mock.patch.object(app, "get_send_file_max_age", side_effect=boom)),
        }

    def test_e1_every_route_keeps_5xx_status(self):
        cases = self._cases()
        endpoints = {r.endpoint for r in app.url_map.iter_rules() if r.methods & {"GET", "POST"}}
        # 新しいルートを足したらここにも足す(足し忘れはこの比較で落ちる)
        self.assertEqual(endpoints, set(cases))
        for endpoint, (method, path, body, patcher) in cases.items():
            with self.subTest(endpoint=endpoint):
                with patcher(), self.assertLogs("slide_studio", level="ERROR") as cm:
                    r = self.client.open(path, method=method, json=body)
                self.assertEqual(r.status_code, 503)
                self.assertEqual(r.mimetype, "application/json")
                data = r.get_json()
                self.assertTrue(data["error_id"])
                self.assertIn(data["error_id"], data["error"])
                self.assertIn(data["error_id"], "\n".join(cm.output))

    def test_e1_route_functions_have_no_broad_except(self):
        import ast
        tree = ast.parse((ROOT / "web_app.py").read_text(encoding="utf-8"))
        broad = {"Exception", "BaseException", "HTTPException"}

        def names(node):
            if node is None:
                return {"<bare>"}
            if isinstance(node, ast.Tuple):
                return set().union(*(names(e) for e in node.elts))
            return {getattr(node, "id", getattr(node, "attr", ""))}

        routes = 0
        for fn in tree.body:
            if not isinstance(fn, ast.FunctionDef):
                continue
            decos = [d for d in fn.decorator_list if isinstance(d, ast.Call)
                     and getattr(d.func, "attr", "") in ("get", "post", "route")]
            if not decos:
                continue
            routes += 1
            for node in ast.walk(fn):
                if isinstance(node, ast.ExceptHandler):
                    with self.subTest(route=fn.name, line=node.lineno):
                        self.assertFalse(names(node.type) & (broad | {"<bare>"}))
        self.assertGreaterEqual(routes, 6)


class TopLevelTypeTests(unittest.TestCase):
    """style / color は文字列か null のみ(native_templates.OPTIONAL_TOP_LEVEL_STR が情報源)"""

    def setUp(self):
        self.client = app.test_client()

    def test_t1_non_string_style_color_is_400(self):
        for key in ("style", "color"):
            for bad in ([], {}, 1, True, 0, False, 1.5):
                for url in ("/api/validate", "/api/generate"):
                    with self.subTest(key=key, bad=bad, url=url):
                        p = payload()
                        p["content"][key] = bad
                        r = self.client.post(url, json=p)
                        self.assertEqual(r.status_code, 400)
                        self.assertIn(key, json.dumps(r.get_json(), ensure_ascii=False))

    def test_t1_null_and_string_style_are_accepted(self):
        for key in ("style", "color"):
            with self.subTest(key=key):
                p = payload()
                p["content"][key] = None
                self.assertEqual(self.client.post("/api/validate", json=p).status_code, 200)
                p["content"][key] = ""
                self.assertEqual(self.client.post("/api/validate", json=p).status_code, 200)

    def test_t1_validator_keys_cover_all_used_top_level_keys(self):
        import re
        from native_templates import OPTIONAL_TOP_LEVEL_STR
        src = "\n".join((ROOT / f).read_text(encoding="utf-8")
                        for f in ("web_app.py", "generate_from_json.py", "generate_from_template.py"))
        used = set(re.findall(r"""content\.get\(\s*["'](\w+)["']""", src))
        required = {"title_top", "title_mid", "title_bottom", "subtitle", "sections", "closing_quote"}
        # design と notes は文字列ではなく、専用の検証を持つ(normalize_design / _validate_notes)
        self.assertEqual(used - required - {"design", "notes"}, set(OPTIONAL_TOP_LEVEL_STR))


if __name__ == "__main__":
    unittest.main()
