import copy
import io
import json
import os
import re
import statistics
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import zipfile
from concurrent.futures import ThreadPoolExecutor
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import acc_common as C  # noqa: E402

TID = "02_corporate_navy"
AGSUB_TEXTS = ("状況を共有する", "提案を具体化する", "実行につなげる")
FULL = {"variant": "alt1", "accent": "#FFD400", "density": "compact", "animation": "presenter"}


def client():
    from web_app import app
    return app.test_client()


def post(cl, url, body):
    return cl.post(url, json=body)


def lower_hex(c):
    return "#%02x%02x%02x" % C.rgb(c)


class ApiTests(C.AccTestCase):
    def test_api_variants_in_template_list(self):
        data = client().get("/api/templates").get_json()
        self.assertEqual({t["id"] for t in data["templates"]} >= set(C.theme_ids()), True)
        for t in data["templates"]:
            if t["id"] in C.theme_ids():
                self.assertEqual(len(t["variants"]), 4, t["id"])
                for v in t["variants"]:
                    self.assertEqual(set(v), {"id", "name", "swatch"})
                    self.assertEqual(len(v["swatch"]), 3)

    def test_api(self):
        import design
        cl = client()
        base = cl.get("/api/templates/%s/scene" % TID).get_json()
        self.assertTrue({"width", "height", "slides"} <= set(base))
        for sl in base["slides"]:
            self.assertTrue({"title", "background", "elements"} <= set(sl))
            for el in sl["elements"]:
                if el["kind"] == "text":
                    self.assertIn("anim", el)
                    self.assertTrue({"text", "paragraphs", "binding", "role", "fontFamily", "fontSize",
                                     "bold", "color", "align", "margins"} <= set(el))
        self.assertIn("design", base)
        self.assertEqual(base["design"], design.DEFAULT_DESIGN)
        self.assertEqual(base["adjusted"], {})

        sc = cl.get("/api/templates/%s/scene?variant=alt1&density=compact" % TID).get_json()
        theme, _ = design.resolve_theme(TID, {"variant": "alt1"})
        self.assertEqual(sc["slides"][0]["background"], lower_hex(theme["bg"]))
        self.assertEqual(sc["design"]["variant"], "alt1")
        self.assertEqual(sc["design"]["density"], "compact")
        self.assertEqual(sc["adjusted"], {})
        kinds = C.slide_kinds()
        for si in (1, 3, 5, 6, 8):
            texts = [e for e in sc["slides"][si]["elements"] if e["kind"] == "text" and e["binding"]]
            self.assertTrue(texts)
            for e in texts:
                self.assertEqual(e["anim"], C.anim_for_binding(kinds[si], e["binding"]), (si, e["binding"]))
        # §9 D: 目次の静的説明 agsub も anim = K
        subs = {e["text"].strip(): e["anim"] for e in sc["slides"][1]["elements"]
                if e["kind"] == "text" and not e["binding"] and e["text"].strip() in AGSUB_TEXTS}
        self.assertEqual(subs, {t: i for i, t in enumerate(AGSUB_TEXTS)})
        # §9 I: divider は 2,4,7 だけ true
        self.assertEqual([i for i, s_ in enumerate(sc["slides"]) if s_["divider"] is True], [2, 4, 7])
        self.assertTrue(all(isinstance(s_["divider"], bool) for s_ in sc["slides"]))
        cards = [e["anim"] for e in sc["slides"][5]["elements"] if e["kind"] == "text" and e["binding"]
                 and ".cards." in e["binding"]]
        self.assertEqual(sorted(set(cards)), [0, 1, 2, 3])

        r = cl.get("/api/templates/%s/scene?accent=red" % TID)
        self.assertEqual(r.status_code, 400)
        self.assertEqual(r.get_json()["details"][0]["path"], "design.accent")

        content = C.sample()
        content["design"] = {"variant": "alt1", "animation": "presenter"}
        r = post(cl, "/api/generate", {"template_id": TID, "content": content})
        self.assertEqual(r.status_code, 200)
        prs = C.prs_of(r.data)
        self.assertIsNotNone(prs.slides[1]._element.find(C.pq("timing")))
        self.assertEqual(tuple(prs.slides[0].background.fill.fore_color.rgb), C.rgb(theme["bg"]))

        content["design"] = {"animation": "x"}
        for url, body in (("/api/generate", {"template_id": TID, "content": content}),
                          ("/api/validate", {"content": content})):
            r = post(cl, url, body)
            self.assertEqual(r.status_code, 400, url)
            self.assertEqual(r.get_json()["details"][0]["path"], "design.animation", url)

    def test_legacy_default_scene_equals_explicit_defaults(self):
        cl = client()
        a = cl.get("/api/templates/%s/scene" % TID).get_json()
        self.assertIn("design", a)
        b = cl.get("/api/templates/%s/scene?variant=default&density=standard" % TID).get_json()
        self.assertEqual(a, b)


class SceneContractTests(C.AccTestCase):
    def test_scene_query_contract(self):
        import design
        from web_app import build_scene
        cl = client()
        url = "/api/templates/%s/scene" % TID
        for q in ("?variant=alt1&variant=bad", "?variant=alt1&variant=alt1"):
            with self.subTest(query=q):
                r = cl.get(url + q)
                self.assertEqual(r.status_code, 400)
                self.assertEqual(r.get_json()["details"][0]["path"], "design.variant")
        base = cl.get(url).get_json()
        r = cl.get(url + "?animation=presenter")
        self.assertEqual(r.status_code, 200)
        got = r.get_json()
        self.assertEqual(got["design"]["animation"], "presenter")
        self.assertEqual(got["slides"], base["slides"])
        r = cl.get(url + "?animation=x")
        self.assertEqual(r.status_code, 400)
        self.assertEqual(r.get_json()["details"][0]["path"], "design.animation")
        self.assertEqual(build_scene(TID, design={}), build_scene(TID))
        with self.assertRaises(ValueError) as cm:
            build_scene(TID, design={"foo": 1})
        self.assertEqual(cm.exception.details[0]["path"], "design")

    def test_scene_recommended_lengths(self):
        import design
        cl = client()
        for d in design.DENSITIES:
            with self.subTest(density=d):
                sc = cl.get("/api/templates/%s/scene?density=%s" % (TID, d)).get_json()
                self.assertEqual(sc["recommended"], design.DENSITY_RECOMMENDED_LENGTHS[d])


class ErrorContractTests(C.AccTestCase):
    LONG = "q" * 40 + "ZZZ"

    def test_design_error_contract(self):
        import design
        allowed = {"variant": design.VARIANT_IDS, "density": design.DENSITIES, "animation": design.ANIMATIONS}
        cases = [("variant", allowed["variant"]), ("density", allowed["density"]),
                 ("animation", allowed["animation"]), ("accent", None)]
        cl = client()
        for key, vals in cases:
            with self.subTest(key=key):
                with self.assertRaises(ValueError) as cm:
                    design.normalize_design({key: self.LONG})
                msg = str(cm.exception)
                self.assertIn(key, msg)
                self.assertIn("q" * 40, msg)
                self.assertNotIn("q" * 41, msg)
                self.assertNotIn("ZZZ", msg)
                for v in (vals or ()):
                    self.assertIn(v, msg)
                if vals is None:
                    self.assertIn("#", msg)  # 許容形式 #RRGGBB
                content = C.sample()
                content["design"] = {key: self.LONG}
                r = post(cl, "/api/generate", {"template_id": TID, "content": content})
                self.assertEqual(r.status_code, 400)
                d0 = r.get_json()["details"][0]
                self.assertEqual(d0["path"], "design." + key)
                self.assertNotIn("ZZZ", d0["message"])
                self.assertIn("q" * 40, d0["message"])
        for bad in ([], {"foo": 1}):
            content = C.sample()
            content["design"] = bad
            for url, body in (("/api/generate", {"template_id": TID, "content": content}),
                              ("/api/validate", {"content": content})):
                r = post(cl, url, body)
                self.assertEqual(r.status_code, 400)
                self.assertEqual(r.get_json()["details"][0]["path"], "design")

    def test_design_error_contract_cli(self):
        for key in ("variant", "density", "animation", "accent"):
            with self.subTest(key=key), tempfile.TemporaryDirectory() as td:
                content = C.sample()
                content["design"] = {key: self.LONG}
                inp, out = os.path.join(td, "in.json"), os.path.join(td, "out.pptx")
                C.write_json(inp, content)
                p = C.run_cli("-i", inp, "-t", TID, "-o", out)
                self.assertEqual(p.returncode, 2, p.stderr)
                self.assertTrue(p.stderr.startswith("エラー: "), p.stderr)
                self.assertNotIn("Traceback", p.stderr)
                self.assertIn(key, p.stderr)
                self.assertNotIn("ZZZ", p.stderr)
                self.assertFalse(os.path.exists(out))


class ConcurrencyAndCacheTests(C.AccTestCase):
    def tasks(self):
        info = client().get("/api/templates").get_json()
        styles, colors = info["styles"], info["colors"]
        def gen_body(design=None, **extra):
            c = C.sample()
            if design is not None:
                c["design"] = design
            c.update(extra)
            return {"template_id": TID, "content": c}
        t = [
            ("post", "/api/generate", gen_body({"variant": "alt1"})),
            ("post", "/api/generate", gen_body({"density": "compact"}, style=styles[1])),
            ("post", "/api/generate", gen_body({"animation": "presenter"}, color=colors[1])),
            ("get", "/api/templates/%s/scene?variant=alt2" % TID, None),
            ("post", "/api/generate", gen_body({"accent": "#FFD400"}, title_top="並行")),
            ("get", "/api/templates/%s/scene?density=relaxed&accent=%%23FFD400" % TID, None),
            ("post", "/api/generate", gen_body({"animation": "x"})),
            ("post", "/api/generate", gen_body({"variant": "alt3", "animation": "standard"})),
        ]
        return t

    @staticmethod
    def run_one(task):
        cl = client()
        kind, url, body = task
        r = cl.post(url, json=body) if kind == "post" else cl.get(url)
        if r.status_code == 200 and kind == "post":
            return r.status_code, C.parts(r.data)
        return r.status_code, r.get_json()

    def test_concurrent_generate_and_scene(self):
        tasks = self.tasks()
        seq = [self.run_one(t) for t in tasks]
        self.assertEqual(seq[6][0], 400)
        with ThreadPoolExecutor(max_workers=8) as ex:
            par = list(ex.map(self.run_one, tasks * 2))
        for i, got in enumerate(par):
            self.assertEqual(got, seq[i % len(tasks)], i)
        self.assertEqual(self.run_one(tasks[0]), seq[0])  # 失敗要求の後も生成可

    def _opens(self):
        calls = []
        orig = zipfile.ZipFile.__init__

        def spy(zself, file, *a, **k):
            if isinstance(file, (str, os.PathLike)) and str(file).endswith(".pptx"):
                calls.append(str(file))
            return orig(zself, file, *a, **k)
        return calls, mock.patch.object(zipfile.ZipFile, "__init__", spy)

    def _designs(self, n):
        import itertools
        out = []
        accents = [None, "#112233", "#445566", "#778899", "#AABBCC", "#DDEEFF"]
        for v, d, a in itertools.product(("default", "alt1", "alt2", "alt3"),
                                         ("relaxed", "standard", "compact"), accents):
            out.append({"variant": v, "density": d, "accent": a})
        return out[:n]

    def test_scene_lru(self):
        from web_app import build_scene
        ds = self._designs(65)
        self.assertEqual(len(ds), 65)
        for d in ds:
            build_scene(TID, d)
        calls, patch = self._opens()
        with patch:
            build_scene(TID, ds[64])
            build_scene(TID, ds[1])
            self.assertEqual(calls, [], "直近 64 件はキャッシュヒットのはず")
            build_scene(TID, ds[0])
            self.assertEqual(len(calls), 1, "最古は追い出されているはず")

    def test_scene_cache_accent_case_is_same_key(self):
        from web_app import build_scene
        build_scene(TID, {"accent": "#ffd400", "density": "relaxed"})
        calls, patch = self._opens()
        with patch:
            build_scene(TID, {"accent": "#FFD400", "density": "relaxed"})
        self.assertEqual(calls, [])

    def test_scene_cache_not_polluted_by_caller(self):
        from web_app import build_scene
        d = {"variant": "alt2", "density": "compact"}
        a = build_scene(TID, d)
        ref = copy.deepcopy(a)
        a["slides"].clear()
        a["width"] = -1
        a["design"] = None
        b = build_scene(TID, d)
        self.assertEqual(b, ref)
        b["slides"][0]["elements"].clear()
        self.assertEqual(build_scene(TID, d), ref)


class LatencyTests(C.AccTestCase):
    def test_design_latency(self):
        def timed(tid, **kw):
            t = time.perf_counter()
            C.gen(tid, **kw)
            return time.perf_counter() - t
        diffs = []
        for tid in C.theme_ids():
            timed(tid)
            timed(tid, design=dict(FULL))
            base = statistics.median(timed(tid) for _ in range(10))
            full = statistics.median(timed(tid, design=dict(FULL)) for _ in range(10))
            diffs.append(full - base)
        self.assertLessEqual(sum(diffs) / len(diffs), 0.5)
        cl = client()
        t = time.perf_counter()
        r = cl.get("/api/templates/%s/scene?variant=alt3&density=relaxed&accent=%%23A1B2C3" % TID)
        miss = time.perf_counter() - t
        self.assertEqual(r.status_code, 200)
        self.assertLessEqual(miss, 1.0)
        hits = []
        for _ in range(10):
            t = time.perf_counter()
            cl.get("/api/templates/%s/scene?variant=alt3&density=relaxed&accent=%%23A1B2C3" % TID)
            hits.append(time.perf_counter() - t)
        self.assertLessEqual(statistics.median(hits), 0.05)


class CliAndDistTests(C.AccTestCase):
    def test_cli_and_dist(self):
        import make_dist
        with tempfile.TemporaryDirectory() as td:
            content = C.sample()
            content["design"] = {"density": "relaxed", "animation": "subtle"}
            inp, out = os.path.join(td, "in.json"), os.path.join(td, "o.pptx")
            C.write_json(inp, content)
            p = C.run_cli("-i", inp, "--template", TID, "--density", "compact", "-o", out)
            self.assertEqual(p.returncode, 0, p.stderr)
            got = C.prs_file(out)
            ref = C.prs_of(C.gen(TID, design={"density": "compact", "animation": "subtle"}))
            self.assertEqual(C.sg_sizes(got), C.sg_sizes(ref))
            for si, s in enumerate(got.slides):
                tr = s._element.find(C.pq("transition"))
                self.assertEqual([C.lname(c) for c in tr], ["fade"], si)
                self.assertIsNone(s._element.find(C.pq("timing")), si)

    def test_cli_override_does_not_rescue_invalid_json(self):
        for jd, flag, label in (("dense", ("--density", "compact"), "json-invalid"),
                                ("relaxed", ("--density", "dense"), "cli-invalid")):
            with self.subTest(case=label), tempfile.TemporaryDirectory() as td:
                content = C.sample()
                content["design"] = {"density": jd}
                inp, out = os.path.join(td, "in.json"), os.path.join(td, "o.pptx")
                C.write_json(inp, content)
                p = C.run_cli("-i", inp, "-t", TID, *flag, "-o", out)
                self.assertEqual(p.returncode, 2, p.stderr)
                self.assertTrue(p.stderr.startswith("エラー: "), p.stderr)
                self.assertIn("density", p.stderr)
                self.assertIn("dense", p.stderr)
                self.assertNotIn("Traceback", p.stderr)
                self.assertFalse(os.path.exists(out))

    def test_cli_invalid_accent(self):
        with tempfile.TemporaryDirectory() as td:
            inp, out = os.path.join(td, "in.json"), os.path.join(td, "o.pptx")
            C.write_json(inp, C.sample())
            p = C.run_cli("-i", inp, "--template", TID, "--accent", "red", "-o", out)
            self.assertEqual(p.returncode, 2)
            self.assertTrue(p.stderr.startswith("エラー: "), p.stderr)
            self.assertNotIn("Traceback", p.stderr)
            self.assertFalse(os.path.exists(out))

    def test_cli_key_precedence(self):
        with tempfile.TemporaryDirectory() as td:
            content = C.sample()
            content["design"] = {"variant": "alt1", "density": "relaxed"}
            inp, out = os.path.join(td, "in.json"), os.path.join(td, "o.pptx")
            C.write_json(inp, content)
            p = C.run_cli("-i", inp, "-t", TID, "--density", "compact", "--animation", "subtle", "-o", out)
            self.assertEqual(p.returncode, 0, p.stderr)
            import design
            theme, _ = design.resolve_theme(TID, {"variant": "alt1"})
            prs = C.prs_file(out)
            self.assertEqual(tuple(prs.slides[0].background.fill.fore_color.rgb), C.rgb(theme["bg"]))  # JSON の variant
            ref = C.sg_sizes(C.prs_of(C.gen(TID, design={"density": "compact"})))
            self.assertEqual(C.sg_sizes(prs), ref)  # CLI の density が JSON に勝つ
            self.assertEqual([C.lname(c) for c in prs.slides[0]._element.find(C.pq("transition"))], ["fade"])

    def test_dist_contains_modules_and_runs(self):
        import make_dist
        with tempfile.TemporaryDirectory() as td:
            z = make_dist.build(C.ROOT, os.path.join(td, "dist"))
            with zipfile.ZipFile(z) as zf:
                names = zf.namelist()
                top = names[0].split("/")[0]
                self.assertIn(top + "/design.py", names)
                self.assertIn(top + "/animation.py", names)
                ex = os.path.join(td, "x")
                zf.extractall(ex)
            root = os.path.join(ex, top)
            out = os.path.join(td, "dist_out.pptx")
            p = subprocess.run([C.PY, "generate_from_json.py", "--template", TID, "--variant", "alt1",
                                "--animation", "standard", "-o", out],
                               cwd=root, capture_output=True, text=True, encoding="utf-8", timeout=180)
            self.assertEqual(p.returncode, 0, p.stderr)
            self.assertTrue(os.path.isfile(out))
            prs = C.prs_file(out)
            self.assertIsNotNone(prs.slides[1]._element.find(C.pq("timing")))

    def test_modules_import_standalone(self):
        for mod in ("design", "animation", "build_templates", "generate_from_template"):
            with self.subTest(module=mod):
                p = subprocess.run([C.PY, "-c", "import %s" % mod], cwd=C.ROOT,
                                   capture_output=True, text=True, timeout=120)
                self.assertEqual(p.returncode, 0, p.stderr)


class LegacyJsonTests(C.AccTestCase):
    def test_legacy_json(self):
        import generate_from_template as gft
        with open(os.path.join(C.ROOT, "content.json"), encoding="utf-8") as f:
            base = json.load(f)
        legacy = os.path.join(C.ROOT, "templates", gft.LEGACY_TEMPLATE)
        for label, mutate in (("omitted", lambda c: c.pop("design", None)),
                              ("null", lambda c: c.__setitem__("design", None))):
            with tempfile.TemporaryDirectory() as td:
                c = copy.deepcopy(base)
                mutate(c)
                inp = os.path.join(td, "in.json")
                C.write_json(inp, c)
                for tmpl in (TID, gft.LEGACY_TEMPLATE if os.path.isfile(legacy) else None):
                    if tmpl is None:
                        continue
                    with self.subTest(design=label, template=tmpl):
                        out = os.path.join(td, "o.pptx")
                        p = C.run_cli("-i", inp, "-t", tmpl, "-o", out)
                        self.assertEqual(p.returncode, 0, p.stderr)
                        self.assertTrue(os.path.isfile(out))
                        if os.path.exists(out):
                            os.remove(out)
        from pptx.exc import PackageNotFoundError
        errs = (ValueError,) if os.path.isfile(legacy) else (ValueError, FileNotFoundError, PackageNotFoundError)  # §11
        for d in ({"variant": "alt1"}, {"accent": "#FFD400"}, {"density": "compact"},
                  {"animation": "subtle"}):
            with self.subTest(refused=d):
                with self.assertRaises(errs):
                    C.gen(legacy, copy.deepcopy(base), design=d)


if __name__ == "__main__":
    unittest.main()
