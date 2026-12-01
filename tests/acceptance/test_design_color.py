import os
import random
import shutil
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import acc_common as C  # noqa: E402

BG3 = ("bg", "surface", "card")


def pairs11(theme):
    ps = [(theme[k], theme[b]) for k in ("ink", "muted", "accent") for b in BG3]
    ps.append((theme["on_accent"], theme["accent"]))
    ps.append((theme["on_accent2"], theme["accent2"]))
    return ps


class ColorTests(C.AccTestCase):
    def test_variants_catalog(self):
        import design
        for tid in C.theme_ids():
            th = C.theme_of(tid)
            vs = design.variants_for(tid)
            with self.subTest(template=tid):
                self.assertEqual([v["id"] for v in vs], list(design.VARIANT_IDS))
                self.assertEqual(len(vs), 4)
                for v in vs:
                    self.assertEqual(len(v["swatch"]), 3)
                self.assertTrue(v["name"])
                self.assertEqual([C.rgb(x) for x in vs[0]["swatch"]],
                                 [tuple(th["bg"]), tuple(th["accent"]), tuple(th["ink"])])
                self.assertEqual(len({tuple(C.rgb(x) for x in v["swatch"]) for v in vs}), 4)
                for v in design.VARIANT_IDS[1:]:
                    theme, adjusted = design.resolve_theme(tid, {"variant": v})
                    self.assertEqual(adjusted, {})
                    for fg, bg in pairs11(theme):
                        self.assertGreaterEqual(C.contrast(fg, bg), 4.5, (v, fg, bg))

    def test_accent_contrast_random(self):
        import design
        rnd = random.Random(376)
        colors = ["#%06X" % rnd.randrange(0x1000000) for _ in range(1000)]
        for tid in C.theme_ids():
            base, _ = design.resolve_theme(tid, {})
            for col in colors:
                theme, adjusted = design.resolve_theme(tid, {"accent": col})
                acc = theme["accent"]
                ok_before = all(C.contrast(col, base[k]) >= 4.5 for k in BG3)
                for k in BG3:
                    self.assertGreaterEqual(C.contrast(acc, theme[k]), 4.5, (tid, col, k))
                self.assertGreaterEqual(C.contrast(theme["on_accent"], acc), 4.5, (tid, col))
                if ok_before:
                    self.assertEqual(adjusted, {}, (tid, col))
                    self.assertEqual(C.rgb(acc), C.rgb(col))
                else:
                    self.assertEqual(C.hexs(adjusted["accent"]["from"]), col)
                    self.assertEqual(C.rgb(adjusted["accent"]["to"]), C.rgb(acc))

    def test_colors_reach_output(self):
        import design
        base = C.gen("02_corporate_navy")
        alt = C.gen("02_corporate_navy", design={"variant": "alt1"})
        theme, _ = design.resolve_theme("02_corporate_navy", {"variant": "alt1"})
        prs = C.prs_of(alt)
        self.assertEqual(tuple(prs.slides[0].background.fill.fore_color.rgb), C.rgb(theme["bg"]))

        def names_texts(data):
            p = C.prs_of(data)
            return {k: v.text_frame.text for k, v in C.sg_shapes(p).items()}
        self.assertEqual(names_texts(alt), names_texts(base))

        out = C.gen("01_minimal_white", design={"accent": "#FFD400"})
        _, adj = design.resolve_theme("01_minimal_white", {"accent": "#FFD400"})
        self.assertIn("accent", adj)
        blob = self._all_xml(out)
        self.assertNotIn("FFD400", blob)
        self.assertIn(C.hexs(adj["accent"]["to"])[1:], blob)

        out = C.gen("01_minimal_white", design={"accent": "#1B4E96"})
        _, adj = design.resolve_theme("01_minimal_white", {"accent": "#1B4E96"})
        self.assertEqual(adj, {})
        self.assertIn("1B4E96", self._all_xml(out))

    @staticmethod
    def _all_xml(data):
        import io
        import zipfile
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return "\n".join(z.read(n).decode("utf-8", "ignore").upper()
                             for n in z.namelist() if n.endswith(".xml") or n.endswith(".rels"))

    def test_color_refused(self):
        import generate_from_template as gft
        with tempfile.TemporaryDirectory() as td:
            # 編集済み(図形追加)+ THEMES の id と同名
            from pptx import Presentation
            from pptx.util import Inches
            prs = Presentation(C.tpath("02_corporate_navy"))
            shp = prs.slides[3].shapes.add_shape(1, Inches(0.1), Inches(0.1), Inches(0.5), Inches(0.5))
            shp.name = "acc_added_shape"
            edited = os.path.join(td, "02_corporate_navy.pptx")
            prs.save(edited)
            with self.assertRaises(ValueError) as cm:
                C.gen(edited, design={"variant": "alt1"})
            self.assertIn("variant", str(cm.exception))
            out = C.gen(edited, design={"density": "compact"})
            names = {s.name for sl in C.prs_of(out).slides for s in C.iter_shapes(sl.shapes)}
            self.assertIn("acc_added_shape", names)
            # 無改変だが THEMES の id でないファイル名
            custom = os.path.join(td, "my_custom.pptx")
            shutil.copy(C.tpath("02_corporate_navy"), custom)
            with self.assertRaises(ValueError):
                C.gen(custom, design={"variant": "alt1"})
            # §11: 編集済みテンプレ(別名)への色指定も拒否
            prs2 = Presentation(C.tpath("03_editorial_terracotta"))
            shp2 = prs2.slides[3].shapes.add_shape(1, Inches(0.1), Inches(0.1), Inches(0.5), Inches(0.5))
            shp2.name = "acc_added_shape2"
            edited2 = os.path.join(td, "my_edited.pptx")
            prs2.save(edited2)
            for d in ({"variant": "alt2"}, {"accent": "#FFD400"}):
                with self.subTest(edited=d):
                    with self.assertRaises(ValueError):
                        C.gen(edited2, design=d)
            # 従来 SEO テンプレ(LEGACY_TEMPLATE 名)への非既定 design: ファイルがあれば ValueError、
            # 無ければテンプレ無しのエラー(§11)。どちらの環境でも「エラーになる」ことを検査する
            legacy = os.path.join(C.ROOT, "templates", gft.LEGACY_TEMPLATE)
            import json
            with open(os.path.join(C.ROOT, "content.json"), encoding="utf-8") as f:
                content = json.load(f)
            from pptx.exc import PackageNotFoundError
            errs = (ValueError,) if os.path.isfile(legacy) else (ValueError, FileNotFoundError, PackageNotFoundError)
            for d in ({"density": "compact"}, {"variant": "alt1"}, {"accent": "#FFD400"}):
                with self.subTest(legacy=d):
                    with self.assertRaises(errs):
                        C.gen(legacy, content, design=d)
            p = C.run_cli("-t", gft.LEGACY_TEMPLATE, "--variant", "alt1",
                          "-o", os.path.join(td, "legacy_out.pptx"))
            self.assertEqual(p.returncode, 2, p.stderr)
            self.assertTrue(p.stderr.startswith("エラー: "), p.stderr)
            self.assertFalse(os.path.exists(os.path.join(td, "legacy_out.pptx")))


def lab(c):
    def lin(x):
        x /= 255.0
        return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4
    r, g, b = (lin(v) for v in C.rgb(c))
    X = 0.4124564 * r + 0.3575761 * g + 0.1804375 * b
    Y = 0.2126729 * r + 0.7151522 * g + 0.0721750 * b
    Z = 0.0193339 * r + 0.1191920 * g + 0.9503041 * b
    def f(t):
        return t ** (1 / 3.0) if t > 216 / 24389.0 else (24389 / 27.0 * t + 16) / 116
    fx, fy, fz = f(X / 0.95047), f(Y / 1.0), f(Z / 1.08883)
    return (116 * fy - 16, 500 * (fx - fy), 200 * (fy - fz))


def delta_e(a, b):
    la, lb = lab(a), lab(b)
    return sum((x - y) ** 2 for x, y in zip(la, lb)) ** 0.5


class VariantDistinctnessTests(C.AccTestCase):
    def test_variant_distinctness(self):
        import itertools
        import design
        for tid in C.theme_ids():
            themes = {v: design.resolve_theme(tid, {"variant": v})[0] for v in design.VARIANT_IDS}
            for a, b in itertools.combinations(design.VARIANT_IDS, 2):
                with self.subTest(template=tid, pair=(a, b)):
                    ta, tb = themes[a], themes[b]
                    self.assertGreaterEqual(max(delta_e(ta["bg"], tb["bg"]),
                                                delta_e(ta["accent"], tb["accent"])), 10)
            for v, th in themes.items():
                with self.subTest(template=tid, variant=v):
                    line = th.get("line", th["accent2"])
                    self.assertGreaterEqual(max(delta_e(th["card"], th["bg"]), delta_e(line, th["bg"])), 10)


class AccentEndpointTests(C.AccTestCase):
    def test_accent_endpoints(self):
        import design
        for tid in C.theme_ids():
            for v in design.VARIANT_IDS:
                base, _ = design.resolve_theme(tid, {"variant": v})
                for col in ("#000000", "#FFFFFF"):
                    with self.subTest(template=tid, variant=v, accent=col):
                        theme, adj = design.resolve_theme(tid, {"variant": v, "accent": col})
                        for k in BG3:
                            self.assertGreaterEqual(C.contrast(theme["accent"], theme[k]), 4.5)
                        self.assertGreaterEqual(C.contrast(theme["on_accent"], theme["accent"]), 4.5)
                        if adj:
                            self.assertEqual(C.hexs(adj["accent"]["from"]), col)
                            self.assertEqual(C.rgb(adj["accent"]["to"]), C.rgb(theme["accent"]))
                        else:
                            self.assertEqual(C.rgb(theme["accent"]), C.rgb(col))
                            self.assertTrue(all(C.contrast(col, base[k]) >= 4.5 for k in BG3))

    def test_accent_impossible_raises_without_hanging(self):
        import signal
        import design
        theme, _ = design.resolve_theme("01_minimal_white", {})
        fmt = (lambda c: tuple(c)) if not isinstance(theme["bg"], str) else (lambda c: "#%02X%02X%02X" % tuple(c))
        bad = dict(theme)
        bad["bg"], bad["surface"], bad["card"] = fmt((0, 0, 0)), fmt((255, 255, 255)), fmt((128, 128, 128))

        def on_alarm(*_):
            raise AssertionError("adjust_accent が 10 秒以内に終了しない")
        old = signal.signal(signal.SIGALRM, on_alarm)
        signal.alarm(10)
        try:
            with self.assertRaises(ValueError) as cm:
                design.adjust_accent(bad, "#808080")
            self.assertEqual(cm.exception.details[0]["path"], "design.accent")
        finally:
            signal.alarm(0)
            signal.signal(signal.SIGALRM, old)

    def test_adjust_accent_satisfiable_returns_pair(self):
        import design
        theme, _ = design.resolve_theme("01_minimal_white", {})
        acc, adj = design.adjust_accent(theme, "#FFD400")
        self.assertTrue(adj)
        self.assertEqual(C.hexs(adj["accent"]["from"]), "#FFD400")
        self.assertEqual(C.rgb(adj["accent"]["to"]), C.rgb(acc))
        for k in BG3:
            self.assertGreaterEqual(C.contrast(acc, theme[k]), 4.5)


def solid_rgb(sh):
    try:
        if sh.fill.type == 1:
            return tuple(sh.fill.fore_color.rgb)
    except Exception:
        return None
    return None


def rendered_pairs(data):
    """{(slide, shape index, para, run): contrast}。背景 = 中心点を含む、自身以下の最前面の塗り図形(無ければスライド背景)。"""
    out = {}
    prs = C.prs_of(data)
    for si, slide in enumerate(prs.slides):
        shapes = list(slide.shapes)
        try:
            bg = tuple(slide.background.fill.fore_color.rgb)
        except Exception:
            bg = (255, 255, 255)
        for i, sh in enumerate(shapes):
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            cx, cy = sh.left + sh.width / 2, sh.top + sh.height / 2
            back = bg
            for j in range(i, -1, -1):
                o = shapes[j]
                if o.left <= cx <= o.left + o.width and o.top <= cy <= o.top + o.height:
                    c = solid_rgb(o)
                    if c is not None:
                        back = c
                        break
            for pi, p in enumerate(sh.text_frame.paragraphs):
                for ri, r in enumerate(p.runs):
                    if not r.text.strip():
                        continue
                    try:
                        col = tuple(r.font.color.rgb) if r.font.color.type is not None else None
                    except Exception:
                        col = None
                    if col is not None:
                        out[(si, i, pi, ri)] = C.contrast(col, back)
    return out


class RenderedContrastTests(C.AccTestCase):
    def test_rendered_contrast(self):
        for tid in C.theme_ids():
            default = rendered_pairs(C.gen(tid))
            self.assertTrue(default, "文字色が取得できない: " + tid)
            for v in ("alt1", "alt2", "alt3"):
                with self.subTest(template=tid, variant=v):
                    got = rendered_pairs(C.gen(tid, design={"variant": v}))
                    for key, ratio in got.items():
                        if default.get(key, 99) < 4.5:
                            continue
                        self.assertGreaterEqual(ratio, 4.5, key)


if __name__ == "__main__":
    unittest.main()
