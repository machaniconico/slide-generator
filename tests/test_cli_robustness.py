"""レーン C: 生成エンジンと CLI の堅牢化の受け入れテスト（C1〜C7）。

Run: python -m unittest discover -s tests -v
"""

import contextlib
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

from pptx import Presentation

import generate_from_template as gft
from generate_from_template import (MIN_FONT_PT, estimate_text_width,
                                    generate_presentation, list_templates, pick_template)
from slidegen_version import __version__

ROOT = Path(__file__).resolve().parents[1]
CLI = str(ROOT / "generate_from_json.py")
CANVA_FILES = ("Bold Isometric SEO Strategy Marketing Presentation.pptx",
               "One Page Business Case Report.pptx")


def run_cli(*args, env=None, cwd=None):
    full_env = dict(os.environ)
    if env:
        full_env.update(env)
    return subprocess.run([sys.executable, CLI, *args], capture_output=True, text=True,
                          encoding="utf-8", env=full_env, cwd=cwd, timeout=120)


def load_content():
    return json.loads((ROOT / "content.json").read_text(encoding="utf-8"))


def style_fingerprint(path):
    """判定可能なスタイル指標: 各ランの (フォント名, 色, サイズ) と全テキスト"""
    marks = []
    for slide in Presentation(path).slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    color = run.font.color.rgb if run.font.color and run.font.color.type else None
                    size = run.font.size.pt if run.font.size else None
                    marks.append((run.text, run.font.name, str(color), size))
    return marks


class CliErrorTests(unittest.TestCase):
    def assert_clean_failure(self, proc):
        self.assertEqual(proc.returncode, 2, proc.stderr)
        self.assertNotIn("Traceback", proc.stderr)
        lines = [ln for ln in proc.stderr.splitlines() if ln.strip()]
        self.assertTrue(1 <= len(lines) <= 2, proc.stderr)
        self.assertIn("エラー", proc.stderr)

    def write(self, tmp, text):
        path = Path(tmp) / "in.json"
        path.write_text(text, encoding="utf-8")
        return str(path)

    def test_c1_missing_input_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            proc = run_cli("-i", str(Path(tmp) / "nothing.json"), "-o", str(Path(tmp) / "o.pptx"))
        self.assert_clean_failure(proc)

    def test_c1_invalid_json(self):
        with tempfile.TemporaryDirectory() as tmp:
            proc = run_cli("-i", self.write(tmp, "{not json"), "-o", str(Path(tmp) / "o.pptx"))
        self.assert_clean_failure(proc)

    def test_c1_empty_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            proc = run_cli("-i", self.write(tmp, ""), "-o", str(Path(tmp) / "o.pptx"))
        self.assert_clean_failure(proc)

    def test_c1_missing_required_field(self):
        data = load_content()
        del data["subtitle"]
        with tempfile.TemporaryDirectory() as tmp:
            proc = run_cli("-i", self.write(tmp, json.dumps(data, ensure_ascii=False)),
                           "-o", str(Path(tmp) / "o.pptx"))
        self.assert_clean_failure(proc)
        self.assertIn("subtitle", proc.stderr)


class ReviewFixTests(CliErrorTests):
    """レビュー差し戻し分(R1〜R5)の回帰テスト"""

    def test_r1_deeply_nested_json_is_clean_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = self.write(tmp, "[" * 2000 + "]" * 2000)
            proc = run_cli("-i", path, "-o", str(Path(tmp) / "o.pptx"))
        self.assert_clean_failure(proc)

    def test_r2_wrong_types_are_clean_errors(self):
        from native_templates import validate_content
        cases = []
        extra = load_content()
        extra["sections"][0]["slides"][0]["cards"] = 1
        cases.append(("overview に余分な cards:数値", extra, True))
        extra2 = load_content()
        extra2["sections"][0]["slides"][0]["stats"] = "x"
        cases.append(("overview に余分な stats:文字列", extra2, True))
        bad_cards = load_content()
        bad_cards["sections"][1]["slides"][0]["cards"] = 1
        cases.append(("cards が数値", bad_cards, False))
        bad_str = load_content()
        bad_str["sections"][0]["slides"][0]["detail"] = {"a": 1}
        cases.append(("detail が dict", bad_str, False))
        for label, data, valid in cases:
            with self.subTest(label), tempfile.TemporaryDirectory() as tmp:
                if not valid:
                    with self.assertRaises(ValueError):
                        validate_content(data)
                proc = run_cli("-i", self.write(tmp, json.dumps(data, ensure_ascii=False)),
                               "-o", str(Path(tmp) / "o.pptx"))
                if valid:
                    self.assertNotIn("Traceback", proc.stderr)
                    self.assertIn(proc.returncode, (0, 2))
                else:
                    self.assert_clean_failure(proc)

    def test_r3_unknown_template_name_is_clean_error(self):
        proc = run_cli("-t", "存在しない名前", "-o", os.devnull)
        self.assert_clean_failure(proc)
        proc = subprocess.run([sys.executable, str(ROOT / "generate_from_template.py"), "存在しない名前"],
                              capture_output=True, text=True, encoding="utf-8", cwd=tempfile.gettempdir())
        self.assert_clean_failure(proc)

    def test_r4_native_fit_never_below_floor(self):
        from pptx.util import Pt, Emu
        shape = mock.Mock()
        shape.width = Emu(int(40 * 12700))   # 余白 7.2pt×2 を引いて内寸を小さくする
        shape.height = Emu(int(30 * 12700))
        tf = shape.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(int(10 * 12700))
        with self.assertLogs("generate_from_template", level="WARNING") as logs:
            out = gft.calc_native_fit_size(shape, "長" * 40, Pt(10.25))
        self.assertGreaterEqual(out.pt, MIN_FONT_PT)
        self.assertFalse(any("9.75" in m for m in logs.output))
        # 元サイズが下限未満の図形は元サイズを維持し、縮小しない
        small = gft.calc_native_fit_size(shape, "長" * 40, Pt(8))
        self.assertEqual(small.pt, 8)

    def test_r5_halfwidth_kana_is_half_width(self):
        self.assertAlmostEqual(estimate_text_width("ｱ", 10), 5)
        self.assertAlmostEqual(estimate_text_width("ア", 10), 10)
        self.assertLess(estimate_text_width("ｱ", 10), estimate_text_width("ア", 10))


class VersionTests(unittest.TestCase):
    def test_c2_version_flag(self):
        proc = run_cli("--version")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn(__version__, proc.stdout)


class ReproducibilityTests(unittest.TestCase):
    def generate_cli(self, tmp, name, *args):
        out = str(Path(tmp) / name)
        proc = run_cli("-o", out, *args)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        return proc, out

    def test_c3_default_is_deterministic(self):
        with tempfile.TemporaryDirectory() as tmp:
            p1, o1 = self.generate_cli(tmp, "a.pptx")
            p2, o2 = self.generate_cli(tmp, "b.pptx")
            self.assertEqual(p1.stdout.count("テンプレート:"), 1)
            self.assertEqual([l for l in p1.stdout.splitlines() if l.startswith("テンプレート:")],
                             [l for l in p2.stdout.splitlines() if l.startswith("テンプレート:")])
            self.assertEqual(style_fingerprint(o1), style_fingerprint(o2))
        self.assertEqual(pick_template(), pick_template())

    def test_c3_seed_is_reproducible_and_random_varies(self):
        self.assertEqual(pick_template(randomize=True, seed=7), pick_template(randomize=True, seed=7))
        picks = {pick_template(randomize=True, seed=s) for s in range(30)}
        self.assertGreater(len(picks), 1)
        with tempfile.TemporaryDirectory() as tmp:
            _, o1 = self.generate_cli(tmp, "a.pptx", "--random", "--seed", "3")
            _, o2 = self.generate_cli(tmp, "b.pptx", "--random", "--seed", "3")
            self.assertEqual(style_fingerprint(o1), style_fingerprint(o2))

    def test_c3_legacy_default_style_is_deterministic(self):
        # Canva 由来テンプレートが無い環境(販売物)では一覧に出ないことを検証する
        if not (ROOT / "templates" / CANVA_FILES[0]).exists():
            self.assertNotIn(CANVA_FILES[0], gft.list_templates())
            with self.assertRaises(FileNotFoundError):
                gft.pick_template(CANVA_FILES[0])
            return
        content = load_content()
        with tempfile.TemporaryDirectory() as tmp, contextlib.redirect_stdout(io.StringIO()):
            src = str(ROOT / "templates" / CANVA_FILES[0])
            a = generate_presentation(src, copy.deepcopy(content), str(Path(tmp) / "a.pptx"))
            b = generate_presentation(src, copy.deepcopy(content), str(Path(tmp) / "b.pptx"))
            self.assertEqual(style_fingerprint(a), style_fingerprint(b))


class AutoShrinkFloorTests(unittest.TestCase):
    def test_c4_floor_is_10pt_and_warns(self):
        self.assertEqual(MIN_FONT_PT, 10)
        content = load_content()
        content["title_top"] = "あ" * 400
        content["sections"][0]["slides"][0]["detail"] = "長" * 2000
        for template_id in ("01_minimal_white", "05_midnight_tech"):
            with self.subTest(template=template_id), tempfile.TemporaryDirectory() as tmp:
                out = str(Path(tmp) / "o.pptx")
                with contextlib.redirect_stdout(io.StringIO()), \
                        self.assertLogs("generate_from_template", level="WARNING") as logs:
                    generate_presentation(str(ROOT / "templates" / f"{template_id}.pptx"), content, out)
                self.assertTrue(any("収まりません" in m for m in logs.output))
                sizes = [m[3] for m in style_fingerprint(out) if m[0].strip()]
                self.assertTrue(sizes)
                for size in sizes:
                    if size is not None:
                        self.assertGreaterEqual(size, 10)


class TextWidthTests(unittest.TestCase):
    def test_c5_east_asian_emoji_and_combining(self):
        w = lambda t: estimate_text_width(t, 10)
        self.assertGreater(w("あいう"), w("ABC"))
        self.assertAlmostEqual(w("あいう"), 30)
        # 絵文字は全角相当(ZWJ 連結は構成絵文字3つ分)で ABC より広く、ZWJ・異体字セレクタは幅0
        self.assertGreater(w("👨‍👩‍👧"), w("ABC"))
        self.assertAlmostEqual(w("👨‍👩‍👧"), 30)
        self.assertAlmostEqual(w("👨‍👩‍👧"), w("あいう"))
        self.assertAlmostEqual(w("❤️"), w("❤"))
        # 結合文字は幅0: e + 結合アクセントは e 単体と同じ
        self.assertAlmostEqual(w("é"), w("e"))
        self.assertAlmostEqual(w("é"), w("é"))


class BroadExceptTests(unittest.TestCase):
    def test_c6_broken_template_is_warned_not_swallowed_silently(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad = Path(tmp) / "broken.pptx"
            bad.write_bytes(b"not a zip")
            with self.assertLogs("generate_from_template", level="WARNING") as logs:
                self.assertFalse(gft._is_native_file(str(bad)))
            self.assertTrue(any("broken.pptx" in m for m in logs.output))
            # 想定外の例外型は握りつぶさない
            with mock.patch.object(gft, "Presentation", side_effect=RuntimeError("想定外")):
                with self.assertRaises(RuntimeError):
                    gft._is_native_file(str(bad))


class WithoutCanvaTemplatesTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.tdir = Path(cls.tmp.name) / "templates"
        shutil.copytree(ROOT / "templates", cls.tdir,
                        ignore=shutil.ignore_patterns(*CANVA_FILES))

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_c7_fixture_has_no_canva_files(self):
        for name in CANVA_FILES:
            self.assertFalse((self.tdir / name).exists())

    def test_c7_list_and_default_pick_in_process(self):
        with mock.patch.object(gft, "TEMPLATES_DIR", str(self.tdir)):
            names = list_templates()
            catalog = json.loads((ROOT / "templates" / "catalog.json").read_text(encoding="utf-8"))
            self.assertEqual(len(names), len(catalog))
            self.assertTrue(all(n[:2].isdigit() for n in names))
            self.assertIn(Path(pick_template()).name, names)
            self.assertIn(Path(pick_template(randomize=True, seed=1)).name, names)

    def test_c7_cli_list_and_default_generation(self):
        env = {"SLIDEGEN_TEMPLATES_DIR": str(self.tdir)}
        listing = run_cli("--list", env=env)
        self.assertEqual(listing.returncode, 0, listing.stderr)
        self.assertNotIn("Bold Isometric", listing.stdout)
        self.assertNotIn("One Page", listing.stdout)
        with tempfile.TemporaryDirectory() as out_dir:
            out = str(Path(out_dir) / "o.pptx")
            proc = run_cli("-o", out, env=env)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            self.assertTrue(Path(out).exists())
            line = [l for l in proc.stdout.splitlines() if l.startswith("テンプレート:")][0]
            self.assertRegex(line, r"テンプレート: \d\d_")



class TopLevelTypeCliTests(unittest.TestCase):
    def test_t1_non_string_style_color_exit_2(self):
        with tempfile.TemporaryDirectory() as tmp:
            for key in ("style", "color"):
                for bad in ([], {}, 1, True):
                    with self.subTest(key=key, bad=bad):
                        content = load_content()
                        content[key] = bad
                        path = Path(tmp) / "in.json"
                        path.write_text(json.dumps(content, ensure_ascii=False), encoding="utf-8")
                        proc = run_cli("-i", str(path), "-o", str(Path(tmp) / "o.pptx"))
                        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
                        self.assertIn(key, proc.stderr)
                        self.assertNotIn("Traceback", proc.stderr)
                        self.assertFalse((Path(tmp) / "o.pptx").exists())


class OutputPathErrorTests(CliErrorTests):
    def test_o1_output_is_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            proc = run_cli("-o", tmp)
            self.assert_clean_failure(proc)
            self.assertIn("ディレクトリ", proc.stderr)
            self.assertEqual(os.listdir(tmp), [])

    def test_o1_output_parent_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            proc = run_cli("-o", str(Path(tmp) / "no" / "such" / "out.pptx"))
            self.assert_clean_failure(proc)
            self.assertIn("存在しません", proc.stderr)

    def test_o1_output_not_writable(self):
        self.assertNotEqual(os.geteuid(), 0, "root では書込権限の拒否を再現できない")
        with tempfile.TemporaryDirectory() as tmp:
            ro = Path(tmp) / "ro"
            ro.mkdir()
            ro.chmod(0o500)
            try:
                proc = run_cli("-o", str(ro / "out.pptx"))
            finally:
                ro.chmod(0o700)
            self.assert_clean_failure(proc)
            self.assertIn("権限", proc.stderr)
            self.assertFalse((ro / "out.pptx").exists())

    def test_o1_oserror_during_save_is_clean(self):
        # 事前検査をすり抜ける入出力エラー(書込中のディスク不足等)もトレースバックにしない
        import generate_from_json as gfj
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(gfj, "generate_presentation", side_effect=OSError(28, "No space left on device")), \
                mock.patch.object(sys, "argv", ["generate_from_json.py", "-o", str(Path(tmp) / "o.pptx")]), \
                contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()) as err:
            with self.assertRaises(SystemExit) as cm:
                gfj.main()
        self.assertEqual(cm.exception.code, 2)
        self.assertIn("エラー: ファイルを読み書きできません", err.getvalue())


class ExperimentalNoticeTests(unittest.TestCase):
    """SPEC §11: 試験的な動き(standard / presenter)・配色(alt1〜alt3)は stderr に「注意: 」1 行、終了 0。出力は変えない"""

    def run_case(self, flags=(), design=None):
        with tempfile.TemporaryDirectory() as tmp:
            args = ["-o", str(Path(tmp) / "o.pptx"), *flags]
            if design is not None:
                content = load_content()
                content["design"] = design
                path = Path(tmp) / "in.json"
                path.write_text(json.dumps(content, ensure_ascii=False), encoding="utf-8")
                args = ["-i", str(path), *args]
            proc = run_cli(*args)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            self.assertTrue((Path(tmp) / "o.pptx").exists())
            return [ln for ln in proc.stderr.splitlines() if ln.startswith("注意: ")]

    def test_experimental_flags_and_json_design_print_one_notice(self):
        cases = [("animation", "standard"), ("animation", "presenter"),
                 ("variant", "alt1"), ("variant", "alt2"), ("variant", "alt3")]
        for key, value in cases:
            with self.subTest(path="flag", key=key, value=value):
                lines = self.run_case(flags=("--" + key, value))
                self.assertEqual(len(lines), 1, lines)
                self.assertIn(value, lines[0])
            with self.subTest(path="json", key=key, value=value):
                lines = self.run_case(design={key: value})
                self.assertEqual(len(lines), 1, lines)
                self.assertIn(value, lines[0])

    def test_non_experimental_settings_print_no_notice(self):
        cases = [("animation", "none"), ("animation", "subtle"), ("variant", "default")]
        for key, value in cases:
            with self.subTest(path="flag", key=key, value=value):
                self.assertEqual(self.run_case(flags=("--" + key, value)), [])
            with self.subTest(path="json", key=key, value=value):
                self.assertEqual(self.run_case(design={key: value}), [])
        self.assertEqual(self.run_case(), [])


if __name__ == "__main__":
    unittest.main()
