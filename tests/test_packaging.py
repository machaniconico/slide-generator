"""配布物(package.json / requirements / make_dist / 起動スクリプト)の検査。"""
import json
import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import make_dist  # noqa: E402
from slidegen_version import __version__  # noqa: E402

with open(os.path.join(ROOT, "templates", "catalog.json"), encoding="utf-8") as _f:
    NATIVE = [e["id"] for e in json.load(_f)]


class PackageJsonTest(unittest.TestCase):  # A1
    def test_fields(self):
        with open(os.path.join(ROOT, "package.json"), encoding="utf-8") as f:
            pkg = json.load(f)
        self.assertEqual(pkg["scripts"]["test"], "python3 -m unittest discover -s tests")
        self.assertIs(pkg["private"], True)
        self.assertEqual(pkg["license"], "UNLICENSED")
        self.assertTrue(pkg["description"].strip())
        self.assertNotIn("main", pkg)
        self.assertEqual(pkg["version"], __version__)


class RequirementsTest(unittest.TestCase):  # A2
    def test_pinned(self):
        with open(os.path.join(ROOT, "requirements.txt"), encoding="utf-8") as f:
            lines = [l.strip() for l in f if l.strip() and not l.startswith("#")]
        self.assertTrue(lines)
        for l in lines:
            self.assertRegex(l, r"^[A-Za-z0-9_.-]+==[0-9][0-9A-Za-z.]*$")
        names = {l.split("==")[0].lower() for l in lines}
        self.assertEqual(names, {"python-pptx", "lxml", "flask", "werkzeug"})


class StartScriptTest(unittest.TestCase):  # A5
    def test_sh(self):
        path = os.path.join(ROOT, "start_web.sh")
        self.assertTrue(os.access(path, os.X_OK))
        if shutil.which("bash"):
            subprocess.run(["bash", "-n", path], check=True)


class StartScriptVenvTest(unittest.TestCase):  # A5 回帰: 既存 .venv を消さない
    def test_existing_venv_kept(self):
        tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, tmp, ignore_errors=True)
        shutil.copy(os.path.join(ROOT, "start_web.sh"), tmp)
        os.makedirs(os.path.join(tmp, ".venv"))
        keep = os.path.join(tmp, ".venv", "user.txt")
        with open(keep, "w") as f:
            f.write("mine")
        bindir = os.path.join(tmp, "bin")
        os.makedirs(bindir)
        fake = os.path.join(bindir, "python3")
        with open(fake, "w") as f:
            f.write("#!/bin/sh\nexit 1\n")
        os.chmod(fake, 0o755)
        env = dict(os.environ, PATH=bindir + os.pathsep + os.environ["PATH"])
        r = subprocess.run(["bash", os.path.join(tmp, "start_web.sh")], env=env,
                           capture_output=True, text=True, timeout=60)
        self.assertNotEqual(r.returncode, 0)
        self.assertTrue(os.path.exists(keep))
        self.assertIn(".venv", r.stdout)

    def test_failed_creation_cleans_only_own_venv(self):
        tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, tmp, ignore_errors=True)
        shutil.copy(os.path.join(ROOT, "start_web.sh"), tmp)
        bindir = os.path.join(tmp, "bin")
        os.makedirs(bindir)
        fake = os.path.join(bindir, "python3")
        with open(fake, "w") as f:
            f.write("#!/bin/sh\nmkdir -p .venv\nexit 1\n")
        os.chmod(fake, 0o755)
        env = dict(os.environ, PATH=bindir + os.pathsep + os.environ["PATH"])
        r = subprocess.run(["bash", os.path.join(tmp, "start_web.sh")], env=env,
                           capture_output=True, text=True, timeout=60)
        self.assertNotEqual(r.returncode, 0)
        self.assertFalse(os.path.exists(os.path.join(tmp, ".venv")))


    def test_broken_symlink_venv_kept(self):
        # .venv が存在しない宛先へのシンボリックリンク: 起動は失敗してよいがリンクは消さない
        tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, tmp, ignore_errors=True)
        shutil.copy(os.path.join(ROOT, "start_web.sh"), tmp)
        link = os.path.join(tmp, ".venv")
        target = os.path.join(tmp, "no-such-venv")
        os.symlink(target, link)
        bindir = os.path.join(tmp, "bin")
        os.makedirs(bindir)
        fake = os.path.join(bindir, "python3")
        with open(fake, "w") as f:
            f.write("#!/bin/sh\nexit 1\n")
        os.chmod(fake, 0o755)
        env = dict(os.environ, PATH=bindir + os.pathsep + os.environ["PATH"])
        r = subprocess.run(["bash", os.path.join(tmp, "start_web.sh")], env=env,
                           capture_output=True, text=True, timeout=60)
        self.assertNotEqual(r.returncode, 0)
        self.assertTrue(os.path.islink(link))
        self.assertEqual(os.readlink(link), target)
        self.assertFalse(os.path.exists(target))
        self.assertIn(".venv", r.stdout)


class GitignoreTest(unittest.TestCase):  # A6
    def test_entries(self):
        with open(os.path.join(ROOT, ".gitignore"), encoding="utf-8") as f:
            lines = {l.strip() for l in f}
        for e in ("dist/", ".goal-loop/", ".omc/", "session-handoff.txt", ".venv/"):
            self.assertIn(e, lines)

    def test_changelog_has_version(self):
        with open(os.path.join(ROOT, "CHANGELOG.md"), encoding="utf-8") as f:
            self.assertRegex(f.read(), r"(?m)^## %s\b" % re.escape(__version__))


class MakeDistTest(unittest.TestCase):  # A3
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        cls.zip_path = make_dist.build(ROOT, os.path.join(cls.tmp, "dist"))
        cls.top = "slide-generator-%s/" % __version__
        with zipfile.ZipFile(cls.zip_path) as zf:
            cls.names = zf.namelist()
            zf.extractall(os.path.join(cls.tmp, "x"))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_name_and_top(self):
        self.assertEqual(os.path.basename(self.zip_path), "slide-generator-%s.zip" % __version__)
        for n in self.names:
            self.assertTrue(n.startswith(self.top), n)

    def test_excluded(self):
        banned = (
            "Bold Isometric SEO Strategy Marketing Presentation.pptx",
            "One Page Business Case Report.pptx",
            "claude_ai_kit.zip", "template_pack_10.zip", "session-handoff.txt",
        )
        for n in self.names:
            rel = n[len(self.top):]
            parts = rel.split("/")
            self.assertFalse(set(parts) & set(banned), n)
            self.assertFalse(any(p.startswith((".goal-loop", ".omc", ".venv")) for p in parts), n)
            self.assertNotIn("__pycache__", parts, n)
            self.assertNotIn(parts[0], ("tests", "dist"), n)

    def test_included(self):
        want = ["templates/%s.pptx" % t for t in NATIVE] + [
            "templates/catalog.json", "web/index.html", "web_app.py", "README.md",
            "requirements.txt", "start_web.bat", "start_web.sh", "CHANGELOG.md",
            "slidegen_version.py", "EULA.md", "THIRD_PARTY_NOTICES.md",
        ]
        have = {n[len(self.top):] for n in self.names}
        for w in want:
            self.assertIn(w, have)
        self.assertIn("licenses/python/Flask.txt", have)

    def test_license_included_when_present(self):
        root = os.path.join(self.tmp, "fake")
        shutil.copytree(os.path.join(ROOT, "templates"), os.path.join(root, "templates"))
        shutil.copytree(os.path.join(ROOT, "web"), os.path.join(root, "web"))
        for f in make_dist.FILES:
            dst = os.path.join(root, f)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            if not os.path.exists(dst):
                shutil.copy(os.path.join(ROOT, f), dst)
        self.assertNotIn("LICENSE", make_dist.collect_files(root))
        with open(os.path.join(root, "LICENSE"), "w", encoding="utf-8") as f:
            f.write("x")
        self.assertIn("LICENSE", make_dist.collect_files(root))

    def test_hidden_and_junk_files_excluded(self):
        root = os.path.join(self.tmp, "fake2")
        for d in ("templates", "web", "templates/previews"):
            shutil.copytree(os.path.join(ROOT, d), os.path.join(root, d), dirs_exist_ok=True)
        for f in make_dist.FILES:
            dst = os.path.join(root, f)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            if not os.path.exists(dst):
                shutil.copy(os.path.join(ROOT, f), dst)
        junk = ["web/static/.omc/note.txt", "web/static/.hidden.png", "web/.DS_Store",
                "web/static/Thumbs.db", "web/static/app.js.bak.20260101", "web/static/app.js~",
                "templates/previews/.x/a.png", "templates/previews/01.png.orig", "web/static/notes.txt"]
        for j in junk:
            os.makedirs(os.path.dirname(os.path.join(root, j)), exist_ok=True)
            with open(os.path.join(root, j), "w") as f:
                f.write("x")
        got = make_dist.collect_files(root)
        for j in junk:
            self.assertNotIn(j, got)
        self.assertIn("web/static/app.js", got)

    def test_merge_junk_and_extra_templates_excluded(self):
        # 一時ディレクトリに複製して再現する(実リポジトリにはゴミを置かない)
        root = os.path.join(self.tmp, "fake3")
        for d in ("templates", "web"):
            shutil.copytree(os.path.join(ROOT, d), os.path.join(root, d), dirs_exist_ok=True)
        for f in make_dist.FILES:
            dst = os.path.join(root, f)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            if not os.path.exists(dst):
                shutil.copy(os.path.join(ROOT, f), dst)
        junk = ["web/static/app.BASE.1234.js", "web/static/app.LOCAL.1234.js",
                "web/static/app.REMOTE.1234.js", "web/static/app.BACKUP.1234.js",
                "web/static/style.css.orig", "web/static/app.js.rej", "web/static/app.bak.js",
                "web/static/app.tmp.js", "web/static/app~.js",
                "templates/01_minimal_white.bak.pptx", "templates/99_extra.pptx"]
        for j in junk:
            with open(os.path.join(root, j), "w") as f:
                f.write("x")
        got = make_dist.collect_files(root)  # 11 種目扱いで止まらないこと
        for j in junk:
            self.assertNotIn(j, got)
        with open(os.path.join(ROOT, "templates", "catalog.json"), encoding="utf-8") as f:
            want = {"templates/" + e["file"] for e in json.load(f)}
        self.assertEqual({g for g in got if g.endswith(".pptx")}, want)
        self.assertIn("web/static/app.js", got)

    def _fake_root(self, name):
        root = os.path.join(self.tmp, name)
        for d in ("templates", "web"):
            shutil.copytree(os.path.join(ROOT, d), os.path.join(root, d), dirs_exist_ok=True)
        for f in make_dist.FILES:
            dst = os.path.join(root, f)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            if not os.path.exists(dst):
                shutil.copy(os.path.join(ROOT, f), dst)
        return root

    def test_missing_required_file_keeps_existing_zip(self):
        # 必須ファイル欠落で失敗しても、既存 ZIP は 1 バイトも変わらず、一時ファイルも残らない
        root = self._fake_root("fake_missing")
        out = os.path.join(self.tmp, "dist_missing")
        zip_path = make_dist.build(root, out)
        with open(zip_path, "rb") as f:
            before = f.read()
        os.rename(os.path.join(root, "EULA.md"), os.path.join(root, "EULA.md.moved"))
        with self.assertRaises(SystemExit) as cm:
            make_dist.build(root, out)
        self.assertNotEqual(cm.exception.code, 0)
        with open(zip_path, "rb") as f:
            self.assertEqual(f.read(), before)
        self.assertEqual(os.listdir(out), [os.path.basename(zip_path)])

    def _write_notices(self, root, eula, notices):
        with open(os.path.join(root, "EULA.md"), "w", encoding="utf-8") as f:
            f.write(eula)
        with open(os.path.join(root, "THIRD_PARTY_NOTICES.md"), "w", encoding="utf-8") as f:
            f.write(notices)

    def _build_capturing(self, root, out, **kw):
        import contextlib
        import io
        err = io.StringIO()
        with contextlib.redirect_stderr(err):
            path = make_dist.build(root, out, **kw)
        return path, err.getvalue()

    def test_unfinished_eula_and_notices_warn_but_build(self):
        # EULA の [角括弧](リンクは除く)と第三者表記の「要確認」が残っていれば、ZIP は作るが stderr に「警告: 」と残数
        root = self._fake_root("fake_unfinished")
        self._write_notices(root, "本契約は[販売者名]と[購入者]の間で。詳細は[こちら](https://example.com)。\n",
                            "- 要確認: 配布元\n- ライセンスは要確認\n- 確認済み\n")
        self.assertEqual(make_dist.unfinished_counts(root), {"EULA.md": 2, "THIRD_PARTY_NOTICES.md": 2})
        zip_path, err = self._build_capturing(root, os.path.join(self.tmp, "dist_unfinished"))
        self.assertTrue(os.path.isfile(zip_path))
        lines = [ln for ln in err.splitlines() if ln.strip()]
        self.assertEqual(len(lines), 1, err)
        self.assertTrue(lines[0].startswith("警告: "), err)
        self.assertIn("2 件", lines[0])
        self.assertIn("「要確認」2 件", lines[0])

    def test_finished_eula_and_notices_build_quietly(self):
        root = self._fake_root("fake_finished")
        self._write_notices(root, "本契約は株式会社サンプルと購入者の間で。詳細は[こちら](https://example.com)。\n", "- 確認済み\n")
        zip_path, err = self._build_capturing(root, os.path.join(self.tmp, "dist_finished"), strict=True)
        self.assertTrue(os.path.isfile(zip_path))
        self.assertEqual(err, "")

    def test_strict_refuses_unfinished_and_keeps_existing_zip(self):
        root = self._fake_root("fake_strict")
        out = os.path.join(self.tmp, "dist_strict")
        self._write_notices(root, "記入済み\n", "確認済み\n")
        zip_path = make_dist.build(root, out, strict=True)
        with open(zip_path, "rb") as f:
            before = f.read()
        self._write_notices(root, "[販売者名]\n", "要確認\n")
        with self.assertRaises(SystemExit) as cm:
            make_dist.build(root, out, strict=True)
        self.assertNotEqual(cm.exception.code, 0)
        self.assertIn("EULA.md", str(cm.exception.code))
        with open(zip_path, "rb") as f:
            self.assertEqual(f.read(), before)
        self.assertEqual(os.listdir(out), [os.path.basename(zip_path)])

    def test_strict_flag_on_command_line(self):
        # python3 make_dist.py --strict は未記入が残っていれば終了コード 0 以外
        root = self._fake_root("fake_strict_cli")
        shutil.copy(os.path.join(ROOT, "make_dist.py"), os.path.join(root, "make_dist.py"))
        shutil.copy(os.path.join(ROOT, "slidegen_version.py"), os.path.join(root, "slidegen_version.py"))
        self._write_notices(root, "[販売者名]\n", "確認済み\n")
        proc = subprocess.run([sys.executable, "make_dist.py", "--strict"], cwd=root, capture_output=True,
                              text=True, encoding="utf-8", timeout=120)
        self.assertNotEqual(proc.returncode, 0)
        self.assertIn("EULA.md", proc.stderr)
        self.assertFalse(os.path.exists(os.path.join(root, "dist", "slide-generator-%s.zip" % __version__)))

    def test_web_bundle_equals_reference_set(self):
        # 同梱する web/ 配下 == index.html から(JS/CSS 経由も含め)参照される物 + API が返すプレビュー画像
        web = Path(ROOT) / "web"
        want = {"web/index.html"}
        html = (web / "index.html").read_text(encoding="utf-8")
        pending = ["web" + u for u in re.findall(r'(?:src|href)="(/static/[^"]+)"', html)]
        while pending:
            rel = pending.pop()
            if rel in want:
                continue
            want.add(rel)
            if rel.endswith((".js", ".css")):
                text = (Path(ROOT) / rel).read_text(encoding="utf-8")
                pending += ["web" + u for u in re.findall(r"""["'](/static/[^"']+)["']""", text)]
                pending += [posixpath.normpath(posixpath.join(posixpath.dirname(rel), u))
                            for u in re.findall(r"""\bfrom\s*["'](\.{1,2}/[^"']+)["']""", text)]
                # 動的 import("./vendor/...") も辿る(動画書き出しのライブラリ)
                pending += [posixpath.normpath(posixpath.join(posixpath.dirname(rel), u))
                            for u in re.findall(r"""\bimport\(\s*["'](\.{1,2}/[^"']+)["']\s*\)""", text)]
                if rel.endswith(".css"):
                    pending += [posixpath.normpath(posixpath.join(posixpath.dirname(rel), u))
                                for u in re.findall(r"""url\(["']?([^"')#:]+)""", text)]
        import web_app
        covers = web_app.app.test_client().get("/api/templates").get_json()["templates"]
        want |= {"web" + t["cover"] for t in covers}
        self.assertIn("web/static/width_table.js", want)
        self.assertIn("web/static/vendor/mp4-muxer-5.2.2.js", want)
        have = {n[len(self.top):] for n in self.names if n[len(self.top):].startswith("web/")}
        self.assertEqual(have, want)

    def test_unreferenced_static_files_excluded(self):
        root = self._fake_root("fake4")
        stray = ["web/static/app_BASE_1234.js", "web/static/app_LOCAL_1234.js", "web/static/app copy.js",
                 "web/static/old.css", "web/static/previews/99_unused.png", "web/static/notes.json",
                 "web/extra.html", "templates/previews/unused.png"]
        for j in stray:
            with open(os.path.join(root, j), "w") as f:
                f.write("x")
        got = make_dist.collect_files(root)
        for j in stray:
            self.assertNotIn(j, got)
        self.assertIn("web/static/app.js", got)
        self.assertIn("web/static/width_table.js", got)

    def test_width_table_json_bundled(self):
        self.assertIn(self.top + "data/width_table.json", self.names)

    def test_page_relative_static_urls_in_js_are_collected(self):
        root = self._fake_root("fake_rel")
        with open(os.path.join(root, "web", "static", "app.js"), "a", encoding="utf-8") as f:
            f.write('\nfetch("./static/theme.json");\nfetch(\'static/extra.json\');\n')
        for name in ("theme.json", "extra.json"):
            with open(os.path.join(root, "web", "static", name), "w") as f:
                f.write("{}")
        got = make_dist.collect_files(root)
        self.assertIn("web/static/theme.json", got)
        self.assertIn("web/static/extra.json", got)
        os.remove(os.path.join(root, "web", "static", "extra.json"))
        with self.assertRaises(SystemExit):
            make_dist.collect_files(root)

    def test_broken_reference_stops_build(self):
        root = self._fake_root("fake5")
        os.remove(os.path.join(root, "web", "static", "width_table.js"))
        with self.assertRaises(SystemExit):
            make_dist.collect_files(root)

    def test_generate_from_extracted_zip(self):
        d = os.path.join(self.tmp, "x", self.top.rstrip("/"))
        out = os.path.join(self.tmp, "out.pptx")
        r = subprocess.run(
            [sys.executable, "generate_from_json.py", "--template", "01_minimal", "--output", out],
            cwd=d, capture_output=True, text=True, timeout=300,
        )
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        from pptx import Presentation
        self.assertGreater(len(Presentation(out).slides), 0)


if __name__ == "__main__":
    unittest.main()
