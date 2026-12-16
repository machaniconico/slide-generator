"""配布 ZIP を作る: python make_dist.py  ->  dist/slide-generator-<version>.zip

ホワイトリスト + 参照ベース。FILES に列挙したファイルと、そこから実際に参照される
ファイル(web/index.html → JS/CSS → import/fetch 先、templates/README.md → 画像、
catalog.json → テンプレートとプレビュー画像)だけを同梱する。ディレクトリを丸ごと
拾わないので、作業ファイル(マージ残骸・バックアップ等)は名前に関係なく入らない。
"""
import json
import os
import posixpath
import re
import sys
import tempfile
import zipfile

from slidegen_version import __version__

ROOT = os.path.dirname(os.path.abspath(__file__))

# 同梱する個別ファイル(存在しないとエラー)
FILES = [
    "README.md", "CHANGELOG.md", "INSTRUCTIONS.md", "WEB_APP.md",
    "EULA.md", "THIRD_PARTY_NOTICES.md",   # 使用許諾と第三者ライセンス表記(無ければ配布物を作らない)
    "requirements.txt", "start_web.bat", "start_web.sh",
    "slidegen_version.py", "web_app.py",
    "generate_from_json.py", "generate_from_template.py",
    "native_templates.py", "build_templates.py",
    "design.py", "animation.py", "visual_3d.py",
    "content.json", "content_schema.json",
    "templates/README.md", "templates/catalog.json",
    "fonts/README.md",
    "data/width_table.json",   # 生成側 char_width_factor が引く文字幅表(tools/gen_width_table.py が生成)
]
# 同梱書体(SIL OFL 1.1)。利用者が PowerPoint 用にインストールする TTF と、各書体のライセンス全文。
# 明示リスト(ディレクトリを丸ごと拾わない)。Web プレビュー用の woff2 は web/static/fonts.css の url() から辿る
FONT_FILES = [
    "BIZUDPGothic-Bold.ttf", "BIZUDPGothic-Regular.ttf", "DelaGothicOne-Regular.ttf",
    "MPLUSRounded1c-Bold.ttf", "MPLUSRounded1c-Regular.ttf",
    "NotoSansJP-Bold.ttf", "NotoSansJP-Regular.ttf",
    "ShipporiMincho-Bold.ttf", "ShipporiMincho-Regular.ttf",
    "ZenMaruGothic-Bold.ttf", "ZenMaruGothic-Regular.ttf",
]
FONT_LICENSES = [
    "OFL-bizudpgothic.txt", "OFL-delagothicone.txt", "OFL-mplusrounded1c.txt",
    "OFL-notosansjp.txt", "OFL-shipporimincho.txt", "OFL-zenmarugothic.txt",
]
FILES += ["fonts/" + n for n in FONT_FILES] + ["fonts/licenses/" + n for n in FONT_LICENSES]
# Python 依存のライセンス全文(licenses/python/。利用者が pip install する依存の参考として同梱)
PY_LICENSES = [
    "Flask", "Jinja2", "MarkupSafe", "Werkzeug", "blinker", "click", "itsdangerous", "lxml",
    "pillow", "python-pptx", "typing_extensions", "xlsxwriter",
]
FILES += ["licenses/python/%s.txt" % n for n in PY_LICENSES]
# ネイティブテンプレートは templates/catalog.json の "file" に載っている物だけを同梱する
# (Canva 由来の第三者テンプレートや .bak.pptx 等の作業ファイルは catalog に無いので入らない)
# 参照解析の起点。ここから辿れるファイルだけを同梱する
REFERENCE_ROOTS = ["web/index.html", "templates/README.md"]
# web_app.api_templates が "/static/previews/<id>.png" を返す(静的な参照が無いのでここで明示)
CATALOG_PREVIEW = "web/static/previews/%s.png"
# ルートに存在すれば同梱する任意ファイル
OPTIONAL = ["LICENSE", "LICENSE.txt", "LICENSE.md"]

# 拡張子ごとの参照の書き方。.md は画像リンクだけを辿る(第三者テンプレートへのリンクは辿らない)
_REF_PATTERNS = {
    ".html": [r"""\b(?:src|href)\s*=\s*["']([^"']+)["']"""],
    ".js": [r"""\bimport\s*(?:[\w$*{}\s,]+\sfrom\s*)?["']([^"']+)["']""",
            r"""\bimport\(\s*["']([^"']+)["']\s*\)""",
            r"""["'](/static/[^"']*)["']"""],
    ".css": [r"""url\(\s*["']?([^"')]+?)["']?\s*\)""", r"""@import\s+["']([^"']+)["']"""],
    ".md": [r"""\]\(([^)\s]+\.(?:png|jpe?g|gif|svg|webp))\)"""],
}
# JS 内の fetch("./static/x.json") / "static/x.json" のようなページ相対 URL。fetch 等の相対 URL は
# モジュールではなくページ(/ = web/index.html)基準で解決されるので /static/... として扱う
_JS_PAGE_RELATIVE = r"""["'](?:\./)?(static/[^"']*)["']"""


def _resolve_ref(src_rel, ref):
    """参照文字列を同梱対象の相対パスにする。外部 URL・API・データ URI は None。"""
    ref = ref.split("#", 1)[0].split("?", 1)[0]
    if not ref or re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", ref) or ref.startswith("//"):
        return None
    if ref.startswith("/static/"):
        return "web" + ref                      # Flask の static_url_path=/static → web/static
    if ref.startswith("/"):
        return None                             # /api/... や / はファイルではない
    return posixpath.normpath(posixpath.join(posixpath.dirname(src_rel), ref))


def referenced_files(root, start_files=None):
    """起点ファイルから参照を辿り、参照されたファイルの相対パス集合を返す(起点を含む)。

    参照先が存在しない・リポジトリ外を指す場合は止める(壊れた参照を配布しない)。
    """
    seen = set()
    stack = list(REFERENCE_ROOTS if start_files is None else start_files)
    while stack:
        rel = stack.pop()
        if rel in seen:
            continue
        full = os.path.join(root, rel)
        if rel.startswith("../") or not os.path.isfile(full):
            raise SystemExit("参照先のファイルがありません: %s" % rel)
        seen.add(rel)
        patterns = _REF_PATTERNS.get(os.path.splitext(rel)[1].lower())
        if not patterns:
            continue
        with open(full, encoding="utf-8") as f:
            text = f.read()
        refs = [ref for pat in patterns for ref in re.findall(pat, text)]
        if rel.endswith(".js"):
            refs += ["/" + ref for ref in re.findall(_JS_PAGE_RELATIVE, text)]
        for ref in refs:
            target = _resolve_ref(rel, ref)
            if target is not None and target not in seen:
                stack.append(target)
    return seen


def _catalog(root):
    """templates/catalog.json の (id, テンプレートファイル名) 一覧を返す。"""
    with open(os.path.join(root, "templates", "catalog.json"), encoding="utf-8") as f:
        catalog = json.load(f)
    out = []
    for entry in catalog:
        tid = entry.get("id") if isinstance(entry, dict) else None
        name = entry.get("file") if isinstance(entry, dict) else None
        if not isinstance(tid, str) or not re.fullmatch(r"[A-Za-z0-9_-]+", tid):
            raise SystemExit("catalog.json の id が不正です: %r" % (tid,))
        if (not isinstance(name, str) or name != os.path.basename(name) or "\\" in name
                or not name.endswith(".pptx")):
            raise SystemExit("catalog.json のテンプレートファイル名が不正です: %r" % (name,))
        out.append((tid, name))
    return out


def collect_files(root=ROOT):
    """同梱するファイルの相対パス一覧(昇順)を返す。"""
    files = list(FILES)
    catalog = _catalog(root)
    templates = sorted({name for _, name in catalog})
    if not templates or len(templates) != len(catalog):
        raise SystemExit("catalog.json のテンプレートが空か、id とファイルが 1 対 1 ではありません: %r" % (templates,))
    files += ["templates/" + n for n in templates]
    files += [CATALOG_PREVIEW % tid for tid, _ in catalog]
    files += sorted(referenced_files(root))
    files += [n for n in OPTIONAL if os.path.isfile(os.path.join(root, n))]
    missing = [f for f in files if not os.path.isfile(os.path.join(root, f))]
    if missing:
        raise SystemExit("同梱するファイルがありません: %s" % ", ".join(missing))
    return sorted(set(files))


# 販売前に埋める空欄: EULA.md の [角括弧](Markdown のリンク [文字](URL) は除く)と THIRD_PARTY_NOTICES.md の「要確認」
_EULA_BLANK = re.compile(r"\[[^\]\n]+\](?!\()")


def unfinished_counts(root=ROOT):
    """{"EULA.md": 空欄の数, "THIRD_PARTY_NOTICES.md": 「要確認」の数} を返す。"""
    with open(os.path.join(root, "EULA.md"), encoding="utf-8") as f:
        eula = len(_EULA_BLANK.findall(f.read()))
    with open(os.path.join(root, "THIRD_PARTY_NOTICES.md"), encoding="utf-8") as f:
        notices = f.read().count("要確認")
    return {"EULA.md": eula, "THIRD_PARTY_NOTICES.md": notices}


def _unfinished_message(counts):
    return "EULA.md の [角括弧] の空欄 %d 件、THIRD_PARTY_NOTICES.md の「要確認」%d 件が残っています" % (
        counts["EULA.md"], counts["THIRD_PARTY_NOTICES.md"])


def build(root=ROOT, out_dir=None, strict=False):
    """配布 ZIP を作る。EULA / 第三者表記に未記入が残っていれば stderr に「警告: 」を出す。
    strict=True なら未記入が残っている時は ZIP を作らずに終了する(既存 ZIP は変えない)。"""
    out_dir = out_dir or os.path.join(root, "dist")
    top = "slide-generator-%s" % __version__
    files = collect_files(root)  # 必須ファイルの検査は ZIP を開く前に行う(失敗しても既存 ZIP に触れない)
    counts = unfinished_counts(root)
    if any(counts.values()):
        if strict:
            raise SystemExit("エラー: " + _unfinished_message(counts) + "。記入してから作り直してください。")
        print("警告: " + _unfinished_message(counts) + "。販売前に記入してください。", file=sys.stderr)
    os.makedirs(out_dir, exist_ok=True)
    zip_path = os.path.join(out_dir, top + ".zip")
    fd, tmp_path = tempfile.mkstemp(prefix=top + ".", suffix=".tmp", dir=out_dir)
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for rel in files:
                info = zipfile.ZipInfo.from_file(os.path.join(root, rel), "%s/%s" % (top, rel))
                info.compress_type = zipfile.ZIP_DEFLATED
                with open(os.path.join(root, rel), "rb") as f:
                    zf.writestr(info, f.read())
        os.replace(tmp_path, zip_path)
    except BaseException:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise
    return zip_path


if __name__ == "__main__":
    path = build(strict="--strict" in sys.argv[1:])
    print("作成しました: %s" % os.path.relpath(path, ROOT))
    sys.exit(0)
