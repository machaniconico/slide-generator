"""テンプレートのプレビュー画像を作り直す開発用ツール(製品の実行には不要)。

PPTX → PDF(LibreOffice)→ 画像(pymupdf)→ 合成(Pillow)の順で、次を生成する。
  templates/previews/<id>.png   全10枚の一覧(1600px 幅、2 列 × 5 段、見出しと 01〜10 の番号付き)
  templates/previews/catalog.png  全テンプレートの表紙一覧(2 列)
  web/static/previews/<id>.png    Web 画面の表紙サムネイル(--web-covers または --premium 指定時、864x486)

--premium は同梱フォントと Pillow で立体背景の一覧と表紙を生成する。他のモードでは pymupdf が必要。
LibreOffice の soffice は環境変数 SOFFICE で指定する(未指定なら PATH の soffice)。

  python3 tools/render_previews.py --premium
  SOFFICE=/path/to/soffice python3 tools/render_previews.py --ids 11_calm_clinic 12_startup_pitch
  SOFFICE=... python3 tools/render_previews.py --catalog-only   # catalog.png だけ作り直す
  SOFFICE=... python3 tools/render_previews.py --web-covers --ids 11_calm_clinic

--ids を省くと catalog.json の全件を作り直す。既存の画像だけ残したい時は --ids で対象を絞ること。
Yu Gothic / Yu Mincho が無い環境では LibreOffice が代替フォントで描くため、字形は実機の PowerPoint と少し違う。
"""
import argparse
import base64
import json
import os
import shutil
import subprocess
import sys
import tempfile
from io import BytesIO

from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATES = os.path.join(ROOT, "templates")
PREVIEWS = os.path.join(TEMPLATES, "previews")
WEB_PREVIEWS = os.path.join(ROOT, "web", "static", "previews")

CANVAS_W = 1600
BG = (233, 233, 236)
INK = (28, 28, 32)
LABEL = (70, 70, 76)
MARGIN = 24
GAP = 32
SLIDE_W = (CANVAS_W - 2 * MARGIN - GAP) // 2  # 760
SLIDE_H = SLIDE_W * 9 // 16                    # 427
TOP = 58
PITCH = 478
NUMBER_WORDS = {10: "TEN", 15: "FIFTEEN", 20: "TWENTY", 25: "TWENTY-FIVE"}


def _font(size, bold=False):
    bundled = os.path.join(ROOT, "fonts", "NotoSansJP-" + ("Bold" if bold else "Regular") + ".ttf")
    if os.path.isfile(bundled):
        return ImageFont.truetype(bundled, size)
    for name in ("Yu Gothic:bold" if bold else "Yu Gothic", "DejaVu Sans:bold" if bold else "DejaVu Sans"):
        try:
            path = subprocess.run(["fc-match", "-f", "%{file}", name], capture_output=True,
                                  text=True, timeout=20).stdout.strip()
            if path:
                return ImageFont.truetype(path, size)
        except (OSError, subprocess.SubprocessError):
            pass
    return ImageFont.load_default()


def _convert(pptx_paths, workdir):
    soffice = os.environ.get("SOFFICE") or shutil.which("soffice")
    if not soffice:
        raise SystemExit("soffice が見つかりません。環境変数 SOFFICE で指定してください。")
    profile = os.path.join(workdir, "profile")
    cmd = [soffice, "-env:UserInstallation=file://" + profile, "--headless",
           "--convert-to", "pdf", "--outdir", workdir] + list(pptx_paths)
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=900)
    if proc.returncode != 0:
        raise SystemExit("LibreOffice の変換に失敗しました:\n" + proc.stderr)


def _pages(pdf_path, width):
    """PDF の各ページを幅 width の RGB 画像にする(2 倍で描いて縮小)。"""
    out = []
    import pymupdf as fitz
    with fitz.open(pdf_path) as doc:
        for page in doc:
            zoom = 2.0 * width / page.rect.width
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            out.append(img.resize((width, width * 9 // 16), Image.LANCZOS))
    return out


def _label_for(entry):
    return entry["id"].replace("_", " ", 1).upper().replace("_", " ")


def _sheet(title, items, label_numbers):
    """items = [(画像, ラベル)] を 2 列で並べる。"""
    rows = (len(items) + 1) // 2
    sheet = Image.new("RGB", (CANVAS_W, TOP + rows * PITCH + 2), BG)
    draw = ImageDraw.Draw(sheet)
    draw.text((MARGIN, 14), title, font=_font(26, True), fill=INK)
    f = _font(20)
    for i, (img, label) in enumerate(items):
        x = MARGIN + (i % 2) * (SLIDE_W + GAP)
        y = TOP + (i // 2) * PITCH
        sheet.paste(img, (x, y))
        draw.text((x, y + SLIDE_H + 8), label, font=f, fill=LABEL)
    return sheet


def _scene_pages(tid):
    """Draw the native 3D layouts from their Web scene at twice thumbnail size."""
    from web_app import build_scene

    scene = build_scene(tid)
    scale = 1728 / scene["width"]
    for slide in scene["slides"]:
        page = Image.new("RGB", (1728, 972), slide["background"])
        draw = ImageDraw.Draw(page)
        for el in slide["elements"]:
            x, y, w, h = (el[k]*scale for k in ("x", "y", "w", "h"))
            box = (x, y, x+w, y+h)
            stroke = max(1, round((el.get("lineWidth") or 1)*scale))
            if el["kind"] == "image":
                raw = base64.b64decode(el["src"].split(",", 1)[1])
                with Image.open(BytesIO(raw)) as img:
                    page.paste(img.resize((round(w), round(h)), Image.Resampling.LANCZOS),
                               (round(x), round(y)))
            elif el["kind"] == "line":
                draw.line(box, el["line"], stroke)
            elif el["kind"] == "rect":
                draw.rectangle(box, el["fill"], el["line"], stroke)
            elif el["kind"] == "text":
                family = "ShipporiMincho" if el["fontFamily"] == "Yu Mincho" else "NotoSansJP"
                weight = "Bold" if el["bold"] else "Regular"
                path = os.path.join(ROOT, "fonts", f"{family}-{weight}.ttf")
                m = el["margins"]
                left = x + m["l"]*scale
                top = y + m["t"]*scale
                width = w - (m["l"]+m["r"])*scale
                height = h - (m["t"]+m["b"])*scale
                size = round(el["fontSize"]*scale)
                while True:
                    font = ImageFont.truetype(path, size)
                    lines = []
                    for para in el["text"].split("\n"):
                        line = ""
                        for ch in para:
                            if line and font.getlength(line+ch) > width:
                                lines.append(line)
                                line = ""
                            line += ch
                        lines.append(line)
                    if len(lines)*size*1.25 <= height+1 or size <= 10*scale:
                        break
                    size -= 1
                align = {"left": 0, "center": .5, "right": 1}[el["align"]]
                for line in lines:
                    offset = (width-font.getlength(line))*align
                    draw.text((left+offset, top+size*.625), line, el["color"], font, anchor="lm")
                    top += size*1.25
            else:
                raise ValueError(f"Unsupported 3D layout element {el['kind']}")
        yield page.resize((864,486), Image.Resampling.LANCZOS)


def _premium_previews(catalog, targets):
    sys.path.insert(0, ROOT)
    from build_templates import THEMES

    premium = {th["id"] for th in THEMES if th.get("art3d")}
    covers = []
    os.makedirs(WEB_PREVIEWS, exist_ok=True)
    for entry in catalog:
        tid = entry["id"]
        path = os.path.join(WEB_PREVIEWS, tid + ".png")
        if tid in premium and tid in targets:
            items = []
            for i, page in enumerate(_scene_pages(tid)):
                if i == 0:
                    page.save(path)
                items.append((page.resize((SLIDE_W, SLIDE_H), Image.Resampling.LANCZOS), f"{i+1:02d}"))
            _sheet(_label_for(entry), items, True).save(os.path.join(PREVIEWS, tid + ".png"))
        with Image.open(path) as cover:
            covers.append((cover.resize((SLIDE_W, SLIDE_H), Image.Resampling.LANCZOS), _label_for(entry)))
    word = NUMBER_WORDS.get(len(catalog), str(len(catalog)))
    _sheet(f"{word} PRESENTATION TEMPLATES", covers, False).save(os.path.join(PREVIEWS, "catalog.png"))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ids", nargs="*", help="作り直す id(省略時は catalog の全件)")
    ap.add_argument("--catalog-only", action="store_true", help="catalog.png だけ作り直す")
    ap.add_argument("--web-covers", action="store_true", help="web/static/previews/<id>.png も作る")
    ap.add_argument("--premium", action="store_true", help="Pillow と同梱フォントで立体背景の一覧と表紙を生成")
    args = ap.parse_args()

    with open(os.path.join(TEMPLATES, "catalog.json"), encoding="utf-8") as f:
        catalog = json.load(f)
    ids_all = [e["id"] for e in catalog]
    targets = ids_all if args.ids is None else args.ids
    for tid in targets:
        if tid not in ids_all:
            raise SystemExit("catalog に無い id です: %s" % tid)

    os.makedirs(PREVIEWS, exist_ok=True)
    if args.premium:
        return _premium_previews(catalog, [] if args.catalog_only else targets)
    with tempfile.TemporaryDirectory() as work:
        # 表紙一覧は全件の 1 枚目が要るので、catalog.png を作る時は全件変換する
        files = {e["id"]: os.path.join(TEMPLATES, e["file"]) for e in catalog}
        _convert([files[i] for i in ids_all], work)
        covers = []
        for entry in catalog:
            tid = entry["id"]
            pages = _pages(os.path.join(work, os.path.splitext(entry["file"])[0] + ".pdf"), SLIDE_W)
            if len(pages) != 10:
                raise SystemExit("%s: ページ数が 10 ではありません (%d)" % (tid, len(pages)))
            covers.append((pages[0], "%02d %s" % (len(covers) + 1, _label_for(entry)[3:])))
            if tid in targets and not args.catalog_only:
                name = _label_for(entry)
                items = [(p, "%02d" % (k + 1)) for k, p in enumerate(pages)]
                _sheet(name, items, True).save(os.path.join(PREVIEWS, tid + ".png"), optimize=True)
                print("wrote previews/%s.png" % tid)
            if args.web_covers and tid in targets:
                big = _pages(os.path.join(work, os.path.splitext(entry["file"])[0] + ".pdf"), 864)[0]
                os.makedirs(WEB_PREVIEWS, exist_ok=True)
                big.save(os.path.join(WEB_PREVIEWS, tid + ".png"), optimize=True)
                print("wrote web/static/previews/%s.png" % tid)
        word = NUMBER_WORDS.get(len(catalog), str(len(catalog)))
        _sheet("%s PRESENTATION TEMPLATES" % word, covers, False).save(
            os.path.join(PREVIEWS, "catalog.png"), optimize=True)
        print("wrote previews/catalog.png")


if __name__ == "__main__":
    sys.exit(main())
