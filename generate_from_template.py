"""
テンプレートからスライド資料を生成するスクリプト
テンプレ内のテキストを差し替えてコンテンツを流し込む
"""

import bisect
import copy
import io
import json
import logging
import math
import os
import random
import re
import subprocess
import sys
import unicodedata
import zipfile
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.exc import PackageNotFoundError


_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# 環境変数 SLIDEGEN_TEMPLATES_DIR でテンプレートの置き場所を差し替えられる（検証・配布用）
TEMPLATES_DIR = os.environ.get("SLIDEGEN_TEMPLATES_DIR") or os.path.join(_SCRIPT_DIR, "templates")
OUTPUT_DIR = _SCRIPT_DIR

logger = logging.getLogger(__name__)

# 自動縮小の下限（pt）。これ未満には縮めず、収まらなければ警告する
MIN_FONT_PT = 10

# フィールド別デフォルトフォントサイズ
# テンプレートのテキストボックス実測値から算出
# ボックスサイズ(内部pt) → CJK文字幅≒フォントサイズ で逆算
FIELD_FONT_SIZES = {
    "title_top": Pt(100),           # box 430×243  → 4字: 400<430 ✓
    "title_mid": Pt(36),            # box 388×51   → 8字: 288<388, h:47<51 ✓
    "title_bottom": Pt(36),         # box 366×52   → 8字: 288<366, h:47<52 ✓
    "subtitle": Pt(16),             # box 526×24   → 25字: 400<526, h:21<24 ✓
    "section_name": Pt(80),         # box 671×134  → 8字: 640<671, h:104<134 ✓
    "overview_title_top": Pt(96),   # box 264×135  → 2字: 192<264, h:125<135 ✓
    "overview_title_bottom": Pt(120),# box 917×220 → 7字: 840<917, h:156<220 ✓
    "overview_subtitle": Pt(24),    # box 347×37   → 12字: 288<347, h:31<37 ✓
    "detail": Pt(14),               # box 347×58   → 24字/行×2行=48字, h:36<58 ✓
    "body": Pt(16),                 # box 600×34   → 30字: 480<600, h:21<34 ✓
    "card_slide_title": Pt(48),     # box 677×276  → 12字: 576<677, h:62<276 ✓
    "card_title": Pt(24),           # box 290×37   → 10字: 240<290, h:31<37 ✓
    "card_desc": Pt(14),            # box 230×51   → 16字/行×2行=32字, h:36<51 ✓
    "stat_value": Pt(100),          # box 491×192  → 5hw: 275<491, h:130<192 ✓
    "stat_label": Pt(14),           # box 328×22   → 12字: 168<328, h:18<22 ✓
    "timeline_title": Pt(48),       # box 773×135  → 14字: 672<773, h:62<135 ✓
    "timeline_year": Pt(24),        # box 87×38    → 4hw: 53<87, h:31<38 ✓
    "timeline_heading": Pt(24),     # box 300×37   → 10字: 240<300, h:31<37 ✓
    "timeline_desc": Pt(14),        # box 251×51   → 15字: 210<251, h:36<51 ✓
    "closing_quote": Pt(48),        # box 994×318  → 20字: 960<994, h:62<318 ✓
}

# === フォントスタイル（16種類） ===
# heading / body / *_bold が PPTX の書体指定(latin・ea の両方に heading / body の名前が入る)。
# 追加キー(Web プレビューと案内用。PPTX 出力には影響しない):
#   source:       "windows"(Windows 標準) | "mac_windows"(Windows 標準 + Office for Mac) | "bundled"(同梱・要インストール)
#   css_heading / css_body: プレビュー用 font-family スタック("SG " 付きは web/static/fonts.css の @font-face。UI 本体の書体に影響させないための別名)
#   files:        同梱の TTF(fonts/ 配下)。windows / mac_windows は []
# 先頭 10 種(既定・乱択の対象)の name / heading / body / bold は互換のため変更しない。
_CSS_YUGOTHIC = '"Yu Gothic", "YuGothic", "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Noto Sans JP", sans-serif'
_CSS_YUMINCHO = '"Yu Mincho", "YuMincho", "Hiragino Mincho ProN", "Noto Serif JP", serif'
_CSS_MEIRYO = '"Meiryo", "メイリオ", "Hiragino Sans", "Noto Sans JP", sans-serif'
_CSS_BIZUDP = '"SG BIZ UDPGothic", "BIZ UDPGothic", "BIZ UDPゴシック", "Hiragino Sans", "Yu Gothic", "Noto Sans JP", sans-serif'
_CSS_UDDIGI = '"UD Digi Kyokasho NK-R", "UDデジタル教科書体 NK-R", "Hiragino Maru Gothic ProN", "Zen Maru Gothic", sans-serif'
_CSS_UDDIGI_B = '"UD Digi Kyokasho NK-B", "UDデジタル教科書体 NK-B", "Hiragino Maru Gothic ProN", "Zen Maru Gothic", sans-serif'
_CSS_NOTO = '"SG Noto Sans JP", "Noto Sans JP", "Hiragino Sans", "Yu Gothic", sans-serif'
_CSS_SHIPPORI = '"SG Shippori Mincho", "Shippori Mincho", "Hiragino Mincho ProN", "Yu Mincho", serif'
_CSS_ZENMARU = '"SG Zen Maru Gothic", "Zen Maru Gothic", "Hiragino Maru Gothic ProN", "Yu Gothic", sans-serif'
_CSS_MPLUS = '"SG Rounded Mplus 1c", "Rounded Mplus 1c", "M PLUS Rounded 1c", "Hiragino Maru Gothic ProN", sans-serif'
_CSS_DELA = '"SG Dela Gothic One", "Dela Gothic One", "Hiragino Sans", "Yu Gothic", sans-serif'
_CSS_BIZUDP_BUNDLED = '"SG BIZ UDPGothic", "BIZ UDPGothic", "BIZ UDPゴシック", "Hiragino Sans", "Yu Gothic", sans-serif'

FONT_STYLES = [
    {"name": "シンプル",         "heading": "游ゴシック Medium", "body": "游ゴシック",        "heading_bold": False, "body_bold": False,
     "source": "mac_windows", "css_heading": _CSS_YUGOTHIC, "css_body": _CSS_YUGOTHIC, "files": []},
    {"name": "アーティスティック", "heading": "游明朝 Demibold",   "body": "游明朝",            "heading_bold": False, "body_bold": False,
     "source": "mac_windows", "css_heading": _CSS_YUMINCHO, "css_body": _CSS_YUMINCHO, "files": []},
    {"name": "コーポレート",     "heading": "BIZ UDPGothic",     "body": "BIZ UDPGothic",     "heading_bold": True,  "body_bold": False,
     "source": "windows", "css_heading": _CSS_BIZUDP, "css_body": _CSS_BIZUDP, "files": []},
    {"name": "カジュアル",       "heading": "メイリオ",           "body": "メイリオ",           "heading_bold": False, "body_bold": False,
     "source": "windows", "css_heading": _CSS_MEIRYO, "css_body": _CSS_MEIRYO, "files": []},
    {"name": "フォーマル",       "heading": "游明朝",            "body": "游ゴシック",        "heading_bold": False, "body_bold": False,
     "source": "mac_windows", "css_heading": _CSS_YUMINCHO, "css_body": _CSS_YUGOTHIC, "files": []},
    {"name": "テック",           "heading": "BIZ UDPGothic",     "body": "游ゴシック",        "heading_bold": True,  "body_bold": False,
     "source": "windows", "css_heading": _CSS_BIZUDP, "css_body": _CSS_YUGOTHIC, "files": []},
    {"name": "ナチュラル",       "heading": "游ゴシック Light",   "body": "游ゴシック Light",   "heading_bold": False, "body_bold": False,
     "source": "mac_windows", "css_heading": _CSS_YUGOTHIC, "css_body": _CSS_YUGOTHIC, "files": []},
    {"name": "ボールド",         "heading": "メイリオ",           "body": "游ゴシック Medium", "heading_bold": True,  "body_bold": False,
     "source": "windows", "css_heading": _CSS_MEIRYO, "css_body": _CSS_YUGOTHIC, "files": []},
    {"name": "ソフト",           "heading": "UDデジタル教科書体 NK-B", "body": "UDデジタル教科書体 NK-R", "heading_bold": False, "body_bold": False,
     "source": "windows", "css_heading": _CSS_UDDIGI_B, "css_body": _CSS_UDDIGI, "files": []},
    {"name": "ミニマル",         "heading": "游ゴシック",        "body": "游ゴシック",        "heading_bold": False, "body_bold": False,
     "source": "mac_windows", "css_heading": _CSS_YUGOTHIC, "css_body": _CSS_YUGOTHIC, "files": []},
    # 以下 6 種は SIL OFL 1.1 の同梱書体(fonts/ の TTF を利用者がインストール)。
    # PPTX に入れる名前は TTF の英語 family 名。M PLUS Rounded 1c は Google Fonts 版の仕様で "Rounded Mplus 1c"。
    # Bold は別名にせず b=1(Regular と Bold が同じ family 名)。ExtraBold は使わない。
    {"name": "モダン",     "heading": "Noto Sans JP",    "body": "Noto Sans JP",    "heading_bold": True,  "body_bold": False,
     "source": "bundled", "css_heading": _CSS_NOTO, "css_body": _CSS_NOTO,
     "files": ["NotoSansJP-Regular.ttf", "NotoSansJP-Bold.ttf"]},
    {"name": "上品",       "heading": "Shippori Mincho", "body": "Shippori Mincho", "heading_bold": True,  "body_bold": False,
     "source": "bundled", "css_heading": _CSS_SHIPPORI, "css_body": _CSS_SHIPPORI,
     "files": ["ShipporiMincho-Regular.ttf", "ShipporiMincho-Bold.ttf"]},
    {"name": "丸ゴシック", "heading": "Zen Maru Gothic", "body": "Zen Maru Gothic", "heading_bold": True,  "body_bold": False,
     "source": "bundled", "css_heading": _CSS_ZENMARU, "css_body": _CSS_ZENMARU,
     "files": ["ZenMaruGothic-Regular.ttf", "ZenMaruGothic-Bold.ttf"]},
    {"name": "ポップ",     "heading": "Rounded Mplus 1c", "body": "Rounded Mplus 1c", "heading_bold": True, "body_bold": False,
     "source": "bundled", "css_heading": _CSS_MPLUS, "css_body": _CSS_MPLUS,
     "files": ["MPLUSRounded1c-Regular.ttf", "MPLUSRounded1c-Bold.ttf"]},
    # Dela Gothic One は単一ウェイトの極太。b=1 にすると疑似太字で崩れるので heading_bold は False
    {"name": "インパクト", "heading": "Dela Gothic One", "body": "Noto Sans JP",    "heading_bold": False, "body_bold": False,
     "source": "bundled", "css_heading": _CSS_DELA, "css_body": _CSS_NOTO,
     "files": ["DelaGothicOne-Regular.ttf", "NotoSansJP-Regular.ttf"]},
    {"name": "読みやすさ(UD)", "heading": "BIZ UDPGothic", "body": "BIZ UDPGothic", "heading_bold": True, "body_bold": False,
     "source": "bundled", "css_heading": _CSS_BIZUDP_BUNDLED, "css_body": _CSS_BIZUDP_BUNDLED,
     "files": ["BIZUDPGothic-Regular.ttf", "BIZUDPGothic-Bold.ttf"]},
]
# 乱択(--random / seed)の対象は従来の先頭 10 種のまま(seed 指定時の出力を変えない)
_LEGACY_FONT_STYLE_COUNT = 10

# === 配色パターン（10種類） ===
# ライトテーマ前提: heading=濃い色, accent=鮮やかな差し色, body=ダークグレー
COLOR_PALETTES = [
    {"name": "ネイビー",     "heading": RGBColor(0x1A, 0x36, 0x5D), "accent": RGBColor(0x2E, 0x86, 0xDE), "body": RGBColor(0x2D, 0x2D, 0x2D)},
    {"name": "フォレスト",   "heading": RGBColor(0x1E, 0x4D, 0x3A), "accent": RGBColor(0x27, 0xAE, 0x60), "body": RGBColor(0x2D, 0x2D, 0x2D)},
    {"name": "ボルドー",     "heading": RGBColor(0x6B, 0x1D, 0x2A), "accent": RGBColor(0xC0, 0x39, 0x2B), "body": RGBColor(0x33, 0x33, 0x33)},
    {"name": "スレート",     "heading": RGBColor(0x2C, 0x3E, 0x50), "accent": RGBColor(0x5D, 0x6D, 0x7E), "body": RGBColor(0x44, 0x44, 0x44)},
    {"name": "インディゴ",   "heading": RGBColor(0x2E, 0x1A, 0x6B), "accent": RGBColor(0x8E, 0x44, 0xAD), "body": RGBColor(0x2D, 0x2D, 0x2D)},
    {"name": "サンセット",   "heading": RGBColor(0x7D, 0x3C, 0x08), "accent": RGBColor(0xE6, 0x7E, 0x22), "body": RGBColor(0x33, 0x33, 0x33)},
    {"name": "オーシャン",   "heading": RGBColor(0x0A, 0x3D, 0x62), "accent": RGBColor(0x00, 0x97, 0xE6), "body": RGBColor(0x2D, 0x2D, 0x2D)},
    {"name": "モノクロ",     "heading": RGBColor(0x1A, 0x1A, 0x1A), "accent": RGBColor(0x55, 0x55, 0x55), "body": RGBColor(0x33, 0x33, 0x33)},
    {"name": "テラコッタ",   "heading": RGBColor(0x6E, 0x3B, 0x2A), "accent": RGBColor(0xD4, 0xA5, 0x74), "body": RGBColor(0x3D, 0x30, 0x28)},
    {"name": "ミント",       "heading": RGBColor(0x0E, 0x4D, 0x45), "accent": RGBColor(0x1A, 0xBC, 0x9C), "body": RGBColor(0x2D, 0x2D, 0x2D)},
]

# フィールドタイプ → ロール（フォント・カラー両方で参照）
FIELD_STYLE_ROLE = {
    "section_number": "accent",
    "title_top": "heading",
    "title_mid": "heading",
    "title_bottom": "heading",
    "subtitle": "body",
    "section_name": "heading",
    "overview_title_top": "accent",
    "overview_title_bottom": "heading",
    "overview_subtitle": "accent",
    "detail": "body",
    "body": "body",
    "card_slide_title": "heading",
    "card_title": "accent",
    "card_desc": "body",
    "stat_value": "accent",
    "stat_label": "body",
    "timeline_title": "heading",
    "timeline_year": "accent",
    "timeline_heading": "accent",
    "timeline_desc": "body",
    "closing_quote": "heading",
}

# アクティブなスタイル（generate_presentation で設定）
_active_font_style = None
_active_color_palette = None


def _is_light_color(rgb_color):
    """色が明るい（ダーク背景上のテキスト）かどうか判定"""
    hex_str = str(rgb_color)
    r = int(hex_str[0:2], 16)
    g = int(hex_str[2:4], 16)
    b = int(hex_str[4:6], 16)
    return (r + g + b) > 400


def _set_ea_font(run, font_name):
    """East Asianフォント（日本語フォント）をXMLレベルで設定"""
    from pptx.oxml.ns import qn
    from lxml import etree
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = etree.SubElement(rPr, qn('a:ea'))
    ea.set('typeface', font_name)


def _get_style_font(field_type, original_font, original_bold):
    """フィールドタイプとアクティブスタイルからフォント・太字を決定"""
    if _active_font_style is None or field_type is None:
        return original_font, original_bold

    role = FIELD_STYLE_ROLE.get(field_type)
    if role in ("heading", "accent"):
        return _active_font_style["heading"], _active_font_style.get("heading_bold", original_bold)
    elif role == "body":
        return _active_font_style["body"], _active_font_style.get("body_bold", original_bold)

    return original_font, original_bold


def _get_style_color(field_type, original_color):
    """フィールドタイプとアクティブ配色から使用する色を決定"""
    if _active_color_palette is None or field_type is None:
        return original_color

    # 元の色が明るい → ダーク背景上のテキストなので上書きしない
    if original_color and _is_light_color(original_color):
        return original_color

    role = FIELD_STYLE_ROLE.get(field_type)
    if role and role in _active_color_palette:
        return _active_color_palette[role]

    return original_color


LEGACY_TEMPLATE = "Bold Isometric SEO Strategy Marketing Presentation.pptx"
UNSUPPORTED_TEMPLATES = {"One Page Business Case Report.pptx"}


def _is_native_file(path):
    """Marked native template (keywords == NATIVE_MARKER)か判定"""
    from native_templates import NATIVE_MARKER
    try:
        prs = Presentation(path)
        kw = (prs.core_properties.keywords or "").strip()
        return kw == NATIVE_MARKER
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, PackageNotFoundError) as e:
        logger.warning("テンプレートを読み込めないため一覧から除外します: %s (%s)", path, e)
        return False


def list_templates():
    """利用可能なテンプレート一覧（対応形式のみ・ソート済み）"""
    templates = []
    for f in os.listdir(TEMPLATES_DIR):
        if not f.endswith(".pptx"):
            continue
        if f in UNSUPPORTED_TEMPLATES:
            continue
        if f == LEGACY_TEMPLATE:
            templates.append(f)
            continue
        if _is_native_file(os.path.join(TEMPLATES_DIR, f)):
            templates.append(f)
            continue
        # legacy SEO と marked native のみ対応。それ以外は除外。
        continue
    return sorted(templates)


def pick_template(name=None, randomize=False, seed=None):
    """テンプレートを選択。完全一致を部分一致より優先。

    name 省略時は既定（一覧の先頭=ネイティブ10種のいずれか）で固定。
    randomize=True または seed 指定時のみ乱択（seed で再現可能）。
    """
    templates = list_templates()
    if not templates:
        raise FileNotFoundError("templates/ にテンプレートがありません")

    if name:
        for t in templates:
            if t == name:
                return os.path.join(TEMPLATES_DIR, t)
        for t in templates:
            if os.path.splitext(t)[0] == name:
                return os.path.join(TEMPLATES_DIR, t)
        matches = [t for t in templates if name.lower() in t.lower()]
        if matches:
            return os.path.join(TEMPLATES_DIR, matches[0])
        # 未対応テンプレの明示選択には有用なエラーを返す
        all_names = [f for f in os.listdir(TEMPLATES_DIR) if f.endswith(".pptx")]
        unsupported_hit = [t for t in all_names if name.lower() in t.lower()]
        if unsupported_hit:
            raise FileNotFoundError(
                f"'{name}' は未対応テンプレートです ({unsupported_hit[0]}): "
                f"この2ページ形式等は content.json 構成に対応していません。"
            )
        raise FileNotFoundError(f"'{name}' に一致するテンプレートが見つかりません")

    if randomize or seed is not None:
        return os.path.join(TEMPLATES_DIR, random.Random(seed).choice(templates))
    # 既定はネイティブ優先で決定的に先頭を返す（従来SEOは明示指定時のみ）
    native = [t for t in templates if t != LEGACY_TEMPLATE]
    return os.path.join(TEMPLATES_DIR, (native or templates)[0])


def find_textboxes(slide):
    """スライド内のTextBoxをname→shapeのdictで返す"""
    result = {}
    for shape in slide.shapes:
        if shape.has_text_frame:
            result[shape.name] = shape
    return result


# 文字幅係数(フォントサイズ比)の唯一の規則は _rule_width_factor。tools/gen_width_table.py がこれを
# 全コードポイントに適用して data/width_table.json(生成側が引く)と web/static/width_table.js
# (プレビューが引く)を同じ区間データから書き出す(手で編集しない)。実行時は unicodedata を引かず
# 同梱表だけを引くので、Python の Unicode 版が違っても生成側とプレビューの幅は一致する。
# 規則を変えたら `python3 tools/gen_width_table.py` で表を作り直す(tests が表の鮮度を検査する)。
_EMOJI_RANGES = ((0x1F000, 0x1FAFF), (0x2300, 0x23FF), (0x2600, 0x27BF), (0x2B00, 0x2BFF))
_SKIN_TONE = (0x1F3FB, 0x1F3FF)


def _rule_width_factor(ch):
    """1 文字の推定幅をフォントサイズ比で返す規則(表の生成専用。実行時は char_width_factor を使う)。
    上から順に最初に当たった規則を使う。

    1. 幅 0: 一般カテゴリ Mn/Me/Cf(ZWJ・ZWNJ・異体字セレクタ VS1〜VS256 を含む)と絵文字の肌色修飾子
    2. East Asian Width が W/F = 1.0(Mc も EAW に従う。例: U+302E は W なので 1.0、U+0903 は N なので 0.55)
    3. East Asian Width が H = 0.5(半角カナ・半角ハングル等)
    4. 絵文字ブロック(U+1F000〜1FAFF, 2300〜23FF, 2600〜27BF, 2B00〜2BFF)= 1.0。
       EAW が N/A でも絵文字表示される環境に備えた安全側。ZWJ 連結は構成絵文字ごとに数える
    5. それ以外 = 0.55。ただし空白・タブ 0.3、.,;:!? 0.35、大文字(str.isupper)0.7
    """
    cp = ord(ch)
    if unicodedata.category(ch) in ("Mn", "Me", "Cf") or _SKIN_TONE[0] <= cp <= _SKIN_TONE[1]:
        return 0.0
    eaw = unicodedata.east_asian_width(ch)
    if eaw in ("W", "F"):
        return 1.0
    if eaw == "H":
        return 0.5
    if any(lo <= cp <= hi for lo, hi in _EMOJI_RANGES):
        return 1.0
    if ch in (" ", "\t"):
        return 0.3
    if ch in ".,;:!?":
        return 0.35
    if ch.isupper():
        return 0.7
    return 0.55


WIDTH_TABLE_PATH = os.path.join(_SCRIPT_DIR, "data", "width_table.json")
_width_table = None


def _load_width_table():
    """同梱の文字幅表 (区間開始コードポイント一覧, 係数一覧) を読み込んで返す(初回のみ読む)。"""
    global _width_table
    if _width_table is None:
        try:
            with open(WIDTH_TABLE_PATH, encoding="utf-8") as f:
                table = json.load(f)
            factors = table["factors"]
            starts = table["starts"]
            classes = table["classes"]
        except (OSError, ValueError, KeyError, TypeError) as e:
            raise RuntimeError("文字幅表 %s を読み込めません: %s" % (WIDTH_TABLE_PATH, e)) from e
        _width_table = (starts, [factors[ord(c) - 48] for c in classes])
    return _width_table


def char_width_factor(ch):
    """1 文字の推定幅をフォントサイズ比で返す。同梱の data/width_table.json を引く
    (規則は _rule_width_factor。実行環境の unicodedata には依存しない)。"""
    starts, factors = _load_width_table()
    return factors[bisect.bisect_right(starts, ord(ch)) - 1]


def estimate_text_width(text, font_pt):
    """テキストの推定幅(pt)。各文字の char_width_factor × font_pt の和(プレビュー側も同じ式)。"""
    width = 0
    for ch in text:
        width += font_pt * char_width_factor(ch)
    return width


def get_inner_size(shape):
    """テキストボックスのマージンを考慮した内部サイズ（pt）を返す"""
    tf = shape.text_frame
    # デフォルトマージン: 左右約7.2pt, 上下約3.6pt
    margin_l = (tf.margin_left or 91440) / 12700   # EMU→pt
    margin_r = (tf.margin_right or 91440) / 12700
    margin_t = (tf.margin_top or 45720) / 12700
    margin_b = (tf.margin_bottom or 45720) / 12700

    inner_w = shape.width / 12700 - margin_l - margin_r
    inner_h = shape.height / 12700 - margin_t - margin_b
    return max(inner_w, 10), max(inner_h, 10)


def calc_fit_size(shape, text, original_size):
    """テキストがシェイプに収まるフォントサイズを計算"""
    if not original_size or not shape.width or not text:
        return original_size

    inner_w, inner_h = get_inner_size(shape)
    font_pt = original_size / 12700

    # 現在のサイズでのテキスト幅
    text_width = estimate_text_width(text, font_pt)

    if text_width <= inner_w:
        # 1行に収まる → そのまま
        return original_size

    # 折り返しが必要 → 行数チェック
    line_height = font_pt * 1.3
    max_lines = max(1, int(inner_h / line_height))
    lines_needed = text_width / inner_w

    if lines_needed <= max_lines:
        # 折り返せば収まる → そのまま
        return original_size

    # 収まらない → 二分探索でフィットするサイズを見つける（下限 MIN_FONT_PT）
    floor = min(MIN_FONT_PT, font_pt)
    lo, hi = floor, font_pt
    best = lo
    for _ in range(20):
        mid = (lo + hi) / 2
        w = estimate_text_width(text, mid)
        lh = mid * 1.3
        ml = max(1, int(inner_h / lh))
        ln = w / inner_w

        if ln <= ml:
            best = mid
            lo = mid + 0.5
        else:
            hi = mid - 0.5

    fitted = max(floor, int(best))
    if fitted <= floor:
        w = estimate_text_width(text, floor)
        if w / inner_w > max(1, int(inner_h / (floor * 1.3))):
            logger.warning("文字が枠に収まりません（%dpt が下限）: %s…", floor, text[:20])
    return Pt(fitted)


def set_autofit_text(shape):
    """テキストフレームにautofit（テキスト縮小）属性をXMLレベルで設定"""
    from pptx.oxml.ns import qn
    txBody = shape.text_frame._txBody
    bodyPr = txBody.find(qn('a:bodyPr'))
    if bodyPr is not None:
        # 既存のfit設定を削除
        for child in list(bodyPr):
            if child.tag in (qn('a:normAutofit'), qn('a:spAutoFit'), qn('a:noAutofit')):
                bodyPr.remove(child)
        # normAutofit を追加（PowerPointの「テキストに合わせて縮小」）
        from lxml import etree
        autofit = etree.SubElement(bodyPr, qn('a:normAutofit'))
        autofit.set('fontScale', '100000')  # 初期値100%、PowerPointが自動調整


def calc_native_fit_size(shape, text, original_size):
    """Fit native fields by both width and height, including explicit newlines."""
    if not original_size or not text:
        return original_size
    width, height = get_inner_size(shape)
    size = original_size.pt
    # 下限は MIN_FONT_PT。元サイズが下限未満の図形は元サイズを維持し、縮小しない
    floor = min(MIN_FONT_PT, size)

    def _fits(sz):
        lines = sum(max(1, math.ceil(estimate_text_width(line, sz) / width))
                    for line in text.split("\n"))
        return lines * sz * 1.25 <= height

    while size > floor and not _fits(size):
        size = max(floor, size - 0.5)
    if not _fits(size):
        logger.warning("文字が枠に収まりません（%gpt が下限）: %s…", size, text[:20])
    return Pt(size)


def replace_text_keep_format(shape, new_text, field_type=None, preserve_size=False):
    """テキストを差し替え（フォーマット維持 + 自動サイズ調整 + autofit）

    preserve_size=True の場合 FIELD_FONT_SIZES による上書きを避け、
    テンプレ本来のサイズを起点に calc_fit_size のみ行う（native既定用）。
    """
    tf = shape.text_frame
    tf.word_wrap = True
    if not tf.paragraphs:
        return

    # 最初のパラグラフの最初のランのフォーマットを取得
    first_para = tf.paragraphs[0]
    if first_para.runs:
        ref_run = first_para.runs[0]
        font_name = ref_run.font.name
        font_size = ref_run.font.size
        font_bold = ref_run.font.bold
        font_color = ref_run.font.color.rgb if ref_run.font.color and ref_run.font.color.rgb else None
    else:
        font_name = None
        font_size = None
        font_bold = None
        font_color = None

    # フィールド別デフォルトサイズで上書き（native既定では維持）
    if field_type and field_type in FIELD_FONT_SIZES and not preserve_size:
        font_size = FIELD_FONT_SIZES[field_type]

    # フォントサイズを計算
    adjusted_size = (calc_native_fit_size(shape, new_text, font_size) if preserve_size
                     else calc_fit_size(shape, new_text, font_size))

    # 全パラグラフをクリア
    for i in range(len(tf.paragraphs) - 1, 0, -1):
        p = tf.paragraphs[i]._p
        p.getparent().remove(p)

    # スタイル上書き（フォント・太字・カラー）
    font_name, font_bold = _get_style_font(field_type, font_name, font_bold)
    final_color = _get_style_color(field_type, font_color)

    # 最初のパラグラフにテキストをセット
    first_para.clear()
    run = first_para.add_run()
    run.text = new_text
    if font_name:
        run.font.name = font_name
        _set_ea_font(run, font_name)
    if adjusted_size:
        run.font.size = adjusted_size
    if font_bold is not None:
        run.font.bold = font_bold
    if final_color:
        run.font.color.rgb = final_color

    # PowerPointの自動縮小もフォールバックとして有効化
    set_autofit_text(shape)


def replace_text_multiline(shape, lines):
    """複数行テキストを差し替え（各行をパラグラフとして追加）"""
    tf = shape.text_frame

    # 最初のパラグラフからフォーマットを取得
    first_para = tf.paragraphs[0]
    if first_para.runs:
        ref_run = first_para.runs[0]
        font_name = ref_run.font.name
        font_size = ref_run.font.size
        font_bold = ref_run.font.bold
        font_color = ref_run.font.color.rgb if ref_run.font.color and ref_run.font.color.rgb else None
        alignment = first_para.alignment
    else:
        font_name = None
        font_size = None
        font_bold = None
        font_color = None
        alignment = None

    # 全パラグラフをクリア
    for i in range(len(tf.paragraphs) - 1, 0, -1):
        p = tf.paragraphs[i]._p
        p.getparent().remove(p)

    # 最初の行
    first_para.clear()
    run = first_para.add_run()
    run.text = lines[0]
    if font_name:
        run.font.name = font_name
    if font_size:
        run.font.size = font_size
    if font_bold is not None:
        run.font.bold = font_bold
    if font_color:
        run.font.color.rgb = font_color

    # 残りの行を追加
    from pptx.oxml.ns import qn
    from copy import deepcopy
    for line in lines[1:]:
        new_p = deepcopy(first_para._p)
        # テキストを設定
        for r in new_p.findall(qn('a:r')):
            for t in r.findall(qn('a:t')):
                t.text = line
        tf._txBody.append(new_p)


def delete_slides(prs, slide_indices_to_keep):
    """指定したインデックスのスライドだけ残して他を削除"""
    # 逆順で削除
    all_indices = set(range(len(prs.slides)))
    to_remove = sorted(all_indices - set(slide_indices_to_keep), reverse=True)

    for idx in to_remove:
        rId = prs.slides._sldIdLst[idx].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        if rId:
            prs.part.drop_rel(rId)
        sldId = prs.slides._sldIdLst[idx]
        prs.slides._sldIdLst.remove(sldId)


def _embed_brand_logo(prs, brand_logo):
    """ロゴを図形 deco:logo として置く。寸法は web/static/brand_kit.js の computeLogoPlacement と同じ(960×540pt)。"""
    if not brand_logo or brand_logo["position"] == "none":
        return
    width, height = brand_logo["width"], brand_logo["height"]
    for index, slide in enumerate(prs.slides):
        if index == 0:
            max_w, max_h, right = 115, 45, 40
        elif brand_logo["position"] == "all_corners":
            max_w, max_h, right = 84, 30, 32
        else:
            continue
        scale = min(max_w / width, max_h / height)
        w, h = width * scale, height * scale
        top = 28 if index == 0 else 540 - 42
        picture = slide.shapes.add_picture(io.BytesIO(brand_logo["png_bytes"]),
                                           Pt(960 - right - w), Pt(top), Pt(w), Pt(h))
        picture.name = "deco:logo"
        picture._element.nvPicPr.cNvPr.set("descr", "ブランドロゴ")


# notes に入れられない文字(XML 1.0 外の制御文字・単独サロゲート・非文字)。改行とタブは残す
_NOTE_BAD_CHARS = re.compile(r"[\x00-\x08\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def _apply_speaker_notes(prs, notes):
    """発表者ノートを先頭から順に各スライドの「ノート」欄へ書く。

    省略・空白だけの要素は何もしない(空の notes slide を作らず、テンプレートの既存ノートも変えない)。
    native / legacy のどちらの経路でも、書き込む前に native と同じ検証を通す(不正な notes は ValueError)。
    """
    from native_templates import _validate_notes
    _validate_notes(notes)
    if notes is None:
        return
    for slide, note in zip(prs.slides, notes):
        if not isinstance(note, str):
            continue
        # 改行は \n にそろえる(\r を残すと "_x000D_" という文字列になって表示される)
        text = _NOTE_BAD_CHARS.sub("", note.replace("\r\n", "\n").replace("\r", "\n").replace("\v", "\n"))
        if not text.strip():
            continue
        frame = slide.notes_slide.notes_text_frame
        if frame is None:
            raise ValueError("テンプレートのノート欄が見つからないため、発表者ノートを書き込めません。")
        frame.text = text


def generate_presentation(template_path, content, output_name, style_name=None, color_name=None,
                          randomize=False, seed=None, design=None, brand_logo=None):
    """
    content = {
        "title": "メインタイトル",
        "subtitle": "サブタイトル",
        "sections": [
            {
                "number": "01",
                "name": "セクション名",
                "slides": [
                    {"type": "content", "title": "...", "body": "..."},
                    {"type": "cards", "items": [("title","body"), ...]},
                    {"type": "stats", "items": [("number","label"), ...]},
                ]
            },
        ],
        "closing_quote": "クロージングメッセージ"
    }
    style_name: フォントスタイル名（省略時、従来SEOは固定の先頭スタイル）
    color_name: 配色パターン名（省略時、従来SEOは固定の先頭配色）
    randomize / seed: True または seed 指定時のみ、従来SEOの未指定スタイル・配色を乱択（seed で再現可能）
    design: 色・密度・動きの指定(省略時は content["design"])。従来SEOテンプレは既定値のみ
    brand_logo: {"png_bytes", "width", "height", "position"}(省略時はロゴを置かない)
    """
    global _active_font_style, _active_color_palette
    import animation
    import design as design_module

    raw_design = (content.get("design") if isinstance(content, dict) else None) if design is None else design
    settings = design_module.normalize_design(raw_design)
    prs, _adjusted = design_module.prepare_template(template_path, settings)

    # --- Native分岐: legacyスライド索引に触る前に判定 ---
    from native_templates import fill_native_presentation, is_native_presentation
    if is_native_presentation(prs):
        # native既定はテンプレ本来のフォント/色/サイズを維持（None）。
        # 明示 --style/--color 指定のみ上書きする。
        if style_name:
            matches = [s for s in FONT_STYLES if s["name"] == style_name]
            if not matches:
                raise ValueError(f"不明なフォントスタイル: {style_name}。--list で一覧を確認してください。")
            _active_font_style = matches[0]
        else:
            _active_font_style = None
        if color_name:
            matches = [c for c in COLOR_PALETTES if c["name"] == color_name]
            if not matches:
                raise ValueError(f"不明な配色: {color_name}。--list で一覧を確認してください。")
            _active_color_palette = matches[0]
        else:
            _active_color_palette = None
        if _active_font_style or _active_color_palette:
            print(f"スタイル: {(_active_font_style or {}).get('name', 'テンプレ既定')} × "
                  f"{(_active_color_palette or {}).get('name', 'テンプレ既定')} (native上書き)")
        else:
            print("スタイル: テンプレ既定 (native)")

        def _native_replace(shape, text, role):
            # preserve_size=True: テンプレサイズ起点で縮小のみ。
            # 暗背景の明色テキストは _get_style_color が維持し可読性を保つ。
            replace_text_keep_format(shape, text, role, preserve_size=True)

        fill_native_presentation(prs, content, _native_replace)
        design_module.apply_stats_art(prs, template_path, settings,
                                      content["sections"][1]["slides"][1]["stats"],
                                      color_override=bool(color_name))
        # animation キーが無い(未指定)なら切替・登場効果に触らず、テンプレ・既存の指定を保つ
        if isinstance(raw_design, dict) and "animation" in raw_design:
            animation.apply_animation(prs, settings["animation"])
        _embed_brand_logo(prs, brand_logo)
        _apply_speaker_notes(prs, content.get("notes"))
        output_path = os.path.join(OUTPUT_DIR, output_name)
        prs.save(output_path)
        print(f"生成完了: {output_path}")
        return output_path

    # --- Legacy経路（既定は固定、--random / seed 指定時のみ乱択） ---
    rng = random.Random(seed) if (randomize or seed is not None) else None
    _active_font_style = None
    _active_color_palette = None
    if style_name:
        matches = [s for s in FONT_STYLES if s["name"] == style_name]
        if not matches:
            raise ValueError(f"不明なフォントスタイル: {style_name}。--list で一覧を確認してください。")
        _active_font_style = matches[0]
    else:
        _active_font_style = rng.choice(FONT_STYLES[:_LEGACY_FONT_STYLE_COUNT]) if rng else FONT_STYLES[0]

    if color_name:
        matches = [c for c in COLOR_PALETTES if c["name"] == color_name]
        if not matches:
            raise ValueError(f"不明な配色: {color_name}。--list で一覧を確認してください。")
        _active_color_palette = matches[0]
    else:
        _active_color_palette = rng.choice(COLOR_PALETTES) if rng else COLOR_PALETTES[0]

    print(f"スタイル: {_active_font_style['name']} × {_active_color_palette['name']}")

    # テンプレートのスライドを解析してテキスト差し替え
    slides = list(prs.slides)

    # --- スライド1: 表紙 ---
    s1_texts = find_textboxes(slides[0])
    for name, shape in s1_texts.items():
        text = shape.text_frame.text.strip()
        if text == "SEO":
            replace_text_keep_format(shape, content.get("title_top", ""), "title_top")
        elif text == "ISOMETRIC":
            replace_text_keep_format(shape, content.get("title_mid", ""), "title_mid")
        elif text == "STRATEGY":
            replace_text_keep_format(shape, content.get("title_bottom", ""), "title_bottom")

    # --- スライド2: 目次 ---
    s2_texts = find_textboxes(slides[1])
    sections = content.get("sections", [])
    section_names = {
        "INTRODUCTION": sections[0]["name"] if len(sections) > 0 else "",
        "OUR PROJECTS": sections[1]["name"] if len(sections) > 1 else "",
        "ABOUT US": sections[2]["name"] if len(sections) > 2 else "",
    }
    for name, shape in s2_texts.items():
        text = shape.text_frame.text.strip()
        if text in section_names:
            replace_text_keep_format(shape, section_names[text], "section_name")

    # --- スライド3: セクション1区切り ---
    s3_texts = find_textboxes(slides[2])
    for name, shape in s3_texts.items():
        text = shape.text_frame.text.strip()
        if text == "INTRODUCTION":
            replace_text_keep_format(shape, sections[0]["name"] if sections else "", "section_name")
        elif "SEO STRATEGY" in text:
            replace_text_keep_format(shape, content.get("subtitle", ""), "subtitle")
        elif "Elaborate" in text:
            body = sections[0]["slides"][0]["body"] if sections and sections[0]["slides"] else ""
            replace_text_keep_format(shape, body, "body")

    # --- スライド5: 概要コンテンツ ---
    s5_texts = find_textboxes(slides[4])
    for name, shape in s5_texts.items():
        text = shape.text_frame.text.strip()
        if text == "OUR":
            replace_text_keep_format(shape, sections[0]["slides"][0].get("title_top", ""), "overview_title_top")
        elif text == "COMPANY":
            replace_text_keep_format(shape, sections[0]["slides"][0].get("title_bottom", ""), "overview_title_bottom")
        elif "What we do" in text:
            replace_text_keep_format(shape, sections[0]["slides"][0].get("subtitle", ""), "overview_subtitle")
        elif "Briefly elaborate" in text:
            replace_text_keep_format(shape, sections[0]["slides"][0].get("detail", ""), "detail")

    # --- スライド7: セクション2区切り ---
    s7_texts = find_textboxes(slides[6])
    for name, shape in s7_texts.items():
        text = shape.text_frame.text.strip()
        if text == "OUR PROJECTS":
            replace_text_keep_format(shape, sections[1]["name"] if len(sections) > 1 else "", "section_name")
        elif "SEO STRATEGY" in text:
            replace_text_keep_format(shape, content.get("subtitle", ""), "subtitle")
        elif "Elaborate" in text:
            body = sections[1]["slides"][0]["body"] if len(sections) > 1 and sections[1]["slides"] else ""
            replace_text_keep_format(shape, body, "body")

    # --- スライド8: サービス/カード ---
    s8_texts = find_textboxes(slides[7])
    cards = sections[1]["slides"][0].get("cards", []) if len(sections) > 1 and sections[1]["slides"] else []
    card_titles = ["Service One", "Service Two", "Service Three", "Service Four"]
    elaborate_count = 0
    for name, shape in s8_texts.items():
        text = shape.text_frame.text.strip()
        if text == "WHAT WE OFFER":
            replace_text_keep_format(shape, sections[1]["slides"][0].get("title", ""), "card_slide_title")
        elif text in card_titles:
            idx = card_titles.index(text)
            if idx < len(cards):
                replace_text_keep_format(shape, cards[idx][0], "card_title")
        elif "Elaborate" in text:
            if elaborate_count < len(cards):
                replace_text_keep_format(shape, cards[elaborate_count][1], "card_desc")
            elaborate_count += 1

    # --- スライド10: 統計 ---
    # テンプレの配置順: "5.000"(y=59), "20K +"(y=300), "X 1.5"(y=541)
    # ラベル配置順:     y=228,          y=469,           y=710
    stats = sections[1]["slides"][1].get("stats", []) if len(sections) > 1 and len(sections[1]["slides"]) > 1 else []
    stat_value_order = ["5.000", "20K +", "X 1.5"]  # 上から順

    # 位置でソートしたラベルシェイプを集める
    stat_value_shapes = []
    label_shapes = []
    for shape in slides[9].shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text.strip()
        if text in stat_value_order:
            stat_value_shapes.append((shape.top, shape, stat_value_order.index(text)))
        elif "Elaborate" in text or "featured statistic" in text:
            label_shapes.append((shape.top, shape))

    stat_value_shapes.sort(key=lambda x: x[0])  # 上から順
    label_shapes.sort(key=lambda x: x[0])

    for i, (_, shape, _) in enumerate(stat_value_shapes):
        if i < len(stats):
            replace_text_keep_format(shape, stats[i][0], "stat_value")
    for i, (_, shape) in enumerate(label_shapes):
        if i < len(stats):
            replace_text_keep_format(shape, stats[i][1], "stat_label")

    # --- スライド13: セクション3区切り ---
    s13_texts = find_textboxes(slides[12])
    for name, shape in s13_texts.items():
        text = shape.text_frame.text.strip()
        if text == "ABOUT US":
            replace_text_keep_format(shape, sections[2]["name"] if len(sections) > 2 else "", "section_name")
        elif "SEO STRATEGY" in text:
            replace_text_keep_format(shape, content.get("subtitle", ""), "subtitle")
        elif "Elaborate" in text:
            body = sections[2]["slides"][0]["body"] if len(sections) > 2 and sections[2]["slides"] else ""
            replace_text_keep_format(shape, body, "body")

    # --- スライド15: タイムライン ---
    s15_texts = find_textboxes(slides[14])
    timeline = sections[2]["slides"][0].get("timeline", []) if len(sections) > 2 and sections[2]["slides"] else []
    year_labels = ["2005", "2015", "2025"]
    point_count = 0
    elaborate_count = 0
    for name, shape in s15_texts.items():
        text = shape.text_frame.text.strip()
        if text == "OUR HISTORY":
            replace_text_keep_format(shape, sections[2]["slides"][0].get("title", ""), "timeline_title")
        elif text in year_labels:
            idx = year_labels.index(text)
            if idx < len(timeline):
                replace_text_keep_format(shape, timeline[idx][0], "timeline_year")
        elif "Add a main point" in text:
            if point_count < len(timeline):
                replace_text_keep_format(shape, timeline[point_count][1], "timeline_heading")
            point_count += 1
        elif "Elaborate" in text:
            if elaborate_count < len(timeline):
                replace_text_keep_format(shape, timeline[elaborate_count][2], "timeline_desc")
            elaborate_count += 1

    # --- スライド17: クロージング ---
    s17_texts = find_textboxes(slides[16])
    for name, shape in s17_texts.items():
        text = shape.text_frame.text.strip()
        if "original statement" in text or "inspiring quote" in text:
            replace_text_keep_format(shape, content.get("closing_quote", "Thank you"), "closing_quote")

    # 使用するスライドだけ残す
    keep = [0, 1, 2, 4, 6, 7, 9, 12, 14, 16]
    delete_slides(prs, keep)
    _embed_brand_logo(prs, brand_logo)
    # スライドを間引いた後に書く(notes の添字は出力のページ順)
    _apply_speaker_notes(prs, content.get("notes") if isinstance(content, dict) else None)

    output_path = os.path.join(OUTPUT_DIR, output_name)
    prs.save(output_path)
    print(f"生成完了: {output_path}")
    return output_path


def _find_libreoffice():
    """LibreOfficeの実行パスを探す"""
    candidates = [
        "libreoffice",
        "C:/Program Files/LibreOffice/program/soffice.exe",
        "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
    ]
    for path in candidates:
        try:
            subprocess.run([path, "--version"], capture_output=True, timeout=10)
            return path
        except (FileNotFoundError, subprocess.TimeoutExpired):
            continue
    return None


def convert_to_pdf(pptx_path, pdf_path=None):
    """PPTXをPDFに変換（PowerPoint → LibreOffice の順で試行）"""
    if pdf_path is None:
        pdf_path = os.path.splitext(pptx_path)[0] + '.pdf'

    pptx_abs = os.path.abspath(pptx_path).replace('/', '\\')
    pdf_abs = os.path.abspath(pdf_path).replace('/', '\\')

    # 方法1: PowerPointデスクトップ版（フォント完全一致）
    try:
        ps_cmd = '; '.join([
            '$ErrorActionPreference = "Stop"',
            '$ppt = New-Object -ComObject PowerPoint.Application',
            f'$pres = $ppt.Presentations.Open("{pptx_abs}")',
            f'$pres.SaveAs("{pdf_abs}", 32)',
            '$pres.Close()',
            '$ppt.Quit()',
        ])
        subprocess.run(
            ['powershell.exe', '-NoProfile', '-Command', ps_cmd],
            check=True, capture_output=True, text=True, timeout=120
        )
        print(f"PDF出力（PowerPoint）: {pdf_path}")
        return pdf_path
    except (subprocess.CalledProcessError, FileNotFoundError):
        pass

    # 方法2: LibreOffice（フォントが近い代替に置換される場合あり）
    lo_path = _find_libreoffice()
    if lo_path:
        try:
            out_dir = os.path.dirname(pptx_abs) or '.'
            subprocess.run(
                [lo_path, '--headless', '--convert-to', 'pdf', '--outdir', out_dir, pptx_abs],
                check=True, capture_output=True, text=True, timeout=120
            )
            print(f"PDF出力（LibreOffice）: {pdf_path}")
            print("  ※ フォントが一部代替される場合があります")
            return pdf_path
        except subprocess.CalledProcessError as e:
            error_msg = e.stderr.strip() if e.stderr else str(e)
            raise RuntimeError(f"LibreOffice PDF変換エラー: {error_msg}")

    # どちらもない
    raise RuntimeError(
        "PDF変換に必要なソフトが見つかりません。\n"
        "以下のいずれかをインストールしてください:\n"
        "  1. PowerPointデスクトップ版（推奨・フォント完全一致）\n"
        "  2. LibreOffice（無料・フォントが近似になる場合あり）\n"
        "     https://www.libreoffice.org/download/"
    )


# === サンプルコンテンツ（生成AIトレンド） ===
SAMPLE_CONTENT = {
    "title_top": "生成AI",
    "title_mid": "2025年",
    "title_bottom": "トレンド",
    "subtitle": "主要な技術動向と今後の展望",

    "sections": [
        {
            "number": "01",
            "name": "マルチモーダル",
            "slides": [
                {
                    "type": "overview",
                    "title_top": "AI",
                    "title_bottom": "マルチモーダル",
                    "subtitle": "統合理解の時代へ",
                    "detail": "テキスト・画像・音声・動画を統合処理するモデルが主流に。リアルタイム対話や動画生成が実用化。",
                    "body": "GPT-4o、Gemini、Claude等が対応を強化。2025年は標準機能として定着。",
                },
            ],
        },
        {
            "number": "02",
            "name": "AIエージェント",

            "slides": [
                {
                    "type": "cards",
                    "title": "AIエージェントの主要カテゴリ",
                    "body": "自律型AIエージェントが急速に普及。開発・業務・リサーチで活用拡大。",
                    "cards": [
                        ("コーディング", "PR作成からバグ修正まで自動対応"),
                        ("業務自動化", "定型業務の自律実行が加速"),
                        ("リサーチ", "情報収集と統合を自動化"),
                        ("マルチAgent", "複数AIが協調して問題解決"),
                    ],
                },
                {
                    "type": "stats",
                    "stats": [
                        ("300%", "市場の前年比成長率"),
                        ("x 2.5", "生産性向上の倍率"),
                        ("85%", "大企業の導入率"),
                    ],
                },
            ],
        },
        {
            "number": "03",
            "name": "オープンソース",
            "slides": [
                {
                    "type": "timeline",
                    "title": "オープンソースAIの進化",
                    "timeline": [
                        ("2023", "Llama 2公開", "Meta、商用利用を許可"),
                        ("2024", "性能の急接近", "GPT-4に迫る性能を達成"),
                        ("2025", "実用化の加速", "企業導入が加速"),
                    ],
                    "body": "APIの代替から独自の強みを持つ選択肢へ進化。",
                },
            ],
        },
    ],

    "closing_quote": "AIは道具を超え、パートナーになりつつある",
}


if __name__ == "__main__":
    # --pdf フラグを検出して除去
    pdf_mode = "--pdf" in sys.argv
    argv = [a for a in sys.argv[1:] if a != "--pdf"]

    # 引数: [テンプレ名] [スタイル名] [配色名]
    # native既定はテンプレ本来の見た目を維持、legacy既定は固定の先頭スタイル。
    # 明示スタイル/配色はどちらの経路でも上書きする。
    template_name = argv[0] if len(argv) > 0 else None
    style_name = argv[1] if len(argv) > 1 else None
    color_name = argv[2] if len(argv) > 2 else None

    if template_name == "list":
        print("利用可能なテンプレート:")
        for t in list_templates():
            print(f"  - {t}")
        print(f"\nフォントスタイル（{len(FONT_STYLES)}種）:")
        for s in FONT_STYLES:
            print(f"  - {s['name']}")
        print(f"\n配色パターン（{len(COLOR_PALETTES)}種）:")
        for c in COLOR_PALETTES:
            print(f"  - {c['name']}")
        print(f"\n組み合わせ: {len(FONT_STYLES) * len(COLOR_PALETTES)}通り")
        sys.exit(0)

    try:
        template_path = pick_template(template_name)
        print(f"テンプレート: {os.path.basename(template_path)}")

        output_pptx = "output_presentation.pptx"
        output_path = generate_presentation(template_path, SAMPLE_CONTENT, output_pptx, style_name, color_name)

        if pdf_mode:
            convert_to_pdf(output_path)
    except (ValueError, FileNotFoundError, PermissionError, RuntimeError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        sys.exit(2)
