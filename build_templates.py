"""Build 25 native Japanese PowerPoint templates (16:9, 13.333x7.5in).

Usage:
  python build_templates.py [--output-dir DIR]

Writes 25 PPTX files + templates/catalog.json. Only overwrites its own
outputs; legacy decks are never touched.
"""

import argparse
import json
from io import BytesIO
import math
import os

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from native_templates import NATIVE_MARKER
from generate_from_template import calc_native_fit_size

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_OUT = os.path.join(SCRIPT_DIR, "templates")

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN = 0.7

SAMPLE = {
    "title_top": "企画",
    "title_mid": "伝わる",
    "title_bottom": "プレゼン",
    "subtitle": "アイデアを、次のアクションへ",
    "sections": [
        {
            "number": "01",
            "name": "背景と目的",
            "slides": [
                {
                    "type": "overview",
                    "title_top": "共有",
                    "title_bottom": "現状と課題",
                    "subtitle": "背景の整理",
                    "detail": "目的と現状を整理し、提案の方向性を共有します。",
                    "body": "課題を踏まえ、目指す姿を明確にします。",
                }
            ],
        },
        {
            "number": "02",
            "name": "提案の全体像",
            "slides": [
                {
                    "type": "cards",
                    "title": "提案のポイント",
                    "body": "四つの観点で価値を届けます。",
                    "cards": [
                        ["分かりやすさ", "要点を絞って伝える"],
                        ["進め方", "手順を明確にする"],
                        ["協力体制", "役割を分担する"],
                        ["継続支援", "振り返りを続ける"],
                    ],
                },
                {
                    "type": "stats",
                    "stats": [
                        ["120%", "目標達成の例"],
                        ["3倍", "効率化の例"],
                        ["85%", "満足度の例"],
                    ],
                },
            ],
        },
        {
            "number": "03",
            "name": "実行プラン",
            "slides": [
                {
                    "type": "timeline",
                    "title": "実行の流れ",
                    "timeline": [
                        ["01", "準備を整える", "体制と資料を準備"],
                        ["02", "提案を実行する", "順に取り組みを進行"],
                        ["03", "振り返り改善", "成果を確認し改善"],
                    ],
                    "body": "小さく始めて、確かめながら進めます。",
                }
            ],
        },
    ],
    "closing_quote": "小さく始めて、続けて育てる",
}

YG = "Yu Gothic"
YM = "Yu Mincho"

# id, file stem, display name, description, palette, heading font,
# cover mode, cards/stats/timeline family
THEMES = [
    dict(id="01_minimal_white", name="ミニマル ホワイト",
         desc="白×黒のスイス風。水平罫線と余白で整える。",
         bg=(255, 255, 255), surface=(245, 245, 243), ink=(17, 17, 17),
         muted=(90, 90, 90), accent=(17, 17, 17), accent2=(200, 200, 200),
         card=(255, 255, 255), on_accent=(255, 255, 255),
         font_h=YG, cover=0, cards="row", stats="row", timeline="row", divider=0),
    dict(id="02_corporate_navy", name="コーポレート ネイビー",
         desc="ネイビー×ブルーの分割パネル。堅実な提案向け。",
         bg=(255, 255, 255), surface=(232, 238, 246), ink=(16, 38, 76),
         muted=(80, 100, 130), accent=(27, 78, 150), accent2=(16, 38, 76),
         card=(255, 255, 255), on_accent=(255, 255, 255),
         font_h=YG, cover=1, cards="rail", stats="rail", timeline="rail", divider=1),
    dict(id="03_editorial_terracotta", name="エディトリアル テラコッタ",
         desc="暖色ペーパー×テラコッタの serif 見出しコラム。",
         bg=(250, 244, 235), surface=(242, 230, 212), ink=(62, 39, 28),
         muted=(130, 100, 80), accent=(178, 92, 60), accent2=(122, 62, 40),
         card=(255, 252, 247), on_accent=(255, 255, 255),
         font_h=YM, cover=2, cards="grid", stats="row", timeline="asym", divider=2),
    dict(id="04_botanical_sage", name="ボタニカル セージ",
         desc="クリーム×深緑。楕円リーフと柔らかな面構成。",
         bg=(248, 246, 238), surface=(228, 234, 220), ink=(28, 58, 44),
         muted=(90, 115, 95), accent=(46, 92, 70), accent2=(140, 170, 145),
         card=(255, 255, 252), on_accent=(255, 255, 255),
         font_h=YG, cover=3, cards="asym", stats="asym", timeline="rail", divider=3),
    dict(id="05_midnight_tech", name="ミッドナイト テック",
         desc="深夜ネイビー×シアンの幾何グリッド。暗背景。",
         bg=(13, 22, 41), surface=(24, 36, 62), ink=(235, 242, 255),
         muted=(193, 205, 224), accent=(64, 200, 224), accent2=(150, 140, 230),
         card=(24, 36, 62), on_accent=(10, 18, 34),
         font_h=YG, cover=1, cards="grid", stats="grid", timeline="grid", divider=1),
    dict(id="06_bold_coral", name="ボールド コーラル",
         desc="クリーム×コーラルの大円と色面ブロック。",
         bg=(255, 250, 240), surface=(255, 235, 220), ink=(60, 30, 25),
         muted=(115, 77, 65), accent=(240, 90, 70), accent2=(45, 60, 90),
         card=(255, 255, 255), on_accent=(60, 30, 25),
         font_h=YG, cover=3, cards="asym", stats="asym", timeline="row", divider=0),
    dict(id="07_luxury_charcoal", name="ラグジュアリー チャコール",
         desc="チャコール×真鍮の細枠と serif 見出し。",
         bg=(32, 32, 34), surface=(48, 48, 52), ink=(242, 238, 230),
         muted=(213, 207, 196), accent=(198, 166, 100), accent2=(120, 110, 90),
         card=(48, 48, 52), on_accent=(30, 30, 32),
         font_h=YM, cover=0, cards="rail", stats="row", timeline="rail", divider=2),
    dict(id="08_ocean_blue", name="オーシャン ブルー",
         desc="白×コバルトの重なる帯と円。爽やかな reports 向け。",
         bg=(255, 255, 255), surface=(226, 238, 250), ink=(12, 45, 90),
         muted=(65, 94, 126), accent=(18, 90, 190), accent2=(90, 170, 230),
         card=(244, 248, 253), on_accent=(255, 255, 255),
         font_h=YG, cover=3, cards="row", stats="grid", timeline="asym", divider=3),
    dict(id="09_playful_lilac", name="プレイフル ライラック",
         desc="淡ライラック×黄の角丸カードとドット。",
         bg=(248, 245, 255), surface=(235, 228, 250), ink=(55, 45, 90),
         muted=(95, 80, 127), accent=(110, 85, 200), accent2=(230, 190, 60),
         card=(255, 255, 255), on_accent=(255, 255, 255),
         font_h=YG, cover=2, cards="grid", stats="rail", timeline="grid", divider=0),
    dict(id="10_japanese_ink", name="ジャパニーズ インク",
         desc="生成り×墨×朱の縦罫。和の編集組版。",
         bg=(250, 247, 240), surface=(238, 232, 220), ink=(30, 30, 32),
         muted=(120, 110, 95), accent=(200, 45, 35), accent2=(30, 30, 32),
         card=(255, 255, 255), on_accent=(255, 255, 255),
         font_h=YM, cover=2, cards="rail", stats="grid", timeline="rail", divider=2),
    dict(id="11_calm_clinic", name="カーム クリニック",
         desc="白×ティールの清潔な面構成。医療・公共向けで読みやすい。",
         bg=(255, 255, 255), surface=(232, 245, 244), ink=(14, 46, 54),
         muted=(62, 94, 100), accent=(0, 110, 115), accent2=(0, 78, 86),
         card=(246, 251, 251), on_accent=(255, 255, 255),
         font_h=YG, cover=3, cards="row", stats="grid", timeline="rail", divider=0),
    dict(id="12_startup_pitch", name="スタートアップ ピッチ",
         desc="黒×ライムの高コントラスト。大きな数字で押し切るピッチ向け。",
         bg=(14, 14, 16), surface=(30, 30, 34), ink=(246, 246, 240),
         muted=(190, 190, 184), accent=(196, 242, 66), accent2=(255, 95, 160),
         card=(30, 30, 34), on_accent=(14, 14, 16), line=(104, 104, 112),
         font_h=YG, cover=1, cards="asym", stats="asym", timeline="grid", divider=1),
    dict(id="13_academic_burgundy", name="アカデミック バーガンディ",
         desc="象牙白×ワインレッドの端正な serif 見出し。学術・研究発表向け。",
         bg=(253, 252, 249), surface=(241, 238, 232), ink=(32, 30, 38),
         muted=(88, 84, 96), accent=(122, 28, 52), accent2=(68, 82, 104),
         card=(255, 255, 255), on_accent=(255, 255, 255),
         font_h=YM, cover=0, cards="grid", stats="row", timeline="row", divider=2),
    dict(id="14_friendly_classroom", name="フレンドリー クラスルーム",
         desc="淡いクリーム×グリーンと陽だまりの黄。教育・研修向けで親しみやすい。",
         bg=(255, 253, 244), surface=(255, 241, 204), ink=(36, 52, 72),
         muted=(82, 96, 114), accent=(24, 120, 80), accent2=(255, 200, 60),
         card=(255, 255, 255), on_accent=(255, 255, 255),
         font_h=YG, cover=3, cards="grid", stats="rail", timeline="asym", divider=3),
    dict(id="15_sakura_spring", name="サクラ スプリング",
         desc="桜色×プラムの柔らかな色面。春・新年度・暮らしの企画向け。",
         bg=(255, 248, 248), surface=(252, 228, 234), ink=(74, 36, 52),
         muted=(122, 74, 94), accent=(170, 44, 94), accent2=(236, 150, 178),
         card=(255, 255, 255), on_accent=(255, 255, 255),
         font_h=YG, cover=2, cards="asym", stats="grid", timeline="row", divider=2),
    dict(id="16_isometric_studio", name="アイソメトリック スタジオ",
         desc="白磁と青緑の立体建築。空間設計・製品紹介に。",
         bg=(244, 249, 252), surface=(217, 233, 240), ink=(16, 41, 62),
         muted=(57, 79, 100), accent=(0, 87, 123), accent2=(56, 189, 209),
         card=(237, 246, 250), on_accent=(255, 255, 255), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="17_neon_prism_3d", name="ネオン プリズム 3D",
         desc="黒曜石に輝く光のプリズム。技術発表やイベントに。",
         bg=(6, 7, 25), surface=(20, 21, 48), ink=(244, 251, 255),
         muted=(184, 199, 231), accent=(67, 246, 255), accent2=(255, 66, 203),
         card=(16, 18, 41), on_accent=(0, 0, 0), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="18_aurora_glass", name="オーロラ グラス",
         desc="深い藍とオーロラのガラス層。サービスやビジョンの紹介に。",
         bg=(16, 15, 50), surface=(37, 35, 74), ink=(247, 248, 255),
         muted=(202, 200, 238), accent=(112, 255, 207), accent2=(152, 98, 255),
         card=(27, 28, 66), on_accent=(0, 0, 0), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="19_architect_blueprint", name="アーキテクト ブループリント",
         desc="紺地に浮かぶ建築透視図。設計レビューや開発計画に。",
         bg=(6, 30, 62), surface=(15, 52, 89), ink=(242, 250, 255),
         muted=(189, 219, 245), accent=(135, 220, 255), accent2=(66, 155, 251),
         card=(10, 42, 80), on_accent=(0, 0, 0), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="20_kintsugi_depth", name="金継ぎ デプス",
         desc="墨色と金の亀裂、明朝体。工芸・ブランドの物語に。",
         bg=(23, 23, 24), surface=(44, 41, 40), ink=(255, 249, 237),
         muted=(214, 203, 184), accent=(243, 198, 109), accent2=(176, 114, 54),
         card=(36, 34, 34), on_accent=(0, 0, 0), art3d=True,
         font_h=YM, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="21_swiss_bauhaus_3d", name="スイス バウハウス 3D",
         desc="生成りと朱・群青の立体幾何造形。デザイン提案・ブランド戦略に。",
         bg=(249, 244, 232), surface=(234, 227, 215), ink=(25, 27, 37),
         muted=(69, 66, 73), accent=(181, 34, 39), accent2=(25, 69, 188),
         card=(255, 251, 241), on_accent=(255, 255, 255), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="22_obsidian_fintech_3d", name="オブシディアン フィンテック 3D",
         desc="深黒の立体グリッドと光沢データ曲面。IR・決算説明・投資家ピッチに。",
         bg=(6, 12, 16), surface=(23, 39, 41), ink=(247, 248, 238),
         muted=(198, 217, 213), accent=(50, 228, 170), accent2=(237, 199, 132),
         card=(16, 30, 34), on_accent=(0, 0, 0), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="23_terracotta_monolith_3d", name="テラコッタ モノリス 3D",
         desc="砂岩とテラコッタの建築モノリスと斜光。建築・不動産・高級ブランドに。",
         bg=(247, 235, 217), surface=(233, 216, 195), ink=(48, 28, 22),
         muted=(85, 55, 44), accent=(152, 62, 37), accent2=(180, 129, 70),
         card=(252, 243, 229), on_accent=(255, 255, 255), art3d=True,
         font_h=YM, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="24_botanical_crystal_3d", name="ボタニカル クリスタル 3D",
         desc="乳白と翡翠の多面クリスタルと波紋。ESG・ヘルスケア・ウェルネスに。",
         bg=(245, 250, 244), surface=(217, 237, 227), ink=(12, 52, 42),
         muted=(48, 83, 71), accent=(0, 96, 71), accent2=(56, 182, 157),
         card=(232, 246, 239), on_accent=(255, 255, 255), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
    dict(id="25_cyber_lattice_3d", name="サイバー ラティス 3D",
         desc="濃スレートに浮かぶ高密度3D格子と発光ノード。AI・基盤設計・技術発表に。",
         bg=(16, 25, 39), surface=(35, 55, 74), ink=(239, 250, 255),
         muted=(195, 223, 239), accent=(255, 164, 58), accent2=(125, 232, 255),
         card=(24, 43, 61), on_accent=(0, 0, 0), art3d=True,
         font_h=YG, cover=3, cards="grid", stats="row", timeline="row", divider=0),
]

SLIDE_KINDS = ["cover", "agenda", "section", "overview", "section",
               "cards", "stats", "section", "timeline", "closing"]
NOTES_TEXT = ("Native template (sg: bindings). "
              "Edit via content.json keys; shape names like "
              "'sg:sections.0.name|section_name' show the binding. "
              "Do not rename sg: shapes.")


def _rgb(t):
    return RGBColor(t[0], t[1], t[2])


def _ea(run, font):
    from pptx.oxml.ns import qn
    from lxml import etree
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", font)


def _fmt(shape, text, font, size, color, bold=False, align=PP_ALIGN.LEFT):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    for index, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(0)
        p.line_spacing = 1.05
        run = p.add_run()
        run.text = line
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = _rgb(color)
        _ea(run, font)
    shape.fill.background()
    shape.line.fill.background()
    return shape


def _no_effects(shape):
    """Prevent the default Office theme from adding shadows to flat artwork."""
    shape._element.spPr.append(OxmlElement("a:effectLst"))
    style = shape._element.find(qn("p:style"))
    if style is not None:
        effect = style.find(qn("a:effectRef"))
        if effect is not None:
            effect.set("idx", "0")


def _tb(slide, l, t, w, h, text, th, font, size, color,
        bold=False, align=PP_ALIGN.LEFT, path=None, role=None, static=None):
    tx = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    if path is not None:
        tx.name = "sg:%s|%s" % (path, role)
    elif static:
        tx.name = static
    _fmt(tx, text, font, size, color, bold, align)
    return tx


def _rect(slide, l, t, w, h, fill=None, line=None, lw=1.0, name=None, round_=False, oval=False):
    if oval:
        kind = MSO_SHAPE.OVAL
    elif round_:
        kind = MSO_SHAPE.ROUNDED_RECTANGLE
    else:
        kind = MSO_SHAPE.RECTANGLE
    sp = slide.shapes.add_shape(kind, Inches(l), Inches(t), Inches(w), Inches(h))
    _no_effects(sp)
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = _rgb(line)
        sp.line.width = Pt(lw)
    sp.text_frame.clear()
    if name:
        sp.name = name
    return sp


def _hline(slide, l, t, w, color, lw=2.0, name=None):
    cn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                    Inches(l), Inches(t),
                                    Inches(l + w), Inches(t))
    cn.line.color.rgb = _rgb(color)
    cn.line.width = Pt(lw)
    _no_effects(cn)
    if name:
        cn.name = name
    return cn


def _vline(slide, l, t, h, color, lw=2.0, name=None):
    cn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                    Inches(l), Inches(t),
                                    Inches(l), Inches(t + h))
    cn.line.color.rgb = _rgb(color)
    cn.line.width = Pt(lw)
    _no_effects(cn)
    if name:
        cn.name = name
    return cn


def _ln(th):
    """Border color for cards / panels (theme may override via 'line')."""
    return th.get("line", th["accent2"])


def _bg(slide, th):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(th["bg"])


def _on(fill):
    """Readable text color on a filled panel (white for dark fills)."""
    lum = sum(fill) / 3.0
    if lum < 140:
        return (245, 247, 252)
    return (20, 25, 35)


def _footer(slide, th, num):
    f = th["muted"]
    left_color = f
    right_color = f
    if (num == 0 and th["cover"] == 1) or (num in (2, 4, 7) and th["divider"] == 1):
        left_color = th.get("on_accent2", _on(th["accent2"]))
    if num == 9 and th["id"] in ("02_corporate_navy", "05_midnight_tech"):
        left_color = right_color = th.get("on_accent2", _on(th["accent2"]))
    _tb(slide, MARGIN, 6.95, 8.0, 0.3, th["name_en"] if "name_en" in th else "SLIDE GENERATOR",
        th, YG, 10, left_color, align=PP_ALIGN.LEFT,
        static="foot:brand%d" % num)
    _tb(slide, 12.0, 6.95, 0.63, 0.3, "%02d" % (num + 1), th, YG, 10, right_color,
        align=PP_ALIGN.RIGHT, static="foot:num%d" % num)


def _label(slide, th, l, t, w, text):
    _tb(slide, l, t, w, 0.3, text, th, YG, 11, th["muted"],
        align=PP_ALIGN.LEFT, static="deco:label-%s-%s" % (text, str(l)))


def _notes(slide, extra=""):
    slide.notes_slide.notes_text_frame.text = NOTES_TEXT + extra


def _new_prs():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    prs.core_properties.keywords = NATIVE_MARKER
    return prs


def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


# ---- slide builders ----

# ---- decorations for themes 11-15 (drawn first, i.e. behind the slide text) ----

def _deco_new(sl, th, n, front=False):
    """Per-theme artwork. n = slide index 0..9. No-op for the original ten.

    front=True draws only the pieces that must sit above the slide's own shapes."""
    tid = th["id"]
    if th.get("art3d"):
        if not front:
            from visual_3d import render_slide_art

            art = render_slide_art(th, n, SLIDE_KINDS[n])
            picture = sl.shapes.add_picture(BytesIO(art), 0, 0, Inches(SLIDE_W), Inches(SLIDE_H))
            picture.name = "deco:art3d"
        return
    if front:
        if tid == "11_calm_clinic" and n == 0:
            _vline(sl, 10.4, 1.9, 1.8, th["accent"], 2.0, "deco:cross-v")
            _hline(sl, 9.5, 2.8, 1.8, th["accent"], 2.0, "deco:cross-h")
        if tid == "15_sakura_spring" and n == 0:
            cx, cy = 10.85, 2.85
            for k in range(5):
                a = math.radians(-90 + 72 * k)
                px, py = cx + 0.38 * math.cos(a), cy + 0.38 * math.sin(a)
                _rect(sl, px - 0.35, py - 0.35, 0.7, 0.7, fill=th["accent2"], oval=True, name="deco:petal%d" % k)
            _rect(sl, cx - 0.17, cy - 0.17, 0.34, 0.34, fill=th["accent"], oval=True, name="deco:pistil")
        return
    if tid == "11_calm_clinic":  # thin crosses and hairlines
        if n == 0:
            pass
        else:
            _vline(sl, 12.3, 0.4, 0.4, th["accent"], 1.5, "deco:plus-v")
            _hline(sl, 12.1, 0.6, 0.4, th["accent"], 1.5, "deco:plus-h")
            _hline(sl, MARGIN, 6.85, 11.93, th["accent2"], 0.75, "deco:footline")
    elif tid == "12_startup_pitch":  # progress bar + lime diagonal band
        _rect(sl, 0, 0, SLIDE_W * (n + 1) / 10.0, 0.12, fill=th["accent"], name="deco:progress")
        if n in (0, 9):
            band = _rect(sl, 8.9, 6.3, 3.9, 0.32, fill=th["accent"], name="deco:slash")
            band.rotation = -18
        elif n in (2, 4, 7):
            band = _rect(sl, 9.2, 5.9, 3.6, 0.22, fill=th["accent"], name="deco:slash")
            band.rotation = -18
    elif tid == "13_academic_burgundy":  # double rules
        if n in (0, 9):
            _rect(sl, 0.4, 0.3, 12.53, 6.5, line=th["accent"], lw=2.0, name="deco:frame-outer")
            _rect(sl, 0.5, 0.4, 12.33, 6.3, line=th["accent"], lw=0.75, name="deco:frame-inner")
        else:
            _hline(sl, MARGIN, 0.3, 11.93, th["accent"], 2.5, "deco:dbl-top1")
            _hline(sl, MARGIN, 0.38, 11.93, th["accent"], 0.75, "deco:dbl-top2")
            _hline(sl, MARGIN, 6.8, 11.93, th["accent"], 0.75, "deco:dbl-bot1")
            _hline(sl, MARGIN, 6.86, 11.93, th["accent"], 2.5, "deco:dbl-bot2")
    elif tid == "14_friendly_classroom":  # rounded color blocks + dots
        if n == 0:
            _rect(sl, 8.0, 4.9, 2.4, 1.5, fill=th["accent2"], round_=True, name="deco:soft-block")
            for i, x in enumerate((10.9, 11.5, 12.1)):
                _rect(sl, x, 0.35, 0.28, 0.28, fill=th["accent2"], oval=True, name="deco:dot%d" % i)
        else:
            _rect(sl, 0, 0.8, 0.4, 0.5, fill=th["accent2"], round_=True, name="deco:tab")
            for i, x in enumerate((11.5, 11.95, 12.4)):
                _rect(sl, x, 0.5, 0.24, 0.24, fill=th["accent2"], oval=True, name="deco:dot%d" % i)
    elif tid == "15_sakura_spring":  # overlapping circles / petals
        if n != 0:
            for i, x in enumerate((11.4, 11.75, 12.1)):
                _rect(sl, x, 0.4, 0.6, 0.6, line=th["accent2"], lw=1.5, oval=True, name="deco:ring%d" % i)


def b_cover(slide, th, S):
    _bg(slide, th)
    F = th["font_h"]
    mode = th["cover"]
    if mode == 0:  # centered Swiss
        if th["id"] == "07_luxury_charcoal":
            _rect(slide, 0.5, 0.4, 12.33, 6.4, line=th["accent"], lw=1, name="deco:frame")
        _hline(slide, 5.9, 1.5, 1.5, th["accent"], 3.0, "deco:rule-top")
        _tb(slide, 1.2, 1.9, 10.9, 1.1, S["title_top"], th, F, 54, th["ink"], True, PP_ALIGN.CENTER,
            path="title_top", role="title_top")
        _tb(slide, 1.2, 3.0, 10.9, 0.9, S["title_mid"], th, F, 40, th["ink"], True, PP_ALIGN.CENTER,
            path="title_mid", role="title_mid")
        _tb(slide, 1.2, 3.9, 10.9, 0.9, S["title_bottom"], th, F, 40, th["ink"], True, PP_ALIGN.CENTER,
            path="title_bottom", role="title_bottom")
        _hline(slide, 5.9, 5.1, 1.5, th["accent"], 3.0, "deco:rule-bot")
        _tb(slide, 1.2, 5.5, 10.9, 0.6, S["subtitle"], th, YG, 20, th["muted"], False, PP_ALIGN.CENTER,
            path="subtitle", role="subtitle")
    elif mode == 1:  # split panels
        _rect(slide, 0, 0, 5.6, 7.5, fill=th["accent2"], name="deco:panel")
        _rect(slide, 5.6, 0, 0.08, 7.5, fill=th["accent"], name="deco:stripe")
        _onpanel = th.get("on_accent2", _on(th["accent2"]))
        _tb(slide, 0.9, 1.4, 3.9, 0.5, "PROPOSAL", th, YG, 12, _onpanel, False, PP_ALIGN.LEFT, static="deco:kicker")
        _tb(slide, 0.9, 1.9, 3.9, 1.1, S["title_top"], th, F, 54, _onpanel, True, PP_ALIGN.LEFT,
            path="title_top", role="title_top")
        _tb(slide, 0.9, 3.0, 3.9, 0.8, S["title_mid"], th, F, 36, _onpanel, True, PP_ALIGN.LEFT,
            path="title_mid", role="title_mid")
        _tb(slide, 0.9, 3.8, 3.9, 0.8, S["title_bottom"], th, F, 36, _onpanel, True, PP_ALIGN.LEFT,
            path="title_bottom", role="title_bottom")
        _tb(slide, 6.6, 2.6, 5.4, 1.6, S["subtitle"], th, YG, 22, th["ink"], False, PP_ALIGN.LEFT,
            path="subtitle", role="subtitle")
        _hline(slide, 6.6, 4.4, 1.2, th["accent"], 3.0, "deco:rule")
    elif mode == 2:  # editorial columns
        _vline(slide, 1.1, 1.2, 5.0, th["accent"], 3.0, "deco:rail")
        _tb(slide, 1.6, 1.2, 2.0, 0.4, "VOL. 01 — COVER", th, YG, 11, th["muted"], static="deco:kicker")
        _tb(slide, 1.6, 1.7, 6.5, 1.2, S["title_top"], th, F, 54, th["ink"], True, PP_ALIGN.LEFT,
            path="title_top", role="title_top")
        _tb(slide, 1.6, 2.9, 6.5, 1.0, S["title_mid"], th, F, 44, th["ink"], True, PP_ALIGN.LEFT,
            path="title_mid", role="title_mid")
        _tb(slide, 1.6, 3.9, 6.5, 1.0, S["title_bottom"], th, F, 44, th["ink"], True, PP_ALIGN.LEFT,
            path="title_bottom", role="title_bottom")
        _tb(slide, 1.6, 5.1, 7.5, 0.8, S["subtitle"], th, YG, 20, th["muted"], False, PP_ALIGN.LEFT,
            path="subtitle", role="subtitle")
        if th["id"] == "10_japanese_ink":
            _rect(slide, 9.6, 1.7, 1.8, 1.8, fill=th["accent"], oval=True, name="deco:seal")
            _vline(slide, 11.8, 1.2, 5.0, th["ink"], 1.0, "deco:ink-rail")
        elif th["id"] == "09_playful_lilac":
            _rect(slide, 9.1, 2.0, 3.0, 3.8, fill=th["surface"], round_=True, name="deco:sidebox")
            _rect(slide, 9.7, 1.1, 1.8, 1.8, fill=th["accent2"], oval=True, name="deco:sun")
        else:
            _rect(slide, 9.6, 1.2, 2.5, 5.0, fill=th["surface"], name="deco:sidebox")
            for y in (2.0, 3.7, 5.4):
                _hline(slide, 10.0, y, 1.7, th["accent"], 1, "deco:editorial-%s" % y)
    else:  # blocks + circles
        if th.get("art3d"):
            _hline(slide, 1, 0.95, 0.65, th["accent"], 3, "deco:rule")
        elif th["id"] == "04_botanical_sage":
            _rect(slide, 9.0, 1.0, 3.1, 4.2, fill=th["surface"], oval=True, name="deco:leaf")
            _vline(slide, 10.55, 2.0, 3.8, th["accent2"], 1.5, "deco:stem")
        elif th["id"] == "06_bold_coral":
            _rect(slide, 8.6, 1.0, 3.7, 3.7, fill=th["accent"], oval=True, name="deco:circle")
            _rect(slide, 9.8, 5.1, 2.5, 0.4, fill=th["accent2"], name="deco:shortbar")
        else:
            _rect(slide, 8.6, 1.0, 3.6, 3.6, fill=th["surface"], oval=True, name="deco:block")
        if not th.get("art3d"):
            _rect(slide, 0, 0, 2.2, 0.5, fill=th["accent"], name="deco:bar")
        _tb(slide, 0.9, 1.2, 6.5, 1.2, S["title_top"], th, F, 54, th["ink"], True, PP_ALIGN.LEFT,
            path="title_top", role="title_top")
        _tb(slide, 0.9, 2.4, 6.5, 1.0, S["title_mid"], th, F, 44, th["accent"], True, PP_ALIGN.LEFT,
            path="title_mid", role="title_mid")
        _tb(slide, 0.9, 3.4, 6.5, 1.0, S["title_bottom"], th, F, 44, th["ink"], True, PP_ALIGN.LEFT,
            path="title_bottom", role="title_bottom")
        _tb(slide, 0.9, 4.7, 7.0, 0.8, S["subtitle"], th, YG, 20, th["muted"], False, PP_ALIGN.LEFT,
            path="subtitle", role="subtitle")
        if not th.get("art3d") and th["id"] != "06_bold_coral":
            _rect(slide, 10.6, 4.2, 1.6, 1.6, fill=th["accent"], name="deco:dot", oval=True)


def b_agenda(slide, th, S):
    _bg(slide, th)
    secs = S["sections"]
    _label(slide, th, MARGIN, 0.85, 4.0, "AGENDA — 目次")
    _tb(slide, MARGIN, 1.2, 8.9 if th.get("art3d") else 11.9, 0.9, "内容のご案内", th, th["font_h"], 36, th["ink"], True, PP_ALIGN.LEFT, static="deco:agenda-title")
    _hline(slide, MARGIN, 2.2, 11.9, th["accent"], 2.0, "deco:rule")
    xs = [MARGIN, 4.7, 8.7]
    for i in range(3):
        x = xs[i]
        _rect(slide, x, 2.7, 3.9, 3.4, fill=th["card"], line=_ln(th), lw=1.0, name="deco:agbox%d" % i, round_=(th["id"] == "09_playful_lilac"))
        _tb(slide, x + 0.3, 2.9, 3.3, 0.6, secs[i]["number"], th, YG, 22, th["accent"], True, PP_ALIGN.LEFT,
            path="sections.%d.number" % i, role="section_number")
        _tb(slide, x + 0.3, 3.5, 3.3, 0.9, secs[i]["name"], th, th["font_h"], 30, th["ink"], True, PP_ALIGN.LEFT,
            path="sections.%d.name" % i, role="section_name")
        _tb(slide, x + 0.3, 4.5, 3.3, 1.2, ("状況を共有する", "提案を具体化する", "実行につなげる")[i], th, YG, 18, th["muted"], static="deco:agsub%d" % i)


def b_divider(slide, th, S, sec_idx):
    _bg(slide, th)
    sec = S["sections"][sec_idx]
    mode = th["divider"]
    npath = "sections.%d.number" % sec_idx
    nmpath = "sections.%d.name" % sec_idx
    bpath = "sections.%d.slides.0.body" % sec_idx
    if mode == 0:
        width = 6.8 if th.get("art3d") else 11.0
        _tb(slide, MARGIN, 1.4, 3.0, 0.5, sec["number"], th, YG, 22, th["accent"], True, PP_ALIGN.LEFT,
            path=npath, role="section_number")
        _tb(slide, MARGIN, 1.9, width, 1.3, sec["name"], th, th["font_h"], 48, th["ink"], True, PP_ALIGN.LEFT,
            path=nmpath, role="section_name")
        _hline(slide, MARGIN, 3.4, 6.8 if th.get("art3d") else 11.9, th["accent"], 2.5, "deco:rule")
        _tb(slide, MARGIN, 3.8, 6.8 if th.get("art3d") else 11.9, 0.7, S["subtitle"], th, YG, 20, th["muted"], False, PP_ALIGN.LEFT,
            path="subtitle", role="subtitle")
        _tb(slide, MARGIN, 4.7, width, 1.2, sec["slides"][0].get("body", ""), th, YG, 20, th["ink"], False, PP_ALIGN.LEFT,
            path=bpath, role="body")
    elif mode == 1:
        _rect(slide, 0, 0, 4.6, 7.5, fill=th["accent2"], name="deco:panel")
        _onpanel = th.get("on_accent2", _on(th["accent2"]))
        _tb(slide, 0.9, 1.6, 2.8, 0.6, sec["number"], th, YG, 30, _onpanel, True, PP_ALIGN.LEFT,
            path=npath, role="section_number")
        _tb(slide, 0.8, 2.3, 3.2, 1.8, sec["name"], th, th["font_h"], 30, _onpanel, True, PP_ALIGN.LEFT,
            path=nmpath, role="section_name")
        _tb(slide, 5.6, 1.8, 6.3, 0.8, S["subtitle"], th, YG, 22, th["ink"], False, PP_ALIGN.LEFT,
            path="subtitle", role="subtitle")
        _hline(slide, 5.6, 2.8, 1.2, th["accent"], 3.0, "deco:rule")
        _tb(slide, 5.6, 3.2, 6.3, 2.0, sec["slides"][0].get("body", ""), th, YG, 20, th["muted"], False, PP_ALIGN.LEFT,
            path=bpath, role="body")
    elif mode == 2:
        _vline(slide, 1.0, 1.2, 4.6, th["accent"], 3.0, "deco:rail")
        _tb(slide, 1.5, 1.2, 2.5, 0.5, sec["number"], th, YG, 20, th["accent"], True, PP_ALIGN.LEFT,
            path=npath, role="section_number")
        _tb(slide, 1.5, 1.7, 9.5, 1.2, sec["name"], th, th["font_h"], 44, th["ink"], True, PP_ALIGN.LEFT,
            path=nmpath, role="section_name")
        _tb(slide, 1.5, 3.1, 9.5, 0.8, S["subtitle"], th, YG, 20, th["muted"], False, PP_ALIGN.LEFT,
            path="subtitle", role="subtitle")
        _tb(slide, 1.5, 4.1, 10.5, 1.4, sec["slides"][0].get("body", ""), th, YG, 20, th["ink"], False, PP_ALIGN.LEFT,
            path=bpath, role="body")
    else:
        _rect(slide, 0.9, 1.2, 11.5, 2.2, fill=th["surface"], name="deco:band")
        _tb(slide, 1.3, 1.4, 2.0, 0.6, sec["number"], th, YG, 22, th["accent"], True, PP_ALIGN.LEFT,
            path=npath, role="section_number")
        _tb(slide, 1.3, 2.0, 8.0, 1.0, sec["name"], th, th["font_h"], 40, th["ink"], True, PP_ALIGN.LEFT,
            path=nmpath, role="section_name")
        _tb(slide, 1.3, 3.8, 10.8, 0.7, S["subtitle"], th, YG, 20, th["muted"], False, PP_ALIGN.LEFT,
            path="subtitle", role="subtitle")
        _tb(slide, 1.3, 4.6, 10.8, 1.2, sec["slides"][0].get("body", ""), th, YG, 20, th["ink"], False, PP_ALIGN.LEFT,
            path=bpath, role="body")


def b_overview(slide, th, S):
    _bg(slide, th)
    ov = S["sections"][0]["slides"][0]
    P = "sections.0.slides.0."
    _label(slide, th, MARGIN, 0.85, 5.0, "OVERVIEW — 概要")
    if th.get("art3d") or th["id"] in ("02_corporate_navy", "05_midnight_tech", "07_luxury_charcoal"):
        _tb(slide, MARGIN, 1.2, 2.2, 0.7, ov["title_top"], th, th["font_h"], 36, th["accent"], True, PP_ALIGN.LEFT,
            path=P + "title_top", role="overview_title_top")
        _tb(slide, MARGIN, 1.9, 7.5, 1.1, ov["title_bottom"], th, th["font_h"], 44, th["ink"], True, PP_ALIGN.LEFT,
            path=P + "title_bottom", role="overview_title_bottom")
        premium = bool(th.get("art3d"))
        _tb(slide, MARGIN, 3.1, 7.5, 0.6, ov["subtitle"], th, YG, 20,
            th["ink"] if premium else th["accent"], premium, PP_ALIGN.LEFT,
            path=P + "subtitle", role="overview_subtitle")
        _hline(slide, MARGIN, 3.8, 7.0, th["accent"], 2.0, "deco:rule")
        _tb(slide, MARGIN, 4.0, 7.0, 1.4, ov["detail"], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
            path=P + "detail", role="detail")
        _tb(slide, MARGIN, 5.5, 7.0, 1.0, ov["body"], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")
        if th.get("art3d"):
            return
        _rect(slide, 8.6, 1.2, 3.9, 5.0, fill=th["surface"], line=_ln(th), lw=1.0, name="deco:side")
        _tb(slide, 8.9, 1.6, 3.3, 2.5, "要点を\n整理して\n共有する", th, th["font_h"], 30, th["ink"], True, PP_ALIGN.LEFT, static="deco:sidecopy")
    else:
        _tb(slide, MARGIN, 1.2, 11.9, 0.7, ov["title_top"], th, th["font_h"], 30, th["accent"], True, PP_ALIGN.LEFT,
            path=P + "title_top", role="overview_title_top")
        _tb(slide, MARGIN, 1.9, 11.9, 1.1, ov["title_bottom"], th, th["font_h"], 44, th["ink"], True, PP_ALIGN.LEFT,
            path=P + "title_bottom", role="overview_title_bottom")
        _tb(slide, MARGIN, 3.1, 11.9, 0.6, ov["subtitle"], th, YG, 20, th["accent"], False, PP_ALIGN.LEFT,
            path=P + "subtitle", role="overview_subtitle")
        _hline(slide, MARGIN, 3.8, 11.9, th["accent"], 2.0, "deco:rule")
        _tb(slide, MARGIN, 4.0, 5.7, 1.6, ov["detail"], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
            path=P + "detail", role="detail")
        _tb(slide, 6.9, 4.0, 5.7, 1.6, ov["body"], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")


# ---- cards families ----

def b_cards(slide, th, S):
    _bg(slide, th)
    fam = th["cards"]
    cs = S["sections"][1]["slides"][0]
    P = "sections.1.slides.0."
    cards = cs["cards"]
    _label(slide, th, MARGIN, 0.55, 5.0, "POINTS — 要点")
    rnd = th["id"] == "09_playful_lilac"
    if fam == "row":
        _tb(slide, MARGIN, 1.15, 11.9, 0.8, cs["title"], th, th["font_h"], 34, th["ink"], True, PP_ALIGN.LEFT,
            path=P + "title", role="card_slide_title")
        _tb(slide, MARGIN, 1.95, 11.9, 0.6, cs["body"], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")
        _hline(slide, MARGIN, 2.7, 11.9, th["accent"], 2.0, "deco:rule")
        xs = [MARGIN, 3.75, 6.8, 9.85]
        for i in range(4):
            x = xs[i]
            _rect(slide, x, 3.1, 2.78, 3.1, fill=th["card"], line=_ln(th), lw=1.0, name="deco:card%d" % i, round_=rnd)
            _rect(slide, x, 3.1, 2.78, 0.14, fill=th["accent"], name="deco:cardbar%d" % i)
            _tb(slide, x + 0.25, 3.45, 2.28, 0.6, cards[i][0], th, YG, 20, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "cards.%d.0" % i, role="card_title")
            _tb(slide, x + 0.25, 4.15, 2.28, 1.6, cards[i][1], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
                path=P + "cards.%d.1" % i, role="card_desc")
    elif fam == "grid":
        _tb(slide, MARGIN, 1.15, 11.9, 0.8, cs["title"], th, th["font_h"], 34, th["ink"], True, PP_ALIGN.LEFT,
            path=P + "title", role="card_slide_title")
        _tb(slide, MARGIN, 1.95, 11.9, 0.6, cs["body"], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")
        pos = [(MARGIN, 2.9), (6.75, 2.9), (MARGIN, 4.75), (6.75, 4.75)]
        tick_width, inset = (0.08, 0.62) if th.get("art3d") else (0.5, 1.0)
        for i, (x, y) in enumerate(pos):
            _rect(slide, x, y, 5.88, 1.6, fill=th["card"], line=_ln(th), lw=1.0, name="deco:card%d" % i, round_=rnd)
            _rect(slide, x + 0.3, y + 0.35, tick_width, 0.9, fill=th["accent"], name="deco:tick%d" % i)
            _tb(slide, x + inset, y + 0.2, 5.6 - inset, 0.55, cards[i][0], th, YG, 20, th["ink"], True, PP_ALIGN.LEFT,
                path=P + "cards.%d.0" % i, role="card_title")
            _tb(slide, x + inset, y + 0.75, 5.6 - inset, 0.65, cards[i][1], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
                path=P + "cards.%d.1" % i, role="card_desc")
    elif fam == "rail":
        _rect(slide, MARGIN, 1.0, 3.6, 5.4, fill=th["accent2"] if th["id"] == "02_corporate_navy" else th["surface"],
              name="deco:railpanel")
        _tb(slide, MARGIN + 0.3, 1.3, 3.0, 1.6, cs["title"], th, th["font_h"], 24, th["on_accent"] if th["id"] in ("02_corporate_navy",) else th["ink"],
            True, PP_ALIGN.LEFT, path=P + "title", role="card_slide_title")
        _tb(slide, MARGIN + 0.4, 3.1, 2.8, 1.2, cs["body"], th, YG, 18,
            th["on_accent"] if th["id"] in ("02_corporate_navy",) else th["muted"],
            False, PP_ALIGN.LEFT, path=P + "body", role="body")
        y = 1.0
        for i in range(4):
            _rect(slide, 4.9, y, 7.73, 1.2, fill=th["card"], line=_ln(th), lw=1.0, name="deco:card%d" % i, round_=rnd)
            _tb(slide, 5.2, y + 0.1, 2.4, 0.5, "0%d" % (i + 1), th, YG, 12, th["accent"], True, static="deco:cnum%d" % i)
            _tb(slide, 5.2, y + 0.45, 2.4, 0.6, cards[i][0], th, YG, 20, th["ink"], True, PP_ALIGN.LEFT,
                path=P + "cards.%d.0" % i, role="card_title")
            _tb(slide, 7.9, y + 0.25, 4.4, 0.7, cards[i][1], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
                path=P + "cards.%d.1" % i, role="card_desc")
            y += 1.35
    else:  # asym
        _tb(slide, MARGIN, 1.0, 11.9, 0.8, cs["title"], th, th["font_h"], 34, th["ink"], True, PP_ALIGN.LEFT,
            path=P + "title", role="card_slide_title")
        _tb(slide, MARGIN, 1.8, 11.9, 0.6, cs["body"], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")
        _rect(slide, MARGIN, 2.7, 5.2, 3.7, fill=th["accent"], name="deco:big")
        _tb(slide, MARGIN + 0.4, 2.9, 4.4, 0.6, cards[0][0], th, YG, 22, th["on_accent"], True, PP_ALIGN.LEFT,
            path=P + "cards.0.0", role="card_title")
        _tb(slide, MARGIN + 0.4, 3.6, 4.4, 1.0, cards[0][1], th, YG, 18, th["on_accent"], False, PP_ALIGN.LEFT,
            path=P + "cards.0.1", role="card_desc")
        _tb(slide, MARGIN + 0.4, 5.2, 4.4, 0.8, "ほか三つの観点 →", th, YG, 18, th["on_accent"], False, static="deco:more")
        ys = [2.7, 3.95, 5.2]
        for k in range(1, 4):
            i = k
            y = ys[k - 1]
            _rect(slide, 6.3, y, 6.33, 1.1, fill=th["card"], line=_ln(th), lw=1.0, name="deco:card%d" % i, round_=rnd)
            _tb(slide, 6.6, y + 0.1, 2.6, 0.5, cards[i][0], th, YG, 20, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "cards.%d.0" % i, role="card_title")
            _tb(slide, 9.4, y + 0.25, 3.2, 0.6, cards[i][1], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
                path=P + "cards.%d.1" % i, role="card_desc")


def b_stats(slide, th, S):
    _bg(slide, th)
    fam = th["stats"]
    st = S["sections"][1]["slides"][1]["stats"]
    P = "sections.1.slides.1.stats."
    _label(slide, th, MARGIN, 0.8, 6.0, "NUMBERS — 数字で見る")
    if th.get("art3d"):
        for i in range(3):
            center = 2.65 + 4 * i
            _tb(slide, center - 1.26, 3.0, 2.52, 1.1, st[i][0], th, th["font_h"], 44,
                th["ink"], True, PP_ALIGN.CENTER, path=P + "%d.0" % i, role="stat_value")
            _tb(slide, center - 1.9, 5.65, 3.8, 0.8, st[i][1], th, YG, 19,
                th["muted"], False, PP_ALIGN.CENTER, path=P + "%d.1" % i, role="stat_label")
    elif fam == "row":
        _hline(slide, MARGIN, 1.5, 11.9, th["accent"], 2.0, "deco:rule")
        xs = [MARGIN, 4.7, 8.7]
        for i in range(3):
            x = xs[i]
            _tb(slide, x, 2.0, 3.9, 1.4, st[i][0], th, th["font_h"], 60, th["accent"], True, PP_ALIGN.CENTER,
                path=P + "%d.0" % i, role="stat_value")
            _hline(slide, x + 1.4, 3.5, 1.1, th["accent2"], 2.0, "deco:srule%d" % i)
            _tb(slide, x, 3.8, 3.9, 0.7, st[i][1], th, YG, 18, th["ink"], False, PP_ALIGN.CENTER,
                path=P + "%d.1" % i, role="stat_label")
    elif fam == "grid":
        boxes = [(MARGIN, 1.6, 5.88, 2.1), (6.75, 1.6, 5.88, 2.1), (MARGIN, 3.9, 11.93, 2.1)]
        for i, (x, y, w, h) in enumerate(boxes):
            _rect(slide, x, y, w, h, fill=th["card"], line=_ln(th), lw=1.0, name="deco:stat%d" % i,
                  round_=(th["id"] == "09_playful_lilac"))
            _tb(slide, x + 0.4, y + 0.25, 3.4, 1.2, st[i][0], th, th["font_h"], 54, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "%d.0" % i, role="stat_value")
            _tb(slide, x + 0.4, y + 1.35, 4.5, 0.6, st[i][1], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
                path=P + "%d.1" % i, role="stat_label")
    elif fam == "rail":
        _tb(slide, MARGIN, 1.2, 3.4, 1.0, "数字で\n見る成果", th, th["font_h"], 32, th["ink"], True, PP_ALIGN.LEFT, static="deco:railt")
        _vline(slide, 4.3, 1.2, 5.0, th["accent"], 2.5, "deco:rail")
        y = 1.2
        for i in range(3):
            _tb(slide, 4.8, y, 3.2, 1.0, st[i][0], th, th["font_h"], 54, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "%d.0" % i, role="stat_value")
            _tb(slide, 8.2, y + 0.35, 4.3, 0.7, st[i][1], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
                path=P + "%d.1" % i, role="stat_label")
            y += 1.65
    else:  # asym
        _rect(slide, MARGIN, 1.4, 6.8, 3.6, fill=th["accent"], name="deco:big")
        _tb(slide, MARGIN + 0.5, 1.7, 5.8, 1.4, st[0][0], th, th["font_h"], 66, th["on_accent"], True, PP_ALIGN.LEFT,
            path=P + "0.0", role="stat_value")
        _tb(slide, MARGIN + 0.5, 3.1, 5.8, 0.7, st[0][1], th, YG, 18, th["on_accent"], False, PP_ALIGN.LEFT,
            path=P + "0.1", role="stat_label")
        _rect(slide, 8.0, 1.4, 4.63, 1.65, fill=th["card"], line=_ln(th), lw=1.0, name="deco:stat1")
        _rect(slide, 8.0, 3.35, 4.63, 1.65, fill=th["card"], line=_ln(th), lw=1.0, name="deco:stat2")
        for i, y in ((1, 1.4), (2, 3.35)):
            _tb(slide, 8.4, y + 0.15, 3.8, 0.9, st[i][0], th, th["font_h"], 40, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "%d.0" % i, role="stat_value")
            _tb(slide, 8.4, y + 1.0, 3.8, 0.5, st[i][1], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
                path=P + "%d.1" % i, role="stat_label")


def b_timeline(slide, th, S):
    _bg(slide, th)
    fam = th["timeline"]
    tl = S["sections"][2]["slides"][0]
    P = "sections.2.slides.0."
    ent = tl["timeline"]
    _label(slide, th, MARGIN, 0.55, 6.0, "STEPS — 進め方")
    if fam != "rail":
        _tb(slide, MARGIN, 1.15, 11.9, 0.8, tl["title"], th, th["font_h"], 34, th["ink"], True, PP_ALIGN.LEFT,
            path=P + "title", role="timeline_title")
    if fam == "row":
        if not th.get("art3d"):
            _hline(slide, MARGIN, 2.9, 11.9, th["accent"], 2.5, "deco:spine")
        xs = [MARGIN, 4.7, 8.7]
        for i in range(3):
            x = xs[i]
            if not th.get("art3d"):
                _rect(slide, x, 2.65, 0.5, 0.5, fill=th["accent"], name="deco:dot%d" % i, oval=True)
            _tb(slide, x, 3.35, 3.5, 0.5, ent[i][0], th, YG, 22, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.0" % i, role="timeline_year")
            _tb(slide, x, 3.9, 3.5, 0.6, ent[i][1], th, YG, 20, th["ink"], True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.1" % i, role="timeline_heading")
            _tb(slide, x, 4.55, 3.5, 0.8, ent[i][2], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
                path=P + "timeline.%d.2" % i, role="timeline_desc")
        _tb(slide, MARGIN, 5.7, 11.9, 0.7, tl["body"], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")
    elif fam == "rail":
        _rect(slide, MARGIN, 1.0, 3.4, 5.4, fill=th["surface"], name="deco:railpanel")
        _tb(slide, MARGIN + 0.4, 1.3, 2.6, 0.8, tl["title"], th, th["font_h"], 30, th["ink"], True, PP_ALIGN.LEFT,
            path=P + "title", role="timeline_title")
        _tb(slide, MARGIN + 0.4, 2.4, 2.6, 1.6, tl["body"], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")
        _vline(slide, 5.3, 1.2, 5.0, th["accent"], 2.5, "deco:spine")
        y = 1.2
        for i in range(3):
            _rect(slide, 5.08, y + 0.25, 0.44, 0.44, fill=th["accent"], name="deco:dot%d" % i, oval=True)
            _tb(slide, 5.9, y, 1.2, 0.5, ent[i][0], th, YG, 22, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.0" % i, role="timeline_year")
            _tb(slide, 7.2, y, 5.3, 0.55, ent[i][1], th, YG, 20, th["ink"], True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.1" % i, role="timeline_heading")
            _tb(slide, 7.2, y + 0.6, 5.3, 0.6, ent[i][2], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
                path=P + "timeline.%d.2" % i, role="timeline_desc")
            y += 1.65
    elif fam == "grid":
        ys = [2.2, 2.2, 2.2]
        xs = [MARGIN, 4.7, 8.7]
        for i in range(3):
            x = xs[i]
            _rect(slide, x, ys[i], 3.9, 3.0, fill=th["card"], line=_ln(th), lw=1.0, name="deco:tl%d" % i,
                  round_=(th["id"] == "09_playful_lilac"))
            _rect(slide, x, ys[i], 3.9, 0.16, fill=th["accent"], name="deco:tlbar%d" % i)
            _tb(slide, x + 0.3, ys[i] + 0.35, 3.3, 0.5, ent[i][0], th, YG, 20, th["accent"], True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.0" % i, role="timeline_year")
            _tb(slide, x + 0.3, ys[i] + 0.9, 3.3, 0.6, ent[i][1], th, YG, 20, th["ink"], True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.1" % i, role="timeline_heading")
            _tb(slide, x + 0.3, ys[i] + 1.6, 3.3, 0.9, ent[i][2], th, YG, 18, th["muted"], False, PP_ALIGN.LEFT,
                path=P + "timeline.%d.2" % i, role="timeline_desc")
        _tb(slide, MARGIN, 5.5, 11.9, 0.7, tl["body"], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")
    else:  # asym staggered
        _hline(slide, MARGIN, 3.6, 11.9, th["accent2"], 2.0, "deco:spine")
        boxes = [(MARGIN, 2.0, 3.6, 2.6), (4.85, 2.6, 3.6, 2.6), (8.75, 2.0, 3.88, 2.6)]
        for i, (x, y, w, h) in enumerate(boxes):
            _rect(slide, x, y, w, h, fill=th["card"] if i != 0 else th["accent"], line=_ln(th), lw=1.0,
                  name="deco:tl%d" % i)
            c0 = th["on_accent"] if i == 0 else th["accent"]
            c1 = th["on_accent"] if i == 0 else th["ink"]
            c2 = th["on_accent"] if i == 0 else th["muted"]
            _tb(slide, x + 0.3, y + 0.25, w - 0.6, 0.5, ent[i][0], th, YG, 20, c0, True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.0" % i, role="timeline_year")
            _tb(slide, x + 0.3, y + 0.8, w - 0.6, 0.6, ent[i][1], th, YG, 20, c1, True, PP_ALIGN.LEFT,
                path=P + "timeline.%d.1" % i, role="timeline_heading")
            _tb(slide, x + 0.3, y + 1.5, w - 0.6, 0.8, ent[i][2], th, YG, 18, c2, False, PP_ALIGN.LEFT,
                path=P + "timeline.%d.2" % i, role="timeline_desc")
        _tb(slide, MARGIN, 5.5, 11.9, 0.7, tl["body"], th, YG, 18, th["ink"], False, PP_ALIGN.LEFT,
            path=P + "body", role="body")


def b_closing(slide, th, S):
    _bg(slide, th)
    if th["id"] == "07_luxury_charcoal":
        _rect(slide, 0.5, 0.4, 12.33, 6.4, fill=None, line=th["accent"], lw=1.5, name="deco:frame")
    elif th["id"] == "10_japanese_ink":
        _vline(slide, 1.0, 1.0, 5.5, th["accent"], 4.0, "deco:rail")
        _vline(slide, 12.3, 1.0, 5.5, th["accent2"], 1.5, "deco:rail2")
    elif th["id"] in ("02_corporate_navy", "05_midnight_tech"):
        _rect(slide, 0, 6.3, 13.333, 1.2, fill=th["accent2"], name="deco:band")
    _label(slide, th, MARGIN, 1.3, 5.0, "CLOSING — おわりに")
    quote_y = 2.65 if th.get("art3d") else 2.0
    _tb(slide, 1.2, quote_y, 10.9, 1.95 if th.get("art3d") else 2.6, S["closing_quote"], th, th["font_h"], 40, th["ink"], True, PP_ALIGN.CENTER,
        path="closing_quote", role="closing_quote")
    _hline(slide, 6.1, 4.9, 1.1, th["accent"], 2.5, "deco:rule")
    _tb(slide, 1.2, 5.05 if th.get("art3d") else 5.3, 10.9, 0.6, "ご清聴ありがとうございました", th, YG, 18, th["muted"], False, PP_ALIGN.CENTER,
        static="deco:thanks")


THEME_EN = {
    "01_minimal_white": "MINIMAL WHITE", "02_corporate_navy": "CORPORATE NAVY",
    "03_editorial_terracotta": "EDITORIAL TERRACOTTA", "04_botanical_sage": "BOTANICAL SAGE",
    "05_midnight_tech": "MIDNIGHT TECH", "06_bold_coral": "BOLD CORAL",
    "07_luxury_charcoal": "LUXURY CHARCOAL", "08_ocean_blue": "OCEAN BLUE",
    "09_playful_lilac": "PLAYFUL LILAC", "10_japanese_ink": "JAPANESE INK",
    "11_calm_clinic": "CALM CLINIC", "12_startup_pitch": "STARTUP PITCH",
    "13_academic_burgundy": "ACADEMIC BURGUNDY", "14_friendly_classroom": "FRIENDLY CLASSROOM",
    "15_sakura_spring": "SAKURA SPRING",
    "16_isometric_studio": "ISOMETRIC STUDIO",
    "17_neon_prism_3d": "NEON PRISM 3D",
    "18_aurora_glass": "AURORA GLASS",
    "19_architect_blueprint": "ARCHITECT BLUEPRINT",
    "20_kintsugi_depth": "KINTSUGI DEPTH",
    "21_swiss_bauhaus_3d": "SWISS BAUHAUS 3D",
    "22_obsidian_fintech_3d": "OBSIDIAN FINTECH 3D",
    "23_terracotta_monolith_3d": "TERRACOTTA MONOLITH 3D",
    "24_botanical_crystal_3d": "BOTANICAL CRYSTAL 3D",
    "25_cyber_lattice_3d": "CYBER LATTICE 3D",
}


def build_theme(th):
    th = dict(th)
    th["name_en"] = THEME_EN[th["id"]]
    S = SAMPLE
    prs = _new_prs()

    # 1 cover
    sl = _blank(prs)
    # theme-specific deco behind cover text
    if th["id"] == "05_midnight_tech":
        for gx in (2.0, 4.5, 7.0, 9.5, 12.0):
            _vline(sl, gx, 0, 7.5, th["surface"], 1.0, "tmp:grid%d" % int(gx))
    if th["id"] == "08_ocean_blue":
        _rect(sl, 0, 5.9, 13.333, 1.6, fill=th["surface"], name="tmp:band")
        _rect(sl, 10.8, 0.6, 1.8, 1.8, fill=th["accent2"], name="tmp:circ", oval=True)
    if th["id"] == "09_playful_lilac":
        for dx, dy in ((11.0, 0.8), (11.8, 1.6), (10.4, 1.8)):
            _rect(sl, dx, dy, 0.45, 0.45, fill=th["accent2"], name="tmp:dot%d" % int(dx * 10), oval=True)
    _deco_new(sl, th, 0)
    b_cover(sl, th, S)
    _deco_new(sl, th, 0, front=True)
    _footer(sl, th, 0)
    _notes(sl, " cover")

    # 2 agenda
    sl = _blank(prs)
    _deco_new(sl, th, 1)
    b_agenda(sl, th, S)
    _footer(sl, th, 1)
    _notes(sl, " agenda")

    # 3 divider sec1
    sl = _blank(prs)
    _deco_new(sl, th, 2)
    b_divider(sl, th, S, 0)
    _footer(sl, th, 2)
    _notes(sl, " section divider 1")

    # 4 overview
    sl = _blank(prs)
    _deco_new(sl, th, 3)
    b_overview(sl, th, S)
    _footer(sl, th, 3)
    _notes(sl, " overview")

    # 5 divider sec2
    sl = _blank(prs)
    _deco_new(sl, th, 4)
    b_divider(sl, th, S, 1)
    _footer(sl, th, 4)
    _notes(sl, " section divider 2")

    # 6 cards
    sl = _blank(prs)
    _deco_new(sl, th, 5)
    b_cards(sl, th, S)
    _footer(sl, th, 5)
    _notes(sl, " cards x4")

    # 7 stats
    sl = _blank(prs)
    _deco_new(sl, th, 6)
    b_stats(sl, th, S)
    _footer(sl, th, 6)
    _notes(sl, " stats x3")

    # 8 divider sec3
    sl = _blank(prs)
    _deco_new(sl, th, 7)
    b_divider(sl, th, S, 2)
    _footer(sl, th, 7)
    _notes(sl, " section divider 3")

    # 9 timeline
    sl = _blank(prs)
    _deco_new(sl, th, 8)
    b_timeline(sl, th, S)
    _footer(sl, th, 8)
    _notes(sl, " timeline x3")

    # 10 closing
    sl = _blank(prs)
    _deco_new(sl, th, 9)
    b_closing(sl, th, S)
    _footer(sl, th, 9)
    _notes(sl, " closing")

    # drop tmp deco names? keep as deco (they don't start with sg:)
    for s in prs.slides:
        for shp in s.shapes:
            if shp.name.startswith("tmp:"):
                shp.name = "deco:" + shp.name[4:]
            if shp.has_text_frame and shp.text_frame.paragraphs[0].runs:
                run = shp.text_frame.paragraphs[0].runs[0]
                fitted_size = calc_native_fit_size(shp, shp.text, run.font.size)
                for paragraph in shp.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = fitted_size
    return prs


def main():
    ap = argparse.ArgumentParser(description="Build %d native templates" % len(THEMES))
    ap.add_argument("--output-dir", default=DEFAULT_OUT,
                    help="output dir for PPTX files (default: templates/)")
    args = ap.parse_args()
    os.makedirs(args.output_dir, exist_ok=True)

    from design import _part_hashes
    from zipfile import BadZipFile

    catalog = []
    for th in THEMES:
        prs = build_theme(th)
        fname = th["id"] + ".pptx"
        out = os.path.join(args.output_dir, fname)
        # ZIP timestamps change on save even when all OPC parts are identical.
        buffer = BytesIO()
        prs.save(buffer)
        try:
            unchanged = _part_hashes(out) == _part_hashes(buffer)
        except (FileNotFoundError, BadZipFile):
            unchanged = False
        if not unchanged:
            with open(out, "wb") as f:
                f.write(buffer.getvalue())
            print("wrote %s" % out)
        catalog.append({
            "id": th["id"],
            "name": th["name"],
            "file": fname,
            "style": "%s / %s" % (th["font_h"], th["desc"].split("。")[0]),
            "description": th["desc"],
            "slides": SLIDE_KINDS,
        })

    cat_path = os.path.join(args.output_dir, "catalog.json")
    with open(cat_path, "w", encoding="utf-8") as f:
        json.dump(catalog, f, ensure_ascii=False, indent=2)
    print("wrote %s" % cat_path)


if __name__ == "__main__":
    main()
