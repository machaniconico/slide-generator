"""Local web UI backend for slide-generator (native templates only)."""

import argparse
import base64
import copy
import io
import json
import logging
import os
import re
import struct
import sys
import tempfile
import threading
import unicodedata
import urllib.parse
import uuid
import zipfile
import zlib

from flask import Flask, Response, jsonify, request, send_file, send_from_directory
from PIL import Image, ImageOps
from werkzeug.exceptions import BadRequest, RequestEntityTooLarge

import animation
import design as design_module
import visual_3d
from native_templates import parse_binding, validate_content
from slidegen_version import __version__

log = logging.getLogger("slide_studio")

ROOT = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(ROOT, "templates")
CATALOG_PATH = os.path.join(TEMPLATES_DIR, "catalog.json")
WEB_DIR = os.path.join(ROOT, "web")
STATIC_DIR = os.path.join(WEB_DIR, "static")
INDEX_PATH = os.path.join(WEB_DIR, "index.html")

MAX_BODY = 1024 * 1024
# 画像書き出し(/api/export-slides)だけは PNG 10 枚を base64 で受けるので上限が別。
# 復号後の合計 20MiB が base64 で約 26.7MiB になるため、ボディは 28MiB まで。
MAX_EXPORT_BODY = 28 * 1024 * 1024
MAX_EXPORT_SLIDES = 10
MAX_EXPORT_SLIDE_BYTES = 4 * 1024 * 1024
MAX_EXPORT_TOTAL_BYTES = 20 * 1024 * 1024
MAX_EXPORT_SIZE = (2560, 1440)
PNG_DATA_PREFIX = "data:image/png;base64,"
# /api/generate の brand_logo(data URL の接頭辞 → Pillow が返してよい形式。MPO は複数枚を持つ JPEG)
LOGO_FORMATS = {PNG_DATA_PREFIX: ("PNG",), "data:image/jpeg;base64,": ("JPEG", "MPO")}
LOGO_POSITIONS = ("all_corners", "cover_top_right", "none")
MAX_LOGO_BYTES = 1024 * 1024
MAX_LOGO_SOURCE_SIZE = (4096, 4096)
MAX_LOGO_SIZE = (512, 256)
# 入力上限(1MiB のボディ上限より手前で、フィールド単位の日本語メッセージを返すための値)
MAX_FIELD_CHARS = 2000      # 1 フィールドの文字数
MAX_TOTAL_CHARS = 30000     # 全フィールドの合計文字数
MAX_LIST_ITEMS = 30         # スライド/ページ(リスト)の件数
MAX_DEPTH = 8               # JSON の入れ子の深さ
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

CATEGORY_MAP = {
    "02_corporate_navy": "business",
    "05_midnight_tech": "business",
    "08_ocean_blue": "business",
    "01_minimal_white": "minimal",
    "07_luxury_charcoal": "minimal",
    "10_japanese_ink": "minimal",
    "03_editorial_terracotta": "creative",
    "04_botanical_sage": "creative",
    "06_bold_coral": "creative",
    "09_playful_lilac": "creative",
    "11_calm_clinic": "business",
    "12_startup_pitch": "business",
    "13_academic_burgundy": "minimal",
    "14_friendly_classroom": "creative",
    "15_sakura_spring": "creative",
    "16_isometric_studio": "3d",
    "17_neon_prism_3d": "3d",
    "18_aurora_glass": "3d",
    "19_architect_blueprint": "3d",
    "20_kintsugi_depth": "3d",
    "21_swiss_bauhaus_3d": "3d",
    "22_obsidian_fintech_3d": "3d",
    "23_terracotta_monolith_3d": "3d",
    "24_botanical_crystal_3d": "3d",
    "25_cyber_lattice_3d": "3d",
}

CATEGORY_LABEL = {
    "3d": "3D・立体",
    "business": "ビジネス",
    "minimal": "シンプル",
    "creative": "クリエイティブ",
}

SLIDE_LABELS = [
    "表紙", "目次", "区切り 01", "概要",
    "区切り 02", "ポイント", "数字",
    "区切り 03", "流れ", "おわり",
]

_GEN_LOCK = threading.Lock()
_SCENE_CACHE = {}   # (template_id, variant, accent, density) -> (mtime, scene, bytes)
_SCENE_CACHE_MAX = 64
_SCENE_CACHE_MAX_BYTES = 96 * 1024 * 1024
_SCENE_LOCK = threading.Lock()

app = Flask(__name__, static_folder=STATIC_DIR, static_url_path="/static")
app.config["MAX_CONTENT_LENGTH"] = MAX_BODY


def _safe_template_path(name):
    """catalog 由来のファイル名を検証し、templates/ 配下の実在する .pptx のパスを返す。不正なら None。"""
    if not isinstance(name, str) or not name:
        return None
    if name != os.path.basename(name) or "/" in name or "\\" in name or ".." in name:
        return None
    if not name.lower().endswith(".pptx"):
        return None
    base = os.path.realpath(TEMPLATES_DIR)
    path = os.path.realpath(os.path.join(base, name))
    if os.path.dirname(path) != base or not os.path.isfile(path):
        return None
    return path


def _load_catalog():
    with open(CATALOG_PATH, encoding="utf-8") as f:
        items = json.load(f)
    out = []
    for e in items:
        # 同梱テンプレート(CATEGORY_MAP に載る物)のみを対象にし、ファイルが無い/不正な名前のものは一覧に出さない
        if isinstance(e, dict) and e.get("id") in CATEGORY_MAP and _safe_template_path(e.get("file")):
            out.append(e)
    return out


def _catalog_index():
    return {e["id"]: e for e in _load_catalog()}


def _load_sample():
    from build_templates import SAMPLE
    return copy.deepcopy(SAMPLE)


def _load_style_names():
    from generate_from_template import COLOR_PALETTES, FONT_STYLES
    return (
        [s["name"] for s in FONT_STYLES],
        [c["name"] for c in COLOR_PALETTES],
    )


# ---------- scene extraction ----------

def _emu_pt(v):
    try:
        return round(float(v) / 12700.0, 2)
    except Exception:
        return 0.0


def _rgb_css(rgb):
    try:
        s = str(rgb)
        if len(s) == 6:
            return "#%s" % s.lower()
    except Exception:
        pass
    return None


def _safe_fill(shape):
    try:
        ftype = shape.fill.type
    except Exception:
        return None
    try:
        if int(ftype) == 1:  # SOLID
            return _rgb_css(shape.fill.fore_color.rgb)
    except Exception:
        return None
    return None


def _safe_line(shape):
    try:
        rgb = shape.line.color.rgb
        css = _rgb_css(rgb)
    except Exception:
        css = None
    try:
        w = shape.line.width
        wpt = round(float(w.pt), 2) if w is not None else None
    except Exception:
        wpt = None
    if css is None:
        return None, None
    return css, wpt


def _align_str(a):
    try:
        name = a.name if a is not None else None
    except Exception:
        name = None
    mapping = {"LEFT": "left", "CENTER": "center", "RIGHT": "right", "JUSTIFY": "justify"}
    return mapping.get(str(name), "left")


def _margins_pt(tf):
    def _m(v, default_emu):
        try:
            return round(float(v if v is not None else default_emu) / 12700.0, 2)
        except Exception:
            return round(float(default_emu) / 12700.0, 2)
    return {
        "l": _m(tf.margin_left, 91440),
        "r": _m(tf.margin_right, 91440),
        "t": _m(tf.margin_top, 45720),
        "b": _m(tf.margin_bottom, 45720),
    }


def _iter_flat(shapes):
    for shape in shapes:
        yield shape
        try:
            st = shape.shape_type
            if int(st) == 6 and hasattr(shape, "shapes"):
                for sub in _iter_flat(shape.shapes):
                    yield sub
        except Exception:
            continue


def _text_info(shape):
    tf = shape.text_frame
    paras = []
    for p in tf.paragraphs:
        runs = []
        for r in p.runs:
            try:
                sz = r.font.size.pt if r.font.size is not None else None
            except Exception:
                sz = None
            try:
                col = _rgb_css(r.font.color.rgb) if r.font.color is not None else None
            except Exception:
                col = None
            try:
                nm = r.font.name
            except Exception:
                nm = None
            try:
                bd = bool(r.font.bold)
            except Exception:
                bd = False
            runs.append({
                "text": r.text if isinstance(r.text, str) else "",
                "fontFamily": nm,
                "fontSize": round(float(sz), 2) if sz is not None else None,
                "bold": bd,
                "color": col,
            })
        paras.append({"align": _align_str(p.alignment), "runs": runs})
    text = "\n".join(p.text for p in tf.paragraphs)
    first = None
    for p in paras:
        for r in p["runs"]:
            if r["text"]:
                first = (p, r)
                break
        if first:
            break
    if first:
        p, r = first
        fam, size, bold, col, align = r["fontFamily"], r["fontSize"], r["bold"], r["color"], p["align"]
    else:
        fam, size, bold, col, align = None, None, False, None, "left"
    return text, paras, fam, size, bold, col, align


def _auto_kind(shape):
    try:
        auto = shape.auto_shape_type
    except Exception:
        return None
    try:
        name = auto.name if auto is not None else ""
    except Exception:
        name = str(auto)
    if name == "OVAL":
        return "ellipse"
    if name == "ROUNDED_RECTANGLE":
        return "roundRect"
    return "rect"


def _slide_bg(slide):
    try:
        fill = slide.background.fill
        if int(fill.type) == 1:
            css = _rgb_css(fill.fore_color.rgb)
            if css:
                return css
    except Exception:
        pass
    return "#ffffff"


def _anim_by_shape_id(slide):
    """animation_groups の 0 始まりグループ番号を shape_id ごとに引けるようにする。"""
    return {sid: gi for gi, ids in enumerate(animation.animation_groups(slide)) for sid in ids}


def _scene_bytes(value):
    """Estimate retained memory without encoding or copying base64 strings."""
    size = sys.getsizeof(value)
    if isinstance(value, dict):
        size += sum(sys.getsizeof(k) + _scene_bytes(v) for k, v in value.items())
    elif isinstance(value, list):
        size += sum(_scene_bytes(v) for v in value)
    return size


def _copy_scene(value):
    """Only JSON containers need independent copies for each request."""
    if isinstance(value, dict):
        return {k: _copy_scene(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_copy_scene(v) for v in value]
    return value


def build_scene(template_id, design=None):
    """design の色・密度を反映したシーンを返す。キャッシュは (id, variant, accent, density) の件数・容量制限付き LRU。
    animation は検証して design.animation に返すだけで、slides・キャッシュキーには影響しない。"""
    settings = design_module.normalize_design(design)
    idx = _catalog_index()
    if template_id not in idx:
        raise FileNotFoundError("unknown template")
    path = _safe_template_path(idx[template_id]["file"])
    if path is None:
        raise FileNotFoundError("unknown template")
    mtime = os.path.getmtime(path)
    key = (template_id, settings["variant"], settings["accent"], settings["density"])
    with _SCENE_LOCK:
        cached = _SCENE_CACHE.pop(key, None)
        if cached and cached[0] == mtime:
            _SCENE_CACHE[key] = cached
            scene = cached[1]
        else:
            with _GEN_LOCK:
                scene = _build_scene_uncached(path, settings)
            size = _scene_bytes(scene)
            if size <= _SCENE_CACHE_MAX_BYTES:
                _SCENE_CACHE[key] = (mtime, scene, size)
                total = sum(entry[2] for entry in _SCENE_CACHE.values())
                while len(_SCENE_CACHE) > _SCENE_CACHE_MAX or total > _SCENE_CACHE_MAX_BYTES:
                    total -= _SCENE_CACHE.pop(next(iter(_SCENE_CACHE)))[2]

    result = _copy_scene(scene)
    result["design"]["animation"] = settings["animation"]
    return result


def _build_scene_uncached(path, settings):
    prs, adjusted = design_module.prepare_template(
        path, dict(settings, animation="none"))
    width = _emu_pt(prs.slide_width)
    height = _emu_pt(prs.slide_height)
    slides = []
    for si, slide in enumerate(prs.slides):
        kind = SLIDE_LABELS[si] if si < len(SLIDE_LABELS) else "ページ"
        elements = []
        anim = _anim_by_shape_id(slide)
        for shape in _iter_flat(slide.shapes):
            try:
                st_int = int(shape.shape_type)
            except Exception:
                st_int = -1
            x = _emu_pt(shape.left)
            y = _emu_pt(shape.top)
            w = _emu_pt(shape.width)
            h = _emu_pt(shape.height)
            try:
                rot = float(shape.rotation or 0.0)
            except Exception:
                rot = 0.0
            if st_int == 13:  # picture
                try:
                    image = shape.image
                    mime = image.content_type.lower()
                    blob = image.blob
                except Exception:
                    # Linked pictures may have no embedded image part.
                    continue
                if not blob or mime not in {"image/png", "image/jpeg", "image/gif", "image/webp"}:
                    continue
                data = base64.b64encode(blob).decode("ascii")
                elements.append({
                    "kind": "image", "x": x, "y": y, "w": w, "h": h,
                    "src": f"data:{mime};base64,{data}",
                    "rotation": round(rot, 2),
                })
                continue
            if st_int == 9:  # connector line
                lc, lw = _safe_line(shape)
                elements.append({
                    "kind": "line", "x": x, "y": y, "w": w, "h": h,
                    "fill": None, "line": lc, "lineWidth": lw,
                    "rotation": round(rot, 2),
                })
                continue
            has_tf = False
            try:
                has_tf = bool(shape.has_text_frame)
            except Exception:
                has_tf = False
            txt = ""
            if has_tf:
                try:
                    txt = shape.text or ""
                except Exception:
                    txt = ""
            if has_tf and txt.strip():
                text, paras, fam, size, bold, col, align, = _text_info(shape)
                binding = None
                role = None
                try:
                    nm = shape.name or ""
                    if nm.startswith("sg:"):
                        parsed = parse_binding(nm)
                        if parsed:
                            binding, role = parsed
                except Exception:
                    binding, role = None, None
                fill = _safe_fill(shape)
                lc, lw = _safe_line(shape)
                elements.append({
                    "kind": "text", "x": x, "y": y, "w": w, "h": h,
                    "fill": fill, "line": lc, "lineWidth": lw,
                    "rotation": round(rot, 2),
                    "text": text, "paragraphs": paras,
                    "binding": binding, "role": role,
                    "anim": anim.get(shape.shape_id),
                    "fontFamily": fam, "fontSize": size, "bold": bold,
                    "color": col, "align": align,
                    "margins": _margins_pt(shape.text_frame),
                })
                continue
            ak = _auto_kind(shape)
            if ak is None:
                continue
            fill = _safe_fill(shape)
            lc, lw = _safe_line(shape)
            el = {
                "kind": ak, "x": x, "y": y, "w": w, "h": h,
                "fill": fill, "line": lc, "lineWidth": lw,
                "rotation": round(rot, 2),
            }
            if ak == "roundRect":
                el["radius"] = 10.0
            elements.append(el)
        slides.append({"title": kind, "background": _slide_bg(slide), "elements": elements,
                       "divider": animation.is_divider(slide)})
    return {"width": width, "height": height, "slides": slides, "design": dict(settings), "adjusted": adjusted,
            "recommended": dict(design_module.DENSITY_RECOMMENDED_LENGTHS[settings["density"]])}


# ---------- validation ----------

HARD_LIMITS = [
    ("title_top", 6), ("title_mid", 8), ("title_bottom", 8),
    ("subtitle", 30), ("closing_quote", 30),
]


def _str_len_ok(value, limit):
    return isinstance(value, str) and len(value) <= limit


def collect_warnings(content):
    warnings = []
    try:
        spec = content.get("design")
        density = spec.get("density", "standard") if isinstance(spec, dict) else "standard"
        lengths = design_module.DENSITY_RECOMMENDED_LENGTHS.get(density, design_module.DENSITY_RECOMMENDED_LENGTHS["standard"])
        desc_limit, label_limit, tl_limit = lengths["card_desc"], lengths["stat_label"], lengths["timeline_desc"]
        cards = content["sections"][1]["slides"][0].get("cards", [])
        for i, c in enumerate(cards):
            if isinstance(c, (list, tuple)) and len(c) == 2:
                if isinstance(c[0], str) and len(c[0]) > 6:
                    warnings.append({"path": "sections.1.slides.0.cards.%d.0" % i,
                                     "message": "カード%dのタイトルは6文字以内がおすすめです" % (i + 1)})
                if isinstance(c[1], str) and len(c[1]) > desc_limit:
                    warnings.append({"path": "sections.1.slides.0.cards.%d.1" % i,
                                     "message": "カード%dの説明は%d文字以内がおすすめです" % (i + 1, desc_limit)})
        stats = content["sections"][1]["slides"][1].get("stats", [])
        for i, s in enumerate(stats):
            if isinstance(s, (list, tuple)) and len(s) == 2:
                if isinstance(s[0], str) and len(s[0]) > 5:
                    warnings.append({"path": "sections.1.slides.1.stats.%d.0" % i,
                                     "message": "数値%dは5文字以内がおすすめです" % (i + 1)})
                if isinstance(s[1], str) and len(s[1]) > label_limit:
                    warnings.append({"path": "sections.1.slides.1.stats.%d.1" % i,
                                     "message": "ラベル%dは%d文字以内がおすすめです" % (i + 1, label_limit)})
        tl = content["sections"][2]["slides"][0].get("timeline", [])
        for i, t in enumerate(tl):
            if isinstance(t, (list, tuple)) and len(t) == 3:
                if isinstance(t[0], str) and len(t[0]) > 4:
                    warnings.append({"path": "sections.2.slides.0.timeline.%d.0" % i,
                                     "message": "年号%dは4文字以内がおすすめです" % (i + 1)})
                if isinstance(t[1], str) and len(t[1]) > 8:
                    warnings.append({"path": "sections.2.slides.0.timeline.%d.1" % i,
                                     "message": "見出し%dは8文字以内がおすすめです" % (i + 1)})
                if isinstance(t[2], str) and len(t[2]) > tl_limit:
                    warnings.append({"path": "sections.2.slides.0.timeline.%d.2" % i,
                                     "message": "説明%dは%d文字以内がおすすめです" % (i + 1, tl_limit)})
    except Exception:
        pass
    return warnings


def _check_hard_lengths(content):
    problems = []
    for key, limit in HARD_LIMITS:
        v = content.get(key)
        if isinstance(v, str) and len(v) > limit:
            problems.append({"path": key, "message": "%sは%d文字以内で入力してください（現在%d文字）" % (key, limit, len(v))})
    try:
        secs = content.get("sections", [])
        for i, sec in enumerate(secs):
            nm = sec.get("name") if isinstance(sec, dict) else None
            if isinstance(nm, str) and len(nm) > 10:
                problems.append({"path": "sections.%d.name" % i,
                                 "message": "セクション名は10文字以内で入力してください（現在%d文字）" % len(nm)})
        ov = secs[0]["slides"][0]
        for key, limit in (("title_top", 4), ("title_bottom", 8), ("subtitle", 15),
                           ("detail", 50), ("body", 40)):
            v = ov.get(key)
            if isinstance(v, str) and len(v) > limit:
                problems.append({"path": "sections.0.slides.0." + key,
                                 "message": "概要の%sは%d文字以内で入力してください（現在%d文字）" % (key, limit, len(v))})
        cs = secs[1]["slides"][0]
        for key, limit in (("title", 15), ("body", 40)):
            v = cs.get(key)
            if isinstance(v, str) and len(v) > limit:
                problems.append({"path": "sections.1.slides.0." + key,
                                 "message": "ポイントの%sは%d文字以内で入力してください（現在%d文字）" % (key, limit, len(v))})
        tls = secs[2]["slides"][0]
        for key, limit in (("title", 15), ("body", 40)):
            v = tls.get(key)
            if isinstance(v, str) and len(v) > limit:
                problems.append({"path": "sections.2.slides.0." + key,
                                 "message": "流れの%sは%d文字以内で入力してください（現在%d文字）" % (key, limit, len(v))})
    except Exception:
        pass
    return problems


def _check_limits(content, root_path=""):
    """件数・1 フィールド・合計文字数・深さの上限。違反は details 付き ValueError。"""
    problems = []
    total = [0]

    def walk(v, path, depth):
        if depth > MAX_DEPTH:
            problems.append({"path": path, "message": "入力の入れ子が深すぎます（%s）" % path})
            return
        if isinstance(v, str):
            total[0] += len(v)
            if len(v) > MAX_FIELD_CHARS:
                problems.append({"path": path, "message": "%s は%d文字以内で入力してください（現在%d文字）" % (path, MAX_FIELD_CHARS, len(v))})
        elif isinstance(v, (list, tuple)):
            if len(v) > MAX_LIST_ITEMS:
                problems.append({"path": path, "message": "%s は%d件以内にしてください（現在%d件）" % (path, MAX_LIST_ITEMS, len(v))})
            for i, x in enumerate(v[:MAX_LIST_ITEMS]):
                walk(x, "%s.%d" % (path, i) if path else str(i), depth + 1)
        elif isinstance(v, dict):
            for k, x in v.items():
                walk(x, "%s.%s" % (path, k) if path else str(k), depth + 1)

    walk(content, root_path, 0)
    if total[0] > MAX_TOTAL_CHARS:
        problems.append({"path": root_path, "message": "全体の文字数が多すぎます（上限%d文字、現在%d文字）" % (MAX_TOTAL_CHARS, total[0])})
    if problems:
        err = ValueError(problems[0]["message"])
        err.details = problems
        raise err


def validate_payload(content, check_lengths=True):
    if not isinstance(content, dict):
        raise ValueError("invalid content: expected dict")
    _check_limits(content)
    validate_content(content)
    hard = _check_hard_lengths(content) if check_lengths else []
    if hard:
        msg = hard[0]["message"]
        err = ValueError(msg)
        err.details = hard
        raise err
    style = content.get("style")
    color = content.get("color")
    if style:
        from generate_from_template import FONT_STYLES
        if style not in [s["name"] for s in FONT_STYLES]:
            raise ValueError("不明な書体です: %s" % style)
    if color:
        from generate_from_template import COLOR_PALETTES
        if color not in [c["name"] for c in COLOR_PALETTES]:
            raise ValueError("不明な文字色です: %s" % color)
    return collect_warnings(content)


# ---------- request guards ----------

def _host_ok():
    host = (request.host or "").lower()
    if host.startswith("["):
        end = host.find("]")
        hostname = host[1:end] if end != -1 else host
    else:
        hostname = host.split(":")[0]
    return hostname in ("localhost", "127.0.0.1", "::1")


@app.before_request
def _reject_foreign_host():
    # DNS rebinding 対策: 読み取り系を含む全リクエストで Host を検証する
    if not _host_ok():
        return jsonify({"error": "ローカルからのリクエストのみ許可されています。"}), 403
    return None


def _body_limit():
    """このリクエストに許すボディの上限。画像書き出し以外は MAX_BODY。"""
    return MAX_EXPORT_BODY if request.endpoint == "api_export_slides" else MAX_BODY


@app.before_request
def _set_body_limit():
    request.max_content_length = _body_limit()


@app.before_request
def _limit_unsized_body():
    """Content-Length の無いボディ(チャンク転送等)にも同じ上限をかける。

    Werkzeug は長さ不明のボディを MAX_CONTENT_LENGTH で黙って切り詰めるだけなので、
    切り詰め後の内容が正しい JSON だと上限超過が素通りする。ここで生の入力を
    上限 + 1 バイトまで読み、超えていれば 413 にする。収まれば読んだ内容を
    Content-Length 付きのボディとして差し戻す。
    """
    env = request.environ
    # request.content_length はキャッシュされるので触らず、environ を直接見る
    if env.get("CONTENT_LENGTH") or not env.get("wsgi.input_terminated"):
        return None
    raw = env.get("wsgi.input")
    if raw is None:
        return None
    limit = _body_limit()
    buf = bytearray()
    while len(buf) <= limit:
        chunk = raw.read(limit + 1 - len(buf))
        if not chunk:
            break
        buf += chunk
    if len(buf) > limit:
        raise RequestEntityTooLarge()
    env["wsgi.input"] = io.BytesIO(bytes(buf))
    env["CONTENT_LENGTH"] = str(len(buf))
    env.pop("wsgi.input_terminated", None)
    return None


def _origin_ok():
    origin = request.headers.get("Origin")
    if not origin:
        return True
    try:
        u = urllib.parse.urlparse(origin)
    except Exception:
        return False
    if u.scheme not in ("http", "https"):
        return False
    hostname = (u.hostname or "").lower()
    if hostname not in ("localhost", "127.0.0.1", "::1"):
        return False
    if u.netloc.lower() != (request.host or "").lower():
        return False
    return True


def _guard_write(*, content_type_error=415):
    if not _host_ok():
        return jsonify({"error": "ローカルからのリクエストのみ許可されています。"}), 403
    if not _origin_ok():
        return jsonify({"error": "外部オリジンからのリクエストは許可されていません。"}), 403
    ctype = (request.content_type or "").split(";")[0].strip().lower()
    if ctype != "application/json":
        return jsonify({"error": "JSON形式で送信してください。"}), content_type_error
    return None


# 文字列の外で意味を持つ文字(開き引用符か括弧)
_JSON_QUOTE_OR_BRACKET = re.compile(rb'["\[\]{}]')


def _nesting_too_deep(raw):
    """JSON 文字列リテラルの外の括弧深さを走査(デコード前に RecursionError を防ぐ)。
    画像の base64(数十 MiB の文字列)や大量のエスケープが来るので、追加メモリは一定にし、
    文字列の中身は bytes.find で次の引用符まで飛ばす。"""
    limit = MAX_DEPTH + 2  # リクエスト全体の包み(1 段)+ 余裕分
    depth = 0
    pos = 0
    while True:
        match = _JSON_QUOTE_OR_BRACKET.search(raw, pos)
        if match is None:
            return False
        pos = match.end()
        first = raw[match.start()]
        if first == 0x22:
            end = raw.find(b'"', pos)
            while end != -1:
                # 直前のバックスラッシュが奇数個ならエスケープされた引用符(開き引用符で必ず止まる)
                back = end - 1
                while raw[back] == 0x5C:
                    back -= 1
                if (end - 1 - back) % 2 == 0:
                    break
                end = raw.find(b'"', end + 1)
            if end == -1:
                return False    # 閉じていない文字列は末尾まで中身
            pos = end + 1
        elif first in (0x5B, 0x7B):
            depth += 1
            if depth > limit:
                return True
        else:
            depth -= 1


def _json_body():
    if _nesting_too_deep(request.get_data(cache=True)):
        return None, (jsonify({"error": "入力の入れ子が深すぎます（%d段以内にしてください）。" % MAX_DEPTH,
                               "details": [{"message": "入力の入れ子が深すぎます（%d段以内）" % MAX_DEPTH}]}), 400)
    try:
        data = request.get_json(force=False, silent=False)
    except BadRequest:
        return None, (jsonify({"error": "JSONの形式が正しくありません。"}), 400)
    if data is None:
        return None, (jsonify({"error": "JSON形式で送信してください。"}), 400)
    return data, None


# ---------- routes ----------

@app.get("/api/health")
def health():
    return jsonify({"status": "ok", "version": __version__})


@app.get("/api/templates")
def api_templates():
    entries = _load_catalog()
    out = []
    for e in entries:
        tid = e["id"]
        out.append({
            "id": tid,
            "name": e.get("name", tid),
            "description": e.get("description", ""),
            "category": CATEGORY_MAP.get(tid, "creative"),
            "file": e.get("file", tid + ".pptx"),
            "cover": "/static/previews/%s.png" % tid,
            "slides": 10,
            "art3d": bool(design_module._base_theme(tid).get("art3d")),
            "variants": design_module.variants_for(tid),
        })
    styles, colors = _load_style_names()
    from generate_from_template import FONT_STYLES, FIELD_STYLE_ROLE
    font_styles = [{
        "name": f["name"], "source": f["source"],
        "css_heading": f["css_heading"], "css_body": f["css_body"],
        "heading_bold": bool(f.get("heading_bold")), "body_bold": bool(f.get("body_bold")),
        "files": list(f["files"]),
    } for f in FONT_STYLES]
    # プレビューが生成側と同じ見出し / 本文の割り当てを使うための対応表(accent は見出し書体)
    font_roles = {k: ("body" if v == "body" else "heading") for k, v in FIELD_STYLE_ROLE.items()}
    return jsonify({
        "templates": out,
        "sample": _load_sample(),
        "styles": styles,
        "colors": colors,
        "font_styles": font_styles,
        "font_roles": font_roles,
    })


@app.get("/api/templates/<tid>/scene")
def api_scene(tid):
    if tid not in _catalog_index():
        return jsonify({"error": "テンプレートが見つかりません。"}), 404
    spec = {}
    known = ("variant", "accent", "density", "animation")
    # 同一キーが 2 回以上(同値でも)なら 400、path は design.<key>(SPEC §9 H。未知のキーも同じ)。未知のキーが 1 回なら無視する
    for key in request.args.keys():
        values = request.args.getlist(key)
        if len(values) > 1:
            message = "%s は 1 回だけ指定してください（%d 回指定されています）。" % (key, len(values))
            return jsonify({"error": "デザインの指定に問題があります。",
                            "details": [{"path": "design." + key,
                                         "message": message}]}), 400
        if key in known:
            spec[key] = values[0]
    try:
        scene = build_scene(tid, spec)
    except FileNotFoundError:
        return jsonify({"error": "テンプレートが見つかりません。"}), 404
    except ValueError as e:
        return jsonify({"error": "デザインの指定に問題があります。",
                        "details": getattr(e, "details", [{"message": str(e)}])}), 400
    return jsonify(scene)


@app.post("/api/templates/<tid>/stats-art")
def api_stats_art(tid):
    guard = _guard_write(content_type_error=400)
    if guard:
        return guard
    if tid not in _catalog_index():
        return jsonify({"error": "テンプレートが見つかりません。"}), 404
    body, err = _json_body()
    if err:
        return err

    from build_templates import SLIDE_KINDS
    index = SLIDE_KINDS.index("stats")
    if not design_module._base_theme(tid).get("art3d"):
        return jsonify(art3d=False, src=None, slideIndex=index)

    stats = body.get("stats") if isinstance(body, dict) else None
    if not isinstance(stats, list) or len(stats) != 3:
        return jsonify({"error": "stats は3件の配列で送信してください。"}), 400
    try:
        _check_limits(stats, root_path="stats")
    except ValueError as e:
        return jsonify({"error": str(e), "details": e.details}), 400
    try:
        settings = design_module.normalize_design(body.get("design"))
        palette, _ = design_module.resolve_theme(tid, settings)
    except ValueError as e:
        return jsonify({"error": "デザインの指定に問題があります。",
                        "details": getattr(e, "details", [{"message": str(e)}])}), 400

    ratios = visual_3d.parse_kpi_ratios(stats)
    png = visual_3d.render_slide_art(palette, index, "stats", stats_values=ratios)
    src = "data:image/png;base64," + base64.b64encode(png).decode("ascii")
    return jsonify(art3d=True, slideIndex=index, src=src, ratios=list(ratios))


@app.post("/api/validate")
def api_validate():
    guard = _guard_write()
    if guard:
        return guard
    data, err = _json_body()
    if err:
        return err
    content = data.get("content", data) if isinstance(data, dict) else None
    if content is None or not isinstance(content, dict):
        return jsonify({"error": "入力内容に問題があります。内容を確認してください。",
                        "details": [{"message": "contentはdict形式で送信してください"}]}), 400
    try:
        # Drafts may contain unfinished, over-limit text; export remains strict.
        warnings = validate_payload(content, check_lengths=data.get("draft") is not True)
    except ValueError as e:
        details = getattr(e, "details", [{"message": str(e)}])
        return jsonify({"error": "入力内容に問題があります。内容を確認してください。",
                        "details": details}), 400
    resp = {"valid": True}
    if warnings:
        resp["warnings"] = warnings
    return jsonify(resp)


@app.post("/api/generate")
def api_generate():
    guard = _guard_write()
    if guard:
        return guard
    data, err = _json_body()
    if err:
        return err
    template_id = data.get("template_id") if isinstance(data, dict) else None
    content = data.get("content") if isinstance(data, dict) else None
    if not isinstance(template_id, str) or template_id not in _catalog_index():
        return jsonify({"error": "テンプレートを選択してください。"}), 400
    if not isinstance(content, dict):
        return jsonify({"error": "入力内容に問題があります。内容を確認してください。"}), 400
    try:
        validate_payload(content)
    except ValueError as e:
        details = getattr(e, "details", [{"message": str(e)}])
        return jsonify({"error": "入力内容に問題があります。内容を確認してください。",
                        "details": details}), 400
    try:
        brand_logo = _decode_brand_logo(data.get("brand_logo"))
    except ValueError as e:
        return jsonify({"error": str(e), "details": [{"path": "brand_logo", "message": str(e)}]}), 400
    style_name = content.get("style") or None
    color_name = content.get("color") or None
    if style_name == "":
        style_name = None
    if color_name == "":
        color_name = None
    try:
        from generate_from_template import generate_presentation
        index = _catalog_index()
        src = _safe_template_path(index[template_id]["file"])
        if src is None:
            return jsonify({"error": "テンプレートが見つかりません。"}), 404
        payload = copy.deepcopy(content)
        payload.pop("style", None)
        payload.pop("color", None)
        with _GEN_LOCK:
            with tempfile.TemporaryDirectory() as tmp:
                out_path = os.path.abspath(os.path.join(tmp, "result.pptx"))
                generate_presentation(src, payload, out_path, style_name, color_name,
                                      brand_logo=brand_logo)
                with open(out_path, "rb") as f:
                    blob = f.read()
    except (ValueError, FileNotFoundError) as e:
        return jsonify({"error": "入力内容に問題があります。内容を確認してください。",
                        "details": getattr(e, "details", [{"message": str(e)}])}), 400
    buf = io.BytesIO(blob)
    buf.seek(0)
    return send_file(buf, mimetype=PPTX_MIME, as_attachment=True,
                     download_name="slides_%s.pptx" % template_id)


# ---------- 画像 / PDF 書き出し ----------

# PNG の色の種類 → 許されるビット深度 / 1 画素のチャンネル数
_PNG_DEPTHS = {0: (1, 2, 4, 8, 16), 2: (8, 16), 3: (1, 2, 4, 8), 4: (8, 16), 6: (8, 16)}
_PNG_CHANNELS = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}
# Adam7 の各パスの (開始 x, 開始 y, x の間隔, y の間隔)
_ADAM7_PASSES = ((0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4), (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2))


def _png_is_complete(raw, max_size=MAX_EXPORT_SIZE):
    """先頭だけが長さ 13 の IHDR で、IEND(長さ 0)で終わり、全チャンクの長さと CRC が揃っているか。

    Pillow は画素が揃っていれば IEND や CRC が欠けた PNG も読めてしまうので、load() とは別に確かめる。
    IEND の後ろに余りがあるもの、IEND が長さを持つものは壊れた PNG として扱う。
    IHDR の寸法・色の種類とビット深度の組・圧縮/フィルタ/インターレース方式、IDAT が 1 つ以上連続していること、
    IDAT の zlib が過不足なく終わり、展開後の長さが寸法から決まる長さ(各行のフィルタ 1 バイト込み)と一致することも確かめる。
    """
    view = memoryview(raw)
    if bytes(view[:8]) != b"\x89PNG\r\n\x1a\n":
        return False
    pos = 8    # 署名
    first = True
    decomp = None    # IHDR を読んだら作る zlib の展開器
    expected = 0     # 展開後のちょうどの長さ(IHDR から計算)
    total = 0
    idat = "before"  # before → in → after。IDAT は連続した 1 か所だけ
    while pos + 12 <= len(view):
        length = int.from_bytes(view[pos:pos + 4], "big")
        ctype = bytes(view[pos + 4:pos + 8])
        end = pos + 12 + length
        if end > len(view) or zlib.crc32(view[pos + 4:end - 4]) != int.from_bytes(view[end - 4:end], "big"):
            return False
        if first and (ctype != b"IHDR" or length != 13):
            return False
        if not first and ctype == b"IHDR":    # IHDR は先頭の 1 つだけ
            return False
        if first:
            width, height, depth, color, compression, filter_method, interlace = struct.unpack(
                ">IIBBBBB", view[pos + 8:pos + 21])
            if not (1 <= width <= max_size[0] and 1 <= height <= max_size[1]):
                return False
            if compression != 0 or filter_method != 0 or interlace not in (0, 1):
                return False
            if depth not in _PNG_DEPTHS.get(color, ()):
                return False
            bits = _PNG_CHANNELS[color] * depth
            if interlace == 0:
                expected = height * (1 + (width * bits + 7) // 8)
            else:
                # Adam7: 7 回のパスそれぞれが、空でなければ行ごとにフィルタ 1 バイトを持つ
                for x0, y0, dx, dy in _ADAM7_PASSES:
                    pw = (width - x0 + dx - 1) // dx
                    ph = (height - y0 + dy - 1) // dy
                    if pw > 0 and ph > 0:
                        expected += ph * (1 + (pw * bits + 7) // 8)
            decomp = zlib.decompressobj()
        first = False
        if ctype == b"IDAT":
            if idat == "after":
                return False
            idat = "in"
            # CRC が正しくても中身の zlib が途中で切れたもの・爆弾・長さ違いを弾く。展開量は expected + 1 までに抑える
            data = bytes(view[pos + 8:end - 4])
            try:
                while data:
                    if decomp.eof:
                        return False
                    out = decomp.decompress(data, expected - total + 1)
                    total += len(out)
                    if total > expected:
                        return False
                    data = decomp.unconsumed_tail
            except zlib.error:
                return False
        elif idat == "in":
            idat = "after"
        if ctype == b"IEND":
            return (length == 0 and end == len(view) and idat == "after"
                    and decomp.eof and decomp.unused_data == b"" and total == expected)
        pos = end
    return False


def _decode_export_slides(slides):
    """PNG の data URL の配列を検証し、(生の PNG, 読み込み済み画像) の配列を返す。違反は ValueError。"""
    if not isinstance(slides, list) or not 1 <= len(slides) <= MAX_EXPORT_SLIDES:
        raise ValueError("slides は1〜%d件の配列で送信してください。" % MAX_EXPORT_SLIDES)
    decoded = []
    total = 0
    for number, src in enumerate(slides, 1):
        if not isinstance(src, str) or not src.startswith(PNG_DATA_PREFIX):
            raise ValueError("%d枚目は PNG の data URL で送信してください。" % number)
        payload = src[len(PNG_DATA_PREFIX):]
        too_large = "%d枚目の画像が大きすぎます（1枚%dMiBまで）。" % (number, MAX_EXPORT_SLIDE_BYTES // (1024 * 1024))
        # 復号する前に長さで弾く(+4 は base64 の端数)
        if len(payload) > MAX_EXPORT_SLIDE_BYTES * 4 // 3 + 4:
            raise ValueError(too_large)
        try:
            raw = base64.b64decode(payload, validate=True)
        except ValueError:
            raise ValueError("%d枚目の base64 が正しくありません。" % number) from None
        if len(raw) > MAX_EXPORT_SLIDE_BYTES:
            raise ValueError(too_large)
        total += len(raw)
        if total > MAX_EXPORT_TOTAL_BYTES:
            raise ValueError("画像の合計が大きすぎます（%dMiBまで）。" % (MAX_EXPORT_TOTAL_BYTES // (1024 * 1024)))
        broken = "%d枚目は読み込める PNG 画像ではありません。" % number
        unreadable = (OSError, SyntaxError, ValueError, Image.DecompressionBombError)
        try:
            image = Image.open(io.BytesIO(raw))
        except unreadable:
            raise ValueError(broken) from None
        if image.format != "PNG":
            raise ValueError(broken)
        # 画素を展開する前にヘッダの寸法で弾く
        if image.width > MAX_EXPORT_SIZE[0] or image.height > MAX_EXPORT_SIZE[1]:
            raise ValueError("%d枚目の画像の寸法が大きすぎます（%d×%dまで）。" % ((number,) + MAX_EXPORT_SIZE))
        if not _png_is_complete(raw):
            raise ValueError(broken)
        try:
            image.load()    # 画素データが壊れている PNG はここで失敗する
        except unreadable:
            raise ValueError(broken) from None
        decoded.append((raw, image))
    return decoded


def _decode_brand_logo(raw_logo):
    """brand_logo を検証して、512×256 以内の付加情報の無い PNG にする。ロゴを置かない指定なら None、不正なら ValueError。"""
    if raw_logo is None:
        return None
    if not isinstance(raw_logo, dict):
        raise ValueError("ロゴの指定が正しくありません。")
    position = raw_logo.get("position")
    if not isinstance(position, str) or position not in LOGO_POSITIONS:
        raise ValueError("ロゴの位置は all_corners / cover_top_right / none のいずれかを指定してください。")
    data_url = raw_logo.get("data_url")
    if position == "none" or data_url is None or data_url == "":
        return None
    prefix = next((p for p in LOGO_FORMATS if isinstance(data_url, str) and data_url.startswith(p)), None)
    if prefix is None:
        raise ValueError("ロゴは PNG か JPEG の data URL で送信してください。")
    payload = data_url[len(prefix):]
    too_large = "ロゴ画像が大きすぎます（%dMiBまで）。" % (MAX_LOGO_BYTES // (1024 * 1024))
    if len(payload) > MAX_LOGO_BYTES * 4 // 3 + 4:
        raise ValueError(too_large)
    try:
        raw = base64.b64decode(payload, validate=True)
    except ValueError:
        raise ValueError("ロゴの base64 が正しくありません。") from None
    if len(raw) > MAX_LOGO_BYTES:
        raise ValueError(too_large)
    broken = "ロゴは読み込める画像ではありません。"
    # struct.error: 壊れた EXIF(b"II*\x00" など)を exif_transpose が読む時に出る
    # TypeError: PNG の xmp テキストが XML でない時に exif_transpose が出す
    unreadable = (OSError, SyntaxError, TypeError, ValueError, struct.error, Image.DecompressionBombError)
    try:
        image = Image.open(io.BytesIO(raw))
    except unreadable:
        raise ValueError(broken) from None
    if image.format not in LOGO_FORMATS[prefix]:
        raise ValueError(broken)
    # 画素を展開する前にヘッダの寸法で弾く
    if image.width > MAX_LOGO_SOURCE_SIZE[0] or image.height > MAX_LOGO_SOURCE_SIZE[1]:
        raise ValueError("ロゴ画像の寸法が大きすぎます（%d×%dまで）。" % MAX_LOGO_SOURCE_SIZE)
    if prefix == PNG_DATA_PREFIX and not _png_is_complete(raw, MAX_LOGO_SOURCE_SIZE):
        raise ValueError(broken)
    try:
        image.load()
        # EXIF を捨てる前に、向きの指定は画素へ反映する
        rgb = ImageOps.exif_transpose(image)
        if rgb.mode == "CMYK":
            rgb = rgb.convert("RGB")
        rgba = rgb.convert("RGBA")
    except unreadable:
        raise ValueError(broken) from None
    scale = min(1.0, MAX_LOGO_SIZE[0] / rgba.width, MAX_LOGO_SIZE[1] / rgba.height)
    if scale < 1.0:
        size = (max(1, round(rgba.width * scale)), max(1, round(rgba.height * scale)))
        rgba = rgba.resize(size, Image.Resampling.LANCZOS)
    # 画素だけから作り直す(EXIF・ICC・テキストなどの付加情報を持ち越さない)
    clean = Image.frombytes("RGBA", rgba.size, rgba.tobytes())
    buf = io.BytesIO()
    clean.save(buf, format="PNG")
    return {"png_bytes": buf.getvalue(), "width": clean.width, "height": clean.height, "position": position}


def _build_png_zip(slides):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as archive:
        for number, (raw, _image) in enumerate(slides, 1):
            archive.writestr("slide_%02d.png" % number, raw)
    return buf.getvalue()


def _build_pdf(slides):
    pages = []
    for _raw, image in slides:
        rgba = image.convert("RGBA")
        page = Image.new("RGB", rgba.size, (255, 255, 255))     # 透過は白地に合成する
        page.paste(rgba, mask=rgba.getchannel("A"))
        pages.append(page)
    buf = io.BytesIO()
    # PDF 内の画像は JPEG になるため、文字の輪郭と色が崩れないよう画質を上げ、色差を間引かない
    pages[0].save(buf, format="PDF", resolution=150.0, save_all=True, append_images=pages[1:],
                  quality=95, subsampling=0)
    return buf.getvalue()


_WINDOWS_RESERVED = re.compile(r"^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9]) *(?:\.|$)", re.IGNORECASE)


def _safe_download_name(name, extension):
    """利用者が指定した名前を、どの OS でも保存できるファイル名(拡張子つき)にする。"""
    text = unicodedata.normalize("NFC", name or "")
    # 制御文字・サロゲート・行区切り・表示順を入れ替える文字は捨てる
    text = "".join(c for c in text if unicodedata.category(c) not in ("Cc", "Cs", "Zl", "Zp")
                   and not ("\u202a" <= c <= "\u202e" or "\u2066" <= c <= "\u2069" or c in "\u200e\u200f\u061c"))
    text = re.sub(r'[<>:"/\\|?*;]', "_", text).strip(". ")
    if text.lower().endswith("." + extension):
        text = text[:-len(extension) - 1]
    text = text.encode("utf-8")[:150].decode("utf-8", "ignore").strip(". ")
    if _WINDOWS_RESERVED.match(text):
        text = "_" + text
    return "%s.%s" % (text or "slides", extension)


def _attachment_response(blob, mimetype, filename):
    """ASCII の filename と UTF-8 の filename* を併記した添付応答。"""
    stem, extension = filename.rsplit(".", 1)
    ascii_stem = re.sub(r"[^A-Za-z0-9._ -]+", "", stem).strip(". ") or "slides"
    response = Response(blob, mimetype=mimetype)
    response.headers.set("Content-Disposition", "attachment", **{
        "filename": "%s.%s" % (ascii_stem, extension),
        "filename*": "UTF-8''" + urllib.parse.quote(filename, safe="!#$&+-.^_`|~"),
    })
    return response


# 形式 → (作り方, MIME, 拡張子)
EXPORT_FORMATS = {
    "png_zip": (_build_png_zip, "application/zip", "zip"),
    "pdf": (_build_pdf, "application/pdf", "pdf"),
}


@app.post("/api/export-slides")
def api_export_slides():
    guard = _guard_write()
    if guard:
        return guard
    data, err = _json_body()
    if err:
        return err
    if not isinstance(data, dict):
        return jsonify({"error": "JSONのオブジェクトで送信してください。"}), 400
    export_format = data.get("format")
    if not isinstance(export_format, str) or export_format not in EXPORT_FORMATS:
        return jsonify({"error": "format は png_zip か pdf を指定してください。"}), 400
    filename = data.get("filename")
    if filename is not None and not isinstance(filename, str):
        return jsonify({"error": "filename は文字列で指定してください。"}), 400
    try:
        slides = _decode_export_slides(data.get("slides"))
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    build, mimetype, extension = EXPORT_FORMATS[export_format]
    return _attachment_response(build(slides), mimetype, _safe_download_name(filename, extension))


@app.get("/")
def index():
    return send_from_directory(WEB_DIR, "index.html")


def _log_exception(where):
    error_id = uuid.uuid4().hex[:8]
    log.exception("未処理の例外 error_id=%s where=%s", error_id, where)
    return error_id


# 5xx 応答の文言(エンドポイント別)。文言以外(ステータス決定・error_id・ログ)は unhandled() の 1 箇所だけで行う。
# ルート側で `except Exception` を書くと HTTPException の 5xx(503 等)が 500 に潰れるので書かない
# (tests/test_web_hardening.py がルート関数の except 節を検査する)。
_FAIL_MESSAGES = {
    "api_scene": "プレビューの作成に失敗しました。",
    "api_generate": "書き出しに失敗しました。内容を確認して再度お試しください。",
    "api_export_slides": "画像・PDFの書き出しに失敗しました。もう一度お試しください。",
}


@app.errorhandler(Exception)
def unhandled(e):
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException) and (e.code or 500) < 500:
        return e
    error_id = _log_exception(request.path)
    # 5xx の HTTPException(503 等)は元のステータスを保つ。それ以外の例外は 500
    status = e.code if isinstance(e, HTTPException) and e.code else 500
    message = _FAIL_MESSAGES.get(request.endpoint, "サーバー内部でエラーが発生しました。")
    return jsonify({"error": "%s（エラーID: %s）" % (message, error_id),
                    "error_id": error_id}), status


@app.errorhandler(413)
def too_large(_e):
    return jsonify({"error": "リクエストが大きすぎます（上限%dMiB）。" % (_body_limit() // (1024 * 1024))}), 413


@app.errorhandler(404)
def not_found(_e):
    return jsonify({"error": "見つかりません。"}), 404


def main():
    ap = argparse.ArgumentParser(description="SLIDE STUDIO local server")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--open", action="store_true")
    ap.add_argument("--version", action="version", version="SLIDE STUDIO %s" % __version__)
    args = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s %(message)s")
    if args.open:
        import threading as _th
        import webbrowser as _wb
        _th.Timer(0.8, lambda: _wb.open("http://127.0.0.1:%d/" % args.port)).start()
    app.run(host="127.0.0.1", port=args.port, debug=False)


if __name__ == "__main__":
    main()
