"""Design validation and preparation of native PowerPoint templates."""

import colorsys
import hashlib
import math
import re
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from pptx import Presentation
from pptx.presentation import Presentation as PresentationType
from pptx.util import Pt

from native_templates import _iter_shapes, is_native_presentation, parse_binding


VARIANT_IDS = ("default", "alt1", "alt2", "alt3")
DENSITIES = ("relaxed", "standard", "compact")
ANIMATIONS = ("none", "subtle", "standard", "presenter")
DEFAULT_DESIGN = {
    "variant": "default",
    "accent": None,
    "density": "standard",
    "animation": "none",
}
BODY_ROLES = {"subtitle", "detail", "body", "card_desc", "stat_label", "timeline_desc"}
DENSITY_RECOMMENDED_LENGTHS = {
    "relaxed": {"card_desc": 11, "stat_label": 7, "timeline_desc": 9},
    "standard": {"card_desc": 15, "stat_label": 10, "timeline_desc": 12},
    "compact": {"card_desc": 19, "stat_label": 12, "timeline_desc": 15},
}

_OPTIONS = {"variant": VARIANT_IDS, "density": DENSITIES, "animation": ANIMATIONS}
_ACCENT_FORMAT = re.compile(r"#[0-9A-Fa-f]{6}")
_VARIANT_NAMES = ("既定", "同系の深色", "色相を変更", "明暗反転")
_DENSITY_STYLES = {"relaxed": (1.12, 1.06, 1.2), "compact": (0.88, 0.94, 1.0)}
_BACKGROUNDS = ("bg", "surface", "card")
_MIN_CONTRAST = 4.5
_BLACK = (0, 0, 0)
_WHITE = (255, 255, 255)

# Each pair gives the primary accent and secondary fill. The three pairs are
# ordered by variant: deeper tones, a different hue, and inverted backgrounds.
_PALETTES = {
    "01_minimal_white": (("292D32", "454C55"), ("1F5753", "25413D"), ("DAE1E9", "ABB9C7")),
    "02_corporate_navy": (("18395E", "112A49"), ("524283", "372858"), ("9ACFFF", "78ACDF")),
    "03_editorial_terracotta": (("8D422F", "6E382C"), ("4A6037", "34462B"), ("F0AB90", "D68F70")),
    "04_botanical_sage": (("1B4130", "3A6049"), ("4C537F", "394263"), ("A9D3A7", "80B993")),
    "05_midnight_tech": (("83DCE0", "A6A6F2"), ("FAB682", "E39E76"), ("175A73", "33476F")),
    "06_bold_coral": (("9E4035", "5F3D47"), ("245E63", "33466E"), ("FFAA96", "D88E85")),
    "07_luxury_charcoal": (("F0D398", "C9A66F"), ("BBCDE3", "A2B6D0"), ("735322", "514237")),
    "08_ocean_blue": (("164D8D", "265481"), ("3D5481", "494565"), ("8BCBFF", "83B5D8")),
    "09_playful_lilac": (("563B97", "6B5222"), ("8E3D5D", "523B74"), ("D3BBFF", "ECC66B")),
    "10_japanese_ink": (("962F2D", "393436"), ("265863", "2B4147"), ("FFAA96", "B5B2B8")),
    "11_calm_clinic": (("005561", "234750"), ("364D80", "313E5D"), ("88DDD3", "7AB5BA")),
    "12_startup_pitch": (("DFEF94", "FFA7C8"), ("99D3FF", "AEA8FE"), ("456122", "813257")),
    "13_academic_burgundy": (("69243D", "44485A"), ("2A5754", "354B56"), ("F5B6C7", "A2B4D1")),
    "14_friendly_classroom": (("235A42", "735621"), ("315C85", "544370"), ("A4DAB3", "E8C779")),
    "15_sakura_spring": (("853651", "743853"), ("4B507F", "503655"), ("F2AAC6", "D98EAC")),
    "16_isometric_studio": (("163657", "407D96"), ("79314C", "D87577"), ("57EEDC", "66ABFF")),
    "17_neon_prism_3d": (("60B3FF", "945DFF"), ("FFBC62", "FF5C92"), ("164A71", "7F237D")),
    "18_aurora_glass": (("8AC4FF", "7363E2"), ("FFA9CC", "FF805F"), ("185466", "513688")),
    "19_architect_blueprint": (("91ADFF", "3681F2"), ("FFCE75", "FA8E48"), ("184578", "147390")),
    "20_kintsugi_depth": (("F1A277", "B87538"), ("AFDDBF", "8FAD93"), ("674318", "875D2B")),
    "21_swiss_bauhaus_3d": (("891826", "102F89"), ("185A65", "D88531"), ("FF8875", "699AFF")),
    "22_obsidian_fintech_3d": (("4FB997", "C69C61"), ("94C7FF", "BC93DF"), ("006455", "A5763B")),
    "23_terracotta_monolith_3d": (("783320", "986130"), ("385C49", "94AE7C"), ("FFAE86", "DBAF61")),
    "24_botanical_crystal_3d": (("124939", "278773"), ("454284", "79A4C8"), ("88E8B4", "44C6CA")),
    "25_cyber_lattice_3d": (("E18B37", "5ECADB"), ("DEAEFF", "59FFCC"), ("8E4208", "23738E")),
}


def _error(path, key, allowed, value, reason=None):
    message = f"{key} の指定値「{str(value)[:40]}」が無効です。許容値は {allowed} です。"
    if reason:
        message += reason
    error = ValueError(message)
    error.details = [{"path": path, "message": message}]
    return error


def _normalize_accent(accent):
    if not isinstance(accent, str) or _ACCENT_FORMAT.fullmatch(accent) is None:
        raise _error("design.accent", "accent", "null または # に続く半角16進数6桁", accent)
    return accent.upper()


def normalize_design(design) -> dict:
    """Return an independent, complete design dict with validated values."""
    if design is None:
        return DEFAULT_DESIGN.copy()
    if not isinstance(design, dict):
        raise _error("design", "design", "null またはオブジェクト", design)

    normalized = DEFAULT_DESIGN.copy()
    for key, value in design.items():
        if key not in DEFAULT_DESIGN:
            raise _error("design", "design のキー", ", ".join(DEFAULT_DESIGN), key)
        if key == "accent":
            normalized[key] = _normalize_accent(value) if value is not None else None
        else:
            if not isinstance(value, str) or value not in _OPTIONS[key]:
                raise _error(f"design.{key}", key, ", ".join(_OPTIONS[key]), value)
            normalized[key] = value
    return normalized


def _rgb(color):
    if isinstance(color, str):
        digits = color.removeprefix("#")
        return tuple(int(digits[i:i + 2], 16) for i in (0, 2, 4))
    return tuple(color)


def _hex(rgb):
    return "#%02X%02X%02X" % rgb


def _linear(channel):
    value = channel / 255
    return value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4


_LINEAR_CHANNELS = tuple(_linear(channel) for channel in range(256))


def _brightness(rgb):
    """WCAG relative luminance with the contrast formula's 0.05 offset."""
    red, green, blue = (_LINEAR_CHANNELS[channel] for channel in rgb)
    return 0.2126 * red + 0.7152 * green + 0.0722 * blue + 0.05


def _on_color(rgb):
    brightness = _brightness(rgb)
    return _BLACK if brightness / 0.05 >= 1.05 / brightness else _WHITE


def _allowed_brightness(backgrounds):
    # Between adjacent backgrounds, the color must be brighter than all
    # preceding backgrounds and darker than all following backgrounds.
    lower = 0.05
    for background in sorted(backgrounds):
        upper = background / _MIN_CONTRAST
        if lower <= upper:
            yield lower, upper
        lower = background * _MIN_CONTRAST
    if lower <= 1.05:
        yield lower, 1.05


def adjust_accent(theme, accent) -> tuple[tuple[int, int, int], dict]:
    """Return the RGB accent and any adjustment, preserving HSL hue and saturation."""
    original = _normalize_accent(accent)
    rgb = _rgb(original)
    backgrounds = [_brightness(_rgb(theme[role])) for role in _BACKGROUNDS]
    brightness = _brightness(rgb)
    bands = list(_allowed_brightness(backgrounds))
    if any(lower <= brightness <= upper for lower, upper in bands):
        return rgb, {}

    hue, lightness, saturation = colorsys.rgb_to_hls(*(channel / 255 for channel in rgb))

    def rgb_at(level):
        return tuple(round(channel * 255) for channel in colorsys.hls_to_rgb(hue, level, saturation))

    candidates = []
    for lower, upper in bands:
        brighten = brightness < lower
        near, far = (lightness, 1.0) if brighten else (lightness, 0.0)
        # Along a fixed HSL hue and saturation, RGB luminance is monotonic.
        # Search to finer precision than the spacing of 8-bit RGB steps.
        for _ in range(24):
            mid = (near + far) / 2
            level = _brightness(rgb_at(mid))
            reached = level >= lower if brighten else level <= upper
            if reached:
                far = mid
            else:
                near = mid
        candidate = rgb_at(far)
        if lower <= _brightness(candidate) <= upper:
            candidates.append((abs(far - lightness), candidate))

    if not candidates:
        raise _error("design.accent", "accent", "背景とコントラスト比4.5以上の色", original,
                     "色相と彩度を保つ明度調整では条件を満たせません。")
    _, result = min(candidates)
    return result, {"accent": {"from": original, "to": _hex(result)}}


def _base_theme(template_id):
    from build_templates import THEMES

    for theme in THEMES:
        if theme["id"] == template_id:
            return theme
    raise _error("template_id", "template_id", ", ".join(theme["id"] for theme in THEMES), template_id)


def _blend(base, tint, amount):
    return tuple(round(start + (end - start) * amount) for start, end in zip(base, tint))


def _variant_theme(base, variant):
    theme = base.copy()
    if variant == "default":
        from build_templates import _on

        theme.setdefault("on_accent2", _on(theme["accent2"]))
        return theme

    accent_hex, secondary_hex = _PALETTES[base["id"]][VARIANT_IDS.index(variant) - 1]
    accent, secondary = _rgb(accent_hex), _rgb(secondary_hex)
    dark = _brightness(base["bg"]) < 0.23
    if variant == "alt3":
        dark = not dark

    # Keep the original paper and panel colors for the same-hue variant.
    if variant != "alt1":
        background = _BLACK if dark else _WHITE
        theme.update(
            bg=_blend(background, accent, 0.09 if dark else 0.03),
            surface=_blend(background, accent, 0.19 if dark else 0.10),
            card=_blend(background, accent, 0.15 if dark else 0.05),
        )

    foreground = _WHITE if dark else _BLACK
    theme.update(
        ink=_blend(foreground, accent, 0.17 if dark else 0.36),
        muted=_blend(foreground, accent, 0.37 if dark else 0.67),
        accent=accent,
        accent2=secondary,
        on_accent=_on_color(accent),
        on_accent2=_on_color(secondary),
    )
    return theme


def resolve_theme(template_id, design) -> tuple[dict, dict]:
    """Resolve template colors and report any custom accent adjustment."""
    settings = normalize_design(design)
    theme = _variant_theme(_base_theme(template_id), settings["variant"])
    if settings["accent"] is None:
        return theme, {}

    accent, adjusted = adjust_accent(theme, settings["accent"])
    theme["accent"] = accent
    theme["on_accent"] = _on_color(accent)
    return theme, adjusted


def variants_for(template_id) -> list[dict]:
    """Return display names and RGB hex swatches in catalog order."""
    base = _base_theme(template_id)
    variants = []
    for variant, name in zip(VARIANT_IDS, _VARIANT_NAMES):
        theme = _variant_theme(base, variant)
        variants.append({"id": variant, "name": name,
                         "swatch": [_hex(theme[role]) for role in ("bg", "accent", "ink")]})
    return variants


def _part_hashes(source):
    with ZipFile(source) as archive:
        return sorted((entry.filename, hashlib.sha256(archive.read(entry)).digest())
                      for entry in archive.infolist() if not entry.is_dir())


@lru_cache(maxsize=len(_PALETTES))
def _default_part_hashes(template_id):
    from build_templates import build_theme

    output = BytesIO()
    build_theme(_base_theme(template_id)).save(output)
    return _part_hashes(output)


def _color_error(key, value):
    allowed = "default" if key == "variant" else "null"
    return _error(f"design.{key}", key, allowed, value,
                  "色を変更できるのは同梱テンプレートとファイル名・全パートが一致する場合です。")


def _apply_density(prs, density):
    body_scale, other_scale, line_spacing = _DENSITY_STYLES[density]
    for slide in prs.slides:
        for shape in _iter_shapes(slide.shapes):
            if not shape.has_text_frame:
                continue
            try:
                binding = parse_binding(shape.name or "")
            except ValueError as exc:
                raise _error("design.density", "density", "standard", density,
                             f"図形「{(shape.name or '')[:40]}」の差し込み指定が無効です。") from exc
            if binding is None:
                continue
            scale = body_scale if binding[1] in BODY_ROLES else other_scale
            for paragraph in shape.text_frame.paragraphs:
                paragraph.line_spacing = line_spacing
                for font in (paragraph.font, *(run.font for run in paragraph.runs)):
                    original = font.size
                    if original is not None:
                        size = Pt(math.floor(2 * original.pt * scale + 0.5) / 2)
                        if density == "compact":
                            size = max(size, min(Pt(10), original))
                        font.size = size


def prepare_template(template_path, design) -> tuple[PresentationType, dict]:
    """Open or rebuild a template and apply density before text replacement."""
    settings = normalize_design(design)
    path = Path(template_path)
    if settings == DEFAULT_DESIGN:
        return Presentation(str(path)), {}

    adjusted = {}
    if settings["variant"] != "default" or settings["accent"] is not None:
        from build_templates import build_theme

        key = "variant" if settings["variant"] != "default" else "accent"
        template_id = path.stem
        if template_id not in _PALETTES or path.suffix != ".pptx":
            raise _color_error(key, settings[key])
        try:
            source_parts = _part_hashes(path)
        except (BadZipFile, FileNotFoundError) as exc:
            raise _color_error(key, settings[key]) from exc
        if source_parts != _default_part_hashes(template_id):
            raise _color_error(key, settings[key])
        theme, adjusted = resolve_theme(template_id, settings)
        prs = build_theme(theme)
    else:
        prs = Presentation(str(path))
        if not is_native_presentation(prs):
            key = "density" if settings["density"] != "standard" else "animation"
            raise _error(f"design.{key}", key, DEFAULT_DESIGN[key], settings[key],
                         "従来のテンプレートでは既定のデザインのみ指定できます。")

    if settings["density"] != "standard":
        _apply_density(prs, settings["density"])
    return prs, adjusted


def _check_stats_colors(prs, slide, art, theme):
    """Keep legacy color overrides only where they contrast with the artwork."""
    from PIL import Image
    from pptx.dml.color import RGBColor

    image = Image.open(BytesIO(art))
    sx, sy = image.width / prs.slide_width, image.height / prs.slide_height
    dark = _brightness(theme["bg"]) < _brightness(theme["ink"])
    for shape in slide.shapes:
        binding = parse_binding(shape.name)
        if not binding or binding[1] not in ("stat_value", "stat_label"):
            continue
        box = (round(shape.left*sx), round(shape.top*sy),
               round((shape.left+shape.width)*sx), round((shape.top+shape.height)*sy))
        bounds = image.crop(box).getextrema()
        bg = _brightness(tuple(pair[int(dark)] for pair in bounds))
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                fg = _brightness(run.font.color.rgb)
                if (fg/bg if dark else bg/fg) < _MIN_CONTRAST:
                    key = "ink" if binding[1] == "stat_value" else "muted"
                    run.font.color.rgb = RGBColor(*theme[key])


def apply_stats_art(prs, template_path, settings, stats_items, *, color_override=False):
    """Update only the native 3D stats picture, preserving shape IDs and layering."""
    from build_templates import SLIDE_KINDS, THEMES

    template_id = Path(template_path).stem
    if not any(t["id"] == template_id and t.get("art3d") for t in THEMES):
        return

    from visual_3d import parse_kpi_ratios, render_slide_art

    index = SLIDE_KINDS.index("stats")
    if index >= len(prs.slides):
        return
    slide = prs.slides[index]
    for shape in slide.shapes:
        if shape.name != "deco:art3d":
            continue
        old_id = shape.element.blip_rId
        if not old_id:
            continue
        theme, _ = resolve_theme(template_id, settings)
        art = render_slide_art(theme, index, "stats", parse_kpi_ratios(stats_items))
        _, new_id = slide.part.get_or_add_image_part(BytesIO(art))
        if new_id != old_id:
            shape.element.blipFill.blip.rEmbed = new_id
            if old_id not in slide.element.xpath("//@r:embed"):
                slide.part.drop_rel(old_id)
        if color_override:
            _check_stats_colors(prs, slide, art, theme)
        break
