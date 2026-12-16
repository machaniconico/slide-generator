"""Native (sg: binding) template support.

Binding name format: ``sg:<dot path>|<field role>``
e.g. ``sg:title_top|title_top``, ``sg:sections.0.name|section_name``.

Numeric path components index lists. No eval() is used.
"""

import logging

logger = logging.getLogger(__name__)

NATIVE_MARKER = "slide-generator:native-v1"


def is_native_presentation(prs):
    """True when the deck carries the native marker in core keywords."""
    try:
        kw = (prs.core_properties.keywords or "").strip()
    except (AttributeError, KeyError, ValueError) as e:
        logger.warning("core_properties を読めないため非ネイティブ扱いにします: %s", e)
        return False
    return kw == NATIVE_MARKER


def parse_binding(shape_name):
    """Return (path, role) or None. Raise ValueError on malformed sg: names."""
    if not shape_name.startswith("sg:"):
        return None
    rest = shape_name[3:]
    if "|" not in rest:
        raise ValueError(
            "malformed binding '%s': expected 'sg:<path>|<role>'" % shape_name
        )
    path, role = rest.split("|", 1)
    path = path.strip()
    role = role.strip()
    if not path or not role:
        raise ValueError(
            "malformed binding '%s': empty path or role" % shape_name
        )
    for part in path.split("."):
        if not part:
            raise ValueError(
                "malformed binding '%s': empty path component" % shape_name
            )
    return path, role


def resolve_path(content, path):
    """Resolve a dot path against content dict/lists. Strings only."""
    cur = content
    for part in path.split("."):
        if part.isdigit():
            idx = int(part)
            if not isinstance(cur, (list, tuple)):
                raise ValueError(
                    "unresolved binding '%s': '%s' indexes a non-list" % (path, part)
                )
            if idx < 0 or idx >= len(cur):
                raise ValueError(
                    "missing data for '%s': index %d out of range" % (path, idx)
                )
            cur = cur[idx]
        else:
            if not isinstance(cur, dict):
                raise ValueError(
                    "unresolved binding '%s': key '%s' on non-dict" % (path, part)
                )
            if part not in cur:
                raise ValueError(
                    "missing data for '%s': key '%s' not found" % (path, part)
                )
            cur = cur[part]
    if not isinstance(cur, str):
        raise ValueError(
            "invalid data for '%s': expected string, got %s"
            % (path, type(cur).__name__)
        )
    return cur


def _require_str(obj, path):
    if not isinstance(obj, str):
        raise ValueError(
            "invalid data for '%s': expected string, got %s"
            % (path, type(obj).__name__)
        )
    return obj


# 必須キー以外で生成・Web が読む上位キー(design は normalize_design、notes は _validate_notes が検証)。型の情報源はここ 1 箇所。
# 文字列のみ許可し、null(None)は「既定」として扱う。新しい上位キーを読むときはここへ足す。
OPTIONAL_TOP_LEVEL_STR = ("style", "color")

# 発表者ノート(任意)の上限。content_schema.json と web/static/speaker_notes.js も同じ値
MAX_NOTES = 10
MAX_NOTE_CHARS = 2000


def _notes_error(message, path="notes"):
    err = ValueError(message)
    err.details = [{"path": path, "message": message}]
    return err


def _validate_notes(notes):
    """notes は省略・null か、MAX_NOTES 件以内の文字列の配列。"""
    if notes is None:
        return
    if not isinstance(notes, list):
        raise _notes_error("発表者ノート(notes)は文字列の配列で指定してください（現在の型: %s）" % type(notes).__name__)
    if len(notes) > MAX_NOTES:
        raise _notes_error("発表者ノート(notes)は%d件以内にしてください（現在%d件）" % (MAX_NOTES, len(notes)))
    for i, note in enumerate(notes):
        if not isinstance(note, str):
            raise _notes_error("%d枚目の発表者ノートは文字列で指定してください（現在の型: %s）" % (i + 1, type(note).__name__),
                               "notes.%d" % i)
        if len(note) > MAX_NOTE_CHARS:
            raise _notes_error("%d枚目の発表者ノートは%d文字以内で入力してください（現在%d文字）" % (i + 1, MAX_NOTE_CHARS, len(note)),
                               "notes.%d" % i)


def validate_content(content):
    """Validate the exact 3-section overview -> cards/stats -> timeline shape."""
    if not isinstance(content, dict):
        raise ValueError("invalid content: expected dict")
    for key in OPTIONAL_TOP_LEVEL_STR:
        value = content.get(key)
        if value is not None and not isinstance(value, str):
            raise ValueError("invalid data for '%s': expected string or null, got %s"
                             % (key, type(value).__name__))
    from design import normalize_design   # design.py が本モジュールを import するため遅延 import
    normalize_design(content.get("design"))
    _validate_notes(content.get("notes"))
    for key in ("title_top", "title_mid", "title_bottom", "subtitle", "closing_quote"):
        if key not in content:
            raise ValueError("missing data for '%s'" % key)
        _require_str(content[key], key)
    if "sections" not in content:
        raise ValueError("missing data for 'sections'")
    sections = content["sections"]
    if not isinstance(sections, list) or len(sections) != 3:
        n = len(sections) if isinstance(sections, list) else type(sections).__name__
        raise ValueError(
            "invalid 'sections': expected exactly 3 sections, got %s" % n
        )
    for i, sec in enumerate(sections):
        if not isinstance(sec, dict):
            raise ValueError("invalid 'sections.%d': expected dict" % i)
        for key in ("number", "name"):
            p = "sections.%d.%s" % (i, key)
            if key not in sec:
                raise ValueError("missing data for '%s'" % p)
            _require_str(sec[key], p)
        if "slides" not in sec or not isinstance(sec["slides"], list):
            raise ValueError("missing data for 'sections.%d.slides'" % i)
        for j, slide in enumerate(sec["slides"]):
            if not isinstance(slide, dict):
                raise ValueError("invalid 'sections.%d.slides.%d': expected dict" % (i, j))

    # Section 1: exactly 1 overview slide
    s0slides = sections[0]["slides"]
    if len(s0slides) != 1:
        raise ValueError(
            "invalid 'sections.0.slides': expected 1 overview slide, got %d"
            % len(s0slides)
        )
    ov = s0slides[0]
    if ov.get("type") != "overview":
        raise ValueError("invalid 'sections.0.slides.0.type': expected 'overview'")
    for key in ("title_top", "title_bottom", "subtitle", "detail", "body"):
        p = "sections.0.slides.0.%s" % key
        if key not in ov:
            raise ValueError("missing data for '%s'" % p)
        _require_str(ov[key], p)

    # Section 2: cards + stats
    s1slides = sections[1]["slides"]
    if len(s1slides) != 2:
        raise ValueError(
            "invalid 'sections.1.slides': expected 2 slides (cards, stats), got %d"
            % len(s1slides)
        )
    cards_slide = s1slides[0]
    if cards_slide.get("type") != "cards":
        raise ValueError("invalid 'sections.1.slides.0.type': expected 'cards'")
    for key in ("title", "body"):
        p = "sections.1.slides.0.%s" % key
        if key not in cards_slide:
            raise ValueError("missing data for '%s'" % p)
        _require_str(cards_slide[key], p)
    if "cards" not in cards_slide or not isinstance(cards_slide["cards"], list):
        raise ValueError("missing data for 'sections.1.slides.0.cards'")
    if len(cards_slide["cards"]) != 4:
        raise ValueError(
            "invalid 'sections.1.slides.0.cards': expected exactly 4 cards, got %d"
            % len(cards_slide["cards"])
        )
    for i, c in enumerate(cards_slide["cards"]):
        p = "sections.1.slides.0.cards.%d" % i
        if not isinstance(c, (list, tuple)) or len(c) != 2:
            raise ValueError("invalid '%s': expected [title, desc] pair" % p)
        _require_str(c[0], p + ".0")
        _require_str(c[1], p + ".1")

    stats_slide = s1slides[1]
    if stats_slide.get("type") != "stats":
        raise ValueError("invalid 'sections.1.slides.1.type': expected 'stats'")
    if "stats" not in stats_slide or not isinstance(stats_slide["stats"], list):
        raise ValueError("missing data for 'sections.1.slides.1.stats'")
    if len(stats_slide["stats"]) != 3:
        raise ValueError(
            "invalid 'sections.1.slides.1.stats': expected exactly 3 stats, got %d"
            % len(stats_slide["stats"])
        )
    for i, s in enumerate(stats_slide["stats"]):
        p = "sections.1.slides.1.stats.%d" % i
        if not isinstance(s, (list, tuple)) or len(s) != 2:
            raise ValueError("invalid '%s': expected [value, label] pair" % p)
        _require_str(s[0], p + ".0")
        _require_str(s[1], p + ".1")

    # Section 3: exactly 1 timeline slide
    s2slides = sections[2]["slides"]
    if len(s2slides) != 1:
        raise ValueError(
            "invalid 'sections.2.slides': expected 1 timeline slide, got %d"
            % len(s2slides)
        )
    tl = s2slides[0]
    if tl.get("type") != "timeline":
        raise ValueError("invalid 'sections.2.slides.0.type': expected 'timeline'")
    for key in ("title", "body"):
        p = "sections.2.slides.0.%s" % key
        if key not in tl:
            raise ValueError("missing data for '%s'" % p)
        _require_str(tl[key], p)
    if "timeline" not in tl or not isinstance(tl["timeline"], list):
        raise ValueError("missing data for 'sections.2.slides.0.timeline'")
    if len(tl["timeline"]) != 3:
        raise ValueError(
            "invalid 'sections.2.slides.0.timeline': expected exactly 3 entries, got %d"
            % len(tl["timeline"])
        )
    for i, t in enumerate(tl["timeline"]):
        p = "sections.2.slides.0.timeline.%d" % i
        if not isinstance(t, (list, tuple)) or len(t) != 3:
            raise ValueError("invalid '%s': expected [year, heading, desc] triple" % p)
        _require_str(t[0], p + ".0")
        _require_str(t[1], p + ".1")
        _require_str(t[2], p + ".2")


def _iter_shapes(shapes):
    for shape in shapes:
        yield shape
        try:
            if shape.shape_type == 6 and shape.has_table is False:
                # group shape: recurse
                for sub in _iter_shapes(shape.shapes):
                    yield sub
        except (AttributeError, NotImplementedError, ValueError) as e:
            logger.warning("図形 '%s' の種別を判定できないためグループ展開を省略します: %s",
                           getattr(shape, "name", "?"), e)
            continue


def fill_native_presentation(prs, content, replace_func):
    """Fill every sg: shape. Raise ValueError on missing/malformed data."""
    validate_content(content)
    filled = 0
    for slide in prs.slides:
        names = set()
        for shape in _iter_shapes(slide.shapes):
            name = shape.name or ""
            if name in names and name.startswith("sg:"):
                raise ValueError(
                    "duplicate binding '%s' on one slide" % name
                )
            names.add(name)
            parsed = parse_binding(name)
            if parsed is None:
                continue
            if not shape.has_text_frame:
                raise ValueError(
                    "unresolved binding '%s': shape has no text frame" % name
                )
            path, role = parsed
            text = resolve_path(content, path)
            replace_func(shape, text, role)
            filled += 1
    if filled == 0:
        raise ValueError("no native bindings (sg:*) found in deck")
    return filled
