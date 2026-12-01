"""Slide transitions and entrance animations for native template bindings."""

import logging
import re
from collections import defaultdict
from itertools import count

from lxml import etree
from pptx.oxml.ns import qn
from pptx.presentation import Presentation
from pptx.slide import Slide


_PRESETS = ("none", "subtle", "standard", "presenter")
_FADE_MS = 500
_SECTION_FIELD = re.compile(r"sections\.([0-9]+)\.(?:number|name)")
_SECTION_NAME = re.compile(r"sg:sections\.([0-9]+)\.name")
_AGENDA_SUBTITLE = re.compile(r"deco:agsub([0-9]+)")
_ITEM_FIELD = re.compile(r"(?:^|\.)(cards|stats|timeline)\.([0-9]+)\..+$")
_OVERVIEW_FIELDS = ("detail", "body")
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_ANIMATION_TAGS = {qn("p:transition"), qn("p:timing")}
_BEFORE_TRANSITION = {qn("p:cSld"), qn("p:clrMapOvr")}
_AFTER_TIMING = qn("p:extLst")
_MC_ALTERNATE_CONTENT = _MC + "AlternateContent"
_MC_BRANCHES = {_MC + "Choice", _MC + "Fallback"}


def is_divider(slide: Slide) -> bool:
    """Return whether the slide has one section-name binding and no agenda title."""
    sections = set()
    for shape in slide.shapes:
        name = shape.name
        if name == "deco:agenda-title":
            return False
        section = _SECTION_NAME.fullmatch(name.partition("|")[0])
        if section:
            sections.add(int(section[1]))
    return len(sections) == 1


def animation_groups(slide: Slide) -> list[list[int]]:
    """Return ordered groups of top-level shape IDs for a slide."""
    bindings = []
    agenda_subtitles = defaultdict(list)
    has_agenda_title = False
    for shape in slide.shapes:
        name = shape.name
        has_agenda_title |= name == "deco:agenda-title"
        if name.startswith("sg:"):
            path, _, role = name[3:].partition("|")
            bindings.append((shape.shape_id, path, role))
        subtitle = _AGENDA_SUBTITLE.fullmatch(name)
        if subtitle:
            agenda_subtitles[int(subtitle[1])].append(shape.shape_id)

    sections = defaultdict(list)
    items = defaultdict(list)
    overview = defaultdict(list)
    has_overview = False
    for shape_id, path, role in bindings:
        section = _SECTION_FIELD.fullmatch(path)
        item = _ITEM_FIELD.search(path)
        field = path.rsplit(".", 1)[-1]
        if section:
            sections[int(section[1])].append(shape_id)
        if item:
            items[item[1], int(item[2])].append(shape_id)
        if field in _OVERVIEW_FIELDS:
            overview[field].append(shape_id)
        has_overview |= field == "detail" or role.startswith("overview_")

    # A divider uses the same section bindings as one agenda row.
    if has_agenda_title or len(sections) > 1:
        for index, shape_ids in agenda_subtitles.items():
            sections[index].extend(shape_ids)
        return [sections[index] for index in sorted(sections)]
    if items:
        return [items[key] for key in sorted(items)]
    if has_overview:
        return [overview[field] for field in _OVERVIEW_FIELDS if field in overview]
    return []


def _add(parent, tag, **attrs):
    return etree.SubElement(parent, qn("p:" + tag), **attrs)


def _time_node(parent, ids, **attrs):
    return _add(parent, "cTn", id=str(next(ids)), **attrs)


def _start(node, delay):
    return _add(_add(node, "stCondLst"), "cond", delay=str(delay))


def _parallel(parent, ids, **attrs):
    return _time_node(_add(parent, "par"), ids, **attrs)


def _target_shape(behavior, shape_id):
    _add(_add(behavior, "tgtEl"), "spTgt", spid=shape_id)


def _fade(parent, ids, shape_id, node_type):
    # PowerPoint groups the visibility setter and fade into one entrance effect.
    # grpId=0 is the whole-shape build and is paired with bldP by spid.
    effect = _parallel(parent, ids, presetID="10", presetClass="entr",
                       presetSubtype="0", fill="hold", grpId="0", nodeType=node_type)
    _start(effect, 0)
    behaviors = _add(effect, "childTnLst")

    visibility = _add(behaviors, "set")
    setter = _add(visibility, "cBhvr")
    _start(_time_node(setter, ids, dur="1", fill="hold"), 0)
    _target_shape(setter, shape_id)
    _add(_add(setter, "attrNameLst"), "attrName").text = "style.visibility"
    _add(_add(visibility, "to"), "strVal", val="visible")

    fade = _add(behaviors, "animEffect", transition="in", filter="fade")
    behavior = _add(fade, "cBhvr")
    _time_node(behavior, ids, dur=str(_FADE_MS))
    _target_shape(behavior, shape_id)


def _write_timing(timing, groups, automatic):
    ids = count(1)
    root = _parallel(_add(timing, "tnLst"), ids, dur="indefinite",
                     restart="never", nodeType="tmRoot")
    sequence = _add(_add(root, "childTnLst"), "seq", concurrent="1", nextAc="seek")
    main = _time_node(sequence, ids, dur="indefinite", nodeType="mainSeq")
    steps = _add(main, "childTnLst")
    for tag, event in (("prevCondLst", "onPrev"), ("nextCondLst", "onNext")):
        cond = _add(_add(sequence, tag), "cond", evt=event, delay="0")
        _add(_add(cond, "tgtEl"), "sldTgt")

    builds = _add(timing, "bldLst")
    if automatic:
        # Group delays are relative to the shared slide-entry trigger.
        trigger = _parallel(steps, ids, fill="hold")
        conditions = _start(trigger, "indefinite").getparent()
        begin = _add(conditions, "cond", evt="onBegin", delay="0")
        _add(begin, "tn", val=main.get("id"))
        groups_parent = _add(trigger, "childTnLst")

    for index, group in enumerate(groups):
        if automatic:
            first, delay = "afterEffect", _FADE_MS * index
        else:
            first, delay = "clickEffect", 0
            trigger = _parallel(steps, ids, fill="hold")
            _start(trigger, "indefinite")
            groups_parent = _add(trigger, "childTnLst")

        wrapper = _parallel(groups_parent, ids, fill="hold")
        _start(wrapper, delay)
        effects = _add(wrapper, "childTnLst")
        for offset, shape_id in enumerate(group):
            spid = str(shape_id)
            _fade(effects, ids, spid, first if offset == 0 else "withEffect")
            _add(builds, "bldP", spid=spid, grpId="0")


def _slide_children(element):
    """Yield the slide children exposed by every compatibility branch."""
    if element.tag != _MC_ALTERNATE_CONTENT:
        yield element
        return
    for branch in element:
        if branch.tag in _MC_BRANCHES:
            for child in branch:
                yield from _slide_children(child)


def apply_animation(prs: Presentation, preset: str) -> int:
    """Replace slide transitions and timing, returning the entrance effect count."""
    if not isinstance(preset, str) or preset not in _PRESETS:
        allowed = " / ".join(_PRESETS)
        raise ValueError(f"animation は {allowed} のいずれかを指定してください（指定値 {str(preset)[:40]}）")

    effect_count = 0
    for slide_number, slide in enumerate(prs.slides, start=1):
        element = slide._element
        anchor = None
        first_extension = None
        removals = []
        for old in element:
            children = list(_slide_children(old))
            tags = {child.tag for child in children}
            if tags & _BEFORE_TRANSITION:
                anchor = old
            if first_extension is None and _AFTER_TIMING in tags:
                first_extension = old
            if tags & _ANIMATION_TAGS:
                if tags <= _ANIMATION_TAGS:
                    removals.append(old)
                else:
                    removals.extend(child for child in children if child.tag in _ANIMATION_TAGS)

        # Only insertion needs a position that works for every branch.
        if preset != "none" and (
            anchor is None
            or (first_extension is not None and element.index(anchor) >= element.index(first_extension))
        ):
            logging.warning("スライド %d はアニメーションを正しい位置に挿入できないため、変更をスキップしました。",
                            slide_number)
            continue

        for old in removals:
            old.getparent().remove(old)
        if preset == "none":
            continue

        transition = etree.Element(qn("p:transition"), spd="med")
        if preset == "presenter" and is_divider(slide):
            _add(transition, "push", dir="u")
        else:
            _add(transition, "fade")
        anchor.addnext(transition)

        if preset in ("standard", "presenter"):
            groups = animation_groups(slide)
            if groups:
                timing = etree.Element(qn("p:timing"))
                _write_timing(timing, groups, automatic=preset == "standard")
                transition.addnext(timing)
                effect_count += sum(map(len, groups))
    return effect_count
