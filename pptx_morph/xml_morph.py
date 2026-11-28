"""Low-level OOXML utilities for native PowerPoint Morph transitions."""

from __future__ import annotations

import copy
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.presentation import Presentation
from pptx.slide import Slide

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

VALID_MORPH_OPTIONS = ("byObject", "byWord", "byChar")
VALID_FALLBACKS = ("fade", "cut", "push", "wipe")


@dataclass
class SlideMorphAudit:
    slide_index: int
    has_morph: bool
    option: Optional[str]
    duration_ms: Optional[int]
    fallback: Optional[str]
    shape_names: List[str]
    matched_with_prev: List[str]


def _tag(ns: str, local: str) -> str:
    return f"{{{ns}}}{local}"


def _remove_existing_transitions(sld_el: etree._Element) -> None:
    """Remove existing <p:transition> and transition-bearing <mc:AlternateContent>."""
    for child in list(sld_el):
        if child.tag == _tag(NS_P, "transition"):
            sld_el.remove(child)
        elif child.tag == _tag(NS_MC, "AlternateContent"):
            if child.find(f".//{_tag(NS_P, 'transition')}") is not None:
                sld_el.remove(child)


def add_morph_transition(
    slide: Slide,
    duration_ms: int = 2000,
    option: str = "byObject",
    fallback: str = "fade",
    speed: str = "med",
) -> None:
    """Attach a PowerPoint-native <p159:morph> transition with <mc:Fallback>.

    PowerPoint expects transition elements after <p:cSld> / <p:clrMapOvr> and
    before <p:timing> / <p:extLst>. Wrapping in <mc:AlternateContent> preserves
    clean rendering across PowerPoint, Keynote, and older Office viewers.
    """
    if option not in VALID_MORPH_OPTIONS:
        raise ValueError(f"Unsupported morph option {option!r}; expected one of {VALID_MORPH_OPTIONS}")
    if fallback not in VALID_FALLBACKS:
        raise ValueError(f"Unsupported fallback {fallback!r}; expected one of {VALID_FALLBACKS}")
    if duration_ms <= 0:
        raise ValueError("duration_ms must be positive")

    sld_el = slide._element
    _remove_existing_transitions(sld_el)

    nsmap = {"mc": NS_MC, "p": NS_P, "p14": NS_P14, "p159": NS_P159}
    alt = etree.Element(_tag(NS_MC, "AlternateContent"), nsmap=nsmap)

    choice = etree.SubElement(alt, _tag(NS_MC, "Choice"))
    choice.set("Requires", "p159")
    trans_choice = etree.SubElement(choice, _tag(NS_P, "transition"))
    trans_choice.set("spd", speed)
    trans_choice.set(_tag(NS_P14, "dur"), str(duration_ms))
    morph = etree.SubElement(trans_choice, _tag(NS_P159, "morph"))
    morph.set("option", option)

    fb = etree.SubElement(alt, _tag(NS_MC, "Fallback"))
    trans_fb = etree.SubElement(fb, _tag(NS_P, "transition"))
    trans_fb.set("spd", speed)
    etree.SubElement(trans_fb, _tag(NS_P, fallback))

    # Insert right before <p:timing> or <p:extLst> to satisfy OOXML schema ordering.
    insert_idx = len(sld_el)
    for idx, child in enumerate(list(sld_el)):
        if child.tag in (_tag(NS_P, "timing"), _tag(NS_P, "extLst")):
            insert_idx = idx
            break
    sld_el.insert(insert_idx, alt)


def add_fade_transition(slide: Slide, duration_ms: int = 700, speed: str = "med") -> None:
    """Attach a simple <p:fade> transition (ideal for cover/closing slides)."""
    sld_el = slide._element
    _remove_existing_transitions(sld_el)
    trans = etree.Element(_tag(NS_P, "transition"), nsmap={"p": NS_P, "p14": NS_P14})
    trans.set("spd", speed)
    trans.set(_tag(NS_P14, "dur"), str(duration_ms))
    etree.SubElement(trans, _tag(NS_P, "fade"))

    insert_idx = len(sld_el)
    for idx, child in enumerate(list(sld_el)):
        if child.tag in (_tag(NS_P, "timing"), _tag(NS_P, "extLst")):
            insert_idx = idx
            break
    sld_el.insert(insert_idx, trans)


def _apply_alpha_to_color_container(parent_el: etree._Element, alpha_pct: int) -> None:
    val = str(max(0, min(100, alpha_pct)) * 1000)
    for tag_name in ("srgbClr", "schemeClr", "sysClr", "prstClr", "hslClr", "scrgbClr"):
        for clr in parent_el.findall(f".//{_tag(NS_A, tag_name)}"):
            for existing in clr.findall(_tag(NS_A, "alpha")):
                clr.remove(existing)
            if alpha_pct < 100:
                alpha_el = etree.SubElement(clr, _tag(NS_A, "alpha"))
                alpha_el.set("val", val)


def set_shape_alpha(shape, alpha_pct: int, include_text: bool = True, include_line: bool = True) -> None:
    """Set fill, line, and text opacity (0-100) on a shape for ghost pre-staging or spotlighting."""
    sp = shape._element
    sp_pr = sp.find(_tag(NS_P, "spPr"))
    if sp_pr is not None:
        for child in list(sp_pr):
            if child.tag == _tag(NS_A, "solidFill"):
                _apply_alpha_to_color_container(child, alpha_pct)
            elif include_line and child.tag == _tag(NS_A, "ln"):
                _apply_alpha_to_color_container(child, alpha_pct)

    if include_text:
        tx_body = sp.find(_tag(NS_P, "txBody"))
        if tx_body is not None:
            for r_pr in tx_body.findall(f".//{_tag(NS_A, 'rPr')}"):
                _apply_alpha_to_color_container(r_pr, alpha_pct)
            for def_r_pr in tx_body.findall(f".//{_tag(NS_A, 'defRPr')}"):
                _apply_alpha_to_color_container(def_r_pr, alpha_pct)

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for sub in shape.shapes:
            set_shape_alpha(sub, alpha_pct, include_text=include_text, include_line=include_line)


def _next_shape_id(sp_tree: etree._Element) -> int:
    max_id = 1
    for cnv in sp_tree.findall(f".//{_tag(NS_P, 'cNvPr')}"):
        raw = cnv.get("id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def _assign_fresh_ids(el: etree._Element, start_id: int) -> int:
    cur = start_id
    for cnv in el.findall(f".//{_tag(NS_P, 'cNvPr')}"):
        cnv.set("id", str(cur))
        cur += 1
    return cur


def _find_blank_layout(prs: Presentation):
    for layout in prs.slide_layouts:
        if len(layout.placeholders) == 0:
            return layout
    return prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]


def clone_slide(prs: Presentation, source_slide: Slide, add_morph: bool = True, duration_ms: int = 2000) -> Slide:
    """Clone all shapes and background from source_slide onto a new slide.

    Preserves exact shape `.name` attributes so PowerPoint's byObject Morph
    interpolates matching objects smoothly, while assigning fresh unique OOXML
    shape IDs to keep the package valid.
    """
    blank_layout = _find_blank_layout(prs)
    new_slide = prs.slides.add_slide(blank_layout)

    # Remove any default placeholders on the target layout
    new_sp_tree = new_slide.shapes._spTree
    for child in list(new_sp_tree):
        if child.tag not in (_tag(NS_P, "nvGrpSpPr"), _tag(NS_P, "grpSpPr")):
            new_sp_tree.remove(child)

    # Copy background if explicitly set on source slide
    src_csld = source_slide._element.find(_tag(NS_P, "cSld"))
    dst_csld = new_slide._element.find(_tag(NS_P, "cSld"))
    if src_csld is not None and dst_csld is not None:
        src_bg = src_csld.find(_tag(NS_P, "bg"))
        dst_bg = dst_csld.find(_tag(NS_P, "bg"))
        if dst_bg is not None:
            dst_csld.remove(dst_bg)
        if src_bg is not None:
            dst_csld.insert(0, copy.deepcopy(src_bg))

    next_id = 2
    src_sp_tree = source_slide.shapes._spTree
    for child in src_sp_tree:
        if child.tag in (_tag(NS_P, "nvGrpSpPr"), _tag(NS_P, "grpSpPr")):
            continue
        cloned = copy.deepcopy(child)
        next_id = _assign_fresh_ids(cloned, next_id)
        new_sp_tree.append(cloned)

    if add_morph:
        add_morph_transition(new_slide, duration_ms=duration_ms, option="byObject")
    return new_slide


def find_shape(slide: Slide, name: str):
    """Locate a shape on a slide by exact `.name` (supports group recursion)."""
    for shape in slide.shapes:
        if shape.name == name:
            return shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            for sub in shape.shapes:
                if sub.name == name:
                    return sub
    return None


def inspect_deck(prs: Presentation) -> List[SlideMorphAudit]:
    """Audit every slide in a Presentation for Morph XML and matched shape names."""
    audits: List[SlideMorphAudit] = []
    prev_names: set = set()

    for idx, slide in enumerate(prs.slides, start=1):
        sld_el = slide._element
        morph_el = sld_el.find(f".//{_tag(NS_P159, 'morph')}")
        has_morph = morph_el is not None
        option = morph_el.get("option") if morph_el is not None else None

        dur = None
        for trans in sld_el.findall(f".//{_tag(NS_P, 'transition')}"):
            raw_dur = trans.get(_tag(NS_P14, "dur"))
            if raw_dur and raw_dur.isdigit():
                dur = int(raw_dur)
                break

        fb_el = sld_el.find(f".//{_tag(NS_MC, 'Fallback')}/{_tag(NS_P, 'transition')}")
        fallback = None
        if fb_el is not None and len(fb_el):
            fallback = etree.QName(fb_el[0]).localname

        names = [s.name for s in slide.shapes if s.name]
        matched = sorted(set(names) & prev_names) if idx > 1 else []
        prev_names = set(names)

        audits.append(
            SlideMorphAudit(
                slide_index=idx,
                has_morph=has_morph,
                option=option,
                duration_ms=dur,
                fallback=fallback,
                shape_names=names,
                matched_with_prev=matched,
            )
        )
    return audits


def ensure_explicit_morph_name(name: str) -> str:
    """Prefix a shape name with PowerPoint's explicit Morph matching token `!!`."""
    return name if name.startswith("!!") else f"!!{name}"
