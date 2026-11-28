"""High-level QCon / Keynote-style Morph storyboard builders."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.slide import Slide
from pptx.util import Inches, Pt

from .xml_morph import (
    add_fade_transition,
    add_morph_transition,
    clone_slide,
    ensure_explicit_morph_name,
    find_shape,
    set_shape_alpha,
)


@dataclass
class MorphTheme:
    bg: RGBColor = RGBColor(0x0B, 0x10, 0x1B)
    surface: RGBColor = RGBColor(0x13, 0x1B, 0x2E)
    surface_border: RGBColor = RGBColor(0x25, 0x33, 0x52)
    text: RGBColor = RGBColor(0xF3, 0xF6, 0xFC)
    text_muted: RGBColor = RGBColor(0x8E, 0x9E, 0xBC)
    accent: RGBColor = RGBColor(0x38, 0xBD, 0xF8)
    accent_soft: RGBColor = RGBColor(0x0E, 0x4E, 0x78)
    font_name: str = "Helvetica Neue"


def apply_solid_background(slide: Slide, color: RGBColor) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def stage_ghost_shape(
    slide: Slide,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    fill_color: Optional[RGBColor] = None,
    text_color: Optional[RGBColor] = None,
    font_size: int = 16,
    font_name: str = "Helvetica Neue",
):
    """Pre-stage an invisible (alpha=0) shape on a preceding slide so it fades/morphs in place instead of flying in off-screen."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    shape.name = ensure_explicit_morph_name(name)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color or RGBColor(0x13, 0x1B, 0x2E)
    shape.line.fill.background()
    if text:
        tf = shape.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.name = font_name
        p.font.size = Pt(font_size)
        p.font.color.rgb = text_color or RGBColor(0xF3, 0xF6, 0xFC)
    set_shape_alpha(shape, 0)
    return shape


def build_toc_highlight(
    prs: Presentation,
    items: Sequence[str],
    active_index: int,
    heading: str = "Agenda",
    theme: Optional[MorphTheme] = None,
    duration_ms: int = 1600,
) -> Slide:
    """Create a TOC slide with consistent `!!toc_*` shape names for smooth active-row Morphing."""
    theme = theme or MorphTheme()
    blank = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
    slide = prs.slides.add_slide(blank)
    apply_solid_background(slide, theme.bg)
    add_morph_transition(slide, duration_ms=duration_ms, option="byObject")

    title_box = slide.shapes.add_textbox(Inches(1.1), Inches(0.9), Inches(10.0), Inches(0.8))
    title_box.name = "!!toc_heading"
    p = title_box.text_frame.paragraphs[0]
    p.text = heading
    p.font.name = theme.font_name
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = theme.text

    # Sliding indicator bar sharing the same explicit Morph name across TOC slides
    row_top_start = 2.15
    row_step = 1.05
    indicator = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1.1),
        Inches(row_top_start + active_index * row_step + 0.12),
        Inches(0.12),
        Inches(0.58),
    )
    indicator.name = "!!toc_indicator"
    indicator.fill.solid()
    indicator.fill.fore_color.rgb = theme.accent
    indicator.line.fill.background()

    for idx, label in enumerate(items):
        is_active = idx == active_index
        y = row_top_start + idx * row_step
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(1.45),
            Inches(y),
            Inches(10.4),
            Inches(0.82),
        )
        card.name = f"!!toc_item_{idx}"
        card.fill.solid()
        card.fill.fore_color.rgb = theme.surface if is_active else theme.bg
        if is_active:
            card.line.color.rgb = theme.accent
            card.line.width = Pt(1.5)
        else:
            card.line.color.rgb = theme.surface_border
            card.line.width = Pt(0.75)

        tf = card.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.28)
        para = tf.paragraphs[0]
        para.text = f"0{idx + 1}   {label}"
        para.font.name = theme.font_name
        para.font.size = Pt(20 if is_active else 18)
        para.font.bold = is_active
        para.font.color.rgb = theme.accent if is_active else theme.text_muted
        if not is_active:
            set_shape_alpha(card, 45)

    return slide


def build_pillar_spotlight(
    prs: Presentation,
    base_slide: Slide,
    pillar_names: Sequence[str],
    dim_alpha: int = 25,
    duration_ms: int = 2000,
) -> List[Slide]:
    """Clone `base_slide` once per pillar, spotlighting one pillar per frame via alpha dimming."""
    created: List[Slide] = []
    for focus_name in pillar_names:
        s = clone_slide(prs, base_slide, add_morph=True, duration_ms=duration_ms)
        for name in pillar_names:
            shape = find_shape(s, name)
            if shape is not None:
                set_shape_alpha(shape, 100 if name == focus_name else dim_alpha)
        created.append(s)
    return created


def build_flow_sequence(
    prs: Presentation,
    base_slide: Slide,
    packet_shape_name: str,
    waypoints: Sequence[Tuple[float, float]],
    duration_ms: int = 1600,
) -> List[Slide]:
    """Animate a named packet or focus frame moving across `(left_in, top_in)` waypoints."""
    created: List[Slide] = []
    for left_in, top_in in waypoints:
        s = clone_slide(prs, base_slide, add_morph=True, duration_ms=duration_ms)
        pkt = find_shape(s, packet_shape_name)
        if pkt is not None:
            pkt.left = Inches(left_in)
            pkt.top = Inches(top_in)
            set_shape_alpha(pkt, 100)
        created.append(s)
    return created


class MorphDeck:
    """Ergonomic builder for creating QCon / Keynote-grade Morph presentations."""

    def __init__(self, theme: Optional[MorphTheme] = None, widescreen: bool = True) -> None:
        self.prs = Presentation()
        self.theme = theme or MorphTheme()
        if widescreen:
            self.prs.slide_width = Inches(13.333)
            self.prs.slide_height = Inches(7.5)

    def add_cover(self, title: str, subtitle: str, eyebrow: str = "ARCHITECTURE & AI") -> Slide:
        blank = self.prs.slide_layouts[min(6, len(self.prs.slide_layouts) - 1)]
        slide = self.prs.slides.add_slide(blank)
        apply_solid_background(slide, self.theme.bg)
        add_fade_transition(slide, duration_ms=600)

        badge = slide.shapes.add_textbox(Inches(1.1), Inches(1.8), Inches(6.0), Inches(0.45))
        badge.name = "!!cover_eyebrow"
        bp = badge.text_frame.paragraphs[0]
        bp.text = eyebrow
        bp.font.name = self.theme.font_name
        bp.font.size = Pt(13)
        bp.font.bold = True
        bp.font.color.rgb = self.theme.accent

        tbox = slide.shapes.add_textbox(Inches(1.1), Inches(2.35), Inches(11.0), Inches(1.6))
        tbox.name = "!!cover_title"
        tp = tbox.text_frame.paragraphs[0]
        tp.text = title
        tp.font.name = self.theme.font_name
        tp.font.size = Pt(46)
        tp.font.bold = True
        tp.font.color.rgb = self.theme.text

        sbox = slide.shapes.add_textbox(Inches(1.1), Inches(4.05), Inches(10.5), Inches(1.0))
        sbox.name = "!!cover_subtitle"
        sp = sbox.text_frame.paragraphs[0]
        sp.text = subtitle
        sp.font.name = self.theme.font_name
        sp.font.size = Pt(20)
        sp.font.color.rgb = self.theme.text_muted
        return slide

    def add_toc_sequence(self, items: Sequence[str], indices: Iterable[int], heading: str = "Agenda") -> List[Slide]:
        return [
            build_toc_highlight(self.prs, items, idx, heading=heading, theme=self.theme)
            for idx in indices
        ]

    def build_demo_deck(self) -> Presentation:
        """Build a complete 8-slide tech architecture showcase deck."""
        self.add_cover(
            title="Native PowerPoint Morph with python-pptx",
            subtitle="Keynote Magic-Move fluidity for automated engineering & architecture decks",
            eyebrow="PPTX-MORPH DEMO",
        )

        agenda = [
            "Three-Layer Architecture Overview",
            "End-to-Cloud Data Packet Flow",
            "Zero-Fly-In Ghost Pre-Staging",
        ]
        # TOC entry (Fade) -> TOC highlight shift (Morph)
        toc1 = build_toc_highlight(self.prs, agenda, 0, heading="Talk Outline", theme=self.theme)
        add_fade_transition(toc1, duration_ms=600)
        build_toc_highlight(self.prs, agenda, 1, heading="Talk Outline", theme=self.theme)

        # Three-pillar base slide (Fade entry) + spotlight Morph sequence
        blank = self.prs.slide_layouts[min(6, len(self.prs.slide_layouts) - 1)]
        pillars_slide = self.prs.slides.add_slide(blank)
        apply_solid_background(pillars_slide, self.theme.bg)
        add_fade_transition(pillars_slide, duration_ms=600)

        h = pillars_slide.shapes.add_textbox(Inches(1.0), Inches(0.7), Inches(11.0), Inches(0.7))
        h.name = "!!pillars_title"
        hp = h.text_frame.paragraphs[0]
        hp.text = "Core Engineering Pillars"
        hp.font.name = self.theme.font_name
        hp.font.size = Pt(32)
        hp.font.bold = True
        hp.font.color.rgb = self.theme.text

        pillar_specs = [
            ("!!pillar_1", "01  Edge Runtime", "Local SQLite FTS5 + zero-latency cache"),
            ("!!pillar_2", "02  Smart Router", "Deterministic rule engine + semantic fallback"),
            ("!!pillar_3", "03  Cloud Sync", "Encrypted snapshot replication & audit trail"),
        ]
        for idx, (pname, ptitle, pdesc) in enumerate(pillar_specs):
            x = 1.0 + idx * 3.9
            card = pillars_slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.0), Inches(3.55), Inches(4.1)
            )
            card.name = pname
            card.fill.solid()
            card.fill.fore_color.rgb = self.theme.surface
            card.line.color.rgb = self.theme.accent if idx == 0 else self.theme.surface_border
            card.line.width = Pt(1.5)
            tf = card.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            tf.margin_left = Inches(0.28)
            tf.margin_right = Inches(0.28)
            tf.margin_top = Inches(0.35)
            p1 = tf.paragraphs[0]
            p1.text = ptitle
            p1.font.name = self.theme.font_name
            p1.font.size = Pt(21)
            p1.font.bold = True
            p1.font.color.rgb = self.theme.accent
            p2 = tf.add_paragraph()
            p2.text = "\n" + pdesc
            p2.font.name = self.theme.font_name
            p2.font.size = Pt(15)
            p2.font.color.rgb = self.theme.text

        build_pillar_spotlight(
            self.prs,
            pillars_slide,
            ["!!pillar_1", "!!pillar_2", "!!pillar_3"],
            dim_alpha=28,
            duration_ms=1800,
        )

        # Architecture data-flow slide (Fade entry) + moving packet Morph sequence
        flow_base = self.prs.slides.add_slide(blank)
        apply_solid_background(flow_base, self.theme.bg)
        add_fade_transition(flow_base, duration_ms=600)

        fh = flow_base.shapes.add_textbox(Inches(1.0), Inches(0.7), Inches(11.0), Inches(0.7))
        fh.name = "!!flow_title"
        fhp = fh.text_frame.paragraphs[0]
        fhp.text = "End-to-Cloud Packet Morph Sequence"
        fhp.font.name = self.theme.font_name
        fhp.font.size = Pt(32)
        fhp.font.bold = True
        fhp.font.color.rgb = self.theme.text

        nodes = [
            ("!!node_client", "Client App", 1.1),
            ("!!node_edge", "Edge Gateway", 5.15),
            ("!!node_cloud", "Cloud Core", 9.2),
        ]
        for nname, nlabel, nx in nodes:
            box = flow_base.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(3.2), Inches(3.0), Inches(1.4)
            )
            box.name = nname
            box.fill.solid()
            box.fill.fore_color.rgb = self.theme.surface
            box.line.color.rgb = self.theme.surface_border
            box.line.width = Pt(1.5)
            tf = box.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.text = nlabel
            p.font.name = self.theme.font_name
            p.font.size = Pt(18)
            p.font.bold = True
            p.font.color.rgb = self.theme.text

        pkt = flow_base.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.85), Inches(2.25), Inches(1.5), Inches(0.55)
        )
        pkt.name = "!!data_packet"
        pkt.fill.solid()
        pkt.fill.fore_color.rgb = self.theme.accent
        pkt.line.fill.background()
        ptf = pkt.text_frame
        ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
        pp = ptf.paragraphs[0]
        pp.alignment = PP_ALIGN.CENTER
        pp.text = "Payload"
        pp.font.name = self.theme.font_name
        pp.font.size = Pt(13)
        pp.font.bold = True
        pp.font.color.rgb = self.theme.bg

        build_flow_sequence(
            self.prs,
            flow_base,
            "!!data_packet",
            waypoints=[(5.9, 2.25), (9.95, 2.25)],
            duration_ms=1500,
        )

        # Closing slide
        closing = self.add_cover(
            title="Built with pptx-morph",
            subtitle="github.com/leotyndale/pptx-morph  ·  MIT License",
            eyebrow="THANK YOU",
        )
        add_fade_transition(closing, duration_ms=700)
        return self.prs

    def save(self, output_path: str) -> None:
        self.prs.save(output_path)
