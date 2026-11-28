"""pptx-morph: Keynote & QCon-grade native PowerPoint Morph engine for python-pptx."""

from .patterns import (
    MorphDeck,
    build_flow_sequence,
    build_pillar_spotlight,
    build_toc_highlight,
    stage_ghost_shape,
)
from .xml_morph import (
    VALID_MORPH_OPTIONS,
    add_morph_transition,
    clone_slide,
    inspect_deck,
    set_shape_alpha,
)

__all__ = [
    "MorphDeck",
    "VALID_MORPH_OPTIONS",
    "add_morph_transition",
    "build_flow_sequence",
    "build_pillar_spotlight",
    "build_toc_highlight",
    "clone_slide",
    "inspect_deck",
    "set_shape_alpha",
    "stage_ghost_shape",
]

__version__ = "0.1.0"
