---
name: pptx-morph
description: Generate Keynote and QCon-grade native PowerPoint byObject Morph animations with python-pptx and pptx-morph. Use whenever an AI agent is asked to build technical architecture presentations, executive decks, or animated slide transitions in Python.
---

# pptx-morph Agent Skill

When building `.pptx` decks programmatically with `python-pptx`, static slides feel flat and amateur. PowerPoint's native **Morph (`p159:morph`)** matches shapes across consecutive slides by `.name` and interpolates position, size, color, and alpha smoothly—just like Keynote Magic Move.

## Core Rules for Keynote-Grade Morph Decks

1. **Always use explicit Morph names (`!!name`)** on animated shapes:
   - Prefix shared object names with `!!` (e.g., `!!toc_indicator`, `!!pillar_1`, `!!data_packet`) using `ensure_explicit_morph_name()`.
   - PowerPoint matches `!!`-prefixed shapes deterministically across adjacent slides even when text or styling changes.
2. **One Beat, One Visual Change**:
   - Use `clone_slide(prs, prev_slide)` before mutating only the target elements. Never redesign the whole slide between two Morph frames or shapes will fly randomly.
3. **Never Fly Shapes In Off-Screen**:
   - Pre-stage newly appearing shapes on the *previous* slide at their final coordinates with `set_shape_alpha(shape, 0)` (or `stage_ghost_shape(...)`), then restore `alpha=100` on the next slide so they fade smoothly in place.
4. **Always Include `<mc:AlternateContent>` Fallback**:
   - Use `add_morph_transition(slide, duration_ms=2000, option="byObject", fallback="fade")` rather than raw XML fragments so older PowerPoint/WPS viewers degrade gracefully.
5. **Verify Before Delivering**:
   - Run `pptx-morph inspect <deck.pptx>` to confirm `matched_prev > 0` on every Morph slide.

## Quick Python Pattern

```python
from pptx_morph import MorphDeck, build_pillar_spotlight, build_flow_sequence

deck = MorphDeck()
deck.build_demo_deck()
deck.save("architecture_morph.pptx")
```
