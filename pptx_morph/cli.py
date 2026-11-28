"""CLI for pptx-morph: generate, patch, and inspect Morph-enabled .pptx decks."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from pptx import Presentation

from .patterns import MorphDeck
from .xml_morph import VALID_FALLBACKS, VALID_MORPH_OPTIONS, add_morph_transition, inspect_deck


def cmd_demo(args: argparse.Namespace) -> int:
    deck = MorphDeck()
    deck.build_demo_deck()
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    deck.save(str(out))
    print(f"Generated {len(deck.prs.slides)}-slide Morph demo deck -> {out}")
    return 0


def cmd_patch(args: argparse.Namespace) -> int:
    src = Path(args.input)
    if not src.exists():
        print(f"Error: input file not found: {src}", file=sys.stderr)
        return 1
    prs = Presentation(str(src))
    start_idx = max(1, args.start_slide)
    count = 0
    for idx, slide in enumerate(prs.slides, start=1):
        if idx < start_idx:
            continue
        add_morph_transition(
            slide,
            duration_ms=args.duration,
            option=args.option,
            fallback=args.fallback,
        )
        count += 1
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"Patched {count} slides with {args.option} Morph ({args.duration}ms) -> {out}")
    return 0


def cmd_inspect(args: argparse.Namespace) -> int:
    src = Path(args.input)
    if not src.exists():
        print(f"Error: input file not found: {src}", file=sys.stderr)
        return 1
    prs = Presentation(str(src))
    audits = inspect_deck(prs)
    print(f"Deck: {src} ({len(audits)} slides)")
    for a in audits:
        kind = f"Morph({a.option}, {a.duration_ms}ms, fallback={a.fallback})" if a.has_morph else "No Morph"
        matched = f", matched_prev={len(a.matched_with_prev)}" if a.slide_index > 1 else ""
        print(f"  Slide {a.slide_index:02d}: {kind} | shapes={len(a.shape_names)}{matched}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptx-morph",
        description="Keynote & QCon-grade native PowerPoint Morph animation engine for python-pptx",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_demo = sub.add_parser("demo", help="Generate a polished 11-slide QCon-style Morph showcase deck")
    p_demo.add_argument("-o", "--output", default="demo_qcon_morph.pptx", help="Output .pptx path")
    p_demo.set_defaults(func=cmd_demo)

    p_patch = sub.add_parser("patch", help="Inject native byObject/byWord/byChar Morph into an existing .pptx")
    p_patch.add_argument("input", help="Input .pptx file")
    p_patch.add_argument("-o", "--output", required=True, help="Output .pptx file")
    p_patch.add_argument("--duration", type=int, default=2000, help="Transition duration in ms (default: 2000)")
    p_patch.add_argument("--option", choices=VALID_MORPH_OPTIONS, default="byObject", help="Morph mode")
    p_patch.add_argument("--fallback", choices=VALID_FALLBACKS, default="fade", help="Viewer fallback transition")
    p_patch.add_argument("--start-slide", type=int, default=2, help="First slide index to morph (default: 2)")
    p_patch.set_defaults(func=cmd_patch)

    p_inspect = sub.add_parser("inspect", help="Audit Morph transitions and matched shape names in a .pptx")
    p_inspect.add_argument("input", help="Input .pptx file")
    p_inspect.set_defaults(func=cmd_inspect)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
