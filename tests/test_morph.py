import tempfile
import unittest
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from pptx_morph import (
    MorphDeck,
    add_morph_transition,
    build_flow_sequence,
    build_pillar_spotlight,
    build_toc_highlight,
    clone_slide,
    inspect_deck,
    set_shape_alpha,
    stage_ghost_shape,
)
from pptx_morph.cli import main as cli_main
from pptx_morph.xml_morph import NS_A, NS_MC, NS_P, NS_P14, NS_P159


class TestPptxMorph(unittest.TestCase):
    def test_add_morph_transition_xml_and_schema_order(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_morph_transition(slide, duration_ms=2000, option="byObject", fallback="fade")

        xml = etree.tostring(slide._element, encoding="unicode")
        self.assertIn("p159", xml)
        self.assertIn('option="byObject"', xml)
        self.assertIn('dur="2000"', xml)

        morph = slide._element.find(f".//{{{NS_P159}}}morph")
        self.assertIsNotNone(morph)
        self.assertEqual(morph.get("option"), "byObject")

        fb = slide._element.find(f".//{{{NS_MC}}}Fallback/{{{NS_P}}}transition/{{{NS_P}}}fade")
        self.assertIsNotNone(fb)

        # Calling twice replaces existing transition rather than duplicating
        add_morph_transition(slide, duration_ms=1500, option="byWord", fallback="wipe")
        morphs = slide._element.findall(f".//{{{NS_P159}}}morph")
        self.assertEqual(len(morphs), 1)
        self.assertEqual(morphs[0].get("option"), "byWord")

    def test_clone_slide_preserves_names_and_assigns_unique_ids(self) -> None:
        prs = Presentation()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        a = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))
        a.name = "!!card_a"
        b = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4), Inches(1), Inches(2), Inches(1))
        b.name = "!!card_b"

        s2 = clone_slide(prs, s1, duration_ms=1800)
        self.assertEqual([s.name for s in s2.shapes], ["!!card_a", "!!card_b"])

        ids = [
            el.get("id")
            for el in s2._element.findall(f".//{{{NS_P}}}cNvPr")
            if el.get("id") is not None
        ]
        self.assertEqual(len(ids), len(set(ids)))

        audits = inspect_deck(prs)
        self.assertEqual(len(audits), 2)
        self.assertTrue(audits[1].has_morph)
        self.assertEqual(audits[1].duration_ms, 1800)
        self.assertEqual(audits[1].matched_with_prev, ["!!card_a", "!!card_b"])

    def test_set_shape_alpha_and_ghost_staging(self) -> None:
        prs = Presentation()
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        ghost = stage_ghost_shape(
            s1,
            name="reveal_box",
            left=1.0,
            top=2.0,
            width=3.0,
            height=1.0,
            text="Hidden before reveal",
            fill_color=RGBColor(0x11, 0x22, 0x33),
        )
        self.assertEqual(ghost.name, "!!reveal_box")
        alphas = ghost._element.findall(f".//{{{NS_A}}}alpha")
        self.assertTrue(len(alphas) >= 1)
        self.assertTrue(all(a.get("val") == "0" for a in alphas))

        set_shape_alpha(ghost, 25)
        alphas_25 = ghost._element.findall(f".//{{{NS_A}}}alpha")
        self.assertTrue(all(a.get("val") == "25000" for a in alphas_25))

    def test_patterns_toc_pillar_and_flow(self) -> None:
        prs = Presentation()
        toc1 = build_toc_highlight(prs, ["Overview", "Architecture", "Benchmarks"], active_index=0)
        toc2 = build_toc_highlight(prs, ["Overview", "Architecture", "Benchmarks"], active_index=1)
        self.assertEqual(len(prs.slides), 2)
        self.assertIn("!!toc_indicator", [s.name for s in toc1.shapes])
        self.assertIn("!!toc_indicator", [s.name for s in toc2.shapes])

        base = prs.slides.add_slide(prs.slide_layouts[6])
        p1 = base.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(2))
        p1.name = "!!p1"
        p1.fill.solid()
        p1.fill.fore_color.rgb = RGBColor(0x38, 0xBD, 0xF8)
        p2 = base.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4), Inches(1), Inches(2), Inches(2))
        p2.name = "!!p2"
        p2.fill.solid()
        p2.fill.fore_color.rgb = RGBColor(0x38, 0xBD, 0xF8)

        spots = build_pillar_spotlight(prs, base, ["!!p1", "!!p2"], dim_alpha=20)
        self.assertEqual(len(spots), 2)

        flows = build_flow_sequence(prs, base, "!!p1", [(2.0, 2.0), (5.0, 2.0)])
        self.assertEqual(len(flows), 2)
        self.assertEqual(flows[1].shapes[0].left, Inches(5.0))

    def test_demo_deck_and_cli_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            demo_path = Path(tmp) / "demo.pptx"
            patched_path = Path(tmp) / "patched.pptx"

            rc = cli_main(["demo", "-o", str(demo_path)])
            self.assertEqual(rc, 0)
            self.assertTrue(demo_path.exists())

            prs = Presentation(str(demo_path))
            audits = inspect_deck(prs)
            self.assertGreaterEqual(len(audits), 10)
            morph_slides = [a for a in audits if a.has_morph]
            self.assertGreaterEqual(len(morph_slides), 6)
            self.assertTrue(all(len(a.matched_with_prev) >= 3 for a in morph_slides))

            # Patch an existing plain deck
            plain = Presentation()
            plain.slides.add_slide(plain.slide_layouts[6])
            plain.slides.add_slide(plain.slide_layouts[6])
            plain_path = Path(tmp) / "plain.pptx"
            plain.save(str(plain_path))

            self.assertEqual(
                cli_main(["patch", str(plain_path), "-o", str(patched_path), "--duration", "1200"]),
                0,
            )
            self.assertEqual(cli_main(["inspect", str(patched_path)]), 0)
            patched_audits = inspect_deck(Presentation(str(patched_path)))
            self.assertFalse(patched_audits[0].has_morph)
            self.assertTrue(patched_audits[1].has_morph)
            self.assertEqual(patched_audits[1].duration_ms, 1200)


if __name__ == "__main__":
    unittest.main()
