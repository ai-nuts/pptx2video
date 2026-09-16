from __future__ import annotations

import json
import shutil
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from pptx2video.render_video import (
    AnimationEffect,
    AnimationSlide,
    PptxAnimationLayerError,
    _pptx_diff_layer,
    render_pptx_animation_assets,
)


def make_visibility_deck(path: Path) -> dict[int, AnimationSlide]:
    deck = Presentation()
    animation_map = {}
    for index, kind in enumerate(("empty", "occluded", "visible"), start=1):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1),
        )
        shape.name = kind
        shape.line.fill.background()
        if kind == "empty":
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(255, 0, 0)
        if kind == "occluded":
            cover = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.5), Inches(3), Inches(2),
            )
            cover.fill.solid()
            cover.fill.fore_color.rgb = RGBColor(255, 255, 255)
            cover.line.fill.background()
        animation_map[index] = AnimationSlide(index, kind, [
            AnimationEffect(1, kind, "Fade In", 0.0, 1.0, "native", str(shape.shape_id)),
        ])
    deck.save(path)
    return animation_map


class AnimationVisibilityTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.before = self.root / "before.png"
        self.after = self.root / "after.png"
        self.layer = self.root / "layer.png"
        Image.new("RGB", (20, 20), "white").save(self.before)

    def test_identical_frames_include_paths_and_pixel_evidence(self) -> None:
        shutil.copy2(self.before, self.after)
        with self.assertRaises(PptxAnimationLayerError) as caught:
            _pptx_diff_layer(self.before, self.after, self.layer)
        self.assertEqual(caught.exception.reason, "no_visible_pixel_change")
        self.assertEqual(caught.exception.details["changed_pixels"], 0)
        self.assertIn(str(self.before), str(caught.exception))
        self.assertFalse(self.layer.exists())

    def test_subthreshold_delta_remains_a_failure(self) -> None:
        Image.new("RGB", (20, 20), (254, 255, 255)).save(self.after)
        with self.assertRaises(PptxAnimationLayerError) as caught:
            _pptx_diff_layer(self.before, self.after, self.layer)
        self.assertEqual(caught.exception.details["max_channel_delta"], 1)
        self.assertEqual(caught.exception.details["changed_pixels"], 400)
        self.assertEqual(caught.exception.details["visible_pixels"], 0)

    def test_visible_layer_retains_original_pixels(self) -> None:
        after = Image.new("RGB", (20, 20), "white")
        after.paste((255, 0, 0), (5, 5, 15, 15))
        after.save(self.after)
        self.assertEqual(_pptx_diff_layer(self.before, self.after, self.layer), (3, 3, 14, 14))
        with Image.open(self.layer) as layer:
            self.assertEqual(layer.mode, "RGBA")
            self.assertEqual(layer.getpixel((7, 7)), (255, 0, 0, 255))

    def test_mismatched_dimensions_are_distinguished(self) -> None:
        Image.new("RGB", (30, 20), "white").save(self.after)
        with self.assertRaises(PptxAnimationLayerError) as caught:
            _pptx_diff_layer(self.before, self.after, self.layer)
        self.assertEqual(caught.exception.reason, "reveal_dimensions_mismatch")

    @unittest.skipUnless(shutil.which("libreoffice") and shutil.which("pdftoppm"), "requires raster tools")
    def test_real_pptx_reports_all_failures_and_preserves_comparison_frames(self) -> None:
        pptx = self.root / "fixture.pptx"
        animation_map = make_visibility_deck(pptx)
        report_path = self.root / "reports" / "animation_visibility_report.json"
        with self.assertRaises(SystemExit) as caught:
            render_pptx_animation_assets(
                pptx, animation_map, self.root / "layers", width=320, height=240,
                libreoffice=shutil.which("libreoffice"), pdftoppm=shutil.which("pdftoppm"),
                visibility_report_path=report_path,
            )
        self.assertIn("slide 1 ('empty'), shape_id=2", str(caught.exception))
        self.assertIn("slide 2 ('occluded'), shape_id=2", str(caught.exception))
        report = json.loads(report_path.read_text())
        self.assertFalse(report["passed"])
        self.assertEqual(report["checked_effects"], 3)
        self.assertEqual(report["failed_effects"], 2)
        self.assertEqual([row["status"] for row in report["effects"]], ["failed", "failed", "passed"])
        shutil.rmtree(self.root / "layers")
        for row in report["effects"][:2]:
            for key in ("before_frame", "after_frame"):
                self.assertTrue((report_path.parent / row[key]).is_file())


if __name__ == "__main__":
    unittest.main()
