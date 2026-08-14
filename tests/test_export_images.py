#!/usr/bin/env python3
import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path


SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

SPEC = importlib.util.spec_from_file_location("export_images", SCRIPTS_DIR / "export_images.py")
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC and SPEC.loader
SPEC.loader.exec_module(MODULE)


class StitchOverviewTests(unittest.TestCase):
    def test_grid_dimensions(self):
        try:
            image_cls, draw_cls, image_font = MODULE.ensure_pillow()
        except MODULE.ExportError:
            self.skipTest("Pillow is not available")
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            images = []
            for index in range(1, 5):
                path = root / f"{index}.jpeg"
                image = image_cls.new("RGB", (320, 180), (index * 40 % 255, 30, 60))
                image.save(path, "JPEG")
                images.append(path)
            overview = MODULE.stitch_overview(
                images, root / "overview.jpg", image_cls, draw_cls, image_font
            )
            self.assertTrue(overview.is_file())
            with image_cls.open(overview) as result:
                self.assertEqual(
                    result.width,
                    3 * MODULE.OVERVIEW_THUMB_WIDTH + 4 * MODULE.OVERVIEW_GAP,
                )
                rows = 2
                cell = MODULE.OVERVIEW_LABEL_HEIGHT + 360
                self.assertEqual(result.height, rows * cell + (rows + 1) * MODULE.OVERVIEW_GAP)


class FlattenTextTests(unittest.TestCase):
    def test_strips_inline_tags_keeps_paragraph_breaks(self):
        self.assertEqual(
            MODULE._flatten_text("<p>hello <strong>world</strong></p>"),
            "hello world\n",
        )

    def test_expands_br_tag(self):
        self.assertEqual(MODULE._flatten_text("a<br/>b"), "a\nb")

    def test_empty_input(self):
        self.assertEqual(MODULE._flatten_text(""), "")


class EndToEndRenderTests(unittest.TestCase):
    def test_render_minimal_fixture(self):
        fixture = Path(__file__).resolve().parents[1] / "tests" / "fixtures" / "minimal"
        with tempfile.TemporaryDirectory() as name:
            output = Path(name) / "qa"
            summary = MODULE.export_images(fixture, output, force=True)
            self.assertEqual(summary["pages"], 1)
            self.assertTrue((output / "overview.jpg").is_file())
            self.assertTrue((output / "pages" / "1.jpeg").is_file())


if __name__ == "__main__":
    unittest.main()