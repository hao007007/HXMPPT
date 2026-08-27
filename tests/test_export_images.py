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


class ChartSketchPreviewTests(unittest.TestCase):
    """The QA preview draws data-true sketches for the common chart types."""

    def _render_page_with(self, chart_yaml: str):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\n"
                "theme:\n  colors:\n    primary: \"#2563EB\"\n"
                "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                "pageType: content\nelements:\n" + chart_yaml, encoding="utf-8"
            )
            output = root / "qa"
            MODULE.export_images(root, output, force=True)
            from PIL import Image

            return Image.open(output / "pages" / "1.jpeg").convert("RGB")

    def _count_near(self, image, region, target, tol=60):
        width, height = image.size
        scale_x, scale_y = width / 960.0, height / 540.0
        x, y, w, h = region
        count = 0
        for px in range(int(x * scale_x), int((x + w) * scale_x)):
            for py in range(int(y * scale_y), int((y + h) * scale_y)):
                r, g, b = image.getpixel((px, py))
                if abs(r - target[0]) <= tol and abs(g - target[1]) <= tol and abs(b - target[2]) <= tol:
                    count += 1
        return count

    def test_bar_chart_sketch_draws_series_colors(self):
        image = self._render_page_with(
            """  - elementId: c1
    elementType: chart
    bounds: [100, 100, 400, 300]
    data:
      cols: [q, a, b]
      rows:
        - [Q1, 10, 20]
        - [Q2, 14, 18]
    series:
      - type: bar
        encode: {x: q, y: a}
        fill: "$primary"
      - type: bar
        encode: {x: q, y: b}
        fill: "#DC2626"
"""
        )
        self.assertGreater(self._count_near(image, (100, 100, 400, 300), (37, 99, 235)), 300)
        self.assertGreater(self._count_near(image, (100, 100, 400, 300), (220, 38, 38)), 300)

    def test_pie_donut_sketch_punches_hole(self):
        image = self._render_page_with(
            """  - elementId: c1
    elementType: chart
    bounds: [100, 100, 300, 300]
    data:
      cols: [k, v]
      rows:
        - [A, 60]
        - [B, 40]
    series:
      - type: pie
        encode: {category: k, value: v}
        innerRadius: 0.55
"""
        )
        # slices drawn around the rim
        self.assertGreater(
            self._count_near(image, (100, 100, 300, 300), (69, 123, 220))
            + self._count_near(image, (100, 100, 300, 300), (224, 98, 98)),
            200,
        )
        # the hole shows the chart frame background
        width, height = image.size
        cx, cy = int(250 * width / 960), int(250 * height / 540)
        self.assertEqual(image.getpixel((cx, cy)), (247, 248, 250))

    def test_mixed_series_falls_back_to_placeholder(self):
        image = self._render_page_with(
            """  - elementId: c1
    elementType: chart
    bounds: [100, 100, 400, 300]
    title: mixed
    data:
      cols: [q, a, b]
      rows:
        - [Q1, 10, 3]
    series:
      - type: bar
        encode: {x: q, y: a}
      - type: line
        encode: {x: q, y: b}
"""
        )
        # placeholder frame fill covers the whole chart box
        width, height = image.size
        px = image.getpixel((int(120 * width / 960), int(280 * height / 540)))
        self.assertEqual(px, (247, 248, 250))


class VectorIconPreviewTests(unittest.TestCase):
    def _render_deck(self, page_yaml: str):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\n"
                "theme:\n  colors:\n    primary: \"#2563EB\"\n"
                "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(page_yaml)
            output = root / "qa"
            MODULE.export_images(root, output, force=True)
            from PIL import Image

            return Image.open(output / "pages" / "1.jpeg").convert("RGB")

    def _count_color(self, image, region, target, tol=30):
        width, height = image.size
        scale_x, scale_y = width / 960.0, height / 540.0
        x, y, w, h = region
        count = 0
        for px in range(int(x * scale_x), int((x + w) * scale_x)):
            for py in range(int(y * scale_y), int((y + h) * scale_y)):
                r, g, b = image.getpixel((px, py))
                if abs(r - target[0]) <= tol and abs(g - target[1]) <= tol and abs(b - target[2]) <= tol:
                    count += 1
        return count

    def test_catalog_icon_drawn_in_requested_color(self):
        image = self._render_deck(
            """pageType: content
elements:
  - elementId: bg
    elementType: shape
    bounds: [0, 0, 960, 540]
    shapeName: rect
    fill: {type: solid, color: "#F8FAFC"}
  - elementId: ic
    elementType: icon
    bounds: [100, 100, 56, 56]
    iconName: rocket
    fill: {type: solid, color: "$primary"}
"""
        )
        # regression guard: RGBColor is a tuple, not an int — the silhouette
        # compositor used to crash with int() on it
        self.assertGreater(self._count_color(image, (100, 100, 56, 56), (37, 99, 235)), 50)

    def test_hollow_custom_shape_draws_as_ring(self):
        image = self._render_deck(
            """pageType: content
elements:
  - elementId: bg
    elementType: shape
    bounds: [0, 0, 960, 540]
    shapeName: rect
    fill: {type: solid, color: "#F8FAFC"}
  - elementId: ring
    elementType: shape
    bounds: [100, 100, 90, 90]
    shapeName: custom
    viewBox: [100, 100]
    path: "M10,90 C10,10 90,10 90,90 Z M30,70 C30,35 70,35 70,70 Z"
    fill: {type: solid, color: "#DB2777"}
"""
        )
        ring_pixels = self._count_color(image, (100, 100, 90, 90), (219, 39, 119))
        center = self._count_color(image, (135, 135, 20, 20), (248, 250, 252))
        self.assertGreater(ring_pixels, 100)  # contour ink present
        self.assertGreater(center, 300)  # hollow center shows the background


class ShapeFillStrokeTests(unittest.TestCase):
    """Placeholder shapes must stay invisible; rounded fills must not spill."""

    def _render_deck(self, page_yaml: str):
        try:
            MODULE.ensure_pillow()
        except MODULE.ExportError:
            self.skipTest("Pillow is not available")
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\n"
                "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(page_yaml)
            output = root / "qa"
            MODULE.export_images(root, output, force=True)
            from PIL import Image

            return Image.open(output / "pages" / "1.jpeg").convert("RGB")

    def _count_near(self, image, region, target, tol):
        width, height = image.size
        scale_x, scale_y = width / 960.0, height / 540.0
        x, y, w, h = region
        count = 0
        for px in range(int(x * scale_x), int((x + w) * scale_x)):
            for py in range(int(y * scale_y), int((y + h) * scale_y)):
                r, g, b = image.getpixel((px, py))
                if abs(r - target[0]) <= tol and abs(g - target[1]) <= tol and abs(b - target[2]) <= tol:
                    count += 1
        return count

    def test_empty_placeholder_shape_draws_nothing(self):
        # Regression: Pillow strokes a white 1px border for
        # rectangle(fill=None, outline=None), so PPTD placeholder shapes
        # (no fill, no border) used to print ghost frames over the page.
        image = self._render_deck(
            """pageType: content
elements:
  - elementId: bg
    elementType: shape
    bounds: [0, 0, 960, 540]
    shapeName: rect
    fill: {type: solid, color: "#1E1E3C"}
  - elementId: ghost
    elementType: shape
    bounds: [100, 100, 200, 60]
    shapeName: rect
"""
        )
        white_pixels = self._count_near(image, (95, 95, 210, 70), (255, 255, 255), 45)
        self.assertLess(white_pixels, 30, "empty placeholder shape left a visible border")

    def test_rounded_fill_does_not_spill_corners(self):
        image = self._render_deck(
            """pageType: content
elements:
  - elementId: bg
    elementType: shape
    bounds: [0, 0, 960, 540]
    shapeName: rect
    fill: {type: solid, color: "#1E1E3C"}
  - elementId: card
    elementType: shape
    bounds: [100, 100, 200, 60]
    shapeName: roundRect
    fill: {type: solid, color: "#FFFFFF"}
"""
        )
        width, height = image.size
        scale_x, scale_y = width / 960.0, height / 540.0
        for cx, cy in ((101.5, 101.5), (298.5, 101.5), (101.5, 158.5), (298.5, 158.5)):
            px = image.getpixel((int(cx * scale_x), int(cy * scale_y)))
            self.assertLess(
                sum(px),
                300,
                f"corner ({cx},{cy}) shows spilled fill instead of background",
            )


class RichTextAlignTests(unittest.TestCase):
    def _render_deck(self, page_yaml: str):
        try:
            MODULE.ensure_pillow()
        except MODULE.ExportError:
            self.skipTest("Pillow is not available")
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\n"
                "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(page_yaml)
            output = root / "qa"
            MODULE.export_images(root, output, force=True)
            from PIL import Image

            return Image.open(output / "pages" / "1.jpeg").convert("RGB")

    def _ink_coords(self, image, region, target, tol=60):
        width, height = image.size
        scale_x, scale_y = width / 960.0, height / 540.0
        x, y, w, h = region
        xs, ys = [], []
        for px in range(int(x * scale_x), int((x + w) * scale_x)):
            for py in range(int(y * scale_y), int((y + h) * scale_y)):
                r, g, b = image.getpixel((px, py))
                if abs(r - target[0]) <= tol and abs(g - target[1]) <= tol and abs(b - target[2]) <= tol:
                    xs.append(px / scale_x)
                    ys.append(py / scale_y)
        return xs, ys

    def test_paragraph_center_alignment(self):
        image = self._render_deck(
            """pageType: content
elements:
  - elementId: bg
    elementType: shape
    bounds: [0, 0, 960, 540]
    shapeName: rect
    fill: {type: solid, color: "#F8FAFC"}
  - elementId: line
    elementType: text
    bounds: [100, 240, 760, 60]
    content:
      text: '<p style="text-align:center"><span style="font-size:30px;color:#C82828">集中</span></p>'
      align: [left, top]
      wrap: true
"""
        )
        xs, _ = self._ink_coords(image, (100, 240, 760, 60), (200, 40, 40))
        self.assertTrue(xs, "text pixels not found")
        left_gap = min(xs) - 100
        right_gap = 860 - max(xs)
        self.assertLess(
            abs(left_gap - right_gap) / max(left_gap, right_gap),
            0.25,
            f"text not centered: left_gap={left_gap:.0f} right_gap={right_gap:.0f}",
        )

    def test_element_vertical_middle(self):
        image = self._render_deck(
            """pageType: content
elements:
  - elementId: bg
    elementType: shape
    bounds: [0, 0, 960, 540]
    shapeName: rect
    fill: {type: solid, color: "#F8FAFC"}
  - elementId: mid
    elementType: text
    bounds: [300, 100, 360, 340]
    content:
      text: '<p style="text-align:center"><span style="font-size:20px;color:#C82828">中</span></p>'
      align: [center, middle]
      wrap: true
"""
        )
        _, ys = self._ink_coords(image, (300, 100, 360, 340), (200, 40, 40))
        self.assertTrue(ys, "text pixels not found")
        center = (min(ys) + max(ys)) / 2
        self.assertLess(abs(center - 270), 25, f"text not vertically middle: center={center:.0f}")


if __name__ == "__main__":
    unittest.main()