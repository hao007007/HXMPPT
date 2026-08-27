#!/usr/bin/env python3
import importlib.util
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path


SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

SPEC = importlib.util.spec_from_file_location("export_pptx", SCRIPTS_DIR / "export_pptx.py")
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC and SPEC.loader
SPEC.loader.exec_module(MODULE)


class ReplaceTransitionTests(unittest.TestCase):
    def test_fade_is_inserted_before_timing(self):
        source = (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<p:sld xmlns:p="urn:test"><p:cSld><p:spTree><p:extLst/>'
            b'</p:spTree></p:cSld><p:clrMapOvr/><p:timing/><p:extLst/></p:sld>'
        )
        result_bytes = MODULE.replace_transition(source, "fade")
        result = result_bytes.decode("utf-8")
        self.assertIn("<p:transition", result)
        self.assertIn("<p:fade/>", result)
        self.assertGreater(result.index("<p:transition"), result.index("<p:clrMapOvr"))
        self.assertLess(result.index("<p:transition"), result.index("<p:timing"))
        MODULE.validate_transition_order(result_bytes, "fade")

    def test_existing_transition_is_replaced_or_removed(self):
        source = (
            b'<p:sld xmlns:p="urn:test"><p:cSld/>'
            b'<p:transition><p:wipe/></p:transition><p:extLst/></p:sld>'
        )
        faded = MODULE.replace_transition(source, "fade").decode("utf-8")
        self.assertNotIn("p:wipe", faded)
        self.assertEqual(faded.count("<p:transition"), 1)
        MODULE.validate_transition_order(faded.encode("utf-8"), "fade")
        cleared = MODULE.replace_transition(source, "none").decode("utf-8")
        self.assertNotIn("p:transition", cleared)
        MODULE.validate_transition_order(cleared.encode("utf-8"), "none")

    def test_nested_transition_is_relocated_to_slide_root(self):
        source = (
            b'<p:sld xmlns:p="urn:test"><p:cSld><p:spTree>'
            b'<p:transition><p:fade/></p:transition><p:extLst/>'
            b'</p:spTree></p:cSld><p:clrMapOvr/><p:extLst/></p:sld>'
        )
        result = MODULE.replace_transition(source, "fade")
        MODULE.validate_transition_order(result, "fade")
        self.assertEqual(MODULE.root_child_names(result), [
            "cSld", "clrMapOvr", "transition", "extLst"
        ])

    def test_patch_transitions_preserves_a_valid_zip(self):
        with tempfile.TemporaryDirectory() as name:
            deck = Path(name) / "test.pptx"
            with zipfile.ZipFile(deck, "w", zipfile.ZIP_DEFLATED) as archive:
                archive.writestr(
                    "[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Override PartName="/ppt/presentation.xml" '
                    f'ContentType="{MODULE.PPTX_CONTENT_TYPE}"/></Types>',
                )
                archive.writestr("ppt/presentation.xml", "<p:presentation xmlns:p=\"urn:test\"/>")
                archive.writestr(
                    "ppt/slides/slide1.xml",
                    '<p:sld xmlns:p="urn:test"><p:cSld/></p:sld>',
                )
            self.assertEqual(MODULE.patch_transitions(deck, "fade"), 1)
            with zipfile.ZipFile(deck) as archive:
                self.assertIsNone(archive.testzip())
                slide = archive.read("ppt/slides/slide1.xml")
                self.assertIn(b"<p:fade/>", slide)


class ColorAndStyleTests(unittest.TestCase):
    def test_resolve_color_with_theme_reference(self):
        theme_colors = {"primary": "#2563EB"}
        color = MODULE.resolve_color("$primary", theme_colors)
        self.assertIsNotNone(color)
        self.assertEqual(str(color), "2563EB")

    def test_resolve_color_with_nested_reference(self):
        theme_colors = {"brand": "$primary", "primary": "#2563EB"}
        color = MODULE.resolve_color("$brand", theme_colors)
        self.assertEqual(str(color), "2563EB")

    def test_resolve_color_with_alpha_hex(self):
        theme = {}
        color = MODULE.resolve_color("#2563EB80", theme)
        self.assertEqual(str(color), "2563EB")

    def test_resolve_color_missing_reference_returns_none(self):
        theme_colors = {}
        self.assertIsNone(MODULE.resolve_color("$missing", theme_colors))

    def test_resolve_color_rgba_alpha_hex(self):
        rgb, alpha = MODULE.resolve_color_rgba("#2563EB80", {})
        self.assertEqual(str(rgb), "2563EB")
        self.assertAlmostEqual(alpha, 0x80 / 255.0, places=5)

    def test_resolve_color_rgba_no_alpha(self):
        rgb, alpha = MODULE.resolve_color_rgba("#2563EB", {})
        self.assertEqual(str(rgb), "2563EB")
        self.assertIsNone(alpha)

    def test_resolve_color_rgba_theme_chain_with_alpha(self):
        theme = {"semi": "#2563EB40", "brand": "$semi"}
        rgb, alpha = MODULE.resolve_color_rgba("$brand", theme)
        self.assertEqual(str(rgb), "2563EB")
        self.assertAlmostEqual(alpha, 0x40 / 255.0, places=5)

    def test_resolve_text_style_merges_theme_and_inline(self):
        theme = {"textStyles": {"title": {"fontSize": 40, "color": "#2563EB", "bold": True}}}
        content = {"style": "$title", "fontSize": 48}
        style = MODULE.resolve_text_style(content, theme)
        self.assertEqual(style["fontSize"], 48)
        self.assertEqual(style["color"], "#2563EB")
        self.assertTrue(style["bold"])

    def test_font_name_is_locked_to_microsoft_yahei(self):
        # Any input — string, dict, or None — resolves to the one locked font.
        self.assertEqual(MODULE.font_name("MiSans"), "微软雅黑")
        self.assertEqual(MODULE.font_name("Arial"), "微软雅黑")
        self.assertEqual(
            MODULE.font_name({"latin": "Arial", "ea": "MiSans"}), "微软雅黑"
        )


class ShapeEnumTests(unittest.TestCase):
    def test_common_shape_overrides(self):
        self.assertEqual(MODULE.shape_enum("roundRect").name, "ROUNDED_RECTANGLE")
        self.assertEqual(MODULE.shape_enum("ellipse").name, "OVAL")
        self.assertEqual(MODULE.shape_enum("rtTriangle").name, "RIGHT_TRIANGLE")
        self.assertEqual(MODULE.shape_enum("pentagon").name, "REGULAR_PENTAGON")
        self.assertEqual(MODULE.shape_enum("noSmoking").name, "NO_SYMBOL")
        self.assertEqual(MODULE.shape_enum("lineInv").name, "LINE_INVERSE")

    def test_rect_and_other_spec_common_shapes(self):
        self.assertEqual(MODULE.shape_enum("rect").name, "RECTANGLE")
        self.assertEqual(MODULE.shape_enum("homePlate").name, "PENTAGON")
        self.assertEqual(MODULE.shape_enum("bracePair").name, "DOUBLE_BRACE")
        self.assertEqual(MODULE.shape_enum("diamond").name, "DIAMOND")
        self.assertEqual(MODULE.shape_enum("chevron").name, "CHEVRON")
        self.assertEqual(MODULE.shape_enum("donut").name, "DONUT")

    def test_camel_to_snake_conversion(self):
        self.assertEqual(MODULE.shape_enum("rightArrow").name, "RIGHT_ARROW")
        self.assertEqual(MODULE.shape_enum("leftRightArrow").name, "LEFT_RIGHT_ARROW")

    def test_flowchart_prefix(self):
        self.assertEqual(MODULE.shape_enum("flowChartProcess").name, "FLOWCHART_PROCESS")
        self.assertEqual(MODULE.shape_enum("flowChartDecision").name, "FLOWCHART_DECISION")

    def test_unknown_shape_returns_none(self):
        self.assertIsNone(MODULE.shape_enum("thisDoesNotExist"))


class SvgPathSamplerTests(unittest.TestCase):
    def test_line_path(self):
        subpaths = MODULE._sample_svg_path("M0,0 L100,0 L100,100 Z")
        self.assertEqual(len(subpaths), 1)
        self.assertEqual(subpaths[0]["points"], [(0, 0), (100, 0), (100, 100)])
        self.assertTrue(subpaths[0]["closed"])

    def test_relative_commands(self):
        subpaths = MODULE._sample_svg_path("m10,10 l20,0 l0,20 z")
        points = subpaths[0]["points"]
        self.assertEqual(points[0], (10, 10))
        self.assertEqual(points[1], (30, 10))
        self.assertEqual(points[2], (30, 30))
        self.assertTrue(subpaths[0]["closed"])

    def test_cubic_bezier_is_densely_sampled(self):
        subpaths = MODULE._sample_svg_path("M0,0 C0,100 100,100 100,0")
        points = subpaths[0]["points"]
        self.assertGreater(len(points), 8)  # sampled, not just endpoints
        self.assertEqual(points[0], (0, 0))
        self.assertAlmostEqual(points[-1][0], 100, places=4)
        self.assertAlmostEqual(points[-1][1], 0, places=4)

    def test_quadratic_and_smooth_commands(self):
        subpaths = MODULE._sample_svg_path("M0,0 Q50,100 100,0 T200,0")
        points = subpaths[0]["points"]
        self.assertGreater(len(points), 8)
        self.assertAlmostEqual(points[-1][0], 200, places=4)

    def test_arc_and_multiple_subpaths(self):
        # Hollow ring: outer circle + inner circle as two contours.
        subpaths = MODULE._sample_svg_path(
            "M500,0 A500,500 0 1 1 499,0 Z M500,200 A300,300 0 1 0 499,200 Z"
        )
        self.assertEqual(len(subpaths), 2)
        self.assertTrue(all(subpath["closed"] for subpath in subpaths))
        for subpath in subpaths:
            self.assertGreater(len(subpath["points"]), 20)
            xs = [p[0] for p in subpath["points"]]
            ys = [p[1] for p in subpath["points"]]
            self.assertGreater(max(xs), 400)
            self.assertLess(min(ys), 250)

    def test_empty_path_returns_none(self):
        self.assertIsNone(MODULE._sample_svg_path(""))


class DependencyInstallTests(unittest.TestCase):
    def test_no_install_env_var_blocks_pip(self):
        import os

        os.environ["HXMPPT_NO_INSTALL"] = "1"
        try:
            with self.assertRaisesRegex(MODULE.ExportError, "HXMPPT_NO_INSTALL"):
                MODULE.ensure_package("hxmppt_definitely_missing_module_xyz", "HXMPPT-missing")
        finally:
            os.environ.pop("HXMPPT_NO_INSTALL", None)

    def test_legacy_env_var_still_blocks_pip(self):
        import os

        os.environ["OPEN_KIMI_PPT_NO_INSTALL"] = "1"
        try:
            with self.assertRaisesRegex(MODULE.ExportError, "HXMPPT_NO_INSTALL"):
                MODULE.ensure_package("hxmppt_definitely_missing_module_xyz", "HXMPPT-missing")
        finally:
            os.environ.pop("OPEN_KIMI_PPT_NO_INSTALL", None)

    def test_in_virtual_env_detection(self):
        result = MODULE._in_virtual_env()
        self.assertIsInstance(result, bool)


class RichTextParserTests(unittest.TestCase):
    def test_plain_text_produces_one_paragraph_with_one_run(self):
        paragraphs = MODULE.RichTextParser().parse("hello world")
        self.assertEqual(len(paragraphs), 1)
        self.assertEqual([run["text"] for run in paragraphs[0]["runs"]], ["hello world"])

    def test_html_paragraphs_and_runs(self):
        text = "<p><strong>bold</strong> and <em>italic</em></p><p>second</p>"
        paragraphs = MODULE.RichTextParser().parse(text)
        self.assertEqual(len(paragraphs), 2)
        self.assertTrue(paragraphs[0]["runs"][0]["bold"])
        self.assertTrue(paragraphs[0]["runs"][2]["italic"])
        self.assertEqual(paragraphs[1]["runs"][0]["text"], "second")

    def test_line_break_preserved_as_run_marker(self):
        paragraphs = MODULE.RichTextParser().parse("a<br/>b")
        runs = paragraphs[0]["runs"]
        self.assertIn("\x0b", [run["text"] for run in runs])

    def test_list_items_become_paragraphs(self):
        text = "<ul><li>one</li><li>two</li></ul>"
        paragraphs = MODULE.RichTextParser().parse(text)
        self.assertEqual(len(paragraphs), 2)
        self.assertTrue(all(p["attrs"].get("list") == "ul" for p in paragraphs))

    def test_inline_style_resets_after_closing_tag(self):
        # Regression: a closed <strong>/<em> must not leak into later runs.
        paragraphs = MODULE.RichTextParser().parse(
            "<p><strong>bold</strong> normal <em>italic</em> plain</p>"
        )
        runs = paragraphs[0]["runs"]
        self.assertEqual([r["text"] for r in runs], ["bold", " normal ", "italic", " plain"])
        self.assertTrue(runs[0]["bold"])
        self.assertFalse(runs[1]["bold"])
        self.assertFalse(runs[1]["italic"])
        self.assertTrue(runs[2]["italic"])
        self.assertFalse(runs[2]["bold"])
        self.assertFalse(runs[3]["bold"])
        self.assertFalse(runs[3]["italic"])

    def test_nested_inline_tags_restore_outer_style(self):
        paragraphs = MODULE.RichTextParser().parse(
            "<p>a<strong>b<em>c</em>d</strong>e</p>"
        )
        runs = paragraphs[0]["runs"]
        flags = [(r["text"], r["bold"], r["italic"]) for r in runs]
        self.assertEqual(
            flags,
            [
                ("a", False, False),
                ("b", True, False),
                ("c", True, True),
                ("d", True, False),
                ("e", False, False),
            ],
        )

    def test_span_color_does_not_leak_into_following_text(self):
        paragraphs = MODULE.RichTextParser().parse(
            '<p><span style="color:#f00">red</span> plain</p>'
        )
        runs = paragraphs[0]["runs"]
        self.assertEqual(runs[0]["color"], "#f00")
        self.assertIsNone(runs[1]["color"])

    def test_paragraph_margin_attributes_are_parsed(self):
        paragraphs = MODULE.RichTextParser().parse(
            '<p style="margin-left:12px; margin-right:8px; text-align:right">x</p>'
        )
        attrs = paragraphs[0]["attrs"]
        self.assertEqual(attrs["marginLeft"], 12.0)
        self.assertEqual(attrs["marginRight"], 8.0)
        self.assertEqual(attrs["align"], "right")


class ManifestTests(unittest.TestCase):
    def test_find_manifest_accepts_project_directory(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            (root / "deck.pptd").write_text("version: v2\npages: []\n")
            self.assertEqual(MODULE.find_manifest(root).name, "deck.pptd")

    def test_find_manifest_rejects_multiple(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            (root / "a.pptd").write_text("version: v2\n")
            (root / "b.pptd").write_text("version: v2\n")
            with self.assertRaisesRegex(MODULE.ExportError, "multiple .pptd manifests"):
                MODULE.find_manifest(root)

    def test_load_deck_requires_version_v2(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            (root / "deck.pptd").write_text("version: v1\npages: []\n")
            with self.assertRaisesRegex(MODULE.ExportError, "PPTD version: v2"):
                MODULE.load_deck(root)


class EndToEndExportTests(unittest.TestCase):
    def test_export_minimal_fixture(self):
        fixture = Path(__file__).resolve().parents[1] / "tests" / "fixtures" / "minimal"
        with tempfile.TemporaryDirectory() as name:
            output = Path(name) / "out.pptx"
            summary = MODULE.export_pptx(fixture, output, transition="fade", embed_fonts=False)
            self.assertEqual(summary["slides"], 1)
            self.assertEqual(summary["transitions"], 1)
            self.assertEqual(summary["transitionPatchedSlides"], 1)
            self.assertTrue(output.is_file())
            self.assertTrue(MODULE.is_pptx(output))

    def test_feature_deck_roundtrip(self):
        """Export a deck exercising alpha colors, bezier shapes, icons, and
        native charts, then verify the generated OOXML structure."""
        from pptx import Presentation

        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: feature\nsize: [960, 540]\n"
                "theme:\n  colors:\n    primary: \"#2563EB\"\n    semi: \"#2563EB80\"\n"
                "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: alpha-shape
    elementType: shape
    bounds: [60, 60, 120, 90]
    shapeName: roundRect
    fill: {type: solid, color: "$semi"}
  - elementId: bezier
    elementType: shape
    bounds: [220, 60, 160, 100]
    shapeName: custom
    viewBox: [100, 100]
    path: "M10,90 C10,10 90,10 90,90 Z"
    fill: {type: solid, color: "$primary"}
  - elementId: heart
    elementType: icon
    bounds: [420, 60, 48, 48]
    iconName: "fas:heart"
    fill: {type: solid, color: "#DC2626"}
  - elementId: bars
    elementType: chart
    bounds: [50, 200, 400, 280]
    data:
      cols: [q, v]
      rows:
        - [Q1, 10]
        - [Q2, 20]
    series:
      - type: bar
        encode: {x: q, y: v}
        fill: "$primary"
  - elementId: pie
    elementType: chart
    bounds: [480, 200, 400, 280]
    data:
      cols: [k, n]
      rows:
        - [A, 3]
        - [B, 4]
    series:
      - type: pie
        encode: {category: k, value: n}
"""
            )
            output = root / "out.pptx"
            summary = MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            self.assertEqual(summary["slides"], 1)
            with zipfile.ZipFile(output) as archive:
                slide_xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
                self.assertIn('<a:alpha val="50196"/>', slide_xml)
                # bezier custom shape + vector heart icon both render as custGeom
                self.assertEqual(slide_xml.count("<a:custGeom>"), 2)
                self.assertIn("DC2626", slide_xml)  # icon fill color applied
                chart_names = [
                    n for n in archive.namelist() if n.startswith("ppt/charts/chart")
                ]
                self.assertEqual(len(chart_names), 2)
            prs = Presentation(str(output))
            slide = prs.slides[0]
            shape_types = [str(shape.shape_type) for shape in slide.shapes]
            charts = [t for t in shape_types if t.startswith("CHART")]
            self.assertEqual(len(charts), 2)

    def test_matplotlib_fallback_chart(self):
        """Waterfall renders as an image chart when matplotlib is available."""
        try:
            __import__("matplotlib")
        except ImportError:
            self.skipTest("matplotlib is not available")
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: wf\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: wf
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [phase, amount, total]
      rows:
        - [Open, 100, true]
        - [Sales, 30, null]
        - [Close, 130, true]
    series:
      - type: waterfall
        encode: {x: phase, y: amount, isTotal: total}
"""
            )
            output = root / "out.pptx"
            summary = MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            self.assertEqual(summary["slides"], 1)
            with zipfile.ZipFile(output) as archive:
                media = [n for n in archive.namelist() if n.startswith("ppt/media/")]
                self.assertTrue(media)


class ImagePipelineTests(unittest.TestCase):
    def test_cover_mode_upscales_small_images_without_black_padding(self):
        image = MODULE.PILImage.new("RGB", (200, 100), (255, 0, 0))
        fitted = MODULE._fit_image(image, (1000, 500), "cover")
        self.assertEqual(fitted.size, (1000, 500))
        # Every pixel must be the source color — no black padding allowed.
        self.assertEqual(fitted.getpixel((0, 0)), (255, 0, 0))
        self.assertEqual(fitted.getpixel((999, 499)), (255, 0, 0))

    def test_cover_mode_downscales_and_center_crops(self):
        image = MODULE.PILImage.new("RGB", (2000, 1000), (0, 0, 255))
        fitted = MODULE._fit_image(image, (500, 500), "cover")
        self.assertEqual(fitted.size, (500, 500))
        self.assertEqual(fitted.getpixel((0, 0)), (0, 0, 255))

    def test_negative_crop_pads_with_transparent_pixels(self):
        image = MODULE.PILImage.new("RGB", (100, 100), (255, 0, 0))
        cropped = MODULE._crop_image(
            image, {"left": -0.2, "top": -0.2, "right": 0, "bottom": 0}
        )
        self.assertEqual(cropped.size, (120, 120))
        self.assertEqual(cropped.mode, "RGBA")
        self.assertEqual(cropped.getpixel((2, 2))[:3], (0, 0, 0))
        self.assertEqual(cropped.getpixel((2, 2))[3], 0)  # transparent corner
        self.assertEqual(cropped.getpixel((30, 30))[:3], (255, 0, 0))

    def test_flatten_if_opaque_keeps_size_small(self):
        opaque = MODULE.PILImage.new("RGBA", (10, 10), (255, 0, 0, 255))
        self.assertEqual(MODULE._flatten_if_opaque(opaque).mode, "RGB")
        transparent = MODULE.PILImage.new("RGBA", (10, 10), (255, 0, 0, 0))
        self.assertEqual(MODULE._flatten_if_opaque(transparent).mode, "RGBA")


class MergedTableTests(unittest.TestCase):
    def test_merged_table_places_cells_at_their_grid_position(self):
        """Regression for the spec's merged-cell layout (pptd.md §Table):
        covered cells are omitted from `rows` and must not shift neighbors."""
        from pptx import Presentation

        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: tbl
    elementType: table
    bounds: [100, 100, 600, 400]
    columnWidths: [0.33, 0.33, 0.34]
    rowHeights: [0.33, 0.33, 0.34]
    rows:
      - - text: "Merged cell"
          rowSpan: 2
          colSpan: 2
        - text: "C1"
      - - text: "C2"
      - - text: "A3"
        - text: "B3"
        - text: "C3"
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            prs = Presentation(str(output))
            table = None
            for shape in prs.slides[0].shapes:
                if shape.has_table:
                    table = shape.table
            self.assertIsNotNone(table)
            self.assertEqual(table.cell(0, 0).text, "Merged cell")
            self.assertEqual(table.cell(0, 2).text, "C1")
            self.assertEqual(table.cell(1, 2).text, "C2")
            self.assertEqual(table.cell(2, 0).text, "A3")
            self.assertEqual(table.cell(2, 2).text, "C3")

    def test_cell_border_array_spec(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: tbl
    elementType: table
    bounds: [100, 100, 600, 400]
    rows:
      - - text: "a"
          border: [{style: solid, width: 2, color: "#FF0000"}, null]
      - - text: "b"
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
            self.assertIn("FF0000", xml)  # top+bottom borders colored
            self.assertIn("<a:lnT ", xml)  # edge elements present
            self.assertNotIn("<a:lnL", xml)  # null array item = no left/right border


class MplChartSizingTests(unittest.TestCase):
    def test_mpl_chart_picture_respects_bounds(self):
        try:
            __import__("matplotlib")
        except ImportError:
            self.skipTest("matplotlib is not available")
        from pptx import Presentation
        from pptx.util import Emu

        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: wf\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: wf
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [phase, amount, total]
      rows:
        - [Open, 100, true]
        - [Sales, 30, null]
        - [Close, 130, true]
    series:
      - type: waterfall
        encode: {x: phase, y: amount, isTotal: total}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            prs = Presentation(str(output))
            pictures = [
                shape
                for shape in prs.slides[0].shapes
                if str(shape.shape_type) == "PICTURE (13)"
            ]
            self.assertEqual(len(pictures), 1)
            picture = pictures[0]
            self.assertEqual(picture.width, Emu(420 * 12700))
            self.assertEqual(picture.height, Emu(240 * 12700))


class PptxImportTests(unittest.TestCase):
    def test_pptx_round_trip(self):
        """Export -> import -> re-export keeps the deck structurally valid."""
        import importlib.util

        import_script = SCRIPTS_DIR / "import_pptx.py"
        spec = importlib.util.spec_from_file_location("import_pptx", import_script)
        importer = importlib.util.module_from_spec(spec)
        assert spec and spec.loader
        spec.loader.exec_module(importer)

        from pptx import Presentation

        fixture = Path(__file__).resolve().parents[1] / "tests" / "fixtures" / "minimal"
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            first = root / "first.pptx"
            MODULE.export_pptx(fixture, first, transition="fade", embed_fonts=False)
            imported = root / "imported"
            summary = importer.convert_pptx(first, imported, force=True)
            self.assertEqual(summary["slides"], 1)
            self.assertTrue((imported / "first.pptd").is_file())
            self.assertTrue((imported / "pages" / "01.page").is_file())
            second = root / "second.pptx"
            MODULE.export_pptx(imported, second, transition="fade", embed_fonts=False)
            self.assertTrue(MODULE.is_pptx(second))
            prs = Presentation(str(second))
            self.assertEqual(len(prs.slides), 1)


class SafetyAndLineTests(unittest.TestCase):
    def test_safe_project_path_blocks_escape(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            self.assertEqual(
                str(MODULE.safe_project_path(root, "media/a.png")),
                str((root / "media" / "a.png").resolve()),
            )
            with self.assertRaisesRegex(MODULE.ExportError, "escapes"):
                MODULE.safe_project_path(root, "../etc/passwd")

    def test_multi_point_line_renders(self):
        """2-point and multi-point lines export without errors."""
        from pptx import Presentation

        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: l1
    elementType: line
    bounds: [60, 60, 200, 120]
    viewBox: [100, 100]
    points: "10,20 90,90"
    arrow: [null, arrow]
    border: {style: solid, width: 2, color: "#2563EB"}
  - elementId: l2
    elementType: line
    bounds: [300, 60, 300, 120]
    viewBox: [100, 100]
    points: "10,90 40,20 70,90 90,30"
    curve: round
    border: {style: solid, width: 4, color: "#E15759"}
  - elementId: l3
    elementType: line
    bounds: [640, 60, 280, 120]
    viewBox: [100, 100]
    points: "10,90 40,20 70,90 90,30"
    curve: smooth
    border: {style: solid, width: 3, color: "#16A34A"}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
            self.assertIn("<a:tailEnd", xml)  # arrow on the 2-point line
            self.assertIn("<a:round/>", xml)  # round join on the polyline
            self.assertIn("<a:custGeom>", xml)  # smooth curve becomes a freeform
            prs = Presentation(str(output))
            self.assertEqual(len(prs.slides), 1)

    def test_shadow_writes_outer_shadow(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: s
    elementType: shape
    bounds: [60, 60, 120, 90]
    shapeName: roundRect
    fill: {type: solid, color: "#2563EB"}
    shadow: {blur: 6, color: "#00000040", offset: [0, 4]}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
            self.assertIn("<a:outerShdw", xml)
            self.assertIn('blurRad="76200"', xml)  # 6pt blur in EMU
            self.assertIn("<a:alpha", xml)


class ChartSmokeTests(unittest.TestCase):
    """One minimal deck per chart type: assert the export succeeds and the
    slide carries the expected shape kind (native chart vs fallback image)."""

    def _export_chart_deck(self, elements_yaml: str) -> "tuple[Path, object]":
        from pptx import Presentation

        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        root = Path(temp.name)
        pages = root / "pages"
        pages.mkdir()
        (root / "deck.pptd").write_text(
            "version: v2\ntitle: smoke\nsize: [960, 540]\npages:\n  - pages/01.page\n"
        )
        (pages / "01.page").write_text("pageType: content\nelements:\n" + elements_yaml)
        output = root / "out.pptx"
        MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
        return output, Presentation(str(output))

    def _chart_xml(self, output: Path) -> str:
        with zipfile.ZipFile(output) as archive:
            chart_names = [
                n for n in archive.namelist()
                if n.startswith("ppt/charts/") and n.endswith(".xml")
            ]
            self.assertEqual(len(chart_names), 1, f"expected one chart part, got {chart_names}")
            return archive.read(chart_names[0]).decode("utf-8")

    def _assert_native_chart(self, output: Path, chart_tag: str) -> str:
        xml = self._chart_xml(output)
        self.assertIn(f"<c:{chart_tag}>", xml)
        return xml

    def _assert_picture_only(self, output: Path, prs: object) -> None:
        shapes = list(prs.slides[0].shapes)
        pictures = [s for s in shapes if str(s.shape_type) == "PICTURE (13)"]
        self.assertTrue(pictures, "expected a fallback image, found none")
        self.assertFalse(
            [s for s in shapes if str(s.shape_type).startswith("CHART")],
            "expected no native chart",
        )

    # -- native chart types -------------------------------------------------

    def test_line_chart_native_with_markers(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [month, actual, target]
      rows:
        - [Jan, 72, 65]
        - [Feb, 85, 70]
        - [Mar, null, 78]
    series:
      - type: line
        encode: {x: month, y: actual}
        name: Actual
        marker: {shape: circle}
      - type: line
        encode: {x: month, y: target}
        name: Target
        lineColor: "#E15759"
        lineStyle: dash
""")
        xml = self._assert_native_chart(output, "lineChart")
        self.assertIn("<c:marker", xml)

    def test_area_chart_percent_stacking(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [week, web, app]
      rows:
        - [W1, 200, 120]
        - [W2, 240, 160]
    seriesDefaults:
      area: {stack: percent}
    series:
      - type: area
        encode: {x: week, y: web}
      - type: area
        encode: {x: week, y: app}
""")
        xml = self._assert_native_chart(output, "areaChart")
        self.assertIn('val="percentStacked"', xml)

    def test_scatter_chart_native(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [x1, y1, x2, y2]
      rows:
        - [1, 5, 2, 8]
        - [2, 7, 3, 12]
    series:
      - type: scatter
        encode: {x: x1, y: y1}
        name: S1
      - type: scatter
        encode: {x: x2, y: y2}
        name: S2
""")
        self._assert_native_chart(output, "scatterChart")

    def test_bubble_chart_native(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [x, y, s]
      rows:
        - [22, 5, 120]
        - [28, 12, 380]
    series:
      - type: bubble
        encode: {x: x, y: y, size: s}
        name: Users
""")
        self._assert_native_chart(output, "bubbleChart")

    def test_donut_chart_native(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [k, n]
      rows:
        - [A, 3]
        - [B, 4]
    series:
      - type: pie
        encode: {category: k, value: n}
        innerRadius: 0.4
""")
        self._assert_native_chart(output, "doughnutChart")

    def test_radar_chart_native(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [dim, a, b]
      rows:
        - [Speed, 80, 60]
        - [Power, 90, 70]
    series:
      - type: radar
        encode: {category: dim, y: a}
        name: A
        lineColor: "#4E79A7"
      - type: radar
        encode: {category: dim, y: b}
        name: B
        lineColor: "#E15759"
""")
        self._assert_native_chart(output, "radarChart")

    def test_horizontal_bar_by_data_inference(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [dept, headcount]
      rows:
        - [Engineering, 120]
        - [Product, 45]
    series:
      - type: bar
        encode: {x: headcount, y: dept}
""")
        xml = self._assert_native_chart(output, "barChart")
        self.assertIn('val="bar"', xml)  # horizontal direction

    def test_horizontal_bar_by_explicit_axis_type(self):
        # Numeric category column (year): only explicit type: category makes
        # it horizontal — the regression case from the cold review.
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [year, sales]
      rows:
        - [2023, 120]
        - [2024, 150]
    yAxis: {type: category}
    series:
      - type: bar
        encode: {x: sales, y: year}
""")
        xml = self._assert_native_chart(output, "barChart")
        self.assertIn('val="bar"', xml)

    def test_stacked_bar_value(self):
        output, _prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [q, a, b]
      rows:
        - [Q1, 10, 20]
        - [Q2, 15, 25]
    series:
      - type: bar
        encode: {x: q, y: a}
        stack: value
      - type: bar
        encode: {x: q, y: b}
        stack: value
""")
        xml = self._assert_native_chart(output, "barChart")
        self.assertIn('val="stacked"', xml)

    # -- fallback image rendering -------------------------------------------

    def _mpl_available(self) -> bool:
        try:
            __import__("matplotlib")
            return True
        except ImportError:
            return False

    def test_exotic_chart_types_render_as_images(self):
        if not self._mpl_available():
            self.skipTest("matplotlib is not available")
        cases = {
            "candlestick": """
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [date, open, high, low, close]
      rows:
        - [d1, 100, 110, 95, 108]
        - [d2, 108, 115, 105, 112]
    series:
      - type: candlestick
        encode: {x: date, open: open, high: high, low: low, close: close}
""",
            "heatmap": """
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [hour, day, count]
      rows:
        - ["09:00", Mon, 5]
        - ["09:00", Tue, 8]
    series:
      - type: heatmap
        encode: {x: hour, y: day, value: count}
""",
            "treemap": """
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [dept, parent, budget]
      rows:
        - [Engineering, null, 1000]
        - [Frontend, Engineering, 400]
        - [Sales, null, 800]
    series:
      - type: treemap
        encode: {category: dept, value: budget, parent: parent}
""",
            "sunburst": """
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [node, parent, value]
      rows:
        - [Root, null, 100]
        - [A, Root, 60]
        - [A1, A, 30]
    series:
      - type: sunburst
        encode: {category: node, value: value, parent: parent}
""",
            "sankey": """
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [from, to, users]
      rows:
        - [Ads, Landing, 10000]
        - [Landing, Signup, 3000]
    series:
      - type: sankey
        encode: {source: from, target: to, flow: users}
""",
        }
        for name, yaml_body in cases.items():
            with self.subTest(chart_type=name):
                output, prs = self._export_chart_deck(yaml_body)
                self._assert_picture_only(output, prs)

    def test_mixed_bar_line_renders_native_combo(self):
        """bar+line renders as ONE editable chart: c:barChart + c:lineChart
        groups in the same plotArea (was: matplotlib image fallback)."""
        output, prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [month, sales, growth]
      rows:
        - [Jan, 120, 0.10]
        - [Feb, 150, 0.25]
    series:
      - type: bar
        encode: {x: month, y: sales}
      - type: line
        encode: {x: month, y: growth}
""")
        self._assert_native_chart(output, "barChart")
        xml = self._chart_xml(output)
        self.assertIn("<c:barChart>", xml)
        self.assertIn("<c:lineChart>", xml)
        self.assertEqual(xml.count("<c:ser>"), 2)

    def test_combo_secondary_axis_native(self):
        output, prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [month, sales, growth]
      rows:
        - [Jan, 120, 0.10]
        - [Feb, 150, 0.25]
    yAxis:
      - {title: Sales}
      - {title: Growth rate, min: 0, max: 1}
    series:
      - type: bar
        encode: {x: month, y: sales}
      - type: line
        encode: {x: month, y: growth}
        yAxisIndex: 1
""")
        self._assert_native_chart(output, "barChart")
        xml = self._chart_xml(output)
        self.assertIn("<c:lineChart>", xml)
        # a cloned secondary axis pair: hidden catAx + right-side valAx
        self.assertEqual(xml.count("<c:catAx>"), 2)
        self.assertEqual(xml.count("<c:valAx>"), 2)
        self.assertIn('<c:axPos val="r"/>', xml)
        self.assertIn('<c:crosses val="max"/>', xml)

    def test_mixed_stacked_unstacked_falls_back_to_image(self):
        if not self._mpl_available():
            self.skipTest("matplotlib is not available")
        output, prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [q, a, b]
      rows:
        - [Q1, 10, 20]
        - [Q2, 15, 25]
    series:
      - type: bar
        encode: {x: q, y: a}
        stack: value
      - type: bar
        encode: {x: q, y: b}
""")
        self._assert_picture_only(output, prs)

    def test_secondary_axis_falls_back_to_image(self):
        if not self._mpl_available():
            self.skipTest("matplotlib is not available")
        output, prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [month, sales, growth]
      rows:
        - [Jan, 120, 0.10]
        - [Feb, 150, 0.25]
    yAxis:
      - {title: Sales}
      - {title: Growth rate}
    series:
      - type: line
        encode: {x: month, y: sales}
        yAxisIndex: 0
      - type: line
        encode: {x: month, y: growth}
        yAxisIndex: 1
""")
        self._assert_picture_only(output, prs)

    def test_duplicate_columns_skip_chart_without_crashing(self):
        output, prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 400, 260]
    data:
      cols: [q, v, v]
      rows:
        - [Q1, 10, 20]
    series:
      - type: bar
        encode: {x: q, y: v}
""")
        shapes = list(prs.slides[0].shapes)
        self.assertFalse(
            [s for s in shapes if str(s.shape_type).startswith("CHART")],
            "chart with duplicate columns must be skipped",
        )

    def test_waterfall_is_total_type_validation(self):
        if not self._mpl_available():
            self.skipTest("matplotlib is not available")
        # String "true" is not a valid bool per spec — the chart must be
        # skipped (with a warning) instead of silently coerced.
        output, prs = self._export_chart_deck("""
  - elementId: c1
    elementType: chart
    bounds: [50, 40, 420, 240]
    data:
      cols: [phase, amount, total]
      rows:
        - [Open, 100, "true"]
        - [Close, 100, "true"]
    series:
      - type: waterfall
        encode: {x: phase, y: amount, isTotal: total}
""")
        shapes = list(prs.slides[0].shapes)
        self.assertFalse(
            [s for s in shapes if str(s.shape_type) == "PICTURE (13)"],
            "waterfall with invalid isTotal must be skipped",
        )


class ImageFailurePathTests(unittest.TestCase):
    def _export_single_element(self, elements_yaml: str) -> "tuple[Path, object]":
        from pptx import Presentation

        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        root = Path(temp.name)
        pages = root / "pages"
        pages.mkdir()
        (root / "deck.pptd").write_text(
            "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
        )
        (pages / "01.page").write_text("pageType: content\nelements:\n" + elements_yaml)
        output = root / "out.pptx"
        MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
        return output, Presentation(str(output))

    def test_unreachable_remote_image_degrades_gracefully(self):
        # A connection-refused URL (port 9, discard) must not crash the export.
        output, prs = self._export_single_element("""
  - elementId: img
    elementType: image
    bounds: [50, 50, 200, 150]
    src: "http://127.0.0.1:9/missing.png"
""")
        shapes = list(prs.slides[0].shapes)
        self.assertFalse(
            [s for s in shapes if str(s.shape_type) == "PICTURE (13)"],
            "unreachable remote image must be skipped, not exported",
        )

    def test_custom_crop_shape_degrades_to_rectangle(self):
        from PIL import Image as PILImage

        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        root = Path(temp.name)
        pages = root / "pages"
        media = root / "media"
        pages.mkdir()
        media.mkdir()
        PILImage.new("RGB", (80, 60), (200, 30, 30)).save(media / "pic.png")
        (root / "deck.pptd").write_text(
            "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
        )
        (pages / "01.page").write_text(
            """pageType: content
elements:
  - elementId: img
    elementType: image
    bounds: [50, 50, 200, 150]
    src: "media/pic.png"
    cropShape:
      shapeName: custom
      viewBox: [1000, 1000]
      path: "M500,0 A500,500 0 1 1 499,0 Z"
    fit: {mode: cover}
"""
        )
        output = root / "out.pptx"
        MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
        from pptx import Presentation

        prs = Presentation(str(output))
        pictures = [
            s for s in prs.slides[0].shapes if str(s.shape_type) == "PICTURE (13)"
        ]
        self.assertEqual(len(pictures), 1)  # rectangle fallback still renders


class LockedFontTests(unittest.TestCase):
    def test_font_is_forced_to_microsoft_yahei(self):
        """Any fontFamily in the deck must be overridden by 微软雅黑."""
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\n"
                "theme:\n  textStyles:\n    title: {fontFamily: Liter, fontSize: 30}\n"
                "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: t1
    elementType: text
    bounds: [60, 40, 500, 60]
    content:
      fontFamily: Arial
      text: 中文 text 123
  - elementId: t2
    elementType: text
    bounds: [60, 120, 500, 60]
    content:
      style: "$title"
      text: Second line
  - elementId: c1
    elementType: chart
    bounds: [50, 220, 400, 260]
    fontFamily: Times New Roman
    data:
      cols: [q, v]
      rows:
        - [Q1, 10]
        - [Q2, 20]
    series:
      - type: bar
        encode: {x: q, y: v}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                slide_xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
                chart_xml = archive.read("ppt/charts/chart1.xml").decode("utf-8")
            self.assertIn('typeface="微软雅黑"', slide_xml)
            self.assertNotIn('typeface="Arial"', slide_xml)
            self.assertNotIn('typeface="Liter"', slide_xml)
            self.assertIn('typeface="微软雅黑"', chart_xml)
            self.assertNotIn("Times New Roman", chart_xml)
            # East Asian typeface set on both runs and chart fonts.
            self.assertIn("<a:ea", slide_xml)
            self.assertIn("<c:ea", chart_xml)


class ChartPolishTests(unittest.TestCase):
    def _chart_xml_for(self, page_yaml: str) -> str:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(page_yaml)
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                chart_names = [
                    n for n in archive.namelist() if n.startswith("ppt/charts/chart")
                ]
                self.assertEqual(len(chart_names), 1)
                return archive.read(chart_names[0]).decode("utf-8")

    def test_bar_gap_writes_overlap(self):
        xml = self._chart_xml_for(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [50, 80, 600, 360]
    barGap: 0.3
    data:
      cols: [q, a, b]
      rows:
        - [Q1, 10, 20]
        - [Q2, 14, 18]
    series:
      - type: bar
        encode: {x: q, y: a}
      - type: bar
        encode: {x: q, y: b}
"""
        )
        self.assertIn('<c:overlap val="-30"/>', xml)

    def test_single_unstyled_bar_varies_by_category(self):
        xml = self._chart_xml_for(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [50, 80, 600, 360]
    data:
      cols: [q, v]
      rows:
        - [Q1, 10]
        - [Q2, 20]
        - [Q3, 14]
    series:
      - type: bar
        encode: {x: q, y: v}
"""
        )
        self.assertIn("<c:varyColors/>", xml)  # omitted val defaults to 1

    def test_donut_writes_hole_size(self):
        xml = self._chart_xml_for(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [50, 80, 500, 360]
    data:
      cols: [k, v]
      rows:
        - [A, 3]
        - [B, 4]
    series:
      - type: pie
        encode: {category: k, value: v}
        innerRadius: 0.55
"""
        )
        self.assertIn('<c:holeSize val="55"/>', xml)

    def test_line_series_trendline_written(self):
        xml = self._chart_xml_for(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [50, 80, 600, 360]
    data:
      cols: [m, v]
      rows:
        - [1月, 12]
        - [2月, 15]
        - [3月, 14]
        - [4月, 19]
    series:
      - type: line
        encode: {x: m, y: v}
        trendline: {type: linear}
"""
        )
        self.assertIn("<c:trendline>", xml)
        self.assertIn('<c:trendlineType val="linear"/>', xml)

    def test_moving_avg_trendline_period(self):
        xml = self._chart_xml_for(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [50, 80, 600, 360]
    data:
      cols: [m, v]
      rows:
        - [1月, 12]
        - [2月, 15]
        - [3月, 14]
        - [4月, 19]
    series:
      - type: line
        encode: {x: m, y: v}
        trendline: {type: movingAvg, period: 2}
"""
        )
        self.assertIn('<c:trendlineType val="movingAvg"/>', xml)
        self.assertIn('<c:period val="2"/>', xml)


class DenseLayoutTests(unittest.TestCase):
    """Dense-page features: padding/cellPadding insets, fit:shrink."""

    def _export_page(self, page_yaml: str) -> str:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(page_yaml)
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                return archive.read("ppt/slides/slide1.xml").decode("utf-8")

    def test_text_padding_writes_insets(self):
        xml = self._export_page(
            """pageType: content
elements:
  - elementId: t1
    elementType: text
    bounds: [32, 108, 448, 60]
    content:
      text: 高密正文
      fontSize: 11
      padding: [4, 8, 4, 8]
"""
        )
        self.assertIn('lIns="101600"', xml)   # 8pt
        self.assertIn('rIns="101600"', xml)
        self.assertIn('tIns="50800"', xml)    # 4pt
        self.assertIn('bIns="50800"', xml)

    def test_table_cell_padding_applies_to_all_cells(self):
        xml = self._export_page(
            """pageType: content
elements:
  - elementId: tbl
    elementType: table
    bounds: [32, 156, 896, 240]
    cellPadding: [2, 4, 2, 4]
    columnWidths: [1, 1]
    rows:
      - [{text: 表头A, bold: true}, {text: 表头B, bold: true}]
      - [{text: 数据1}, {text: 数据2}]
"""
        )
        # 2pt top/bottom, 4pt left/right on every cell (4 cells)
        self.assertEqual(xml.count('tIns="25400"'), 4)
        self.assertEqual(xml.count('lIns="50800"'), 4)

    def test_fit_shrink_scales_overflowing_text(self):
        xml = self._export_page(
            """pageType: content
elements:
  - elementId: t1
    elementType: text
    bounds: [32, 108, 300, 40]
    content:
      text: 这是一段明显超过文本框容量的长文本用来验证自动缩字功能会按比例缩小全部字号直到放得下为止不再溢出
      fontSize: 14
      fit: shrink
"""
        )
        # the original 14pt (sz=1400) must be scaled down…
        self.assertNotIn('sz="1400"', xml)
        # …and normAutofit written so PowerPoint keeps fitting on edit
        self.assertIn("<a:normAutofit", xml)

    def test_fit_shrink_keeps_fitting_text_untouched(self):
        xml = self._export_page(
            """pageType: content
elements:
  - elementId: t1
    elementType: text
    bounds: [32, 108, 300, 40]
    content:
      text: 短文本
      fontSize: 14
      fit: shrink
"""
        )
        self.assertIn('sz="1400"', xml)
        self.assertNotIn("<a:normAutofit", xml)


class ReflectionAndPaletteTests(unittest.TestCase):
    def _export_parts(self, page_yaml: str, theme_yaml: str = "") -> dict:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\n"
                + theme_yaml
                + "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(page_yaml)
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                return {
                    n: archive.read(n).decode("utf-8")
                    for n in archive.namelist()
                    if n.endswith(".xml")
                }

    def test_reflection_written_after_shadow(self):
        parts = self._export_parts(
            """pageType: content
elements:
  - elementId: s
    elementType: shape
    bounds: [100, 100, 200, 120]
    shapeName: rect
    fill: {type: solid, color: "#00594B"}
    shadow: {blur: 8, color: "#00000055", offset: [0, 4]}
    reflection: {strength: 0.8}
"""
        )
        xml = parts["ppt/slides/slide1.xml"]
        self.assertIn("<a:reflection", xml)
        self.assertIn('sy="-100000"', xml)
        self.assertIn("<a:outerShdw", xml)
        self.assertLess(xml.index("<a:outerShdw"), xml.index("<a:reflection"))

    def test_theme_brand_tokens_drive_chart_series_colors(self):
        parts = self._export_parts(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [50, 80, 600, 360]
    data:
      cols: [q, a, b, c]
      rows:
        - [Q1, 10, 20, 12]
    series:
      - type: bar
        encode: {x: q, y: a}
      - type: bar
        encode: {x: q, y: b}
      - type: bar
        encode: {x: q, y: c}
""",
            theme_yaml=(
                "theme:\n  colors:\n    primary: \"#00594B\"\n"
                "    secondary: \"#D9C08C\"\n    accent: \"#8C6D3F\"\n"
                "    seriesAlt: \"#7FA89F\"\n"
            ),
        )
        xml = next(v for k, v in parts.items() if k.startswith("ppt/charts/chart"))
        for color in ("00594B", "D9C08C", "8C6D3F"):
            self.assertIn(f'val="{color}"', xml)
        # the generic default palette must NOT leak in
        self.assertNotIn('val="4E79A7"', xml)

    def test_explicit_chart_tokens_win(self):
        parts = self._export_parts(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [50, 80, 600, 360]
    data:
      cols: [q, a, b]
      rows:
        - [Q1, 10, 20]
    series:
      - type: bar
        encode: {x: q, y: a}
      - type: bar
        encode: {x: q, y: b}
""",
            theme_yaml=(
                "theme:\n  colors:\n    primary: \"#00594B\"\n"
                "    secondary: \"#D9C08C\"\n    accent: \"#8C6D3F\"\n"
                "    chart1: \"#111111\"\n    chart2: \"#222222\"\n"
            ),
        )
        xml = next(v for k, v in parts.items() if k.startswith("ppt/charts/chart"))
        self.assertIn('val="111111"', xml)
        self.assertIn('val="222222"', xml)


class ListStyleAndColumnsTests(unittest.TestCase):
    def _slide_xml(self, text_value: str, extra: str = "") -> str:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                f"""pageType: content
elements:
  - elementId: t
    elementType: text
    bounds: [100, 100, 600, 200]
    content:
      text: {text_value}
      {extra}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                return archive.read("ppt/slides/slide1.xml").decode("utf-8")

    def test_ordered_list_alpha_marker(self):
        xml = self._slide_xml(
            '"<ol style=\\"list-style-type: lower-alpha\\"><li>第一</li><li>第二</li></ol>"'
        )
        self.assertIn('<a:buAutoNum type="alphaLcPeriod"/>', xml)

    def test_ordered_list_roman_marker(self):
        xml = self._slide_xml(
            '"<ol style=\\"list-style-type: upper-roman\\"><li>一</li></ol>"'
        )
        self.assertIn('<a:buAutoNum type="romanUcPeriod"/>', xml)

    def test_default_ordered_list_arabic(self):
        xml = self._slide_xml('"<ol><li>一</li></ol>"')
        self.assertIn('<a:buAutoNum type="arabicPeriod"/>', xml)

    def test_two_column_text_writes_num_col(self):
        xml = self._slide_xml(
            '"<p>第一栏内容第一栏内容第一栏内容第一栏内容第一栏内容第一栏内容第一栏内容</p>"',
            extra="columns: 2",
        )
        self.assertIn('numCol="2"', xml)


class ImageTreatmentTests(unittest.TestCase):
    def _treated_image(self, treatment_yaml: str):
        """Run the shared pipeline on a synthetic gradient image."""
        from PIL import Image as PILImageModule

        base = PILImageModule.new("RGB", (60, 60))
        for x in range(60):
            for y in range(60):
                base.putpixel((x, y), (int(255 * x / 59), int(255 * y / 59), 128))
        theme = {"colors": {"primary": "#00594B"}}
        return MODULE.apply_image_treatment(
            base, __import__("yaml").safe_load(treatment_yaml), theme
        )

    def test_duotone_pulls_pixels_toward_brand_color(self):
        treated = self._treated_image("{type: duotone, color: '#00594B'}")
        # the dark corner (0,0,128) maps into the brand-green tone ramp:
        # red stays low and the green channel overtakes blue (0,89,75 bias)
        r, g, b = treated.getpixel((0, 0))
        self.assertLessEqual(r, 60)
        self.assertGreater(g, b)

    def test_grayscale_neutralizes_color(self):
        treated = self._treated_image("{type: grayscale}")
        for x, y in ((0, 0), (59, 59), (30, 30)):
            r, g, b = treated.getpixel((x, y))
            self.assertTrue(abs(r - g) <= 2 and abs(g - b) <= 2)

    def test_blur_smooths(self):
        treated = self._treated_image("{type: blur, strength: 0.8}")
        # adjacent pixels become near-identical after a strong blur
        p1 = treated.getpixel((0, 0))
        p2 = treated.getpixel((3, 0))
        self.assertTrue(all(abs(a - b) <= 12 for a, b in zip(p1, p2)))

    def test_darken_reduces_brightness(self):
        treated = self._treated_image("{type: darken, strength: 0.9}")
        r, g, b = treated.getpixel((59, 0))
        self.assertLess(r, 150)

    def test_unknown_treatment_returns_original(self):
        from PIL import Image as PILImageModule

        base = PILImageModule.new("RGB", (10, 10), (10, 20, 30))
        out = MODULE.apply_image_treatment(base, {"type": "sepia"}, {})
        self.assertEqual(out.getpixel((0, 0)), (10, 20, 30))


class TextEffectsTests(unittest.TestCase):
    def _export_text(self, extra_yaml: str) -> str:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                f"""pageType: content
elements:
  - elementId: t
    elementType: text
    bounds: [100, 100, 600, 80]
    content:
      text: 大标题
      fontSize: 40
      color: "#FFFFFF"
      {extra_yaml}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                return archive.read("ppt/slides/slide1.xml").decode("utf-8")

    def _rpr_of_first_run(self, slide_xml: str) -> str:
        start = slide_xml.index("<a:rPr")
        end = slide_xml.index("</a:rPr>", start)
        return slide_xml[start:end]

    def test_text_gradient_writes_gradfill_in_rpr(self):
        slide_xml = self._export_text(
            'gradient: {stops: [{position: 0, color: "#D9C08C"}, {position: 1, color: "#00594B"}], angle: 90}'
        )
        rpr = self._rpr_of_first_run(slide_xml)
        self.assertIn("<a:gradFill>", rpr)
        self.assertNotIn("<a:solidFill>", rpr)
        self.assertIn('val="D9C08C"', rpr)

    def test_text_outline_writes_ln_before_fill(self):
        slide_xml = self._export_text('outline: {color: "#00594B", width: 1.5}')
        rpr = self._rpr_of_first_run(slide_xml)
        self.assertIn('<a:ln w="19050">', rpr)
        self.assertLess(rpr.index("<a:ln"), rpr.index("<a:solidFill"))

    def test_text_shadow_writes_effectlst(self):
        slide_xml = self._export_text(
            'shadow: {blur: 6, color: "#000000AA", offset: [0, 2]}'
        )
        rpr = self._rpr_of_first_run(slide_xml)
        self.assertIn("<a:effectLst>", rpr)
        self.assertIn("<a:outerShdw", rpr)
        self.assertIn('val="000000"', rpr)

    def test_text_glow_and_gradient_coexist_in_order(self):
        slide_xml = self._export_text(
            'gradient: {stops: [{position: 0, color: "#FFFFFF"}, {position: 1, color: "#D9C08C"}]}\n'
            '      glow: {color: "#D9C08C", radius: 6}'
        )
        rpr = self._rpr_of_first_run(slide_xml)
        self.assertLess(rpr.index("<a:gradFill>"), rpr.index("<a:effectLst>"))
        self.assertIn("<a:glow", rpr)
        self.assertLess(rpr.index("<a:effectLst>"), rpr.index("<a:latin"))


class TransitionVarietyTests(unittest.TestCase):
    def test_push_transition_written(self):
        source = (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<p:sld xmlns:p="urn:test"><p:cSld/><p:clrMapOvr/></p:sld>'
        )
        result = MODULE.replace_transition(source, "push").decode("utf-8")
        self.assertIn('<p:push dir="l"/>', result)
        MODULE.validate_transition_order(result.encode("utf-8"), "push")

    def test_wheel_transition_validated(self):
        source = (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<p:sld xmlns:p="urn:test"><p:cSld/><p:clrMapOvr/></p:sld>'
        )
        result = MODULE.replace_transition(source, "wheel").decode("utf-8")
        self.assertIn('<p:wheel spokes="4"/>', result)
        self.assertTrue(MODULE.has_direct_fade_transition(result.encode(), "wheel"))
        self.assertFalse(MODULE.has_direct_fade_transition(result.encode(), "fade"))

    def test_random_bar_maps_to_random_bar_element(self):
        source = (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<p:sld xmlns:p="urn:test"><p:cSld/><p:clrMapOvr/></p:sld>'
        )
        result = MODULE.replace_transition(source, "random-bar").decode("utf-8")
        self.assertIn("<p:randomBar", result)

    def test_unknown_transition_rejected(self):
        source = (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<p:sld xmlns:p="urn:test"><p:cSld/><p:clrMapOvr/></p:sld>'
        )
        with self.assertRaises(MODULE.ExportError):
            MODULE.replace_transition(source, "morph")


class SpeakerNotesTests(unittest.TestCase):
    def test_page_notes_exported_to_notes_slide(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
notes: 本页讲透铺市率与动销的关系，控制在 3 分钟内。
elements:
  - elementId: t1
    elementType: text
    bounds: [48, 40, 500, 40]
    content: {text: 标题, fontSize: 28}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                names = archive.namelist()
                notes_parts = [n for n in names if n.startswith("ppt/notesSlides/notesSlide")]
                self.assertTrue(notes_parts)
                notes_xml = archive.read(notes_parts[0]).decode("utf-8")
            self.assertIn("本页讲透铺市率与动销的关系", notes_xml)


class ShapeEffectsTests(unittest.TestCase):
    def _export_shape(self, extra_yaml: str) -> str:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                f"""pageType: content
elements:
  - elementId: s
    elementType: shape
    bounds: [100, 100, 200, 120]
    shapeName: roundRect
    fill: {{type: solid, color: "#FFFFFF"}}
    {extra_yaml}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                return archive.read("ppt/slides/slide1.xml").decode("utf-8")

    def test_glow_writes_effect(self):
        slide_xml = self._export_shape('glow: {color: "#2563EB66", radius: 10}')
        self.assertIn('<a:glow rad="127000"', slide_xml)
        self.assertIn('val="2563EB"', slide_xml)
        self.assertIn('<a:alpha val="40000"/>', slide_xml)

    def test_soft_edge_writes_effect(self):
        slide_xml = self._export_shape('softEdge: {radius: 6}')
        self.assertIn('<a:softEdge rad="76200"/>', slide_xml)

    def test_effect_children_in_schema_order(self):
        slide_xml = self._export_shape(
            'glow: {color: "#FF0000", radius: 5}\n'
            '    shadow: {blur: 8, color: "#00000055", offset: [0, 4]}\n'
            '    softEdge: {radius: 4}'
        )
        glow_i = slide_xml.index("<a:glow")
        shdw_i = slide_xml.index("<a:outerShdw")
        soft_i = slide_xml.index("<a:softEdge")
        self.assertLess(glow_i, shdw_i)
        self.assertLess(shdw_i, soft_i)

    def test_effectlst_comes_after_line(self):
        slide_xml = self._export_shape(
            'border: {style: solid, width: 1, color: "#CCCCCC"}\n'
            '    shadow: {blur: 8, color: "#000000", offset: [0, 4]}'
        )
        ln_i = slide_xml.index("<a:ln")
        eff_i = slide_xml.index("<a:effectLst")
        self.assertLess(ln_i, eff_i)


class GradientUpgradeTests(unittest.TestCase):
    def _export_shape(self, fill_yaml: str) -> str:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                f"""pageType: content
elements:
  - elementId: g
    elementType: shape
    bounds: [100, 100, 300, 200]
    shapeName: rect
    fill: {fill_yaml}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                return archive.read("ppt/slides/slide1.xml").decode("utf-8")

    def test_three_stop_gradient_writes_all_stops(self):
        slide_xml = self._export_shape(
            '{type: gradient, gradientType: linear, angle: 90, stops: '
            '[{position: 0, color: "#00594B"}, {position: 0.5, color: "#D9C08C"}, '
            '{position: 1, color: "#F7F3EA"}]}'
        )
        self.assertEqual(slide_xml.count("<a:gs "), 3)
        self.assertIn('<a:gs pos="0"', slide_xml)
        self.assertIn('<a:gs pos="50000"', slide_xml)
        self.assertIn('<a:gs pos="100000"', slide_xml)
        self.assertIn('val="00594B"', slide_xml)
        self.assertIn('val="D9C08C"', slide_xml)
        self.assertIn('<a:lin ang="5400000"', slide_xml)

    def test_radial_gradient_writes_circle_path(self):
        slide_xml = self._export_shape(
            '{type: gradient, gradientType: radial, stops: '
            '[{position: 0, color: "#FFFFFF"}, {position: 1, color: "#00594B"}]}'
        )
        self.assertIn('<a:path path="circle">', slide_xml)
        self.assertIn("<a:fillRect", slide_xml)
        self.assertNotIn("<a:lin", slide_xml)

    def test_stop_alpha_written(self):
        slide_xml = self._export_shape(
            '{type: gradient, stops: '
            '[{position: 0, color: "#00000080"}, {position: 1, color: "#FFFFFF"}]}'
        )
        self.assertIn('<a:alpha val="50196"/>', slide_xml)


class LineBreakRenderTests(unittest.TestCase):
    def test_br_inside_styled_paragraph_exports(self):
        """Regression: <br> inside a styled <p> used to crash with
        'CT_RegularTextRun has no attribute add_break'."""
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: t1
    elementType: text
    bounds: [48, 40, 500, 120]
    content:
      fontSize: 15
      text: '<p style="font-size:15px;color:#2E3432">· 第一条<br/>· 第二条<br/>· 第三条</p>'
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                slide_xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
            self.assertIn("<a:br/>", slide_xml)
            self.assertIn("第一条", slide_xml)


class IconShapeTests(unittest.TestCase):
    """Vector icon catalog: resolution, rendering, and the fallback chain."""

    def _export_icon_deck(self, icon_name: str, bounds: str = "[100, 100, 48, 48]") -> str:
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: icons\nsize: [960, 540]\n"
                "pages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                f"""pageType: content
elements:
  - elementId: ic
    elementType: icon
    bounds: {bounds}
    iconName: "{icon_name}"
    fill: {{type: solid, color: "#DC2626"}}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            with zipfile.ZipFile(output) as archive:
                return archive.read("ppt/slides/slide1.xml").decode("utf-8")

    def test_resolve_icon_name(self):
        self.assertEqual(MODULE.resolve_icon_name("rocket"), "rocket")
        self.assertEqual(MODULE.resolve_icon_name("mdi:rocket"), "rocket")
        self.assertEqual(MODULE.resolve_icon_name("fas:heart"), "heart")
        self.assertEqual(MODULE.resolve_icon_name("magnifying-glass"), "magnify")
        self.assertIsNone(MODULE.resolve_icon_name("definitely-not-an-icon"))

    def test_catalog_integrity(self):
        for target in MODULE.ICON_ALIASES.values():
            self.assertIn(target, MODULE.ICONS)
        self.assertGreater(len(MODULE.ICONS), 400)
        for name, (vw, vh, path) in MODULE.ICONS.items():
            self.assertGreater(vw, 0)
            self.assertGreater(vh, 0)
            self.assertTrue(path.strip().startswith(("M", "m"))), name

    def test_catalog_icon_renders_as_vector_shape(self):
        slide_xml = self._export_icon_deck("rocket")
        self.assertIn("<a:custGeom>", slide_xml)
        self.assertIn("DC2626", slide_xml)  # requested fill color applied

    def test_fa_prefix_and_alias_resolution(self):
        slide_xml = self._export_icon_deck("fas:trash")
        self.assertIn("<a:custGeom>", slide_xml)
        slide_xml = self._export_icon_deck("far:chart-bar")
        self.assertIn("<a:custGeom>", slide_xml)

    def test_aspect_ratio_preserved_on_non_square_bounds(self):
        # 96x48 box with a square 24x24 viewBox: uniform scale (min ratio) = 2,
        # so the shape extent must equal the icon's INK bbox scaled by 2 —
        # never the full (stretched) bounds.
        from pptx import Presentation

        vw, vh, path = MODULE.ICONS["rocket"]
        points = [p for sp in MODULE._sample_svg_path(path) for p in sp["points"]]
        xs = [p[0] for p in points]
        ys = [p[1] for p in points]
        ink_w = max(xs) - min(xs)
        ink_h = max(ys) - min(ys)
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n"
            )
            (pages / "01.page").write_text(
                """pageType: content
elements:
  - elementId: ic
    elementType: icon
    bounds: [100, 100, 96, 48]
    iconName: rocket
    fill: {type: solid, color: "#DC2626"}
"""
            )
            output = root / "out.pptx"
            MODULE.export_pptx(root, output, transition="fade", embed_fonts=False)
            shapes = list(Presentation(str(output)).slides[0].shapes)
            icons = [
                s for s in shapes
                if s._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}custGeom") is not None
            ]
            self.assertEqual(len(icons), 1)
            icon = icons[0]
            self.assertAlmostEqual(icon.width, ink_w * 2 * 12700, delta=254)
            self.assertAlmostEqual(icon.height, ink_h * 2 * 12700, delta=254)
            self.assertNotEqual(icon.width, 96 * 12700)  # not stretched to bounds
            self.assertNotEqual(icon.height, 48 * 12700)

    def test_wide_icon_fills_wide_bounds(self):
        # wide MDI icons (non-square viewBox) still center correctly
        slide_xml = self._export_icon_deck("chart-timeline", bounds="[100, 100, 80, 80]")
        self.assertIn("<a:custGeom>", slide_xml)

    def test_unmapped_name_renders_placeholder(self):
        slide_xml = self._export_icon_deck("definitely-not-an-icon")
        self.assertIn('prst="roundRect"', slide_xml)
        self.assertNotIn("<a:custGeom>", slide_xml)

    def test_glyph_only_name_falls_back_to_unicode(self):
        # "pi" exists in the legacy glyph map but not in the vector catalog
        slide_xml = self._export_icon_deck("pi")
        self.assertIn("\u03C0", slide_xml)
        self.assertNotIn("<a:custGeom>", slide_xml)


if __name__ == "__main__":
    unittest.main()

class NoFillShapeTests(unittest.TestCase):
    """A pptd shape with fill unset means transparent; the exporter must write
    an explicit <a:noFill/> so the python-pptx default <p:style> accent1
    (theme blue) cannot bleed through in PowerPoint."""

    def _make_shape(self):
        from pptx import Presentation
        from pptx.util import Emu

        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        return slide.shapes.add_shape(
            MODULE.shape_enum("rect"), Emu(0), Emu(0), Emu(100), Emu(100)
        )

    def test_apply_fill_none_writes_no_fill(self):
        from pptx.oxml.ns import qn

        shape = self._make_shape()
        MODULE.apply_fill(shape, None, {})
        spPr = shape._element.spPr
        self.assertIsNotNone(spPr.find(qn("a:noFill")))

    def test_apply_fill_dict_still_works(self):
        from pptx.oxml.ns import qn

        shape = self._make_shape()
        MODULE.apply_fill(shape, {"type": "solid", "color": "#00594B"}, {})
        self.assertIsNotNone(shape._element.spPr.find(qn("a:solidFill")))
        self.assertIsNone(shape._element.spPr.find(qn("a:noFill")))
