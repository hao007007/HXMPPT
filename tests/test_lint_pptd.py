#!/usr/bin/env python3
import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path


SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

SPEC = importlib.util.spec_from_file_location("lint_pptd", SCRIPTS_DIR / "lint_pptd.py")
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC and SPEC.loader
SPEC.loader.exec_module(MODULE)


class LintDeckTests(unittest.TestCase):
    def _lint(self, page_yaml: str):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n",
                encoding="utf-8",
            )
            (pages / "01.page").write_text(page_yaml, encoding="utf-8")
            return MODULE.lint_deck(root / "deck.pptd")

    def _messages(self, result):
        return [(i["severity"], i["element"], i["message"]) for i in result["issues"]]

    def test_clean_page_has_no_issues(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: t1
    elementType: text
    bounds: [48, 36, 600, 60]
    content: {text: 标题, fontSize: 28, color: "#111111"}
  - elementId: ic
    elementType: icon
    bounds: [48, 140, 40, 40]
    iconName: rocket
"""
        )
        self.assertEqual(result["issues"], [])

    def test_out_of_bounds_element_is_error(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: oob
    elementType: shape
    bounds: [900, 500, 120, 80]
    shapeName: rect
"""
        )
        self.assertEqual(result["errors"], 1)
        severity, element, message = self._messages(result)[0]
        self.assertEqual((severity, element), ("ERROR", "oob"))
        self.assertIn("beyond the page", message)

    def test_text_overflow_risk_is_warning(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: long
    elementType: text
    bounds: [48, 140, 200, 30]
    content: {text: 这是一段很长很长的文字会超出文本框的高度限制因为宽度太窄而行数变多, fontSize: 14}
"""
        )
        self.assertEqual(result["warnings"], 1)
        severity, element, _ = self._messages(result)[0]
        self.assertEqual((severity, element), ("WARN", "long"))

    def test_single_line_title_not_flagged(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: title
    elementType: text
    bounds: [48, 36, 600, 40]
    content: {text: 质量护栏演示, fontSize: 28}
"""
        )
        self.assertEqual(result["issues"], [])

    def test_tight_line_height_reduces_estimate(self):
        """Dense pages declare lineHeight 1.2; the estimator must honor it
        instead of assuming the presentation-default 1.3."""
        base = """pageType: content
elements:
  - elementId: d
    elementType: text
    bounds: [32, 108, 300, 92]
    content: {text: %s, fontSize: 11, lineHeight: 1.2}
"""
        # same text: with lineHeight 1.2 it fits 92px; at the old fixed 1.3 it would warn
        text = "两行文字两行文字两行文字两行文字两行文字"
        result = self._lint(base % text)
        self.assertEqual(result["issues"], [])

    def test_kpi_big_number_with_small_caption_not_flagged(self):
        """The standard KPI pattern (big number + inline-styled caption)
        must be measured per paragraph, not at the largest font size."""
        result = self._lint(
            """pageType: content
elements:
  - elementId: kpi
    elementType: text
    bounds: [100, 138, 190, 64]
    content:
      fontSize: 30
      text: '<p><strong>448</strong> 万</p><p style="font-size:11px;color:#64748B">6 月收入 · 环比 +8.7%</p>'
"""
        )
        self.assertEqual(result["issues"], [])

    def test_overlapping_text_elements_are_flagged(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: a
    elementType: text
    bounds: [48, 140, 300, 80]
    content: {text: aaa, fontSize: 14}
  - elementId: b
    elementType: text
    bounds: [100, 150, 300, 80]
    content: {text: bbb, fontSize: 14}
"""
        )
        joined = " ".join(m[2] for m in self._messages(result))
        self.assertIn("overlap", joined)

    def test_low_contrast_text_is_flagged(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: pale
    elementType: text
    bounds: [48, 140, 300, 30]
    content: {text: 看不清, fontSize: 14, color: "#FEFEFE"}
"""
        )
        joined = " ".join(m[2] for m in self._messages(result))
        self.assertIn("contrast", joined)

    def test_white_text_on_dark_brand_bar_not_flagged(self):
        """Contrast must be measured against the covering shape's fill,
        not the page background (white-on-green brand bars are fine)."""
        result = self._lint(
            """pageType: content
elements:
  - elementId: brandbar
    elementType: shape
    bounds: [0, 0, 960, 28]
    shapeName: rect
    fill: {type: solid, color: "#00594B"}
  - elementId: brandbar-text
    elementType: text
    bounds: [48, 6, 300, 16]
    content: {text: "MENGNIU · 培训", fontSize: 11, color: "#FFFFFF"}
"""
        )
        self.assertEqual(result["issues"], [])

    def test_decorative_shape_bleed_is_allowed(self):
        """Glow blobs / arcs sweeping off-canvas (patterns.md technique) with
        most of their area on-page must not be flagged."""
        result = self._lint(
            """pageType: content
elements:
  - elementId: blob
    elementType: shape
    bounds: [620, -140, 460, 460]
    shapeName: ellipse
    fill: {type: gradient, gradientType: radial, stops: [{position: 0, color: "#4F8CFF33"}, {position: 1, color: "#4F8CFF00"}]}
"""
        )
        self.assertEqual(result["issues"], [])

    def test_content_bleeding_off_page_is_warned(self):
        """Content (non-shape) with a real but partial bleed gets a WARN."""
        result = self._lint(
            """pageType: content
elements:
  - elementId: t
    elementType: text
    bounds: [760, 40, 300, 30]
    content: {text: 被裁切的文字, fontSize: 14}
"""
        )
        self.assertEqual(result["warnings"], 1)

    def test_thin_hairline_not_flagged_as_tiny(self):
        """Decorative hairlines (1px wide) are intentional, not defects."""
        result = self._lint(
            """pageType: content
elements:
  - elementId: hairline
    elementType: shape
    bounds: [210, 490, 1, 24]
    shapeName: rect
    fill: {type: solid, color: "#E3E9E6"}
  - elementId: goldline
    elementType: shape
    bounds: [48, 260, 56, 2]
    shapeName: rect
    fill: {type: solid, color: "#D9C08C"}
"""
        )
        self.assertEqual(result["issues"], [])

    def test_chart_validation_errors(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [48, 140, 400, 280]
    data:
      cols: [q, v, v]
      rows:
        - [Q1, 10]
    series:
      - type: bar
        encode: {x: q, y: nope}
"""
        )
        joined = " | ".join(m[2] for m in self._messages(result))
        self.assertIn("duplicate column", joined)
        self.assertIn("row 0", joined)
        self.assertIn("missing column 'nope'", joined)
        self.assertGreaterEqual(result["errors"], 3)

    def test_mixed_series_types_is_warning(self):
        """Mixes OTHER than bar+line degrade to images and are flagged."""
        result = self._lint(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [48, 140, 400, 280]
    data:
      cols: [q, v, w]
      rows:
        - [Q1, 10, 3]
    series:
      - type: bar
        encode: {x: q, y: v}
      - type: area
        encode: {x: q, y: w}
"""
        )
        joined = " ".join(m[2] for m in self._messages(result))
        self.assertIn("mixed series types", joined)

    def test_bar_line_combo_not_flagged(self):
        """bar+line renders natively since v2.8 — no degradation warning."""
        result = self._lint(
            """pageType: content
elements:
  - elementId: c1
    elementType: chart
    bounds: [48, 140, 400, 280]
    data:
      cols: [q, v, w]
      rows:
        - [Q1, 10, 3]
    series:
      - type: bar
        encode: {x: q, y: v}
      - type: line
        encode: {x: q, y: w}
"""
        )
        joined = " ".join(m[2] for m in self._messages(result))
        self.assertNotIn("mixed series types", joined)

    def test_missing_local_image_is_error(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: img
    elementType: image
    bounds: [48, 140, 200, 120]
    src: media/not-exist.png
"""
        )
        severity, element, _ = self._messages(result)[0]
        self.assertEqual((severity, element), ("ERROR", "img"))

    def test_unknown_icon_is_warning(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: ic
    elementType: icon
    bounds: [48, 140, 40, 40]
    iconName: not-an-icon
"""
        )
        severity, _, message = self._messages(result)[0]
        self.assertEqual(severity, "WARN")
        self.assertIn("unknown icon name", message)

    def test_known_icon_and_alias_pass(self):
        result = self._lint(
            """pageType: content
elements:
  - elementId: ic1
    elementType: icon
    bounds: [48, 140, 40, 40]
    iconName: rocket
  - elementId: ic2
    elementType: icon
    bounds: [100, 140, 40, 40]
    iconName: "fas:heart"
  - elementId: ic3
    elementType: icon
    bounds: [152, 140, 20, 20]
    iconName: pi
"""
        )
        self.assertEqual(result["issues"], [])


class LintCLITests(unittest.TestCase):
    def test_exit_codes(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n",
                encoding="utf-8",
            )
            (pages / "01.page").write_text(
                "pageType: content\nelements:\n  - elementId: oob\n    elementType: shape\n"
                "    bounds: [900, 500, 120, 80]\n    shapeName: rect\n",
                encoding="utf-8",
            )
            self.assertEqual(MODULE.main([str(root / "deck.pptd")]), 1)
            self.assertEqual(MODULE.main([str(root / "deck.pptd"), "--fail-on-warnings"]), 1)
        self.assertEqual(MODULE.main(["/definitely/not/a/deck"]), 2)


if __name__ == "__main__":
    unittest.main()
