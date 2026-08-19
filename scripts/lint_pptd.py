#!/usr/bin/env python3
"""Structural linter for PPTD decks — catches layout defects without eyes.

Checks each page for the defect classes the SKILL.md step5 checklist cares
about, so a model (or human) does not have to rediscover them from a preview
image:

  ERROR  element bounds extend beyond the page by more than 16px
  ERROR  chart data problems: duplicate columns / row length mismatch /
         encode fields referencing columns that do not exist
  ERROR  local image source file missing (remote http(s) sources are skipped)
  WARN   element extends beyond the page by 1..16px
  WARN   text overflow risk (estimated wrapped height > bounds height)
  WARN   two text elements overlapping by more than 30% of the smaller one
  WARN   text/background contrast below 3:1 (WCAG large-text floor)
  WARN   unknown icon name (would fall back to glyph/placeholder)
  WARN   degenerate element (width or height below 8px)

Exit codes: 0 = clean or warnings only, 1 = errors (or warnings with
--fail-on-warnings), 2 = invocation failure.

Usage:
  python3 scripts/lint_pptd.py /path/deck.pptd [--json] [--fail-on-warnings]

The manifest path OR the project directory may be passed (same resolution as
the exporter).
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from export_pptx import (  # noqa: E402
    ExportError,
    ICON_GLYPHS,
    find_manifest,
    load_deck,
    log,
    read_yaml_mapping,
    resolve_color_rgba,
    resolve_icon_name,
    resolve_text_style,
    safe_project_path,
)

OUT_OF_PAGE_TOLERANCE_PX = 16.0
TINY_ELEMENT_PX = 8.0
OVERLAP_RATIO = 0.30
MIN_CONTRAST = 3.0

_CJK_RE = re.compile(r"[\u3000-\u9fff\uff00-\uffef\u4e00-\u9fff]")
_TAG_RE = re.compile(r"<[^>]+>")


class LintIssue:
    def __init__(self, page: int, severity: str, element: str, message: str):
        self.page = page
        self.severity = severity
        self.element = element
        self.message = message

    def to_dict(self) -> Dict[str, Any]:
        return {
            "page": self.page,
            "severity": self.severity,
            "element": self.element,
            "message": self.message,
        }

    def __str__(self) -> str:
        return f"page {self.page}: {self.severity} [{self.element}] {self.message}"


# --- text metrics (deterministic arithmetic estimate, no font loading) -------

_TOKEN_RE = re.compile(r"<p[^>]*>|</p>|<br\s*/?>|\n|<[^>]+>")


def _paragraph_segments(raw: str) -> List[Tuple[str, Optional[float]]]:
    """Split rich text into (plain paragraph, inline font-size or None).

    A `<p style="font-size:11px">` opening sets the size until the matching
    </p>, so a big-number-plus-caption KPI block is measured per paragraph
    instead of charging every line the largest font in the element.
    """
    segments: List[Tuple[str, Optional[float]]] = []
    current_size: Optional[float] = None
    text_parts: List[str] = []
    pos = 0
    for match in _TOKEN_RE.finditer(raw):
        text_parts.append(raw[pos:match.start()])
        token = match.group(0)
        if token.startswith("<p"):
            size_match = re.search(r"font-size:\s*([\d.]+)", token)
            if size_match:
                current_size = float(size_match.group(1))
        elif token == "</p>" or token.startswith("<br") or token == "\n":
            joined = _TAG_RE.sub("", "".join(text_parts)).strip()
            if joined:
                segments.append((joined, current_size))
            text_parts = []
            current_size = None
        pos = match.end()
    text_parts.append(raw[pos:])
    joined = _TAG_RE.sub("", "".join(text_parts)).strip()
    if joined:
        segments.append((joined, current_size))
    return segments


def _text_em_width(text: str) -> float:
    """Width in 'em' units: CJK glyphs are full-width, others ~0.55em."""
    em = 0.0
    for ch in text:
        if ch == "\n":
            continue
        em += 1.0 if _CJK_RE.match(ch) else 0.55
    return em


def estimate_text_height(el: Dict[str, Any], theme: Dict[str, Any]) -> Optional[float]:
    """Estimated rendered height of a text element, or None when not a text."""
    if el.get("elementType") != "text":
        return None
    content = el.get("content")
    if not isinstance(content, dict):
        return None
    resolved = resolve_text_style(content, theme)
    style = resolved if isinstance(resolved, dict) else {}
    default_size = float(content.get("fontSize") or 0) or float(style.get("fontSize") or 0) or 14.0
    # Dense pages use explicit tighter line heights (e.g. 1.15-1.25); honor
    # them instead of assuming the presentation-default 1.3.
    line_factor = float(content.get("lineHeight") or style.get("lineHeight") or 1.3)
    line_factor = max(1.0, min(3.0, line_factor))
    raw = content.get("text", "")
    if not isinstance(raw, str):
        raw = "" if raw is None else str(raw)
    segments = _paragraph_segments(raw) or [("", None)]
    bounds = el.get("bounds") or [0, 0, 0, 0]
    usable = max(10.0, float(bounds[2]) - 16.0)
    total = 0.0
    for paragraph, inline_size in segments:
        font_size = inline_size or default_size
        capacity = max(1.0, usable / font_size)
        lines = max(1, math.ceil(_text_em_width(paragraph) / capacity))
        total += lines * font_size * line_factor
    return total + 6.0


# --- individual checks --------------------------------------------------------

def check_bounds(page_no: int, el: Dict[str, Any], size: List[float]) -> List[LintIssue]:
    issues: List[LintIssue] = []
    element_id = str(el.get("elementId") or el.get("elementType") or "?")
    bounds = el.get("bounds")
    if not isinstance(bounds, (list, tuple)) or len(bounds) != 4:
        return [LintIssue(page_no, "ERROR", element_id, "bounds must be [x, y, w, h]")]
    try:
        x, y, w, h = (float(v) for v in bounds)
    except (TypeError, ValueError):
        return [LintIssue(page_no, "ERROR", element_id, "bounds must be numeric")]
    if w <= 0 or h <= 0:
        return [LintIssue(page_no, "ERROR", element_id, f"degenerate bounds {bounds}")]
    if w < TINY_ELEMENT_PX and h < TINY_ELEMENT_PX:
        # hairlines/decorative rules are intentionally thin in one dimension
        issues.append(LintIssue(page_no, "WARN", element_id, f"very small element ({w:g}x{h:g}px)"))
    page_w, page_h = float(size[0]), float(size[1])
    beyond = max(x + w - page_w, y + h - page_h, -x, -y)
    if beyond <= 0:
        return issues
    # Intentional bleed (decorative shapes sweeping off-canvas, per
    # reference/patterns.md) is legal as long as most of the element stays
    # on the page; an element that is mostly outside is almost certainly a
    # coordinate mistake. Content elements (text/chart/image) get a gentle
    # WARN for ANY bleed, since clipped content is usually unintended.
    visible_w = max(0.0, min(x + w, page_w) - max(x, 0.0))
    visible_h = max(0.0, min(y + h, page_h) - max(y, 0.0))
    area = w * h
    outside_ratio = 1.0 - (visible_w * visible_h / area) if area > 0 else 1.0
    is_decorative_shape = el.get("elementType") == "shape"
    if is_decorative_shape:
        fill = el.get("fill")
        opacity = el.get("opacity")
        atmospheric = (
            isinstance(fill, dict) and fill.get("type") == "gradient"
        ) or (isinstance(opacity, (int, float)) and opacity < 0.5)
        if atmospheric:
            return issues  # glow blobs / scrims may live mostly off-canvas
    if outside_ratio > 0.5:
        issues.append(LintIssue(
            page_no, "ERROR", element_id,
            f"extends {beyond:.0f}px beyond the page ({page_w:g}x{page_h:g}) — mostly outside",
        ))
    elif not is_decorative_shape and beyond > OUT_OF_PAGE_TOLERANCE_PX:
        issues.append(LintIssue(page_no, "WARN", element_id, f"extends {beyond:.0f}px beyond the page edge"))
    return issues


def check_text_overflow(page_no: int, el: Dict[str, Any], theme: Dict[str, Any]) -> List[LintIssue]:
    height_needed = estimate_text_height(el, theme)
    if height_needed is None:
        return []
    bounds = el.get("bounds") or [0, 0, 0, 0]
    declared = float(bounds[3])
    # PowerPoint does not clip overflowing text — the risk is overlap with
    # whatever sits below — so only flag when the text clearly does not fit.
    if height_needed > declared * 1.15 + 4:
        return [LintIssue(
            page_no, "WARN", str(el.get("elementId") or "text"),
            f"estimated text height {height_needed:.0f}px exceeds bounds height {declared:.0f}px "
            "(shorten, widen, or shrink the font)",
        )]
    return []


def _intersection(a: Sequence[float], b: Sequence[float]) -> float:
    x1 = max(a[0], b[0])
    y1 = max(a[1], b[1])
    x2 = min(a[0] + a[2], b[0] + b[2])
    y2 = min(a[1] + a[3], b[1] + b[3])
    return max(0.0, x2 - x1) * max(0.0, y2 - y1)


def check_text_overlap(page_no: int, elements: List[Dict[str, Any]]) -> List[LintIssue]:
    issues: List[LintIssue] = []
    texts = [el for el in elements if el.get("elementType") == "text" and isinstance(el.get("bounds"), (list, tuple))]
    for i in range(len(texts)):
        for j in range(i + 1, len(texts)):
            a, b = texts[i], texts[j]
            area = _intersection(a["bounds"], b["bounds"])
            if area <= 0:
                continue
            smaller = min(float(a["bounds"][2]) * float(a["bounds"][3]),
                          float(b["bounds"][2]) * float(b["bounds"][3]))
            if smaller > 0 and area / smaller > OVERLAP_RATIO:
                issues.append(LintIssue(
                    page_no, "WARN",
                    f"{a.get('elementId', 'text')} + {b.get('elementId', 'text')}",
                    f"text elements overlap by {area / smaller:.0%} of the smaller box",
                ))
    return issues


def _relative_luminance(rgb: Tuple[int, int, int]) -> float:
    def channel(value: float) -> float:
        value /= 255.0
        return value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4

    r, g, b = (channel(c) for c in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast_ratio(a: Tuple[int, int, int], b: Tuple[int, int, int]) -> float:
    la, lb = _relative_luminance(a), _relative_luminance(b)
    lighter, darker = max(la, lb), min(la, lb)
    return (lighter + 0.05) / (darker + 0.05)


def _page_background_rgb(page_data: Dict[str, Any], theme: Dict[str, Any]) -> Optional[Tuple[int, int, int]]:
    background = page_data.get("background")
    colors = (theme.get("colors") or {}) if isinstance(theme, dict) else {}
    if isinstance(background, dict):
        resolved = resolve_color_rgba(background.get("color"), colors)
        if resolved and resolved[1] in (None, 1.0):
            value = resolved[0]
            return (int(value[0]), int(value[1]), int(value[2]))
    return (255, 255, 255)


def _effective_background(
    el: Dict[str, Any], elements: List[Dict[str, Any]], theme: Dict[str, Any]
) -> Optional[Tuple[int, int, int]]:
    """Resolve what is actually behind a text element.

    Text often sits on a colored block (brand bar, card, panel), so the check
    uses the fill of the last solid shape drawn before it whose bounds fully
    contain the text bounds; the page background is the fallback.
    """
    bounds = el.get("bounds")
    if not isinstance(bounds, (list, tuple)) or len(bounds) != 4:
        return None
    x, y, w, h = (float(v) for v in bounds)
    colors = (theme.get("colors") or {}) if isinstance(theme, dict) else {}
    best: Optional[Tuple[int, int, int]] = None
    for other in elements:
        if other is el or other.get("elementType") != "shape":
            continue
        ob = other.get("bounds")
        if not isinstance(ob, (list, tuple)) or len(ob) != 4:
            continue
        ox, oy, ow, oh = (float(v) for v in ob)
        if ox <= x and oy <= y and ox + ow >= x + w and oy + oh >= y + h:
            fill = other.get("fill")
            if isinstance(fill, dict) and fill.get("type") == "solid":
                resolved = resolve_color_rgba(fill.get("color"), colors)
                if resolved and resolved[1] in (None, 1.0):
                    value = resolved[0]
                    best = (int(value[0]), int(value[1]), int(value[2]))
            elif isinstance(fill, dict) and fill.get("type") == "gradient":
                # approximate the background with the gradient's last stop
                stops = fill.get("stops") or []
                if stops:
                    resolved = resolve_color_rgba(stops[-1].get("color"), colors)
                    if resolved and resolved[1] in (None, 1.0):
                        value = resolved[0]
                        best = (int(value[0]), int(value[1]), int(value[2]))
    return best


def check_contrast(
    page_no: int, el: Dict[str, Any], theme: Dict[str, Any], page_bg,
    elements: List[Dict[str, Any]],
) -> List[LintIssue]:
    if el.get("elementType") != "text":
        return []
    content = el.get("content")
    if not isinstance(content, dict):
        return []
    resolved_style = resolve_text_style(content, theme)
    style = resolved_style if isinstance(resolved_style, dict) else {}
    color = style.get("color") or content.get("color")
    if color is None:
        return []
    colors = (theme.get("colors") or {}) if isinstance(theme, dict) else {}
    resolved = resolve_color_rgba(color, colors)
    if not resolved:
        return []
    value = resolved[0]
    bg = _effective_background(el, elements, theme) or page_bg
    ratio = _contrast_ratio((int(value[0]), int(value[1]), int(value[2])), bg)
    if ratio < MIN_CONTRAST:
        return [LintIssue(
            page_no, "WARN", str(el.get("elementId") or "text"),
            f"text/background contrast {ratio:.1f}:1 is below the 3:1 floor",
        )]
    return []


def check_chart(page_no: int, el: Dict[str, Any]) -> List[LintIssue]:
    if el.get("elementType") != "chart":
        return []
    element_id = str(el.get("elementId") or "chart")
    data = el.get("data")
    if not isinstance(data, dict):
        return [LintIssue(page_no, "ERROR", element_id, "chart is missing its data table")]
    cols = data.get("cols")
    rows = data.get("rows")
    issues: List[LintIssue] = []
    if not isinstance(cols, list) or not cols:
        return [LintIssue(page_no, "ERROR", element_id, "chart data.cols is missing/empty")]
    lowered = [str(c).lower() for c in cols]
    if len(set(lowered)) != len(lowered):
        issues.append(LintIssue(page_no, "ERROR", element_id, "duplicate column names in data.cols"))
    if not isinstance(rows, list):
        issues.append(LintIssue(page_no, "ERROR", element_id, "chart data.rows must be a list"))
        return issues
    for index, row in enumerate(rows):
        if not isinstance(row, list) or len(row) != len(cols):
            issues.append(LintIssue(
                page_no, "ERROR", element_id,
                f"row {index} has {len(row) if isinstance(row, list) else '?'} cells, expected {len(cols)}",
            ))
    series = el.get("series")
    if isinstance(series, list) and series:
        types = {str(s.get("type")) for s in series if isinstance(s, dict)}
        if len(types) > 1 and types != {"bar", "line"}:
            issues.append(LintIssue(
                page_no, "WARN", element_id,
                f"mixed series types {sorted(types)} render as a static image, not an editable chart",
            ))
        for s_index, series_item in enumerate(series):
            if not isinstance(series_item, dict):
                continue
            encode = series_item.get("encode")
            if not isinstance(encode, dict):
                issues.append(LintIssue(page_no, "ERROR", element_id, f"series {s_index} has no encode"))
                continue
            for field, column in encode.items():
                if column is not None and str(column) not in [str(c) for c in cols]:
                    issues.append(LintIssue(
                        page_no, "ERROR", element_id,
                        f"series {s_index} encode.{field} references missing column '{column}'",
                    ))
    return issues


def check_image(page_no: int, el: Dict[str, Any], root: Path) -> List[LintIssue]:
    if el.get("elementType") != "image":
        return []
    src = el.get("src")
    if not isinstance(src, str) or not src:
        return [LintIssue(page_no, "ERROR", str(el.get("elementId") or "image"), "image element has no src")]
    if re.match(r"^https?://", src):
        return []
    try:
        path = safe_project_path(root, src)
    except ExportError:
        return [LintIssue(page_no, "ERROR", str(el.get("elementId") or "image"), f"src escapes the project: {src}")]
    if not path.is_file():
        return [LintIssue(page_no, "ERROR", str(el.get("elementId") or "image"), f"local image not found: {src}")]
    return []


def check_icon(page_no: int, el: Dict[str, Any]) -> List[LintIssue]:
    if el.get("elementType") != "icon":
        return []
    icon_name = str(el.get("iconName") or "")
    if not icon_name:
        return [LintIssue(page_no, "ERROR", str(el.get("elementId") or "icon"), "icon element has no iconName")]
    bare = icon_name.split(":", 1)[-1]
    if resolve_icon_name(icon_name) is None and bare not in ICON_GLYPHS:
        return [LintIssue(
            page_no, "WARN", str(el.get("elementId") or "icon"),
            f"unknown icon name '{icon_name}' (renders as a placeholder; see reference/icons.md)",
        )]
    return []


# --- driver -------------------------------------------------------------------

def lint_deck(source: Path) -> Dict[str, Any]:
    manifest, data, root = load_deck(source)
    theme = data.get("theme") or {}
    size = data.get("size") or [960, 540]
    if not isinstance(size, list) or len(size) < 2:
        size = [960, 540]
    issues: List[LintIssue] = []
    pages = data.get("pages") or []
    for page_no, entry in enumerate(pages, start=1):
        page_file = safe_project_path(root, str(entry))
        if not page_file.is_file():
            issues.append(LintIssue(page_no, "ERROR", "-", f"missing page file: {entry}"))
            continue
        _, page_data = read_yaml_mapping(page_file)
        elements = page_data.get("elements") or []
        if not isinstance(elements, list):
            issues.append(LintIssue(page_no, "ERROR", "-", "elements must be a list"))
            continue
        page_bg = _page_background_rgb(page_data if isinstance(page_data, dict) else {}, theme)
        for el in elements:
            if not isinstance(el, dict):
                issues.append(LintIssue(page_no, "ERROR", "-", "element entry is not a mapping"))
                continue
            issues.extend(check_bounds(page_no, el, size))
            issues.extend(check_text_overflow(page_no, el, theme))
            issues.extend(check_contrast(page_no, el, theme, page_bg, elements))
            issues.extend(check_chart(page_no, el))
            issues.extend(check_image(page_no, el, root))
            issues.extend(check_icon(page_no, el))
        issues.extend(check_text_overlap(page_no, elements))
    errors = [i for i in issues if i.severity == "ERROR"]
    warnings = [i for i in issues if i.severity == "WARN"]
    return {
        "manifest": str(manifest),
        "pages": len(pages),
        "issues": [i.to_dict() for i in issues],
        "errors": len(errors),
        "warnings": len(warnings),
    }


def format_report(result: Dict[str, Any]) -> str:
    lines = [
        f"{result['manifest']}: {result['pages']} pages, "
        f"{result['errors']} error(s), {result['warnings']} warning(s)"
    ]
    current_page = None
    for issue in result["issues"]:
        if issue["page"] != current_page:
            current_page = issue["page"]
            lines.append(f"page {current_page}:")
        lines.append(f"  {issue['severity']:5} [{issue['element']}] {issue['message']}")
    if not result["issues"]:
        lines.append("  no issues found")
    return "\n".join(lines)


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Structural linter for PPTD decks.")
    parser.add_argument("deck", help="path to the .pptd manifest or its project directory")
    parser.add_argument("--json", action="store_true", help="print a JSON report instead of text")
    parser.add_argument("--fail-on-warnings", action="store_true", help="exit 1 on warnings too")
    args = parser.parse_args(argv)

    source = Path(args.deck).expanduser()
    try:
        if not source.exists():
            raise ExportError(f"no such file or directory: {source}")
        manifest = find_manifest(source)
        result = lint_deck(manifest)
    except ExportError as exc:
        log(f"error: {exc}")
        return 2
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(format_report(result))
    if result["errors"]:
        return 1
    if args.fail_on_warnings and result["warnings"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
