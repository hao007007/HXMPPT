#!/usr/bin/env python3
"""Local PPTD -> PPTX converter (no dependency on Kimi's public editor).

The previous implementation drove Kimi's public slide editor (kimi.com/neo-ppt)
through agent-browser and invoked its browser-side OOXML writer to download a
PPTX. That reverse-engineered path was shut down by Moonshot AI, so this script
now renders the PPTD project to OOXML locally with python-pptx + PyYAML.

Supported elements: text (rich text), shape (built-in presets + custom path),
line, image (fit / crop / cropShape), icon (glyph fallback), table (merge +
styles). Charts render natively for bar/line/area/scatter/bubble/pie/radar and
as images for the exotic types. Element animations are not exported and are
reported with a warning.
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import math
import mimetypes
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import uuid
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

SKILL_DIR = Path(__file__).resolve().parent.parent
PPTX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
)
# Base-namespace slide transitions (ST_Transition* children of p:transition).
# `none` is handled separately (removes the transition element). Defaults are
# chosen to look intentional: pushes/slides enter from the left, wipes go
# left-to-right, splits open outward.
TRANSITIONS: Dict[str, str] = {
    "fade": '<p:transition spd="fast" advClick="1"><p:fade/></p:transition>',
    "blinds": '<p:transition spd="fast" advClick="1"><p:blinds dir="horz"/></p:transition>',
    "checker": '<p:transition spd="fast" advClick="1"><p:checker dir="horz"/></p:transition>',
    "circle": '<p:transition spd="fast" advClick="1"><p:circle/></p:transition>',
    "comb": '<p:transition spd="fast" advClick="1"><p:comb dir="horz"/></p:transition>',
    "cover": '<p:transition spd="fast" advClick="1"><p:cover dir="l"/></p:transition>',
    "cut": '<p:transition spd="fast" advClick="1"><p:cut/></p:transition>',
    "diamond": '<p:transition spd="fast" advClick="1"><p:diamond/></p:transition>',
    "dissolve": '<p:transition spd="fast" advClick="1"><p:dissolve/></p:transition>',
    "newsflash": '<p:transition spd="fast" advClick="1"><p:newsflash/></p:transition>',
    "plus": '<p:transition spd="fast" advClick="1"><p:plus/></p:transition>',
    "pull": '<p:transition spd="fast" advClick="1"><p:pull dir="l"/></p:transition>',
    "push": '<p:transition spd="fast" advClick="1"><p:push dir="l"/></p:transition>',
    "random-bar": '<p:transition spd="fast" advClick="1"><p:randomBar dir="horz"/></p:transition>',
    "split": '<p:transition spd="fast" advClick="1"><p:split orient="horz" dir="out"/></p:transition>',
    "strips": '<p:transition spd="fast" advClick="1"><p:strips dir="ld"/></p:transition>',
    "wedge": '<p:transition spd="fast" advClick="1"><p:wedge/></p:transition>',
    "wheel": '<p:transition spd="fast" advClick="1"><p:wheel spokes="4"/></p:transition>',
    "wipe": '<p:transition spd="fast" advClick="1"><p:wipe dir="r"/></p:transition>',
    "zoom": '<p:transition spd="fast" advClick="1"><p:zoom dir="in"/></p:transition>',
}
FADE_TRANSITION_XML = TRANSITIONS["fade"]

# transition name -> expected p:transition child local tag (for validation)
_TRANSITION_TAG = {
    "fade": "fade", "blinds": "blinds", "checker": "checker", "circle": "circle",
    "comb": "comb", "cover": "cover", "cut": "cut", "diamond": "diamond",
    "dissolve": "dissolve", "newsflash": "newsflash", "plus": "plus", "pull": "pull",
    "push": "push", "random-bar": "randomBar", "split": "split", "strips": "strips",
    "wedge": "wedge", "wheel": "wheel", "wipe": "wipe", "zoom": "zoom",
}


class ExportError(RuntimeError):
    pass


def log(message: str) -> None:
    print(f"[HXMPPT] {message}", file=sys.stderr, flush=True)


def run_command(command: Sequence[str], *, timeout: int = 600) -> subprocess.CompletedProcess[str]:
    handle, sink_path = tempfile.mkstemp(prefix="HXMPPT-", suffix=".log")
    os.close(handle)
    sink = Path(sink_path)
    output = ""
    try:
        with sink.open("w", encoding="utf-8", errors="replace") as out:
            returncode = subprocess.call(
                list(command), stdout=out, stderr=subprocess.STDOUT, timeout=timeout
            )
        output = sink.read_text(encoding="utf-8", errors="replace")
    finally:
        try:
            sink.unlink(missing_ok=True)
        except OSError:
            pass
    return subprocess.CompletedProcess(list(command), returncode, output, None)


_TRUTHY_ENV = {"1", "true", "yes", "on"}


def _in_virtual_env() -> bool:
    if os.environ.get("VIRTUAL_ENV") or os.environ.get("CONDA_PREFIX"):
        return True
    return sys.prefix != getattr(sys, "base_prefix", sys.prefix)


def ensure_package(import_name: str, pip_name: str) -> None:
    """Import ``import_name``, auto-installing ``pip_name`` when missing.

    Installation targets the current virtualenv when one is active and
    ``--user`` otherwise. Set ``HXMPPT_NO_INSTALL=1`` to disable the
    auto-install (an explicit error is raised instead, e.g. for air-gapped or
    CI environments).
    """
    try:
        __import__(import_name)
        return
    except ImportError:
        pass
    if (
        os.environ.get("HXMPPT_NO_INSTALL", "").strip().lower() in _TRUTHY_ENV
        or os.environ.get("OPEN_KIMI_PPT_NO_INSTALL", "").strip().lower() in _TRUTHY_ENV
    ):
        raise ExportError(
            f"{pip_name} is required but not installed and "
            f"HXMPPT_NO_INSTALL is set; install it manually with "
            f"`pip install {pip_name}` or clear that variable to allow auto-install"
        )
    log(f"{pip_name} is required; installing with pip")
    command = [sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "-q"]
    if not _in_virtual_env():
        command.append("--user")
    command.append(pip_name)
    process = run_command(command, timeout=1200)
    if process.returncode != 0:
        tail = process.stdout[-2000:]
        hint = ""
        if "externally-managed-environment" in tail:
            hint = (
                "\nThis Python is externally managed (PEP 668). Options: "
                "create a venv (`python3 -m venv .venv && source .venv/bin/activate`), "
                "or install manually with your package manager."
            )
        raise ExportError(
            f"failed to install {pip_name} with pip:\n{tail}{hint}"
            f"\nInstall it manually, or set HXMPPT_NO_INSTALL=1 to skip auto-install."
        )
    try:
        __import__(import_name)
    except ImportError as exc:
        raise ExportError(
            f"{pip_name} installed but still not importable: {exc}"
        ) from exc


def ensure_deps() -> None:
    ensure_package("yaml", "pyyaml")
    ensure_package("pptx", "python-pptx")
    ensure_package("PIL", "pillow")


ensure_deps()

import yaml  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.dml import MSO_FILL_TYPE, MSO_LINE_DASH_STYLE  # noqa: E402
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE as MSO_SHAPE  # noqa: E402
from pptx.enum.shapes import MSO_CONNECTOR  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Emu, Pt  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from PIL import Image as PILImage  # noqa: E402

try:  # the bundled vector catalog ships next to this script
    from icon_catalog import ICONS, ICON_ALIASES  # noqa: E402
except ImportError:  # degrade to Unicode glyphs when the catalog is missing
    ICONS = {}
    ICON_ALIASES = {}

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


# ---------------------------------------------------------------------------
# Project loading
# ---------------------------------------------------------------------------

def find_manifest(source: Path) -> Path:
    source = source.expanduser().resolve()
    if source.is_file():
        if source.suffix.lower() != ".pptd":
            raise ExportError(f"input must be a .pptd file or project directory: {source}")
        return source
    if not source.is_dir():
        raise ExportError(f"input does not exist: {source}")
    manifests = sorted(source.rglob("*.pptd"))
    if not manifests:
        raise ExportError(f"no .pptd manifest found under: {source}")
    if len(manifests) > 1:
        choices = "\n  ".join(str(path) for path in manifests[:20])
        raise ExportError(
            "multiple .pptd manifests found; pass one manifest explicitly:\n  " + choices
        )
    return manifests[0]


def read_yaml_mapping(path: Path) -> Tuple[str, Dict[str, Any]]:
    text = path.read_text(encoding="utf-8")
    try:
        value = yaml.safe_load(text)
    except yaml.YAMLError as exc:
        raise ExportError(f"invalid YAML in {path}: {exc}") from exc
    if not isinstance(value, dict):
        raise ExportError(f"expected a YAML mapping in {path}")
    return text, value


def safe_project_path(root: Path, relative: str) -> Path:
    if not isinstance(relative, str) or not relative.strip():
        raise ExportError("resource path must be a non-empty string")
    # Resolve BOTH sides: on macOS /var is a symlink to /private/var, and an
    # unresolved root would make every legitimate path look like an escape.
    root = root.resolve()
    candidate = (root / relative).resolve()
    try:
        candidate.relative_to(root)
    except ValueError as exc:
        raise ExportError(f"project path escapes the PPTD directory: {relative}") from exc
    return candidate


def load_deck(source: Path) -> Tuple[Path, Dict[str, Any], Path]:
    manifest = find_manifest(source)
    _text, data = read_yaml_mapping(manifest)
    if data.get("version") != "v2":
        raise ExportError("local PPTX export currently requires PPTD version: v2")
    if not isinstance(data.get("pages"), list) or not data["pages"]:
        raise ExportError("PPTD manifest must contain a non-empty pages list")
    return manifest, data, manifest.parent


# ---------------------------------------------------------------------------
# Color and theme resolution
# ---------------------------------------------------------------------------

def resolve_color_rgba(
    value: Any, theme_colors: Dict[str, Any]
) -> Optional[Tuple[RGBColor, Optional[float]]]:
    """Resolve a PPTD color value to ``(RGBColor, alpha)``.

    Supports ``#RRGGBB`` and ``#RRGGBBAA`` hex forms plus chained ``$theme``
    references. ``alpha`` is ``None`` when the value carries no alpha channel;
    otherwise it is a float in ``[0, 1]``. Returns ``None`` when the value is
    not a resolvable color string (including 3/7/9+ digit hex, which the spec
    does not define — they fall back to the caller's default color).
    """
    if not isinstance(value, str):
        return None
    text = value.strip()
    seen = set()
    while text.startswith("$"):
        key = text[1:]
        if key in seen or key not in theme_colors:
            return None
        seen.add(key)
        ref = theme_colors[key]
        if not isinstance(ref, str):
            return None
        text = ref.strip()
    text = text.lstrip("#")
    if re.fullmatch(r"[0-9a-fA-F]{6}", text):
        return RGBColor.from_string(text.upper()), None
    if re.fullmatch(r"[0-9a-fA-F]{8}", text):
        return RGBColor.from_string(text[:6].upper()), int(text[6:8], 16) / 255.0
    return None


def resolve_color(value: Any, theme_colors: Dict[str, Any]) -> Optional[RGBColor]:
    result = resolve_color_rgba(value, theme_colors)
    return result[0] if result else None


def _apply_color_alpha(color_format: Any, alpha: Optional[float]) -> None:
    """Apply a ``[0, 1]`` alpha to a python-pptx ``ColorFormat``.

    Writes ``<a:alpha>`` as the first child of the ``srgbClr`` element so the
    8-digit-hex transparency in PPTD survives the export instead of being
    silently dropped. No-op when ``alpha`` is ``None`` or fully opaque.
    """
    if alpha is None or alpha >= 1.0:
        return
    try:
        from lxml import etree

        srgb = getattr(color_format, "_color", None)
        # python-pptx >= 1.0 wraps the color element in a `_Color` object;
        # unwrap to the underlying `<a:srgbClr>` lxml element when needed.
        if srgb is not None and hasattr(srgb, "_xClr"):
            srgb = srgb._xClr
        if srgb is None:
            log("warning: could not apply color alpha (no srgbClr element)")
            return
        for existing in srgb.findall(qn("a:alpha")):
            srgb.remove(existing)
        alpha_el = etree.SubElement(srgb, qn("a:alpha"))
        alpha_el.set("val", str(int(round(max(0.0, min(1.0, alpha)) * 100000))))
        srgb.remove(alpha_el)
        srgb.insert(0, alpha_el)
    except Exception:
        pass


def _dim_color_format(color_format: Any, factor: float) -> None:
    """Multiply the existing alpha of a ColorFormat by ``factor`` (element
    opacity support for shapes/lines)."""
    try:
        current = 1.0
        srgb = getattr(color_format, "_color", None)
        if srgb is not None and hasattr(srgb, "_xClr"):
            alpha_el = srgb._xClr.find(qn("a:alpha"))
            if alpha_el is not None:
                current = int(alpha_el.get("val", 100000)) / 100000.0
        _apply_color_alpha(color_format, current * factor)
    except Exception:
        pass


def _apply_element_opacity(shape: Any, opacity: Any) -> None:
    """Apply element-level opacity to a shape/line (fill + outline colors)."""
    if not isinstance(opacity, (int, float)) or opacity >= 1.0 or opacity < 0:
        return
    try:
        fill = shape.fill
        if fill.type == MSO_FILL_TYPE.SOLID:
            _dim_color_format(fill.fore_color, float(opacity))
        elif fill.type == MSO_FILL_TYPE.GRADIENT:
            for stop in fill.gradient_stops:
                _dim_color_format(stop.color, float(opacity))
    except Exception:
        pass
    try:
        _dim_color_format(shape.line.color, float(opacity))
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Font policy: Microsoft YaHei is the ONLY font this skill ships by design.
# Every text run, table cell, chart label, icon glyph and native-chart font
# renders in 微软雅黑 regardless of what any PPTD file, theme, or design
# system requests (see reference/fonts.md). The `font_name()` helper below
# is the single enforcement point.
# ---------------------------------------------------------------------------

LOCKED_FONT = "微软雅黑"

DEFAULT_TEXT_STYLE: Dict[str, Any] = {
    "color": "#000000",
    "fontSize": 18,
    "fontFamily": LOCKED_FONT,
    "bold": False,
    "italic": False,
    "lineHeight": 1.0,
}

TEXT_STYLE_KEYS = (
    "color",
    "fontSize",
    "fontFamily",
    "bold",
    "italic",
    "backgroundColor",
    "lineHeight",
    "lineHeightPx",
    "letterSpacing",
    "marginTop",
    "gradient",
    "shadow",
    "glow",
    "softEdge",
    "outline",
)


def resolve_text_style(content: Dict[str, Any], theme: Dict[str, Any]) -> Dict[str, Any]:
    style = dict(DEFAULT_TEXT_STYLE)
    text_styles = theme.get("textStyles") or {}
    ref = content.get("style")
    if isinstance(ref, str) and ref.startswith("$"):
        ref_style = text_styles.get(ref[1:]) or {}
        for key in TEXT_STYLE_KEYS:
            if key in ref_style and ref_style[key] is not None:
                style[key] = ref_style[key]
    for key in TEXT_STYLE_KEYS:
        if key in content and content[key] is not None:
            style[key] = content[key]
    return style


def font_name(font: Any) -> str:
    """Return the single locked font (微软雅黑) for any input.

    The skill mandates Microsoft YaHei as the only font (reference/fonts.md);
    this function is the enforcement point, so font selections in PPTD files
    or design systems cannot leak through.
    """
    return LOCKED_FONT


# ---------------------------------------------------------------------------
# Shape name mapping
# ---------------------------------------------------------------------------

SHAPE_NAME_OVERRIDES: Dict[str, str] = {
    "rect": "RECTANGLE",
    "roundRect": "ROUNDED_RECTANGLE",
    "rtTriangle": "RIGHT_TRIANGLE",
    "triangle": "ISOSCELES_TRIANGLE",
    "ellipse": "OVAL",
    "nonIsoscelesTrapezoid": "NON_ISOSCELES_TRAPEZOID",
    "pentagon": "REGULAR_PENTAGON",
    "noSmoking": "NO_SYMBOL",
    "teardrop": "TEAR",
    "diagStripe": "DIAGONAL_STRIPE",
    "lineInv": "LINE_INVERSE",
    "wedgeRectCallout": "RECTANGULAR_CALLOUT",
    "wedgeRoundRectCallout": "ROUNDED_RECTANGULAR_CALLOUT",
    "wedgeEllipseCallout": "OVAL_CALLOUT",
    "homePlate": "PENTAGON",  # OOXML prst 'homePlate' is PENTAGON in the enum
    "bracePair": "DOUBLE_BRACE",
    "gear6": "GEAR_6",
    "star4": "STAR_4_POINT",
    "star5": "STAR_5_POINT",
    "star6": "STAR_6_POINT",
    "star7": "STAR_7_POINT",
    "star8": "STAR_8_POINT",
    "star10": "STAR_10_POINT",
    "star12": "STAR_12_POINT",
    "star16": "STAR_16_POINT",
    "star24": "STAR_24_POINT",
    "star32": "STAR_32_POINT",
    "pieWedge": "PIE_WEDGE",
    "uturnArrow": "U_TURN_ARROW",
    "horizontalScroll": "HORIZONTAL_SCROLL",
    "verticalScroll": "VERTICAL_SCROLL",
}

# flowChartX / actionButtonX / mathX -> FLOWCHART_/ACTION_BUTTON_/MATH_ members.
_SPECIAL_PREFIXES = {
    "flowChart": "FLOWCHART",
    "actionButton": "ACTION_BUTTON",
    "math": "MATH",
}


def _camel_to_snake(name: str) -> str:
    out = re.sub(r"(?<=[a-z0-9])(?=[A-Z])", "_", name)
    out = re.sub(r"(?<=[A-Z])(?=[A-Z][a-z])", "_", out)
    return out.upper()


def shape_enum(name: str) -> Optional[Any]:
    if name in SHAPE_NAME_OVERRIDES:
        return getattr(MSO_SHAPE, SHAPE_NAME_OVERRIDES[name], None)
    snake = _camel_to_snake(name)
    candidates = [snake]
    for prefix, replacement in _SPECIAL_PREFIXES.items():
        if name.startswith(prefix):
            suffix = name[len(prefix):]
            enum_suffix = "_" + _camel_to_snake(suffix) if suffix else ""
            candidates.append(replacement + enum_suffix)
    for candidate in candidates:
        enum_value = getattr(MSO_SHAPE, candidate, None)
        if enum_value is not None:
            return enum_value
    return None


# ---------------------------------------------------------------------------
# Fill / line / transform helpers
# ---------------------------------------------------------------------------

def _find_xfrm(element: Any) -> Any:
    xfrm = element.find(f"{{{A_NS}}}xfrm")
    if xfrm is None:
        sp_pr = element.find(f"{{{A_NS}}}spPr")
        if sp_pr is not None:
            xfrm = sp_pr.find(f"{{{A_NS}}}xfrm")
    return xfrm


def _set_transform(
    shape: Any,
    bounds: List[float],
    rotation: float = 0.0,
    flip: Optional[List[bool]] = None,
) -> None:
    shape.left = Pt(bounds[0])
    shape.top = Pt(bounds[1])
    shape.width = Pt(bounds[2])
    shape.height = Pt(bounds[3])
    if rotation:
        shape.rotation = rotation
    if flip:
        try:
            from lxml import etree

            xfrm = _find_xfrm(shape._element)
            if xfrm is not None:
                if flip[0]:
                    xfrm.set("flipH", "1")
                if len(flip) > 1 and flip[1]:
                    xfrm.set("flipV", "1")
        except Exception:
            pass


def apply_solid_fill(
    shape: Any, color: RGBColor, alpha: Optional[float] = None
) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    _apply_color_alpha(shape.fill.fore_color, alpha)


def _write_gradient_xml(
    grad: Any,
    stops: List[Tuple[float, Any, Optional[float]]],
    gradient_type: str,
    angle: float,
) -> None:
    """Write gsLst color stops + direction element (a:lin or circular a:path).

    ``stops`` are (position 0..1, RGBColor, alpha) tuples; positions are
    written as 1000ths of a percent per DrawingML. python-pptx only creates a
    2-stop linear gradient, so extra stops and the radial path element are
    grafted on with raw XML following the same pattern as apply_shadow.
    """
    from lxml import etree

    gs_lst = grad.find(qn("a:gsLst"))
    if gs_lst is None:
        gs_lst = etree.SubElement(grad, qn("a:gsLst"))
    for gs in list(gs_lst):
        gs_lst.remove(gs)
    for position, color, alpha in stops:
        gs = etree.SubElement(gs_lst, qn("a:gs"))
        gs.set("pos", str(int(round(position * 100000))))
        srgb = etree.SubElement(gs, qn("a:srgbClr"))
        srgb.set("val", "%02X%02X%02X" % (int(color[0]), int(color[1]), int(color[2])))
        if alpha is not None:
            alpha_el = etree.SubElement(srgb, qn("a:alpha"))
            alpha_el.set("val", str(int(round(alpha * 100000))))
    for tag in ("a:lin", "a:path"):
        for existing in grad.findall(qn(tag)):
            grad.remove(existing)
    if gradient_type == "radial":
        path = etree.SubElement(grad, qn("a:path"))
        path.set("path", "circle")
        fill_rect = etree.SubElement(path, qn("a:fillRect"))
        for side in ("l", "t", "r", "b"):
            fill_rect.set(side, "50000")
    else:
        lin = etree.SubElement(grad, qn("a:lin"))
        lin.set("ang", str(int(round((angle % 360) * 60000))))
        lin.set("scaled", "1")


def apply_fill(shape: Any, fill: Optional[Dict[str, Any]], theme: Dict[str, Any]) -> None:
    if not isinstance(fill, dict):
        # pptd semantics: no fill = transparent. Write explicit <a:noFill/> so the
        # shape's <p:style> theme reference (accent1 blue) cannot bleed through.
        try:
            shape.fill.background()
        except Exception:
            pass
        return
    colors = theme.get("colors") or {}
    kind = fill.get("type")
    if kind == "solid":
        resolved = resolve_color_rgba(fill.get("color"), colors)
        color = resolved[0] if resolved else RGBColor(0, 0, 0)
        apply_solid_fill(shape, color, resolved[1] if resolved else None)
    elif kind == "gradient":
        stops = fill.get("stops") or []
        if not stops:
            apply_solid_fill(shape, RGBColor(0, 0, 0))
            return
        resolved_stops: List[Tuple[float, Any, Optional[float]]] = []
        for index, stop in enumerate(stops):
            resolved = resolve_color_rgba(stop.get("color"), colors)
            color = resolved[0] if resolved else RGBColor(0, 0, 0)
            alpha = resolved[1] if resolved else None
            position = stop.get("position")
            if not isinstance(position, (int, float)):
                position = index / max(1, len(stops) - 1)
            resolved_stops.append((max(0.0, min(1.0, float(position))), color, alpha))
        if len(resolved_stops) == 1:
            resolved_stops.append((1.0, resolved_stops[0][1], resolved_stops[0][2]))
        try:
            shape.fill.gradient()
            grad = shape._element.spPr.find(qn("a:gradFill"))
            if grad is None:
                raise RuntimeError("gradFill element not created")
            _write_gradient_xml(
                grad, resolved_stops, fill.get("gradientType", "linear"),
                float(fill.get("angle", 0)),
            )
        except Exception as exc:
            log(f"warning: gradient fill approximated as solid ({exc})")
            apply_solid_fill(shape, resolved_stops[0][1], resolved_stops[0][2])
    elif kind == "image":
        log("warning: image fill on a shape is not rendered locally; use an image element")


def apply_line(
    shape: Any, border: Optional[Dict[str, Any]], theme: Dict[str, Any]
) -> None:
    if not isinstance(border, dict):
        shape.line.fill.background()
        return
    colors = theme.get("colors") or {}
    resolved = resolve_color_rgba(border.get("color"), colors)
    color = resolved[0] if resolved else RGBColor(0, 0, 0)
    shape.line.color.rgb = color
    _apply_color_alpha(shape.line.color, resolved[1] if resolved else None)
    shape.line.width = Pt(float(border.get("width", 1)))
    style = border.get("style", "solid")
    if style == "dash":
        shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    elif style == "dot":
        shape.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT


def apply_shadow(shape: Any, shadow: Any, theme: Dict[str, Any]) -> None:
    """Backward-compatible wrapper: shadow-only effects."""
    if not isinstance(shadow, dict):
        return
    apply_effects(shape, {"shadow": shadow}, theme)


def _write_glow(glow_el: Any, resolved: Any, glow: Dict[str, Any]) -> None:
    from lxml import etree

    color = resolved[0] if resolved else RGBColor(0, 0, 0)
    glow_el.set("rad", str(int(float(glow.get("radius", 8) or 8) * 12700)))
    srgb = etree.SubElement(glow_el, qn("a:srgbClr"))
    srgb.set("val", str(color))
    if resolved and resolved[1] is not None:
        alpha_el = etree.SubElement(srgb, qn("a:alpha"))
        alpha_el.set("val", str(int(round(max(0.0, min(1.0, resolved[1])) * 100000))))


def _write_outer_shdw(outer: Any, resolved: Any, shadow: Dict[str, Any]) -> None:
    from lxml import etree

    color = resolved[0] if resolved else RGBColor(0, 0, 0)
    blur = float(shadow.get("blur", 0) or 0)
    offset = shadow.get("offset")
    dx, dy = 0.0, 0.0
    if isinstance(offset, (list, tuple)) and offset:
        dx = float(offset[0] or 0)
        if len(offset) > 1:
            dy = float(offset[1] or 0)
    dist = math.hypot(dx, dy)
    direction = int(math.degrees(math.atan2(dy, dx)) * 60000) if dist else 0
    outer.set("blurRad", str(int(blur * 12700)))
    outer.set("dist", str(int(dist * 12700)))
    outer.set("dir", str(direction))
    outer.set("rotWithShape", "0")
    srgb = etree.SubElement(outer, qn("a:srgbClr"))
    srgb.set("val", str(color))
    if resolved and resolved[1] is not None:
        alpha_el = etree.SubElement(srgb, qn("a:alpha"))
        alpha_el.set("val", str(int(round(max(0.0, min(1.0, resolved[1])) * 100000))))


def apply_effects(shape: Any, el: Dict[str, Any], theme: Dict[str, Any]) -> None:
    """Apply PPTD element effects (shadow / glow / softEdge) as one effectLst.

    Children are written in CT_EffectList schema order — glow before
    outerShdw before softEdge — and the effectLst is appended at the end of
    spPr, i.e. after any a:ln element, where the shape-properties sequence
    requires it (the old placement before a:ln violated the schema).
    """
    shadow = el.get("shadow")
    glow = el.get("glow")
    soft = el.get("softEdge")
    reflection = el.get("reflection")
    if not any(
        isinstance(v, dict)
        for v in (shadow, glow, soft, reflection)
    ):
        return
    try:
        shape.shadow.inherit = False
        from lxml import etree

        colors = theme.get("colors") or {}
        sp_pr = shape._element.spPr
        effect_lst = sp_pr.find(qn("a:effectLst"))
        if effect_lst is None:
            effect_lst = etree.SubElement(sp_pr, qn("a:effectLst"))
        for existing in list(effect_lst):
            effect_lst.remove(existing)

        if isinstance(glow, dict):
            resolved = resolve_color_rgba(glow.get("color"), colors)
            glow_el = etree.SubElement(effect_lst, qn("a:glow"))
            _write_glow(glow_el, resolved, glow)
        if isinstance(shadow, dict):
            resolved = resolve_color_rgba(shadow.get("color"), colors)
            outer = etree.SubElement(effect_lst, qn("a:outerShdw"))
            _write_outer_shdw(outer, resolved, shadow)
        if isinstance(reflection, dict):
            # A restrained mirror: ~15% alpha fading out over the top third.
            # strength (0..1) scales the reflection alpha.
            try:
                strength = max(0.0, min(1.0, float(reflection.get("strength", 1))))
            except (TypeError, ValueError):
                strength = 1.0
            alpha = int(round((0.06 + 0.18 * strength) * 100000))
            ref = etree.SubElement(effect_lst, qn("a:reflection"))
            ref.set("blurRad", "0")
            ref.set("stAng", "0")
            ref.set("endAng", "0")
            ref.set("stPos", "0")
            ref.set("endPos", str(int(round(0.20 + 0.15 * strength, 2) * 100000)))
            ref.set("dist", "0")
            ref.set("fadeDir", "5400000")
            ref.set("sy", "-100000")
            ref.set("al", str(alpha))
            ref.set("blPos", "0")
            ref.set("blAl", "0")
        if isinstance(soft, dict):
            soft_el = etree.SubElement(effect_lst, qn("a:softEdge"))
            soft_el.set("rad", str(int(float(soft.get("radius", 8) or 8) * 12700)))
    except Exception as exc:
        log(f"warning: shape effects not applied: {exc}")


# ---------------------------------------------------------------------------
# Rich text parsing and rendering
# ---------------------------------------------------------------------------

def parse_css_style(style_str: Optional[str]) -> Dict[str, str]:
    if not style_str:
        return {}
    result: Dict[str, str] = {}
    for part in style_str.split(";"):
        if ":" not in part:
            continue
        key, _, value = part.partition(":")
        result[key.strip()] = value.strip()
    return result


_INLINE_TAGS = ("span", "strong", "em", "u", "s", "sup", "sub", "a")


class RichTextParser:
    """Tolerant parser for the PPTD rich-text subset -> paragraph/run lists."""

    def __init__(self) -> None:
        self.paragraphs: List[Dict[str, Any]] = []
        self._current: Optional[Dict[str, Any]] = None
        self._list_stack: List[str] = []
        # Stack of the inline-style dicts active at each open inline tag; the
        # entry pushed when a tag opens is the state to restore when it closes.
        self._inline_stack: List[Dict[str, Any]] = []
        # True while between block tags: whitespace-only data there (block
        # scalar newlines) must not become a run.
        self._in_gap = False

    def parse(self, text: str) -> List[Dict[str, Any]]:
        text = text or ""
        self.paragraphs = []
        self._current = None
        self._list_stack = []
        self._inline_stack = []
        self._in_gap = False
        if "<" not in text:
            self._start_paragraph({})
            self._append_run(text)
            self._flush_paragraph()
            return self.paragraphs
        try:
            from html.parser import HTMLParser

            parent = self

            class Parser(HTMLParser):
                def handle_starttag(self, tag, attrs):
                    parent._on_start(tag, dict(attrs))

                def handle_endtag(self, tag):
                    parent._on_end(tag)

                def handle_startendtag(self, tag, attrs):
                    parent._on_start(tag, dict(attrs))
                    parent._on_end(tag)

                def handle_data(self, data):
                    parent._append_run(data)

            parser = Parser()
            parser.feed(text)
            parser.close()
        except Exception:
            self.paragraphs = []
            self._current = None
            self._inline_stack = []
            self._start_paragraph({})
            self._append_run(re.sub(r"<[^>]+>", "", text))
        self._flush_paragraph()
        return self.paragraphs

    def _on_start(self, tag: str, attrs: Dict[str, str]) -> None:
        tag = tag.lower()
        style = parse_css_style(attrs.get("style"))
        if tag == "p":
            self._flush_paragraph()
            self._start_paragraph(self._paragraph_attrs(style))
        elif tag == "li":
            self._flush_paragraph()
            pattrs = self._paragraph_attrs(style)
            entry = self._list_stack[-1] if self._list_stack else None
            pattrs["list"] = entry[0] if entry else None
            if entry and entry[1]:
                pattrs["listStyleType"] = entry[1]
            self._start_paragraph(pattrs)
        elif tag == "ul":
            self._list_stack.append(("ul", style.get("list-style-type")))
        elif tag == "ol":
            self._list_stack.append(("ol", style.get("list-style-type")))
        elif tag == "span":
            inline = {}
            if style.get("color"):
                inline["color"] = style["color"]
            if style.get("font-size"):
                inline["fontSize"] = style["font-size"]
            if style.get("font-family"):
                inline["fontFamily"] = style["font-family"]
            if style.get("font-weight") in ("bold", "700"):
                inline["bold"] = True
            if style.get("background-color"):
                inline["backgroundColor"] = style["background-color"]
            self._start_inline(inline)
        elif tag == "strong":
            self._start_inline({"bold": True})
        elif tag == "em":
            self._start_inline({"italic": True})
        elif tag == "u":
            self._start_inline({"underline": True})
        elif tag == "s":
            self._start_inline({"strike": True})
        elif tag == "sup":
            self._start_inline({"sup": True})
        elif tag == "sub":
            self._start_inline({"sub": True})
        elif tag == "a":
            self._start_inline({"link": attrs.get("href")})
        elif tag == "br":
            self._append_run("\x0b")

    def _on_end(self, tag: str) -> None:
        tag = tag.lower()
        if tag in ("ul", "ol") and self._list_stack:
            self._list_stack.pop()
        elif tag == "p":
            # Close the paragraph at its end tag: unclosed inline styles must
            # not leak past the paragraph boundary.
            self._flush_paragraph()
            self._inline_stack = []
            self._in_gap = True
        elif tag in _INLINE_TAGS and self._inline_stack:
            # Restore the inline style that was active before this tag opened,
            # so formatting stops at the closing tag (e.g. <strong>a</strong>b
            # must not render b in bold).
            if self._current is not None:
                self._current["_active"] = self._inline_stack.pop()
            else:
                self._inline_stack.pop()

    @staticmethod
    def _paragraph_attrs(style: Dict[str, str]) -> Dict[str, Any]:
        attrs: Dict[str, Any] = {}
        if style.get("text-align"):
            attrs["align"] = style["text-align"]
        lh = style.get("line-height")
        if lh:
            attrs["lineHeightPx" if lh.endswith("px") else "lineHeight"] = (
                float(lh[:-2]) if lh.endswith("px") else float(lh)
            )
        for key, target in (
            ("margin-top", "marginTop"),
            ("margin-left", "marginLeft"),
            ("margin-right", "marginRight"),
        ):
            value = style.get(key)
            if value and value.endswith("px"):
                attrs[target] = float(value[:-2])
        return attrs

    def _start_paragraph(self, attrs: Dict[str, Any]) -> None:
        self._flush_paragraph()
        self._inline_stack = []
        self._in_gap = False
        self._current = {"attrs": attrs, "runs": [], "_active": {}}

    def _start_inline(self, props: Dict[str, Any]) -> None:
        self._ensure_current()
        self._in_gap = False
        self._inline_stack.append(dict(self._current["_active"]))
        self._current["_active"].update(props)

    def _ensure_current(self) -> None:
        if self._current is None:
            self._start_paragraph({})

    def _append_run(self, text: str) -> None:
        if text == "":
            return
        if self._in_gap and text.strip() == "":
            return  # whitespace between block tags (block scalar newlines)
        self._in_gap = False
        self._ensure_current()
        active = self._current["_active"]
        run = {
            "text": text,
            "bold": active.get("bold", False),
            "italic": active.get("italic", False),
            "underline": active.get("underline", False),
            "strike": active.get("strike", False),
            "sup": active.get("sup", False),
            "sub": active.get("sub", False),
            "link": active.get("link"),
            "color": active.get("color"),
            "fontSize": active.get("fontSize"),
            "fontFamily": active.get("fontFamily"),
            "backgroundColor": active.get("backgroundColor"),
        }
        self._current["runs"].append(run)

    def _flush_paragraph(self) -> None:
        if self._current is None:
            return
        self._current.pop("_active", None)
        if self._current.get("runs"):
            self.paragraphs.append(self._current)
        self._current = None


def _align_map(horizontal: str) -> Any:
    return {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
        "justify": PP_ALIGN.JUSTIFY,
        "distributed": PP_ALIGN.DISTRIBUTE,
    }.get(horizontal, PP_ALIGN.LEFT)


def _anchor_map(vertical: str) -> Any:
    return {
        "top": MSO_ANCHOR.TOP,
        "middle": MSO_ANCHOR.MIDDLE,
        "bottom": MSO_ANCHOR.BOTTOM,
    }.get(vertical, MSO_ANCHOR.TOP)


def _to_pt(value: Any) -> Any:
    if isinstance(value, str):
        value = value.replace("px", "")
    return Pt(float(value))


_RPR_TAIL_TAGS = (
    "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn",
    "a:uFillTx", "a:uFill", "a:latin", "a:ea", "a:cs", "a:sym",
    "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst",
)


def _insert_before_rpr_tail(rPr: Any, element: Any) -> None:
    """Insert an rPr child before the post-fill tail (effectLst/highlight/latin...)."""
    for tag in _RPR_TAIL_TAGS:
        anchor = rPr.find(qn(tag))
        if anchor is not None:
            anchor.addprevious(element)
            return
    rPr.append(element)


def _apply_run_visual_effects(
    run: Any, props: Dict[str, Any], theme: Dict[str, Any]
) -> None:
    """Text gradient / outline / shadow / glow / softEdge on a run's rPr.

    Child order follows CT_TextCharacterProperties: a:ln first, then the
    fill group (solidFill replaced by gradFill for gradients), then
    effectLst, all before the latin/ea typefaces.
    """
    gradient = props.get("gradient")
    outline = props.get("outline")
    shadow = props.get("shadow")
    glow = props.get("glow")
    soft = props.get("softEdge")
    if not any(isinstance(v, dict) for v in (gradient, outline, shadow, glow, soft)):
        return
    try:
        from lxml import etree

        colors = theme.get("colors") or {}
        rPr = run._r.get_or_add_rPr()

        if isinstance(outline, dict):
            for existing in rPr.findall(qn("a:ln")):
                rPr.remove(existing)
            ln = etree.Element(qn("a:ln"))
            ln.set("w", str(int(float(outline.get("width", 1) or 1) * 12700)))
            resolved = resolve_color_rgba(outline.get("color"), colors)
            color = resolved[0] if resolved else RGBColor(0, 0, 0)
            fill = etree.SubElement(ln, qn("a:solidFill"))
            srgb = etree.SubElement(fill, qn("a:srgbClr"))
            srgb.set("val", str(color))
            if resolved and resolved[1] is not None:
                alpha_el = etree.SubElement(srgb, qn("a:alpha"))
                alpha_el.set(
                    "val", str(int(round(max(0.0, min(1.0, resolved[1])) * 100000)))
                )
            rPr.insert(0, ln)

        if isinstance(gradient, dict):
            stops = gradient.get("stops") or []
            resolved_stops: List[Tuple[float, Any, Optional[float]]] = []
            for index, stop in enumerate(stops):
                resolved = resolve_color_rgba(stop.get("color"), colors)
                color = resolved[0] if resolved else RGBColor(0, 0, 0)
                alpha = resolved[1] if resolved else None
                position = stop.get("position")
                if not isinstance(position, (int, float)):
                    position = index / max(1, len(stops) - 1)
                resolved_stops.append(
                    (max(0.0, min(1.0, float(position))), color, alpha)
                )
            if resolved_stops:
                if len(resolved_stops) == 1:
                    resolved_stops.append(
                        (1.0, resolved_stops[0][1], resolved_stops[0][2])
                    )
                for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:pattFill",
                            "a:blipFill", "a:grpFill"):
                    for existing in rPr.findall(qn(tag)):
                        rPr.remove(existing)
                grad = etree.Element(qn("a:gradFill"))
                _insert_before_rpr_tail(rPr, grad)
                _write_gradient_xml(
                    grad, resolved_stops,
                    gradient.get("gradientType", "linear"),
                    float(gradient.get("angle", 0)),
                )

        if any(isinstance(v, dict) for v in (shadow, glow, soft)):
            for existing in rPr.findall(qn("a:effectLst")):
                rPr.remove(existing)
            effect_lst = etree.Element(qn("a:effectLst"))
            if isinstance(glow, dict):
                resolved = resolve_color_rgba(glow.get("color"), colors)
                glow_el = etree.SubElement(effect_lst, qn("a:glow"))
                _write_glow(glow_el, resolved, glow)
            if isinstance(shadow, dict):
                resolved = resolve_color_rgba(shadow.get("color"), colors)
                outer = etree.SubElement(effect_lst, qn("a:outerShdw"))
                _write_outer_shdw(outer, resolved, shadow)
            if isinstance(soft, dict):
                soft_el = etree.SubElement(effect_lst, qn("a:softEdge"))
                soft_el.set("rad", str(int(float(soft.get("radius", 8) or 8) * 12700)))
            _insert_before_rpr_tail(rPr, effect_lst)
    except Exception as exc:
        log(f"warning: text effects not applied: {exc}")


def _set_run_font(
    run: Any, props: Dict[str, Any], theme: Dict[str, Any], opacity: float = 1.0
) -> None:
    font = run.font
    resolved = resolve_color_rgba(props.get("color"), theme.get("colors") or {})
    if resolved is not None:
        font.color.rgb = resolved[0]
        alpha = resolved[1]
        if opacity < 1.0:
            alpha = (alpha if alpha is not None else 1.0) * opacity
        _apply_color_alpha(font.color, alpha)
    if props.get("bold"):
        font.bold = True
    if props.get("italic"):
        font.italic = True
    if props.get("underline"):
        font.underline = True
    if props.get("fontSize"):
        font.size = _to_pt(props["fontSize"])
    _apply_run_visual_effects(run, props, theme)
    # Locked font: always write the Latin AND East Asian typeface so both
    # scripts render in 微软雅黑 on the viewer's machine.
    name = font_name(props.get("fontFamily"))
    font.name = name
    _set_font_ea(font, name)
    rpr = font._rPr
    if props.get("strike"):
        rpr.set("strike", "sngStrike")
    if props.get("sup"):
        rpr.set("baseline", "30000")
    if props.get("sub"):
        rpr.set("baseline", "-25000")
    if props.get("letterSpacing") is not None:
        # a:rPr@spc is measured in 1/100 pt.
        rpr.set("spc", str(int(float(props["letterSpacing"]) * 100)))
    if props.get("backgroundColor"):
        bg = resolve_color_rgba(props["backgroundColor"], theme.get("colors") or {})
        if bg:
            _set_run_highlight(rpr, bg)
    if props.get("link"):
        run.hyperlink.address = props["link"]


def _set_font_ea(font: Any, name: str) -> None:
    """Also set the East Asian typeface (a:ea) so CJK glyphs use the font.

    python-pptx's ``font.name`` only writes ``a:latin``; PowerPoint falls back
    to a default CJK font unless ``a:ea`` is set explicitly.
    """
    try:
        from lxml import etree

        rpr = font._rPr
        for existing in rpr.findall(qn("a:ea")):
            rpr.remove(existing)
        ea = etree.SubElement(rpr, qn("a:ea"))
        ea.set("typeface", name)
        latin = rpr.find(qn("a:latin"))
        if latin is not None:
            rpr.remove(ea)
            latin.addnext(ea)
    except Exception:
        pass


def _set_run_highlight(rpr: Any, resolved: Tuple[RGBColor, Optional[float]]) -> None:
    """Write ``a:highlight`` (text background) into run properties."""
    try:
        from lxml import etree

        existing = rpr.find(qn("a:highlight"))
        if existing is not None:
            rpr.remove(existing)
        highlight = etree.SubElement(rpr, qn("a:highlight"))
        srgb = etree.SubElement(highlight, qn("a:srgbClr"))
        srgb.set("val", str(resolved[0]))
        if resolved[1] is not None:
            alpha_el = etree.SubElement(srgb, qn("a:alpha"))
            alpha_el.set(
                "val", str(int(round(max(0.0, min(1.0, resolved[1])) * 100000)))
            )
        # Schema order: a:highlight comes after fill/effectLst and before
        # latin/ea/cs/hlink/rtl/extLst children.
        for anchor in (
            "a:latin", "a:ea", "a:cs", "a:sym", "a:uLn", "a:uFill",
            "a:uLnTx", "a:uFillTx", "a:hlinkClick", "a:hlinkMouseOver",
            "a:rtl", "a:extLst",
        ):
            target = rpr.find(qn(anchor))
            if target is not None:
                rpr.remove(highlight)
                target.addprevious(highlight)
                break
    except Exception as exc:
        log(f"warning: text highlight not applied: {exc}")


_ORDERED_LIST_TYPES = {
    "decimal": "arabicPeriod",
    "decimal-leading-zero": "arabicParenR",
    "lower-alpha": "alphaLcPeriod",
    "upper-alpha": "alphaUcPeriod",
    "lower-roman": "romanLcPeriod",
    "upper-roman": "romanUcPeriod",
    "lower-latin": "alphaLcPeriod",
    "upper-latin": "alphaUcPeriod",
}


def _set_bullet(paragraph: Any, kind: Optional[str], list_style: Optional[str] = None) -> None:
    if kind not in ("ul", "ol"):
        return
    try:
        from lxml import etree

        pPr = paragraph._p.get_or_add_pPr()
        for tag in (f"{{{A_NS}}}buChar", f"{{{A_NS}}}buAutoNum", f"{{{A_NS}}}buNone"):
            for el in pPr.findall(tag):
                pPr.remove(el)
        marker = (list_style or "").strip() if isinstance(list_style, str) else ""
        if marker == "none":
            etree.SubElement(pPr, f"{{{A_NS}}}buNone")
        elif kind == "ol":
            bu = etree.SubElement(pPr, f"{{{A_NS}}}buAutoNum")
            bu.set("type", _ORDERED_LIST_TYPES.get(marker.lower(), "arabicPeriod"))
        else:
            bu = etree.SubElement(pPr, f"{{{A_NS}}}buChar")
            bu.set("char", "\u2022")
        # Default hanging indent so wrapped lines align under the text
        # rather than under the bullet; explicit margins win (set later).
        if pPr.get("marL") is None:
            pPr.set("marL", "228600")
            pPr.set("indent", "-228600")
    except Exception:
        pass


def _set_paragraph_margins(
    paragraph: Any, left: Optional[float], right: Optional[float]
) -> None:
    try:
        p_pr = paragraph._p.get_or_add_pPr()
        if left is not None:
            p_pr.set("marL", str(int(round(float(left) * 12700))))
        if right is not None:
            p_pr.set("marR", str(int(round(float(right) * 12700))))
    except Exception:
        pass


_CJK_CHAR_RE = re.compile(r"[\u3000-\u9fff\uff00-\uffef]")


def _resolve_padding(padding: Any) -> Optional[Tuple[float, float, float, float]]:
    """PPTD padding (pt) -> (top, right, bottom, left).

    Accepts a number (all sides), [v, h], [t, h, b], or [t, r, b, l].
    """
    if isinstance(padding, (int, float)):
        value = float(padding)
        return (value, value, value, value)
    if isinstance(padding, (list, tuple)):
        nums = [float(v) for v in padding if isinstance(v, (int, float))]
        if len(nums) == 4:
            t, r, b, l = nums
            return (t, r, b, l)
        if len(nums) == 3:
            t, h, b = nums
            return (t, h, b, h)
        if len(nums) == 2:
            v, h = nums
            return (v, h, v, h)
        if len(nums) == 1:
            return (nums[0], nums[0], nums[0], nums[0])
    return None


def _measure_paragraphs_height(
    paragraphs: List[Dict[str, Any]],
    default_size: float,
    default_line_height: float,
    usable_width: float,
) -> float:
    """Conservative rendered-height estimate of parsed rich-text paragraphs.

    Width is measured per run (run-level fontSize honored); each paragraph's
    line height uses the paragraph's tallest run, which slightly
    over-estimates — exactly what a shrink-to-fit pass wants.
    """
    total = 0.0
    for para in paragraphs:
        attrs = para.get("attrs", {})
        line_height = float(attrs.get("lineHeight") or default_line_height)
        runs = para.get("runs") or [{"text": ""}]
        segments: List[Tuple[float, float]] = []  # (max_size, em-width)
        cur_em, cur_size = 0.0, 0.0
        for run in runs:
            text = run.get("text", "")
            size = float(run.get("fontSize") or default_size)
            if text == "\x0b":
                segments.append((cur_size or size, cur_em))
                cur_em, cur_size = 0.0, 0.0
                continue
            cur_size = max(cur_size, size)
            for ch in text:
                cur_em += 1.0 if _CJK_CHAR_RE.match(ch) else 0.55
        segments.append((cur_size or default_size, cur_em))
        para_lines = 0
        para_size = 0.0
        for size, em in segments:
            capacity = max(1.0, usable_width / size)
            para_lines += max(1, math.ceil(em / capacity)) if em > 0 else 1
            para_size = max(para_size, size)
        total += para_lines * para_size * line_height
    return total


def render_text_frame(
    text_frame: Any,
    content: Dict[str, Any],
    theme: Dict[str, Any],
    opacity: float = 1.0,
) -> None:
    style = resolve_text_style(content, theme)
    align = content.get("align") or ["left", "top"]
    horizontal = align[0] if isinstance(align, list) and align else "left"
    vertical = align[1] if isinstance(align, list) and len(align) > 1 else "top"

    text_frame.word_wrap = bool(content.get("wrap", True))
    text_frame.vertical_anchor = _anchor_map(vertical)
    body_pr = text_frame._txBody.find(qn("a:bodyPr"))
    if content.get("textDirection") == "vertical":
        try:
            if body_pr is not None:
                body_pr.set("vert", "eaVert")
        except Exception:
            pass
    columns = content.get("columns")
    if isinstance(columns, (int, float)) and int(columns) >= 2:
        try:
            if body_pr is not None:
                body_pr.set("numCol", str(int(columns)))
        except Exception:
            pass

    # Dense layout support: explicit insets (PowerPoint defaults are a fat
    # 7.2pt left/right + 3.6pt top/bottom, which destroys tight tables/cards).
    padding = _resolve_padding(content.get("padding"))
    if padding is not None and body_pr is not None:
        top, right, bottom, left = padding
        body_pr.set("tIns", str(int(top * 12700)))
        body_pr.set("rIns", str(int(right * 12700)))
        body_pr.set("bIns", str(int(bottom * 12700)))
        body_pr.set("lIns", str(int(left * 12700)))

    paragraphs = RichTextParser().parse(content.get("text", ""))

    # fit: shrink — scale the whole text down (min 50%) when it cannot fit
    # the frame, and write normAutofit so PowerPoint keeps auto-fitting on
    # later edits. The estimate honors run sizes and actual line heights.
    if content.get("fit") == "shrink":
        try:
            frame_height = float(text_frame._parent.height) / 12700.0
            frame_width = float(text_frame._parent.width) / 12700.0
        except Exception:
            frame_height = frame_width = None
        if frame_height and frame_width:
            pad_v = (padding[0] + padding[2]) if padding else 7.2
            pad_h = (padding[1] + padding[3]) if padding else 14.4
            available_h = frame_height - pad_v - 1.0
            usable_w = frame_width - pad_h - 2.0
            default_size = float(style.get("fontSize") or 0) or 14.0
            default_line_height = float(style.get("lineHeight") or 1.3)
            needed = _measure_paragraphs_height(
                paragraphs, default_size, default_line_height, usable_w
            )
            if needed > available_h > 0:
                factor = max(0.5, available_h / needed)
                style["fontSize"] = round(default_size * factor, 1)
                for para in paragraphs:
                    for run in para.get("runs") or []:
                        if run.get("fontSize"):
                            run["fontSize"] = round(float(run["fontSize"]) * factor, 1)
                try:
                    from lxml import etree

                    if body_pr is not None:
                        for existing in body_pr.findall(qn("a:normAutofit")):
                            body_pr.remove(existing)
                        autofit = etree.SubElement(body_pr, qn("a:normAutofit"))
                        autofit.set("fontScale", str(int(round(factor * 100000))))
                        autofit.set("lnSpcReduction", "0")
                except Exception:
                    pass

    for index, para in enumerate(paragraphs):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()

        attrs = para.get("attrs", {})
        paragraph.alignment = _align_map(attrs.get("align", horizontal))
        if attrs.get("lineHeightPx"):
            paragraph.line_spacing = Pt(float(attrs["lineHeightPx"]))
        elif attrs.get("lineHeight") or style.get("lineHeight"):
            paragraph.line_spacing = float(attrs.get("lineHeight") or style["lineHeight"])
        if attrs.get("marginTop"):
            paragraph.space_before = Pt(float(attrs["marginTop"]))
        if attrs.get("marginLeft") is not None or attrs.get("marginRight") is not None:
            _set_paragraph_margins(paragraph, attrs.get("marginLeft"), attrs.get("marginRight"))
        _set_bullet(paragraph, attrs.get("list"), attrs.get("listStyleType"))

        for run_data in para.get("runs") or [{"text": ""}]:
            if run_data["text"] == "\x0b":
                paragraph._p.add_br()
                continue
            run = paragraph.add_run()
            run.text = run_data["text"]
            merged = dict(style)
            for key, value in run_data.items():
                if key != "text" and value not in (None, False, ""):
                    merged[key] = value
            _set_run_font(run, merged, theme, opacity)


# ---------------------------------------------------------------------------
# Element renderers
# ---------------------------------------------------------------------------

_PURE_LATEX_PATTERN = re.compile(r"^\s*\\\(\s*(.+?)\s*\\\)\s*$", re.DOTALL)


def _try_render_latex_text(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any]
) -> bool:
    """Render a text element that is exactly one ``\\(...\\)`` formula as an image.

    Uses matplotlib's mathtext engine (no LaTeX install needed). Returns True
    when the element was rendered as an image; False when it is not a pure
    formula, matplotlib is unavailable, or rendering failed (in which case the
    normal text path renders the literal string).
    """
    content = el.get("content", {})
    text = content.get("text", "")
    match = _PURE_LATEX_PATTERN.match(text or "")
    if not match:
        return False
    try:
        ensure_package("matplotlib", "matplotlib")
        import matplotlib

        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except Exception:
        return False
    bounds = el["bounds"]
    try:
        style = resolve_text_style(content, theme)
        size_pt = float(style.get("fontSize", 18))
        resolved = resolve_color_rgba(style.get("color"), theme.get("colors") or {})
        color = resolved[0] if resolved else RGBColor(0, 0, 0)
        figure = plt.figure(figsize=(6, 2), dpi=100)
        figure.patch.set_alpha(0.0)
        figure.text(
            0.5,
            0.5,
            f"${match.group(1)}$",
            fontsize=size_pt,
            color=f"#{color}",
            ha="center",
            va="center",
        )
        buffer = io.BytesIO()
        figure.savefig(
            buffer,
            format="png",
            bbox_inches="tight",
            pad_inches=0.04,
            dpi=220,
            transparent=True,
        )
        plt.close(figure)
        buffer.seek(0)
        picture = slide.shapes.add_picture(
            buffer, Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
        )
        _set_transform(picture, bounds, el.get("rotation", 0), el.get("flip"))
        return True
    except Exception as exc:
        log(f"warning: could not render LaTeX formula: {exc}")
        return False


def render_text_element(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any], root: Optional[Path] = None
) -> None:
    if _try_render_latex_text(slide, el, theme):
        return
    bounds = el["bounds"]
    textbox = slide.shapes.add_textbox(
        Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
    )
    _set_transform(textbox, bounds, el.get("rotation", 0), el.get("flip"))
    opacity = el.get("opacity")
    if not isinstance(opacity, (int, float)):
        opacity = 1.0
    render_text_frame(textbox.text_frame, el.get("content", {}), theme, float(opacity))


def _apply_image_fill(
    slide: Any,
    shape: Any,
    fill: Dict[str, Any],
    theme: Dict[str, Any],
    root: Path,
    bounds: List[float],
) -> None:
    """Fill a shape with an image using native OOXML ``a:blipFill``."""
    src = fill.get("src")
    if not src:
        log("warning: image fill on a shape is missing src; keeping solid fill")
        return
    try:
        image_path = _resolve_image_source(src, root)
        box = (max(1, int(bounds[2])), max(1, int(bounds[3])))
        with PILImage.open(image_path) as opened:
            opened.load()
            image = opened.convert("RGBA") if opened.mode != "RGB" else opened
        image = _crop_image(image, fill.get("crop"))
        # ImageFill spec default fit mode is "cover" (pptd.md §Fill).
        image = _fit_image(image, box, (fill.get("fit") or {}).get("mode", "cover"))
        opacity = fill.get("opacity")
        if isinstance(opacity, (int, float)) and opacity < 1.0 and opacity >= 0:
            if image.mode != "RGBA":
                image = image.convert("RGBA")
            image.putalpha(image.getchannel("A").point(lambda value: int(value * opacity)))
        image = _flatten_if_opaque(image)
        buffer = io.BytesIO()
        image.save(buffer, format="PNG")
        buffer.seek(0)
        image_part, r_id = slide.part.get_or_add_image_part(buffer)
    except PILImage.DecompressionBombError:
        log(f"warning: image fill {src} exceeds the pixel safety limit; skipped")
        return
    except Exception as exc:
        log(f"warning: could not prepare image fill for shape: {exc}")
        return
    try:
        from lxml import etree

        sp_pr = shape._element.spPr
        for fill_tag in ("solidFill", "gradFill", "blipFill", "noFill", "pattFill", "grpFill"):
            for existing in sp_pr.findall(qn(f"a:{fill_tag}")):
                sp_pr.remove(existing)
        blip_fill = etree.SubElement(sp_pr, qn("a:blipFill"))
        blip = etree.SubElement(blip_fill, qn("a:blip"))
        blip.set(qn("r:embed"), r_id)
        stretch = etree.SubElement(blip_fill, qn("a:stretch"))
        etree.SubElement(stretch, qn("a:fillRect"))
    except Exception as exc:
        log(f"warning: could not apply image fill to shape: {exc}")


def render_shape_element(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any], root: Optional[Path] = None
) -> None:
    bounds = el["bounds"]
    shape_name = el.get("shapeName", "rect")
    if shape_name == "custom":
        shape = _render_custom_shape(slide, el)
    else:
        enum_value = shape_enum(shape_name)
        if enum_value is not None:
            shape = slide.shapes.add_shape(
                enum_value, Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
            )
        else:
            # PPTD shape names follow the OOXML prst names directly; when the
            # python-pptx enum has no member for one, add a rectangle and
            # rewrite the prst attribute so the real geometry still renders.
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
            )
            try:
                geom = shape._element.spPr.find(qn("a:prstGeom"))
                if geom is not None:
                    geom.set("prst", shape_name)
                else:
                    raise ValueError("no prstGeom")
            except Exception:
                log(f"warning: unsupported shape '{shape_name}', falling back to rectangle")
        adjustments = el.get("adjustments")
        if adjustments:
            try:
                for i, value in enumerate(adjustments):
                    shape.adjustments[i] = float(value) / 100000.0
            except Exception:
                pass
    if shape is None:
        return
    _set_transform(shape, bounds, el.get("rotation", 0), el.get("flip"))
    fill = el.get("fill")
    if isinstance(fill, dict) and fill.get("type") == "image" and root is not None:
        _apply_image_fill(slide, shape, fill, theme, root, bounds)
    else:
        if isinstance(fill, dict) and fill.get("type") == "image":
            log("warning: image fill on a shape needs a project root; using solid fill")
        apply_fill(shape, fill, theme)
    apply_line(shape, el.get("border"), theme)
    apply_effects(shape, el, theme)
    _apply_element_opacity(shape, el.get("opacity"))


def _parse_path_numbers(text: str) -> List[float]:
    return [
        float(n)
        for n in re.findall(r"-?\d+(?:\.\d+)?(?:e[-+]?\d+)?", text, re.IGNORECASE)
    ]


def _cubic_points(
    p0: Tuple[float, float],
    p1: Tuple[float, float],
    p2: Tuple[float, float],
    p3: Tuple[float, float],
    samples: int = 16,
) -> List[Tuple[float, float]]:
    points = []
    for i in range(1, samples + 1):
        t = i / samples
        mt = 1.0 - t
        x = (
            mt * mt * mt * p0[0]
            + 3 * mt * mt * t * p1[0]
            + 3 * mt * t * t * p2[0]
            + t * t * t * p3[0]
        )
        y = (
            mt * mt * mt * p0[1]
            + 3 * mt * mt * t * p1[1]
            + 3 * mt * t * t * p2[1]
            + t * t * t * p3[1]
        )
        points.append((x, y))
    return points


def _quadratic_points(
    p0: Tuple[float, float],
    p1: Tuple[float, float],
    p2: Tuple[float, float],
    samples: int = 12,
) -> List[Tuple[float, float]]:
    points = []
    for i in range(1, samples + 1):
        t = i / samples
        mt = 1.0 - t
        x = mt * mt * p0[0] + 2 * mt * t * p1[0] + t * t * p2[0]
        y = mt * mt * p0[1] + 2 * mt * t * p1[1] + t * t * p2[1]
        points.append((x, y))
    return points


def _arc_points(
    start: Tuple[float, float],
    rx: float,
    ry: float,
    phi_deg: float,
    large_arc: float,
    sweep: float,
    end: Tuple[float, float],
    samples: int = 24,
) -> List[Tuple[float, float]]:
    """Sample an SVG elliptical arc (endpoint parameterization) into points."""
    x1, y1 = start
    x2, y2 = end
    rx, ry = abs(rx), abs(ry)
    if rx == 0 or ry == 0:
        return [end]
    phi = math.radians(phi_deg % 360.0)
    cos_phi, sin_phi = math.cos(phi), math.sin(phi)
    dx, dy = (x1 - x2) / 2.0, (y1 - y2) / 2.0
    x1p = cos_phi * dx + sin_phi * dy
    y1p = -sin_phi * dx + cos_phi * dy
    lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
    if lam > 1:
        factor = math.sqrt(lam)
        rx *= factor
        ry *= factor
    num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p
    den = rx * rx * y1p * y1p + ry * ry * x1p * x1p
    coef = 0.0 if den == 0 else math.sqrt(max(0.0, num / den))
    if large_arc == sweep:
        coef = -coef
    cxp = coef * (rx * y1p / ry) if ry else 0.0
    cyp = coef * (-(ry * x1p) / rx) if rx else 0.0
    cx = cos_phi * cxp - sin_phi * cyp + (x1 + x2) / 2.0
    cy = sin_phi * cxp + cos_phi * cyp + (y1 + y2) / 2.0

    def _angle(ux: float, uy: float, vx: float, vy: float) -> float:
        return math.atan2(ux * vy - uy * vx, ux * vx + uy * vy)

    theta1 = _angle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry)
    dtheta = _angle(
        (x1p - cxp) / rx,
        (y1p - cyp) / ry,
        (-x1p - cxp) / rx,
        (-y1p - cyp) / ry,
    )
    if sweep == 0 and dtheta > 0:
        dtheta -= 2 * math.pi
    elif sweep == 1 and dtheta < 0:
        dtheta += 2 * math.pi
    points = []
    for i in range(1, samples + 1):
        t = theta1 + dtheta * i / samples
        points.append(
            (
                cx + rx * math.cos(t) * cos_phi - ry * math.sin(t) * sin_phi,
                cy + rx * math.cos(t) * sin_phi + ry * math.sin(t) * cos_phi,
            )
        )
    return points


def _sample_svg_path(
    path: str, curve_samples: int = 16
) -> Optional[List[Dict[str, Any]]]:
    """Sample an SVG path string into polyline subpaths.

    Supports ``M/L/H/V/C/S/Q/T/A/Z`` (absolute and relative). Curves and arcs
    are sampled densely so the freeform approximates the real outline instead
    of only touching its endpoints. Returns a list of
    ``{"points": [(x, y), ...], "closed": bool}`` or ``None`` when empty.
    """
    tokens = re.findall(r"[MLHVCSQTAZmlhvcsqtaz][^MLHVCSQTAZmlhvcsqtaz]*", path)
    if not tokens:
        return None
    subpaths: List[Dict[str, Any]] = []
    current_subpath: Optional[Dict[str, Any]] = None
    current = [0.0, 0.0]
    start = (0.0, 0.0)
    last_cubic_ctrl: Optional[Tuple[float, float]] = None
    last_quad_ctrl: Optional[Tuple[float, float]] = None

    for token in tokens:
        cmd = token[0]
        nums = _parse_path_numbers(token[1:])
        if cmd in "Mm":
            if not nums:
                continue
            x, y = nums[0], nums[1]
            if cmd == "m":
                x, y = current[0] + x, current[1] + y
            current_subpath = {"points": [(x, y)], "closed": False}
            subpaths.append(current_subpath)
            current = [x, y]
            start = (x, y)
            last_cubic_ctrl = None
            last_quad_ctrl = None
            for i in range(2, len(nums) - 1, 2):
                x, y = nums[i], nums[i + 1]
                if cmd == "m":
                    x, y = current[0] + x, current[1] + y
                current = [x, y]
                current_subpath["points"].append((x, y))
        elif cmd in "Ll":
            if current_subpath is None:
                continue
            for i in range(0, len(nums) - 1, 2):
                x, y = nums[i], nums[i + 1]
                if cmd == "l":
                    x, y = current[0] + x, current[1] + y
                current = [x, y]
                current_subpath["points"].append((x, y))
        elif cmd in "Hh":
            if current_subpath is None:
                continue
            for value in nums:
                current[0] = value if cmd == "H" else current[0] + value
                current_subpath["points"].append((current[0], current[1]))
        elif cmd in "Vv":
            if current_subpath is None:
                continue
            for value in nums:
                current[1] = value if cmd == "V" else current[1] + value
                current_subpath["points"].append((current[0], current[1]))
        elif cmd in "Cc":
            if current_subpath is None:
                continue
            for i in range(0, len(nums) - 5, 6):
                x1, y1, x2, y2, x, y = nums[i : i + 6]
                if cmd == "c":
                    x1, y1 = current[0] + x1, current[1] + y1
                    x2, y2 = current[0] + x2, current[1] + y2
                    x, y = current[0] + x, current[1] + y
                p0 = (current[0], current[1])
                current_subpath["points"].extend(
                    _cubic_points(p0, (x1, y1), (x2, y2), (x, y), curve_samples)
                )
                current = [x, y]
                last_cubic_ctrl = (x2, y2)
                last_quad_ctrl = None
        elif cmd in "Ss":
            if current_subpath is None:
                continue
            for i in range(0, len(nums) - 3, 4):
                x2, y2, x, y = nums[i : i + 4]
                if cmd == "s":
                    x2, y2 = current[0] + x2, current[1] + y2
                    x, y = current[0] + x, current[1] + y
                x1, y1 = (
                    (2 * current[0] - last_cubic_ctrl[0], 2 * current[1] - last_cubic_ctrl[1])
                    if last_cubic_ctrl
                    else (current[0], current[1])
                )
                p0 = (current[0], current[1])
                current_subpath["points"].extend(
                    _cubic_points(p0, (x1, y1), (x2, y2), (x, y), curve_samples)
                )
                current = [x, y]
                last_cubic_ctrl = (x2, y2)
                last_quad_ctrl = None
        elif cmd in "Qq":
            if current_subpath is None:
                continue
            for i in range(0, len(nums) - 3, 4):
                x1, y1, x, y = nums[i : i + 4]
                if cmd == "q":
                    x1, y1 = current[0] + x1, current[1] + y1
                    x, y = current[0] + x, current[1] + y
                p0 = (current[0], current[1])
                current_subpath["points"].extend(
                    _quadratic_points(p0, (x1, y1), (x, y))
                )
                current = [x, y]
                last_quad_ctrl = (x1, y1)
                last_cubic_ctrl = None
        elif cmd in "Tt":
            if current_subpath is None:
                continue
            for i in range(0, len(nums) - 1, 2):
                x, y = nums[i], nums[i + 1]
                if cmd == "t":
                    x, y = current[0] + x, current[1] + y
                x1, y1 = (
                    (2 * current[0] - last_quad_ctrl[0], 2 * current[1] - last_quad_ctrl[1])
                    if last_quad_ctrl
                    else (current[0], current[1])
                )
                p0 = (current[0], current[1])
                current_subpath["points"].extend(
                    _quadratic_points(p0, (x1, y1), (x, y))
                )
                current = [x, y]
                last_quad_ctrl = (x1, y1)
                last_cubic_ctrl = None
        elif cmd in "Aa":
            if current_subpath is None:
                continue
            for i in range(0, len(nums) - 6, 7):
                rx, ry, rot, laf, sf, x, y = nums[i : i + 7]
                if cmd == "a":
                    x, y = current[0] + x, current[1] + y
                arc_points = _arc_points(
                    (current[0], current[1]), rx, ry, rot, laf, sf, (x, y)
                )
                current_subpath["points"].extend(arc_points)
                current = [x, y]
        elif cmd in "Zz":
            if current_subpath is not None and len(current_subpath["points"]) > 1:
                current_subpath["closed"] = True
            current = [start[0], start[1]]
    return [subpath for subpath in subpaths if len(subpath["points"]) >= 2] or None


def _build_path_freeform(
    slide: Any,
    bounds: List[float],
    path: str,
    view_box: Sequence[float],
    preserve_aspect: bool = False,
) -> Any:
    """Build a freeform shape from SVG path data mapped onto ``bounds``.

    ``preserve_aspect=True`` scales uniformly (min of the axis ratios) and
    centers the drawing inside the bounds — the right behavior for icons,
    where a square 24x24 viewBox must not be stretched into a wide box.
    """
    subpaths = _sample_svg_path(path)
    if not subpaths:
        return None
    vw = float(view_box[0])
    vh = float(view_box[1])
    if preserve_aspect:
        scale_x = scale_y = min(bounds[2] / vw, bounds[3] / vh)
        offset_x = bounds[0] + (bounds[2] - vw * scale_x) / 2.0
        offset_y = bounds[1] + (bounds[3] - vh * scale_y) / 2.0
    else:
        scale_x = bounds[2] / vw
        scale_y = bounds[3] / vh
        offset_x = bounds[0]
        offset_y = bounds[1]
    first = subpaths[0]["points"][0]
    freeform = slide.shapes.build_freeform(
        Pt(first[0] * scale_x + offset_x),
        Pt(first[1] * scale_y + offset_y),
        scale=1.0,
    )
    for index, subpath in enumerate(subpaths):
        mapped = [
            (x * scale_x + offset_x, y * scale_y + offset_y)
            for x, y in subpath["points"]
        ]
        if index == 0:
            vertices = mapped[1:]
        else:
            freeform.move_to(Pt(mapped[0][0]), Pt(mapped[0][1]))
            vertices = mapped[1:]
        freeform.add_line_segments(
            [(Pt(x), Pt(y)) for x, y in vertices], close=subpath["closed"]
        )
    return freeform.convert_to_shape()


def _apply_rotation_flip(shape: Any, rotation: float, flip: Optional[List[bool]]) -> None:
    """Apply rotation/flip without touching the shape's position or size."""
    if rotation:
        shape.rotation = rotation
    if flip and any(flip):
        try:
            xfrm = _find_xfrm(shape._element)
            if xfrm is not None:
                if flip[0]:
                    xfrm.set("flipH", "1")
                if len(flip) > 1 and flip[1]:
                    xfrm.set("flipV", "1")
        except Exception:
            pass


def _render_custom_shape(slide: Any, el: Dict[str, Any]) -> Any:
    path = el.get("path")
    view_box = el.get("viewBox")
    bounds = el["bounds"]
    if not path or not view_box:
        log("warning: custom shape missing path/viewBox; skipped")
        return None
    return _build_path_freeform(slide, bounds, path, view_box)


def _bezier_through_points(
    points: List[Tuple[float, float]], samples: int = 16
) -> List[Tuple[float, float]]:
    """Sample the PPTD `line` smooth curve per spec.

    Spec semantics (pptd.md §Line): the first/last points are the points the
    curve passes through; the middle points are cubic Bezier control points.
    A canonical 4-point path is one cubic; longer paths are chained in groups
    of four (step 3, sharing endpoints), a final 3-point group uses its middle
    point as a doubled control, and a final 2-point group closes with a line.
    """
    if len(points) < 3:
        return list(points)
    result: List[Tuple[float, float]] = [points[0]]
    index = 0
    count = len(points)
    while index < count - 1:
        segment = points[index : index + 4]
        if len(segment) == 4:
            result.extend(
                _cubic_points(segment[0], segment[1], segment[2], segment[3], samples)
            )
            index += 3
        elif len(segment) == 3:
            result.extend(
                _cubic_points(segment[0], segment[1], segment[1], segment[2], samples)
            )
            index += 2
        else:
            result.append(segment[1])
            index += 1
    return result


def _apply_arrows(shape: Any, arrow: Any) -> None:
    if not isinstance(arrow, list) or len(arrow) < 2:
        return
    arrow_type_map = {
        "arrow": "triangle",
        "stealth": "stealth",
        "diamond": "diamond",
        "oval": "oval",
    }
    try:
        from lxml import etree

        ln = shape.line._get_or_add_ln()
        if arrow[0] and arrow[0] in arrow_type_map:
            head = etree.SubElement(ln, f"{{{A_NS}}}headEnd")
            head.set("type", arrow_type_map[arrow[0]])
        if arrow[1] and arrow[1] in arrow_type_map:
            tail = etree.SubElement(ln, f"{{{A_NS}}}tailEnd")
            tail.set("type", arrow_type_map[arrow[1]])
    except Exception:
        pass


def render_line_element(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any], root: Optional[Path] = None
) -> None:
    bounds = el["bounds"]
    raw = _parse_path_numbers(el.get("points", ""))
    if len(raw) < 4:
        log("warning: line requires at least 2 points; skipped")
        return
    coords = [(raw[i], raw[i + 1]) for i in range(0, len(raw), 2)]
    view_box = el.get("viewBox", [1, 1])
    border = el.get("border")

    if len(coords) == 2:
        start = (
            Pt(coords[0][0] * bounds[2] / view_box[0] + bounds[0]),
            Pt(coords[0][1] * bounds[3] / view_box[1] + bounds[1]),
        )
        end = (
            Pt(coords[1][0] * bounds[2] / view_box[0] + bounds[0]),
            Pt(coords[1][1] * bounds[3] / view_box[1] + bounds[1]),
        )
        connector = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *start, *end)
        apply_line(connector, border, theme)
        _apply_arrows(connector, el.get("arrow"))
        apply_effects(connector, el, theme)
        _apply_element_opacity(connector, el.get("opacity"))
        return

    curve = el.get("curve", "round")
    if curve == "smooth":
        coords = _bezier_through_points(coords)
    mapped = [
        (x * bounds[2] / view_box[0] + bounds[0], y * bounds[3] / view_box[1] + bounds[1])
        for x, y in coords
    ]
    freeform = slide.shapes.build_freeform(
        Pt(mapped[0][0]), Pt(mapped[0][1]), scale=1.0
    )
    freeform.add_line_segments(
        [(Pt(x), Pt(y)) for x, y in mapped[1:]], close=False
    )
    shape = freeform.convert_to_shape()
    shape.fill.background()
    apply_line(shape, border, theme)
    if curve == "round":
        try:
            ln = shape.line._get_or_add_ln()
            ln.set("cap", "rnd")
            if ln.find(f"{{{A_NS}}}round") is None:
                from lxml import etree

                etree.SubElement(ln, f"{{{A_NS}}}round")
        except Exception:
            pass
    _apply_arrows(shape, el.get("arrow"))
    apply_effects(shape, el, theme)
    _apply_element_opacity(shape, el.get("opacity"))


_MAX_REMOTE_IMAGE_BYTES = 50 * 1024 * 1024  # 50 MB safety cap


def _resolve_image_source(src: str, root: Path) -> str:
    if src.startswith(("http://", "https://")):
        cache_dir = Path(tempfile.gettempdir()) / "HXMPPT-media"
        cache_dir.mkdir(parents=True, exist_ok=True)
        # Reuse a previously downloaded copy of the same URL (hash-named), so
        # "remote images are cached locally" is actually true across runs.
        import hashlib

        suffix = mimetypes.guess_extension(src.split("?")[0].split("#")[0]) or ".img"
        cache_path = cache_dir / (hashlib.sha1(src.encode("utf-8")).hexdigest() + suffix)
        if cache_path.is_file() and cache_path.stat().st_size > 0:
            return str(cache_path)
        log(f"downloading remote image: {src}")
        request = urllib.request.Request(src, headers={"User-Agent": "HXMPPT/2.0"})
        with urllib.request.urlopen(request, timeout=60) as response, cache_path.open("wb") as out:
            length = response.headers.get("Content-Length")
            if length and int(length) > _MAX_REMOTE_IMAGE_BYTES:
                raise ExportError(
                    f"remote image too large ({int(length)} bytes > "
                    f"{_MAX_REMOTE_IMAGE_BYTES}); skipped"
                )
            total = 0
            while True:
                chunk = response.read(1024 * 1024)
                if not chunk:
                    break
                total += len(chunk)
                if total > _MAX_REMOTE_IMAGE_BYTES:
                    cache_path.unlink(missing_ok=True)
                    raise ExportError(
                        f"remote image exceeds the {_MAX_REMOTE_IMAGE_BYTES} byte "
                        "safety cap; skipped"
                    )
                out.write(chunk)
        return str(cache_path)
    return str(safe_project_path(root, src))


def _fit_image(image: Any, box: Tuple[int, int], fit: str) -> Any:
    mode = fit or "cover"
    if mode == "fill":
        return image.resize(box, PILImage.LANCZOS)
    src_ratio = image.width / image.height
    box_ratio = box[0] / box[1]
    if mode == "cover":
        # Scale so BOTH dimensions are >= box (upscaling included), then
        # center-crop inside bounds — never pad with black.
        scale = max(box[0] / image.width, box[1] / image.height)
        new_w = max(1, int(round(image.width * scale)))
        new_h = max(1, int(round(image.height * scale)))
        resized = image.resize((new_w, new_h), PILImage.LANCZOS)
        left = (new_w - box[0]) // 2
        top = (new_h - box[1]) // 2
        return resized.crop((left, top, left + box[0], top + box[1]))
    if mode == "contain":
        if src_ratio > box_ratio:
            new_w = box[0]
            new_h = int(box[0] / src_ratio)
        else:
            new_h = box[1]
            new_w = int(box[1] * src_ratio)
        resized = image.resize((new_w, new_h), PILImage.LANCZOS)
        canvas = PILImage.new("RGBA", box, (0, 0, 0, 0))
        canvas.paste(resized, ((box[0] - new_w) // 2, (box[1] - new_h) // 2))
        return canvas
    return image.resize(box, PILImage.LANCZOS)


def _crop_image(image: Any, crop: Optional[Dict[str, Any]]) -> Any:
    if not isinstance(crop, dict):
        return image
    left = crop.get("left", 0) or 0
    top = crop.get("top", 0) or 0
    right = crop.get("right", 0) or 0
    bottom = crop.get("bottom", 0) or 0
    w, h = image.size
    x0, y0 = int(left * w), int(top * h)
    x1, y1 = int((1 - right) * w), int((1 - bottom) * h)
    if x1 <= x0 or y1 <= y0:
        return image
    if x0 < 0 or y0 < 0 or x1 > w or y1 > h:
        # Outset crop (negative values): pad the missing margin with
        # transparent pixels instead of PIL's default black.
        if image.mode != "RGBA":
            image = image.convert("RGBA")
        canvas = PILImage.new("RGBA", (x1 - x0, y1 - y0), (0, 0, 0, 0))
        src_box = (max(0, x0), max(0, y0), min(w, x1), min(h, y1))
        canvas.paste(image.crop(src_box), (max(0, -x0), max(0, -y0)))
        return canvas
    return image.crop((x0, y0, x1, y1))


def _flatten_if_opaque(image: Any) -> Any:
    """Convert an RGBA image to RGB when every pixel is opaque (keeps files
    small), preserving alpha only when it actually carries transparency."""
    if image.mode == "RGBA" and image.getextrema()[3] == (255, 255):
        return image.convert("RGB")
    return image


def _apply_crop_shape(image: Any, crop_shape: Optional[Dict[str, Any]]) -> Any:
    from PIL import ImageDraw

    if not isinstance(crop_shape, dict):
        return image
    shape_name = crop_shape.get("shapeName")
    if shape_name not in ("roundRect", "ellipse", "rect"):
        log(f"warning: cropShape '{shape_name}' not rendered locally; using rectangle")
        return image
    w, h = image.size
    mask = PILImage.new("L", (w, h), 0)
    draw = ImageDraw.Draw(mask)
    if shape_name == "ellipse":
        draw.ellipse((0, 0, w, h), fill=255)
    elif shape_name == "roundRect":
        radius = min(w, h) // 8
        adjustments = crop_shape.get("adjustments")
        if adjustments:
            radius = int(float(adjustments[0]) / 100000.0 * min(w, h))
        draw.rounded_rectangle((0, 0, w - 1, h - 1), radius=radius, fill=255)
    else:
        draw.rectangle((0, 0, w, h), fill=255)
    rgba = image.convert("RGBA")
    rgba.putalpha(mask)
    return rgba


def apply_image_treatment(image: Any, treatment: Any, theme: Dict[str, Any]) -> Any:
    """Photo treatment presets: duotone / grayscale / blur / darken.

    Runs on the fitted image with PIL — the QA preview shares this pipeline,
    so previews and exported PPTX show the same treatment. ``strength`` is a
    [0,1] blend between the original and the fully treated image.
    """
    if not isinstance(treatment, dict):
        return image
    kind = treatment.get("type")
    if kind not in ("duotone", "grayscale", "blur", "darken"):
        if kind:
            log(f"warning: unknown image treatment '{kind}' ignored")
        return image
    try:
        strength = max(0.0, min(1.0, float(treatment.get("strength", 1))))
    except (TypeError, ValueError):
        strength = 1.0
    try:
        from PIL import ImageEnhance, ImageFilter, ImageOps

        had_alpha = image.mode == "RGBA"
        alpha = image.getchannel("A") if had_alpha else None
        rgb = image.convert("RGB")
        if kind == "grayscale":
            treated = ImageOps.grayscale(rgb).convert("RGB")
        elif kind == "duotone":
            colors = theme.get("colors") or {}
            resolved = resolve_color_rgba(treatment.get("color"), colors)
            duotone_color = str(resolved[0]) if resolved else "00594B"
            gray = ImageOps.grayscale(rgb)
            treated = ImageOps.colorize(gray, black=f"#{duotone_color}", white="#FFFFFF")
        elif kind == "blur":
            treated = rgb.filter(ImageFilter.GaussianBlur(radius=1 + 11 * strength))
            strength = 1.0  # strength already scales the blur radius
        else:  # darken
            treated = ImageEnhance.Brightness(rgb).enhance(max(0.2, 1.0 - 0.65 * strength))
            strength = 1.0  # strength already scales the darkening
        if strength < 1.0:
            treated = PILImage.blend(rgb, treated, strength)
        if alpha is not None:
            out = treated.convert("RGBA")
            out.putalpha(alpha)
            return out
        return treated
    except Exception as exc:
        log(f"warning: image treatment '{kind}' failed: {exc}")
        return image


def render_image_element(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any], root: Path
) -> None:
    bounds = el["bounds"]
    src = _resolve_image_source(el["src"], root)
    box = (int(bounds[2]), int(bounds[3]))
    if box[0] <= 0 or box[1] <= 0:
        return
    try:
        with PILImage.open(src) as opened:
            opened.load()
            image = opened.convert("RGBA") if opened.mode != "RGB" else opened
        image = _crop_image(image, el.get("crop"))
        image = _fit_image(image, box, (el.get("fit") or {}).get("mode", "cover"))
        image = _apply_crop_shape(image, el.get("cropShape"))
        image = apply_image_treatment(image, el.get("treatment"), theme)
        # Element-level opacity: multiply into the alpha channel.
        opacity = el.get("opacity")
        if isinstance(opacity, (int, float)) and opacity < 1.0 and opacity >= 0:
            if image.mode != "RGBA":
                image = image.convert("RGBA")
            alpha = image.getchannel("A").point(
                lambda value: int(value * opacity)
            )
            image.putalpha(alpha)
        image = _flatten_if_opaque(image)
    except PILImage.DecompressionBombError:
        log(f"warning: image {src} exceeds the pixel safety limit; skipped")
        return
    except Exception as exc:
        log(f"warning: could not process image {src}: {exc}")
        return
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    buffer.seek(0)
    try:
        picture = slide.shapes.add_picture(
            buffer, Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
        )
    except Exception as exc:
        log(f"warning: could not add picture {src}: {exc}")
        return
    _set_transform(picture, bounds, el.get("rotation", 0), el.get("flip"))
    if el.get("border"):
        apply_line(picture, el["border"], theme)
    apply_effects(picture, el, theme)


# Bundled vector icon catalog (scripts/icon_catalog.py, from Material Design
# Icons, Apache 2.0): every name renders as a native editable freeform shape
# with the requested fill/border/shadow/opacity. ICON_GLYPHS below is the
# legacy Unicode-glyph fallback for names not present in the catalog.
ICON_GLYPHS: Dict[str, str] = {
    "arrow-right": "\u2192",
    "arrow-left": "\u2190",
    "arrow-up": "\u2191",
    "arrow-down": "\u2193",
    "arrow-trend-up": "\u2197",
    "arrow-trend-down": "\u2198",
    "arrow-up-right": "\u2197",
    "arrows-left-right": "\u2194",
    "check": "\u2713",
    "check-circle": "\u2713",
    "circle-check": "\u2713",
    "xmark": "\u2715",
    "times": "\u2715",
    "plus": "+",
    "minus": "\u2212",
    "star": "\u2605",
    "star-of-life": "\u2735",
    "heart": "\u2665",
    "circle": "\u25CF",
    "play": "\u25B6",
    "stop": "\u25A0",
    "bolt": "\u26A1",
    "lightning": "\u26A1",
    "sun": "\u2600",
    "moon": "\u263E",
    "cloud": "\u2601",
    "phone": "\u260E",
    "envelope": "\u2709",
    "at": "@",
    "hashtag": "#",
    "percent": "%",
    "quote-left": "\u201C",
    "quote-right": "\u201D",
    "warning": "\u26A0",
    "triangle-exclamation": "\u26A0",
    "question": "?",
    "exclamation": "!",
    "info": "\u24D8",
    "circle-info": "\u24D8",
    "globe": "\u25C9",
    "link": "\u26D3",
    "location-dot": "\u25C9",
    "chart-line": "\u29C8",
    "chart-column": "\u2588",
    "chart-bar": "\u2588",
    "chart-pie": "\u25D4",
    "table": "\u25A9",
    "grid": "\u25A6",
    "gear": "\u2699",
    "lock": "\u25CB",
    "clock": "\u25F7",
    "calendar": "\u25A9",
    "user": "\u25CF",
    "users": "\u25D9",
    "book": "\u25AB",
    "file": "\u25A1",
    "folder": "\u25A1",
    "magnifying-glass": "\u25C9",
    "search": "\u25C9",
    "eye": "\u25C9",
    "pencil": "\u270E",
    "trash": "\u25D8",
    "flask": "\u2697",
    "microscope": "\u25CB",
    "dollar-sign": "$",
    "yen-sign": "\u00A5",
    "wifi": "\u29F6",
    "signal": "\u223F",
    "battery-full": "\u25AE",
    "power-off": "\u23FB",
    "refresh": "\u21BB",
    "rotate": "\u21BB",
    "house": "\u2302",
    "building": "\u25A2",
    "city": "\u25A2",
    "tree": "\u2663",
    "leaf": "\u2766",
    "fire": "\u25B3",
    "droplet": "\u25C7",
    "music": "\u266A",
    "camera": "\u25C9",
    "video": "\u25B6",
    "microphone": "\u25CB",
    "paper-plane": "\u27A4",
    "rocket": "\u27A4",
    "handshake": "\u270B",
    "comments": "\u25D9",
    "comment": "\u25D8",
    "flag": "\u2691",
    "tag": "\u25C9",
    "trophy": "\u25C9",
    "award": "\u25C9",
    "medal": "\u25C9",
    "crown": "\u265B",
    "chess-king": "\u265A",
    "spinner": "\u21BB",
    "sync": "\u21BB",
    "equals": "=",
    "not-equal": "\u2260",
    "greater-than": ">",
    "less-than": "<",
    "divide": "\u00F7",
    "infinity": "\u221E",
    "pi": "\u03C0",
    "square-root-variable": "\u221A",
    "subscript": "\u2082",
    "superscript": "\u00B2",
}


def resolve_icon_name(icon_name: str) -> Optional[str]:
    """Resolve an iconName (optionally ``style:``-prefixed) to a catalog entry."""
    name = icon_name.split(":", 1)[-1] if ":" in icon_name else icon_name
    name = name.strip().lower()
    if name in ICONS:
        return name
    aliased = ICON_ALIASES.get(name)
    if aliased and aliased in ICONS:
        return aliased
    return None


def render_icon_element(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any], root: Optional[Path] = None
) -> None:
    bounds = el["bounds"]
    icon_name = str(el.get("iconName", ""))
    glyph_name = icon_name.split(":", 1)[-1] if ":" in icon_name else icon_name
    colors = theme.get("colors") or {}
    fill = el.get("fill")
    color = RGBColor(0, 0, 0)
    if isinstance(fill, dict):
        resolved = resolve_color_rgba(fill.get("color"), colors)
        if resolved:
            color = resolved[0]
    catalog_name = resolve_icon_name(icon_name)
    if catalog_name:
        vw, vh, path = ICONS[catalog_name]
        shape = _build_path_freeform(slide, bounds, path, (vw, vh), preserve_aspect=True)
        if shape is not None:
            # The freeform already carries the aspect-preserved geometry, so
            # only rotation/flip are applied — do NOT reset width/height here.
            _apply_rotation_flip(shape, el.get("rotation", 0), el.get("flip"))
            icon_fill = fill if isinstance(fill, dict) else {"type": "solid", "color": "#000000"}
            apply_fill(shape, icon_fill, theme)
            apply_line(shape, el.get("border"), theme)
            apply_effects(shape, el, theme)
            _apply_element_opacity(shape, el.get("opacity"))
            return
        # path failed to sample — fall through to glyph/placeholder below
    glyph = ICON_GLYPHS.get(glyph_name)
    if glyph:
        textbox = slide.shapes.add_textbox(
            Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
        )
        _set_transform(textbox, bounds, el.get("rotation", 0), el.get("flip"))
        frame = textbox.text_frame
        frame.word_wrap = False
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        paragraph = frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER
        run = paragraph.add_run()
        run.text = glyph
        run.font.size = Pt(max(6.0, min(bounds[2], bounds[3]) * 0.7))
        run.font.name = font_name(el.get("fontFamily") or "Segoe UI Symbol")
        run.font.color.rgb = color
        opacity = el.get("opacity")
        if isinstance(opacity, (int, float)) and opacity < 1.0:
            _apply_color_alpha(run.font.color, max(0.0, float(opacity)))
        return
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3]),
    )
    apply_fill(shape, el.get("fill"), theme)
    apply_line(shape, el.get("border"), theme)
    log(f"warning: icon '{icon_name}' not in the bundled catalog; rendered as placeholder")


def _cell_border(cell: Any, border_spec: Any, theme: Dict[str, Any]) -> None:
    """Apply a PPTD BorderSpec (null | Border | [tb, lr] | [t, r, b, l])."""
    if border_spec is None:
        return
    colors = theme.get("colors") or {}
    if isinstance(border_spec, list):
        items = list(border_spec)
        if len(items) == 2:
            tb, lr = items[0], items[1]
            edges = {"lnT": tb, "lnB": tb, "lnL": lr, "lnR": lr}
        elif len(items) == 4:
            t, r, b, l = items
            edges = {"lnT": t, "lnB": b, "lnL": l, "lnR": r}
        else:
            log(f"warning: BorderSpec array must have 2 or 4 items, got {len(items)}")
            return
    elif isinstance(border_spec, dict):
        edges = {
            "lnT": border_spec, "lnB": border_spec,
            "lnL": border_spec, "lnR": border_spec,
        }
    else:
        return
    try:
        from lxml import etree

        tc_pr = cell._tc.get_or_add_tcPr()
        for edge in ("lnL", "lnR", "lnT", "lnB"):
            for existing in tc_pr.findall(f"{{{A_NS}}}{edge}"):
                tc_pr.remove(existing)
        for edge, spec in edges.items():
            if not isinstance(spec, dict):
                continue  # null item in the array = no border on that edge
            resolved = resolve_color_rgba(spec.get("color"), colors)
            color = resolved[0] if resolved else RGBColor(0, 0, 0)
            width = spec.get("width", 1)
            ln = etree.SubElement(tc_pr, f"{{{A_NS}}}{edge}")
            ln.set("w", str(int(float(width) * 12700)))
            solid = etree.SubElement(ln, f"{{{A_NS}}}solidFill")
            srgb = etree.SubElement(solid, f"{{{A_NS}}}srgbClr")
            srgb.set("val", str(color))
            if resolved and resolved[1] is not None:
                alpha_el = etree.SubElement(srgb, f"{{{A_NS}}}alpha")
                alpha_el.set(
                    "val", str(int(round(max(0.0, min(1.0, resolved[1])) * 100000)))
                )
            style = spec.get("style", "solid")
            if style == "dash":
                etree.SubElement(ln, f"{{{A_NS}}}prstDash").set("val", "dash")
            elif style == "dot":
                etree.SubElement(ln, f"{{{A_NS}}}prstDash").set("val", "sysDot")
    except Exception as exc:
        log(f"warning: cell border not applied: {exc}")


def render_table_element(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any], root: Optional[Path] = None
) -> None:
    rows = el.get("rows") or []
    if not rows:
        return
    column_count = max(len(row) for row in rows)
    if column_count == 0:
        return
    row_count = len(rows)
    bounds = el["bounds"]
    table_shape = slide.shapes.add_table(
        row_count, column_count, Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
    )
    table = table_shape.table

    column_widths = el.get("columnWidths")
    if column_widths and len(column_widths) == column_count:
        total = sum(float(w) for w in column_widths) or 1
        for index, width in enumerate(column_widths):
            table.columns[index].width = Pt(bounds[2] * float(width) / total)
    row_heights = el.get("rowHeights")
    if row_heights and len(row_heights) == row_count:
        total = sum(float(h) for h in row_heights) or 1
        for index, height in enumerate(row_heights):
            table.rows[index].height = Pt(bounds[3] * float(height) / total)

    table_style = el.get("style")
    if isinstance(table_style, str) and table_style.startswith("$"):
        table_style = (theme.get("tableStyles") or {}).get(table_style[1:])
    if not isinstance(table_style, dict):
        table_style = {}

    first_row_style = table_style.get("firstRowStyle") or {}
    last_row_style = table_style.get("lastRowStyle") or {}
    first_col_style = table_style.get("firstColumnStyle") or {}
    last_col_style = table_style.get("lastColumnStyle") or {}
    cell_style = table_style.get("cellStyle") or {}
    body_styles = table_style.get("bodyStyles") or []

    # Per spec (pptd.md §Table), cells covered by a merged region are omitted
    # from `rows` with no null placeholder. Track covered grid positions and
    # place each cell at its real grid coordinate before merging.
    covered: Set[Tuple[int, int]] = set()
    for row_index, row in enumerate(rows):
        col_cursor = 0
        for cell_data in row:
            while col_cursor < column_count and (row_index, col_cursor) in covered:
                col_cursor += 1
            if col_cursor >= column_count:
                log(
                    f"warning: table row {row_index} has more cells than the grid allows; "
                    "extra cells dropped"
                )
                break
            if not isinstance(cell_data, dict):
                cell_data = {"text": str(cell_data)}
            content = dict(cell_data)
            cell = table.cell(row_index, col_cursor)

            position_style: Dict[str, Any] = {}
            if row_index == 0:
                position_style.update(first_row_style)
            if row_index == row_count - 1:
                position_style.update(last_row_style)
            if col_cursor == 0:
                position_style.update(first_col_style)
            if col_cursor == column_count - 1:
                position_style.update(last_col_style)
            if body_styles and row_index not in (0, row_count - 1):
                body_style = body_styles[(row_index - 1) % len(body_styles)]
                if isinstance(body_style, dict):
                    position_style.update(body_style)

            fill = content.get("fill") or position_style.get("fill") or cell_style.get("fill")
            if fill:
                apply_fill(cell, fill, theme)
            border = (
                content.get("border")
                or position_style.get("border")
                or cell_style.get("border")
            )
            if border is not None:
                _cell_border(cell, border, theme)

            cell_padding = el.get("cellPadding")
            if cell_padding is not None and "padding" not in content:
                content["padding"] = cell_padding
            render_text_frame(cell.text_frame, content, theme)

            row_span = content.get("rowSpan")
            col_span = content.get("colSpan")
            rs = row_span if isinstance(row_span, int) and row_span > 1 else 1
            cs = col_span if isinstance(col_span, int) and col_span > 1 else 1
            rs = min(rs, row_count - row_index)
            cs = min(cs, column_count - col_cursor)
            if rs > 1 or cs > 1:
                try:
                    cell.merge(table.cell(row_index + rs - 1, col_cursor + cs - 1))
                except Exception as exc:
                    log(
                        f"warning: table merge failed at "
                        f"({row_index},{col_cursor}): {exc}"
                    )
            for r in range(row_index, row_index + rs):
                for c in range(col_cursor, col_cursor + cs):
                    covered.add((r, c))
            col_cursor += 1


def render_chart_element(
    slide: Any, el: Dict[str, Any], theme: Dict[str, Any], root: Optional[Path] = None
) -> None:
    try:
        import charts

        charts.render_chart(slide, el, theme, root)
    except ImportError:
        log(f"warning: chart '{el.get('elementId')}' skipped: charts module unavailable")
    except ExportError as exc:
        log(f"warning: chart '{el.get('elementId')}' skipped: {exc}")
    except Exception as exc:
        log(f"warning: chart '{el.get('elementId')}' failed: {exc}")


# ---------------------------------------------------------------------------
# Background / page / deck rendering
# ---------------------------------------------------------------------------

def render_background(
    slide: Any,
    background: Any,
    theme: Dict[str, Any],
    size: List[float],
    root: Path,
) -> None:
    if not isinstance(background, dict):
        background = {"type": "solid", "color": "#FFFFFF"}
    kind = background.get("type")
    if kind == "solid":
        resolved = resolve_color_rgba(
            background.get("color"), theme.get("colors") or {}
        )
        color = resolved[0] if resolved else RGBColor(255, 255, 255)
        rect = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(size[0]), Pt(size[1])
        )
        apply_solid_fill(rect, color, resolved[1] if resolved else None)
        rect.line.fill.background()
    elif kind == "gradient":
        rect = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(size[0]), Pt(size[1])
        )
        apply_fill(rect, background, theme)
        rect.line.fill.background()
    elif kind == "image":
        if background.get("src"):
            try:
                render_image_element(
                    slide,
                    {
                        "bounds": [0, 0, size[0], size[1]],
                        "src": background["src"],
                        "fit": background.get("fit") or {"mode": "cover"},
                        "crop": background.get("crop"),
                    },
                    theme,
                    root,
                )
            except Exception as exc:
                log(f"warning: image background failed: {exc}")


ELEMENT_RENDERERS: Dict[str, Callable[..., None]] = {
    "text": render_text_element,
    "shape": render_shape_element,
    "line": render_line_element,
    "image": render_image_element,
    "icon": render_icon_element,
    "table": render_table_element,
    "chart": render_chart_element,
}


def render_slide(
    prs: Any,
    page_path: Path,
    root: Path,
    theme: Dict[str, Any],
    size: List[float],
) -> None:
    _text, page_data = read_yaml_mapping(page_path)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    render_background(slide, page_data.get("background"), theme, size, root)
    notes = page_data.get("notes")
    if isinstance(notes, str) and notes.strip():
        try:
            slide.notes_slide.notes_text_frame.text = notes.strip()
        except Exception as exc:
            log(f"warning: failed to write speaker notes: {exc}")
    if page_data.get("animations"):
        log("warning: page element animations are not exported to PPTX (limitation)")
    for el in page_data.get("elements", []):
        element_type = el.get("elementType")
        renderer = ELEMENT_RENDERERS.get(element_type)
        if renderer is None:
            log(f"warning: unknown elementType '{element_type}' skipped")
            continue
        try:
            renderer(slide, el, theme, root)
        except Exception as exc:
            log(f"warning: failed to render element '{el.get('elementId')}': {exc}")


def render_deck(source: Path) -> Tuple[Any, Dict[str, Any], List[str]]:
    manifest, data, root = load_deck(source)
    theme = data.get("theme") or {}
    size = data.get("size") or [960, 540]
    if not isinstance(size, list) or len(size) < 2:
        size = [960, 540]

    prs = Presentation()
    prs.slide_width = Pt(float(size[0]))
    prs.slide_height = Pt(float(size[1]))
    if data.get("title"):
        prs.core_properties.title = str(data["title"])

    page_paths: List[str] = []
    for entry in data["pages"]:
        page_file = safe_project_path(root, entry)
        if not page_file.is_file():
            raise ExportError(f"missing page file: {entry}")
        page_paths.append(str(entry))
        render_slide(prs, page_file, root, theme, size)
    return prs, data, page_paths


# ---------------------------------------------------------------------------
# Transition patching and PPTX validation (pure OOXML logic)
# ---------------------------------------------------------------------------

def replace_transition(slide_xml: bytes, transition: str) -> bytes:
    text = slide_xml.decode("utf-8")
    pattern = re.compile(r"<p:transition\b[^>]*(?:/>|>.*?</p:transition>)", re.DOTALL)
    text = pattern.sub("", text)
    if transition == "none":
        return text.encode("utf-8")
    if transition not in TRANSITIONS:
        raise ExportError(
            f"unknown transition '{transition}' (choose from: none, "
            f"{', '.join(sorted(TRANSITIONS))})"
        )
    color_map = re.search(r"<p:clrMapOvr\b[^>]*(?:/>|>.*?</p:clrMapOvr>)", text, re.DOTALL)
    common_slide = re.search(r"<p:cSld\b[^>]*(?:/>|>.*?</p:cSld>)", text, re.DOTALL)
    anchor = color_map or common_slide
    if anchor is None:
        raise ExportError("slide XML has no cSld/clrMapOvr insertion anchor")
    position = anchor.end()
    return (text[:position] + TRANSITIONS[transition] + text[position:]).encode("utf-8")


def root_child_names(slide_xml: bytes) -> List[str]:
    try:
        root = ET.fromstring(slide_xml)
    except ET.ParseError as exc:
        raise ExportError(f"invalid slide XML: {exc}") from exc
    return [child.tag.rsplit("}", 1)[-1] for child in root]


def has_direct_fade_transition(slide_xml: bytes, transition: str = "fade") -> bool:
    """True when the slide's root-level transition matches ``transition``."""
    try:
        root = ET.fromstring(slide_xml)
    except ET.ParseError as exc:
        raise ExportError(f"invalid slide XML: {exc}") from exc
    transition_el = next(
        (child for child in root if child.tag.rsplit("}", 1)[-1] == "transition"), None
    )
    if transition_el is None:
        return False
    expected = _TRANSITION_TAG.get(transition)
    if expected is None:
        return False
    return any(
        child.tag.rsplit("}", 1)[-1] == expected for child in transition_el
    )


def validate_transition_order(slide_xml: bytes, transition: str) -> None:
    names = root_child_names(slide_xml)
    transition_indexes = [index for index, name in enumerate(names) if name == "transition"]
    if transition == "none":
        if transition_indexes:
            raise ExportError("transition=none left a root-level transition")
        return
    if len(transition_indexes) != 1 or not has_direct_fade_transition(slide_xml, transition):
        raise ExportError(
            f"slide does not contain exactly one root-level '{transition}' transition"
        )
    transition_index = transition_indexes[0]
    for required_before in ("cSld", "clrMapOvr"):
        if required_before in names and names.index(required_before) > transition_index:
            raise ExportError(f"{required_before} appears after transition")
    for required_after in ("timing", "extLst"):
        if required_after in names and names.index(required_after) < transition_index:
            raise ExportError(f"{required_after} appears before transition")


def patch_transitions(pptx: Path, transition: str) -> int:
    temporary = pptx.with_name(f".{pptx.name}.{uuid.uuid4().hex}.tmp")
    slide_count = 0
    try:
        with zipfile.ZipFile(pptx, "r") as source, zipfile.ZipFile(temporary, "w") as target:
            target.comment = source.comment
            for info in source.infolist():
                data = source.read(info.filename)
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", info.filename):
                    data = replace_transition(data, transition)
                    slide_count += 1
                target.writestr(info, data, compress_type=info.compress_type)
        if slide_count == 0:
            raise ExportError("exported PPTX contains no slide XML")
        temporary.replace(pptx)
    finally:
        temporary.unlink(missing_ok=True)
    return slide_count


def is_pptx(path: Path) -> bool:
    if not path.is_file():
        return False
    try:
        with zipfile.ZipFile(path) as archive:
            if "ppt/presentation.xml" not in archive.namelist():
                return False
            content_types = archive.read("[Content_Types].xml")
            return PPTX_CONTENT_TYPE.encode("utf-8") in content_types
    except (OSError, KeyError, zipfile.BadZipFile):
        return False


def verify_output(pptx: Path, transition: str, expect_fonts: bool) -> Dict[str, Any]:
    if not is_pptx(pptx):
        raise ExportError(f"output is not a valid PPTX ZIP: {pptx}")
    with zipfile.ZipFile(pptx) as archive:
        broken = archive.testzip()
        if broken:
            raise ExportError(f"PPTX CRC check failed at: {broken}")
        slide_names = [
            name
            for name in archive.namelist()
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)
        ]
        slide_xml = {name: archive.read(name) for name in slide_names}
        for data in slide_xml.values():
            validate_transition_order(data, transition)
        transition_hits = sum(
            has_direct_fade_transition(data, transition) for data in slide_xml.values()
        )
        if transition != "none" and transition_hits != len(slide_names):
            raise ExportError(f"'{transition}' transition was not written to every slide")
        fonts = [
            name
            for name in archive.namelist()
            if name.startswith("ppt/fonts/") and not name.endswith("/")
        ]
        if expect_fonts and not fonts:
            log("note: font embedding is not supported by the local writer")
        return {
            "slides": len(slide_names),
            "transitions": transition_hits,
            "transitionType": transition,
            "fontParts": len(fonts),
            "bytes": pptx.stat().st_size,
        }


# ---------------------------------------------------------------------------
# Export entry point
# ---------------------------------------------------------------------------

def export_pptx(
    source: Path,
    output: Path,
    transition: str,
    embed_fonts: bool,
    force: bool = False,
) -> Dict[str, Any]:
    manifest, _data, _root = load_deck(source)
    output = output.expanduser().resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    if output.exists() and not force:
        raise ExportError(f"output already exists (pass --force to replace it): {output}")

    log(f"manifest: {manifest}")
    log(f"defaults: transition={transition}, embed_fonts={'on' if embed_fonts else 'off'}")
    log("rendering PPTD locally with python-pptx (no Kimi editor dependency)")
    if embed_fonts:
        log("note: font embedding is not supported by the local writer; fonts are referenced by name")

    prs, _data, _pages = render_deck(source)
    prs.save(str(output))

    slide_count = patch_transitions(output, transition)
    summary = verify_output(output, transition, embed_fonts)
    summary["transitionPatchedSlides"] = slide_count
    summary["output"] = str(output)
    summary["note"] = (
        "if this export is a first draft, present it to the human for review "
        "and wait for their verdict (SKILL.md step4 human gate)"
    )
    return summary


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Export a PPTD project to PPTX locally with python-pptx. "
            "Defaults: fade transition."
        )
    )
    parser.add_argument("input", type=Path, help=".pptd manifest or project directory")
    parser.add_argument("--output", "-o", type=Path, help="output .pptx path")
    parser.add_argument(
        "--transition",
        choices=tuple(["none"] + sorted(TRANSITIONS)),
        default="fade",
        help="slide transition written to every slide (default: fade); "
        "also: push, wipe, cover, split, dissolve, zoom, circle, wheel, "
        "blinds, checker, comb, cut, diamond, newsflash, plus, pull, "
        "random-bar, strips, wedge",
    )
    font_group = parser.add_mutually_exclusive_group()
    font_group.add_argument(
        "--embed-fonts",
        dest="embed_fonts",
        action="store_true",
        default=False,
        help="accepted for compatibility; the local writer does not embed fonts",
    )
    font_group.add_argument(
        "--no-embed-fonts",
        dest="embed_fonts",
        action="store_false",
        help="disable font embedding (default)",
    )
    parser.add_argument("--force", action="store_true", help="replace an existing output file")
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    try:
        manifest = find_manifest(args.input)
        output = args.output or manifest.with_suffix(".pptx")
        summary = export_pptx(args.input, output, args.transition, args.embed_fonts, args.force)
    except (ExportError, OSError, subprocess.SubprocessError) as exc:
        print(f"HXMPPT export failed: {exc}", file=sys.stderr)
        return 1
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
