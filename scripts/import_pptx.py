#!/usr/bin/env python3
"""PPTX -> PPTD converter (best effort, one direction).

Reads an existing .pptx with python-pptx and writes a PPTD v2 project
(manifest + pages/*.page + media/) that the local exporter re-renders.

Covered: slide size, solid/gradient backgrounds, text boxes and shapes with
text (rich runs incl. hyperlinks and bullets), autoshapes (prstGeom with
adjustments and custGeom freeform geometry), straight connectors, pictures
(incl. crop), tables (incl. merged cells), rotation and flip.

Skipped with a warning (listed in the returned summary): charts, groups,
embedded media, curved/elbow connectors and animations (speaker notes are
imported back into the page's notes field).
"""

from __future__ import annotations

import argparse
import html
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from export_pptx import ExportError, log, safe_project_path

import yaml  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.dml.color import MSO_COLOR_TYPE  # noqa: E402
from pptx.enum.dml import MSO_FILL_TYPE, MSO_LINE_DASH_STYLE  # noqa: E402
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.util import Pt  # noqa: E402

ALIGN_MAP = {
    PP_ALIGN.LEFT: "left",
    PP_ALIGN.CENTER: "center",
    PP_ALIGN.RIGHT: "right",
    PP_ALIGN.JUSTIFY: "justify",
    PP_ALIGN.DISTRIBUTE: "distributed",
}

ANCHOR_MAP = {
    MSO_ANCHOR.TOP: "top",
    MSO_ANCHOR.MIDDLE: "middle",
    MSO_ANCHOR.BOTTOM: "bottom",
}

ARROW_TYPE_MAP = {
    "triangle": "arrow",
    "stealth": "stealth",
    "diamond": "diamond",
    "oval": "oval",
}


def _emu_to_pt(value: Any) -> float:
    return round(float(value) / 12700.0, 2)


def _rgb_hex(color_format: Any) -> Optional[str]:
    try:
        if color_format.type == MSO_COLOR_TYPE.RGB:
            return str(color_format.rgb).upper()
    except Exception:
        pass
    return None


def _fill_to_pptd(fill: Any) -> Optional[Dict[str, Any]]:
    """Convert a python-pptx FillFormat to a PPTD Fill dict (or None)."""
    try:
        if fill.type == MSO_FILL_TYPE.SOLID:
            color = _rgb_hex(fill.fore_color)
            if color:
                return {"type": "solid", "color": f"#{color}"}
            return None
        if fill.type == MSO_FILL_TYPE.GRADIENT:
            stops = []
            try:
                for stop in fill.gradient_stops:
                    color = _rgb_hex(stop.color)
                    position = round(float(stop.position), 3)
                    if color:
                        stops.append({"position": position, "color": f"#{color}"})
            except Exception:
                pass
            if len(stops) >= 2:
                gradient = {
                    "type": "gradient",
                    "gradientType": "linear",
                    "stops": stops,
                }
                try:
                    gradient["angle"] = round(float(fill.gradient_angle), 2)
                except Exception:
                    pass
                return gradient
        return None
    except Exception:
        return None


def _line_to_border(line: Any) -> Optional[Dict[str, Any]]:
    try:
        color = _rgb_hex(line.color)
        if color is None:
            return None
        border: Dict[str, Any] = {"style": "solid", "width": 1, "color": f"#{color}"}
        if line.width is not None:
            border["width"] = round(line.width.pt, 2)
        dash = line.dash_style
        if dash == MSO_LINE_DASH_STYLE.DASH:
            border["style"] = "dash"
        elif dash in (MSO_LINE_DASH_STYLE.ROUND_DOT, MSO_LINE_DASH_STYLE.SQUARE_DOT):
            border["style"] = "dot"
        return border
    except Exception:
        return None


def _escape(text: str) -> str:
    return html.escape(text, quote=False)


def _run_to_html(run: Any) -> str:
    try:
        font = run.font
        style_bits = []
        try:
            if font.size is not None:
                style_bits.append(f"font-size:{round(font.size.pt, 2)}px")
        except Exception:
            pass
        color = _rgb_hex(font.color)
        if color:
            style_bits.append(f"color:#{color}")
        try:
            if font.name:
                style_bits.append(f"font-family:{font.name}")
        except Exception:
            pass
        text = _escape(run.text)
        href = None
        try:
            address = run.hyperlink.address
            if address:
                href = address
        except Exception:
            pass
        if href:
            text = f'<a href="{href}">{text}</a>'
        if font.bold:
            text = f"<strong>{text}</strong>"
        if font.italic:
            text = f"<em>{text}</em>"
        if font.underline:
            text = f"<u>{text}</u>"
        if style_bits:
            text = f'<span style="{";".join(style_bits)}">{text}</span>'
        return text
    except Exception:
        return _escape(run.text)


def _paragraph_to_html(paragraph: Any) -> str:
    try:
        runs_html = "".join(_run_to_html(run) for run in paragraph.runs)
        style_bits = []
        align = ALIGN_MAP.get(paragraph.alignment)
        if align:
            style_bits.append(f"text-align:{align}")
        try:
            spacing = paragraph.line_spacing
            if isinstance(spacing, float):
                style_bits.append(f"line-height:{round(spacing, 3)}")
            elif spacing is not None:
                style_bits.append(f"line-height:{round(spacing.pt, 2)}px")
        except Exception:
            pass
        try:
            before = paragraph.space_before
            if before is not None and before.pt:
                style_bits.append(f"margin-top:{round(before.pt, 2)}px")
        except Exception:
            pass
        # left margin from pPr marL (EMU -> px)
        try:
            p_pr = paragraph._p.find(qn("a:pPr"))
            if p_pr is not None and p_pr.get("marL"):
                style_bits.append(
                    f"margin-left:{round(int(p_pr.get('marL')) / 12700.0, 2)}px"
                )
        except Exception:
            pass
        style_attr = f' style="{";".join(style_bits)}"' if style_bits else ""
        body = f"<p{style_attr}>{runs_html}</p>"
        # Bullets: wrap list items in ul/ol so the exporter restores markers.
        try:
            p_pr = paragraph._p.find(qn("a:pPr"))
            if p_pr is not None:
                bu_char = p_pr.find(qn("a:buChar"))
                bu_num = p_pr.find(qn("a:buAutoNum"))
                if bu_char is not None:
                    return f"<ul><li{style_attr}>{runs_html}</li></ul>"
                if bu_num is not None:
                    return f"<ol><li{style_attr}>{runs_html}</li></ol>"
        except Exception:
            pass
        return body
    except Exception:
        return f"<p>{_escape(paragraph.text)}</p>"


def _text_frame_to_text(text_frame: Any) -> str:
    return "".join(_paragraph_to_html(paragraph) for paragraph in text_frame.paragraphs)


def _adjustments_from_shape(shape: Any) -> Optional[List[int]]:
    try:
        av_lst = shape._element.spPr.find(qn("a:prstGeom")).find(qn("a:avLst"))
        if av_lst is None:
            return None
        values = [int(gd.get("val")) for gd in av_lst.findall(qn("a:gd"))]
        return values or None
    except Exception:
        return None


def _custom_path_from_shape(shape: Any) -> Optional[Tuple[str, List[float]]]:
    """Reconstruct an SVG path string + viewBox from a custGeom pathLst."""
    try:
        cust_geom = shape._element.spPr.find(qn("a:custGeom"))
        if cust_geom is None:
            return None
        path_lst = cust_geom.find(qn("a:pathLst"))
        if path_lst is None:
            return None
        contours: List[str] = []
        for path in path_lst.findall(qn("a:path")):
            w = int(path.get("w", 0))
            h = int(path.get("h", 0))
            if w <= 0 or h <= 0:
                continue
            parts: List[str] = []
            for child in path:
                tag = child.tag.rsplit("}", 1)[-1]
                pts = child.findall(qn("a:pt"))
                coords = [(int(p.get("x", 0)), int(p.get("y", 0))) for p in pts]
                if tag == "moveTo" and coords:
                    parts.append(f"M{coords[0][0]},{coords[0][1]}")
                elif tag == "lnTo" and coords:
                    x, y = coords[0]
                    parts.append(f"L{x},{y}")
                elif tag == "cubicBezTo" and len(coords) == 3:
                    (x1, y1), (x2, y2), (x, y) = coords
                    parts.append(f"C{x1},{y1} {x2},{y2} {x},{y}")
                elif tag == "quadBezTo" and len(coords) == 2:
                    (x1, y1), (x, y) = coords
                    parts.append(f"Q{x1},{y1} {x},{y}")
                elif tag == "arcTo" and len(coords) == 2:
                    rx = int(child.get("wR", 0))
                    ry = int(child.get("hR", 0))
                    swing = int(child.get("swAng", 0))
                    large = 1 if abs(swing) > 10800000 else 0
                    sweep = 1 if swing > 0 else 0
                    x, y = coords[1]
                    parts.append(f"A{rx},{ry} 0 {large},{sweep} {x},{y}")
                elif tag == "close":
                    parts.append("Z")
            if parts:
                contours.append(" ".join(parts))
        if contours:
            return " ".join(contours), [float(w), float(h)]
    except Exception:
        pass
    return None


def _element_base(index: int, shape: Any) -> Dict[str, Any]:
    element: Dict[str, Any] = {
        "elementId": f"el-{index}",
        "bounds": [
            _emu_to_pt(shape.left),
            _emu_to_pt(shape.top),
            _emu_to_pt(shape.width),
            _emu_to_pt(shape.height),
        ],
    }
    try:
        rotation = shape.rotation
        if rotation:
            element["rotation"] = round(float(rotation), 2)
    except Exception:
        pass
    try:
        xfrm = shape._element.spPr.find(qn("a:xfrm"))
        if xfrm is not None:
            flips = [xfrm.get("flipH") == "1", xfrm.get("flipV") == "1"]
            if any(flips):
                element["flip"] = flips
    except Exception:
        pass
    return element


def _text_element(index: int, shape: Any, text: str, anchor: Any) -> Dict[str, Any]:
    element = _element_base(index, shape)
    element["elementType"] = "text"
    content: Dict[str, Any] = {"text": text}
    try:
        content["align"] = ["left", ANCHOR_MAP.get(anchor, "top")]
    except Exception:
        pass
    try:
        text_frame = shape.text_frame
        wrap = text_frame.word_wrap
        if wrap is not None:
            content["wrap"] = bool(wrap)
        try:
            body_pr = text_frame._txBody.find(qn("a:bodyPr"))
            if body_pr is not None and body_pr.get("vert") in ("vert", "eaVert"):
                content["textDirection"] = "vertical"
        except Exception:
            pass
    except Exception:
        pass
    element["content"] = content
    return element


def _picture_element(index: int, shape: Any, warnings: List[str]) -> Dict[str, Any]:
    element = _element_base(index, shape)
    element["elementType"] = "image"
    try:
        blob = shape.image.blob
        extension = (shape.image.ext or "png").lower()
        media_name = f"media-{index}.{extension}"
    except Exception:
        warnings.append(f"picture '{shape.name}' has no readable image; skipped")
        raise ValueError("unreadable picture")
    element["src"] = f"media/{media_name}"
    crop: Dict[str, float] = {}
    for key, attr in (
        ("left", "crop_left"), ("top", "crop_top"),
        ("right", "crop_right"), ("bottom", "crop_bottom"),
    ):
        try:
            value = getattr(shape, attr)
            if value:
                crop[key] = round(float(value), 4)
        except Exception:
            pass
    if crop:
        element["crop"] = crop
    element["fit"] = {"mode": "fill"}  # PPTX pictures stretch by default
    return element, blob, media_name  # type: ignore[return-value]


def _shape_element(index: int, shape: Any, warnings: List[str]) -> Dict[str, Any]:
    element = _element_base(index, shape)
    element["elementType"] = "shape"
    prst_geom = shape._element.spPr.find(qn("a:prstGeom"))
    if prst_geom is not None:
        prst = prst_geom.get("prst")
        if prst:
            element["shapeName"] = prst
        adjustments = _adjustments_from_shape(shape)
        if adjustments:
            element["adjustments"] = adjustments
    else:
        custom = _custom_path_from_shape(shape)
        if custom is None:
            warnings.append(f"shape '{shape.name}' has unknown geometry; skipped")
            raise ValueError("unknown geometry")
        element["shapeName"] = "custom"
        element["path"], element["viewBox"] = custom
    fill = _fill_to_pptd(shape.fill)
    if fill:
        element["fill"] = fill
    border = _line_to_border(shape.line)
    if border:
        element["border"] = border
    return element


def _connector_element(index: int, shape: Any, warnings: List[str]) -> Dict[str, Any]:
    element = _element_base(index, shape)
    element["elementType"] = "line"
    try:
        x1, y1 = _emu_to_pt(shape.begin_x), _emu_to_pt(shape.begin_y)
        x2, y2 = _emu_to_pt(shape.end_x), _emu_to_pt(shape.end_y)
    except Exception:
        warnings.append(f"connector '{shape.name}' has no readable endpoints; skipped")
        raise ValueError("no endpoints")
    left, top = min(x1, x2), min(y1, y2)
    width, height = abs(x2 - x1), abs(y2 - y1)
    element["bounds"] = [left, top, max(width, 0.01), max(height, 0.01)]
    element["viewBox"] = [1, 1]
    if width <= 0.01 or height <= 0.01:
        element["points"] = "0,0 1,1"
    else:
        nx1, ny1 = (x1 - left) / width, (y1 - top) / height
        nx2, ny2 = (x2 - left) / width, (y2 - top) / height
        element["points"] = f"{nx1},{ny1} {nx2},{ny2}"
    border = _line_to_border(shape.line)
    if border:
        element["border"] = border
    arrow = [None, None]
    try:
        ln = shape.line._get_or_add_ln()
        head = ln.find(qn("a:headEnd"))
        tail = ln.find(qn("a:tailEnd"))
        if head is not None:
            arrow[0] = ARROW_TYPE_MAP.get(head.get("type"))
        if tail is not None:
            arrow[1] = ARROW_TYPE_MAP.get(tail.get("type"))
    except Exception:
        pass
    if any(arrow):
        element["arrow"] = arrow
    return element


def _table_element(index: int, shape: Any, warnings: List[str]) -> Dict[str, Any]:
    element = _element_base(index, shape)
    element["elementType"] = "table"
    table = shape.table
    row_count = len(table.rows)
    col_count = len(table.columns)
    try:
        widths = [_emu_to_pt(column.width) for column in table.columns]
        total = sum(widths) or 1
        element["columnWidths"] = [round(w / total, 4) for w in widths]
    except Exception:
        pass
    try:
        heights = [_emu_to_pt(row.height) for row in table.rows]
        total = sum(heights) or 1
        element["rowHeights"] = [round(h / total, 4) for h in heights]
    except Exception:
        pass
    rows: List[List[Dict[str, Any]]] = []
    for r in range(row_count):
        row_cells: List[Dict[str, Any]] = []
        for c in range(col_count):
            cell = table.cell(r, c)
            if cell.is_spanned:
                continue  # covered by a merge origin; omitted per PPTD spec
            content: Dict[str, Any] = {}
            if cell.text_frame is not None and cell.text:
                content["text"] = _text_frame_to_text(cell.text_frame)
            span_h = cell.span_height
            span_w = cell.span_width
            if span_h > 1:
                content["rowSpan"] = span_h
            if span_w > 1:
                content["colSpan"] = span_w
            row_cells.append(content)
        rows.append(row_cells)
    element["rows"] = rows
    return element


def _background_to_pptd(slide: Any) -> Optional[Dict[str, Any]]:
    try:
        background = slide.background
        fill = _fill_to_pptd(background.fill)
        if fill:
            return fill
    except Exception:
        pass
    return None


def convert_pptx(source: Path, output: Path, force: bool = False) -> Dict[str, Any]:
    source = source.expanduser().resolve()
    if not source.is_file() or source.suffix.lower() != ".pptx":
        raise ExportError(f"input must be an existing .pptx file: {source}")
    output = output.expanduser().resolve()
    if output.exists() and any(output.iterdir()) and not force:
        raise ExportError(f"output directory already exists (pass --force): {output}")
    pages_dir = output / "pages"
    media_dir = output / "media"
    pages_dir.mkdir(parents=True, exist_ok=True)
    media_dir.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(source))
    size = [_emu_to_pt(prs.slide_width), _emu_to_pt(prs.slide_height)]
    warnings: List[str] = []
    page_paths: List[str] = []
    media_count = 0

    for slide_index, slide in enumerate(prs.slides, start=1):
        page: Dict[str, Any] = {"pageType": "content"}
        try:
            if slide.has_notes_slide:
                notes_text = slide.notes_slide.notes_text_frame.text
                if notes_text and notes_text.strip():
                    page["notes"] = notes_text.strip()
        except Exception:
            pass
        background = _background_to_pptd(slide)
        if background:
            page["background"] = background
        elements: List[Dict[str, Any]] = []
        element_index = 0
        for shape in slide.shapes:
            element_index += 1
            try:
                shape_type = str(shape.shape_type)
                if shape_type.startswith("TEXT_BOX"):
                    # A text box with a visible fill is emitted as a rectangle
                    # behind the text (PPTD text elements carry no fill).
                    fill = _fill_to_pptd(shape.fill)
                    if fill:
                        box_element = _element_base(element_index, shape)
                        box_element["elementType"] = "shape"
                        box_element["shapeName"] = "rect"
                        box_element["fill"] = fill
                        border = _line_to_border(shape.line)
                        if border:
                            box_element["border"] = border
                        elements.append(box_element)
                        element_index += 1
                    if shape.has_text_frame and shape.text:
                        elements.append(
                            _text_element(
                                element_index, shape,
                                _text_frame_to_text(shape.text_frame),
                                shape.text_frame.vertical_anchor,
                            )
                        )
                    continue
                if shape_type.startswith("PICTURE"):
                    element, blob, media_name = _picture_element(element_index, shape, warnings)
                    (media_dir / media_name).write_bytes(blob)
                    media_count += 1
                    elements.append(element)
                    continue
                if shape_type.startswith("TABLE"):
                    elements.append(_table_element(element_index, shape, warnings))
                    continue
                if shape_type.startswith(("CONNECTOR", "LINE")):
                    # python-pptx reports straight/curved/elbow connectors as
                    # MSO_SHAPE_TYPE.LINE; all are imported as 2-point lines.
                    elements.append(_connector_element(element_index, shape, warnings))
                    continue
                if shape_type.startswith(("AUTO_SHAPE", "FREEFORM")):
                    elements.append(_shape_element(element_index, shape, warnings))
                    # PPTD shapes cannot hold text: emit the label separately.
                    try:
                        if shape.has_text_frame and shape.text:
                            element_index += 1
                            elements.append(
                                _text_element(
                                    element_index, shape,
                                    _text_frame_to_text(shape.text_frame),
                                    shape.text_frame.vertical_anchor,
                                )
                            )
                    except Exception:
                        pass
                    continue
                if shape_type.startswith("CHART"):
                    warnings.append(
                        f"slide {slide_index}: chart '{shape.name}' skipped (not imported)"
                    )
                    continue
                if shape_type.startswith("GROUP"):
                    warnings.append(
                        f"slide {slide_index}: group '{shape.name}' skipped (not imported)"
                    )
                    continue
                warnings.append(
                    f"slide {slide_index}: shape '{shape.name}' ({shape_type}) skipped"
                )
            except ValueError:
                element_index -= 1
                continue
            except Exception as exc:
                warnings.append(f"slide {slide_index}: shape '{shape.name}' failed: {exc}")
                element_index -= 1
                continue
        page["elements"] = elements
        page_name = f"{slide_index:02d}.page"
        (pages_dir / page_name).write_text(
            yaml.safe_dump(page, sort_keys=False, allow_unicode=True), encoding="utf-8"
        )
        page_paths.append(f"pages/{page_name}")
        log(f"converted slide {slide_index}: {len(elements)} elements")

    manifest: Dict[str, Any] = {
        "version": "v2",
        "size": size,
        "pages": page_paths,
    }
    try:
        manifest["title"] = prs.core_properties.title or ""
    except Exception:
        pass
    manifest_name = f"{source.stem}.pptd"
    (output / manifest_name).write_text(
        yaml.safe_dump(manifest, sort_keys=False, allow_unicode=True), encoding="utf-8"
    )

    summary: Dict[str, Any] = {
        "slides": len(page_paths),
        "manifest": str(output / manifest_name),
        "pages": str(pages_dir),
        "media": str(media_dir),
        "mediaCount": media_count,
        "skipped": len(warnings),
        "output": str(output),
    }
    for warning in warnings:
        log(f"warning: {warning}")
    return summary


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert an existing .pptx into a PPTD v2 project (best effort)."
    )
    parser.add_argument("input", type=Path, help="input .pptx file")
    parser.add_argument(
        "--output", "-o", type=Path,
        help="output project directory (default: <input-stem>-pptd next to the input)",
    )
    parser.add_argument("--force", action="store_true", help="replace an existing output directory")
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    try:
        output = args.output or Path(
            str(args.input.expanduser().resolve().with_suffix("")) + "-pptd"
        )
        summary = convert_pptx(args.input, output, args.force)
    except (ExportError, OSError) as exc:
        print(f"HXMPPT import failed: {exc}", file=sys.stderr)
        return 1
    import json

    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
