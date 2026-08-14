#!/usr/bin/env python3
"""Local PPTD page preview renderer for visual QA (no Kimi editor dependency).

The previous implementation drove Kimi's public editor to export a page-image
ZIP for visual QA. Since that reverse-engineered path is gone, this script now
renders each page to a JPEG directly from the PPTD project using Pillow, then
stitches all pages into a single overview image a multimodal model can review.

Rendering is intentionally lightweight (a QA preview, not a pixel-perfect
replica): it draws backgrounds (solid/gradient/image), text, common shapes,
images, tables, icon glyphs, and labeled chart placeholder boxes. Chart pixels
are not replicated; chart correctness is verified in the exported PPTX.
Overflow and layout problems remain visible because text is drawn wrapped but
not clipped.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from export_pptx import (  # noqa: E402
    ExportError,
    ICON_GLYPHS,
    RichTextParser,
    _apply_crop_shape,
    _crop_image,
    _fit_image,
    _resolve_image_source,
    ensure_package,
    find_manifest,
    font_name,
    load_deck,
    log,
    read_yaml_mapping,
    resolve_color,
    resolve_color_rgba,
    resolve_text_style,
    safe_project_path,
)

OVERVIEW_COLUMNS = 3
OVERVIEW_THUMB_WIDTH = 640
OVERVIEW_LABEL_HEIGHT = 32
OVERVIEW_GAP = 12

IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".webp"}


def ensure_pillow() -> Tuple[Any, Any, Any]:
    ensure_package("PIL", "pillow")
    from PIL import Image, ImageDraw, ImageFont

    return Image, ImageDraw, ImageFont


# ---------------------------------------------------------------------------
# Font resolution (CJK-capable when available)
# ---------------------------------------------------------------------------

_FONT_CANDIDATES = (
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
    "C:/Windows/Fonts/msyh.ttc",
    "C:/Windows/Fonts/msyh.ttf",
    "C:/Windows/Fonts/simhei.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
)

_BOLD_FONT_CANDIDATES = (
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/Hiragino Sans GB W6.ttc",
    "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    "/System/Library/Fonts/Helvetica Bold.ttf",
    "C:/Windows/Fonts/msyhbd.ttc",
    "C:/Windows/Fonts/msyhbd.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
)


def _load_font(image_font: Any, size: int, bold: bool = False) -> Any:
    candidates = _BOLD_FONT_CANDIDATES if bold else _FONT_CANDIDATES
    for candidate in candidates:
        if os.path.isfile(candidate):
            try:
                return image_font.truetype(candidate, size)
            except Exception:
                continue
    try:
        return image_font.load_default(size=size)
    except TypeError:
        return image_font.load_default()


# ---------------------------------------------------------------------------
# Lightweight page rendering
# ---------------------------------------------------------------------------

def _flatten_text(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r"<br\s*/?>", "\n", text)
    text = re.sub(r"</(?:p|li|h[1-6]|div)>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    return text


def _draw_wrapped_text(
    draw: Any,
    box: Tuple[float, float, float, float],
    text: str,
    font: Any,
    fill: Tuple[int, int, int],
    align: str = "left",
) -> None:
    x, y, w, h = box
    lines: List[str] = []
    for paragraph in text.split("\n"):
        if paragraph == "":
            lines.append("")
            continue
        current = ""
        for word in paragraph:
            candidate = current + word
            if draw.textlength(candidate, font=font) <= w or not current:
                current = candidate
            else:
                lines.append(current)
                current = word
        lines.append(current)

    line_height = font.size * 1.25
    cursor_y = y
    for line in lines:
        if cursor_y + line_height > y + h:
            break
        if line == "":
            cursor_y += line_height
            continue
        line_width = draw.textlength(line, font=font)
        if align == "center":
            line_x = x + (w - line_width) / 2
        elif align == "right":
            line_x = x + (w - line_width)
        else:
            line_x = x
        draw.text((line_x, cursor_y), line, font=font, fill=fill)
        cursor_y += line_height


def _draw_fill(draw: Any, fill: Optional[Dict[str, Any]], theme: Dict[str, Any], box: Tuple[float, float, float, float]) -> Optional[Tuple[int, int, int]]:
    """Return the solid color used, or None (for image fills)."""
    if not isinstance(fill, dict):
        return None
    colors = theme.get("colors") or {}
    kind = fill.get("type")
    if kind == "solid":
        resolved = resolve_color_rgba(fill.get("color"), colors)
        if resolved is None:
            return None
        color = resolved[0]
        if resolved[1] is not None and resolved[1] < 1.0:
            from PIL import Image as PILImageModule

            x0, y0, x1, y1 = [int(round(v)) for v in box]
            overlay = PILImageModule.new(
                "RGB", (max(1, x1 - x0), max(1, y1 - y0)), (color[0], color[1], color[2])
            )
            region = draw._image.crop((x0, y0, x1, y1))
            draw._image.paste(PILImageModule.blend(region, overlay, resolved[1]), (x0, y0))
            # Return None so callers do not redraw an opaque fill over the blend.
            return None
        draw.rectangle(box, fill=(color[0], color[1], color[2]))
        return (color[0], color[1], color[2])
    if kind == "gradient":
        stops = fill.get("stops") or []
        if not stops:
            return None
        first = resolve_color(stops[0].get("color"), colors)
        last = resolve_color(stops[-1].get("color"), colors) if len(stops) > 1 else first
        if first is None or last is None:
            return None
        x0, y0, x1, y1 = box
        angle = float(fill.get("angle", 0)) % 360
        vertical = (45 <= angle < 135) or (225 <= angle < 315)
        reverse = 135 <= angle < 315
        if vertical:
            # vertical gradient (top -> bottom, reversed when coming from below)
            steps = max(2, int(y1 - y0))
            for i in range(steps):
                t = i / (steps - 1)
                t = 1 - t if reverse else t
                color = tuple(int(first[j] + (last[j] - first[j]) * t) for j in range(3))
                draw.line([(x0, y0 + i), (x1, y0 + i)], fill=color)
        else:
            steps = max(2, int(x1 - x0))
            for i in range(steps):
                t = i / (steps - 1)
                t = 1 - t if reverse else t
                color = tuple(int(first[j] + (last[j] - first[j]) * t) for j in range(3))
                draw.line([(x0 + i, y0), (x0 + i, y1)], fill=color)
        return None
    return None


def _draw_rich_text(
    draw: Any,
    image_font: Any,
    box: Tuple[float, float, float, float],
    content: Dict[str, Any],
    theme: Dict[str, Any],
    scale: float,
) -> None:
    """Render a PPTD rich-text element honoring per-run color/font-size/bold.

    Replaces the old flatten-to-plain-text path so QA previews reflect the
    actual PPTX output (inline <span> styles, <strong>, paragraph margins).
    """
    x0, y0, x1, y1 = box
    width = x1 - x0
    style = resolve_text_style(content, theme)
    colors = theme.get("colors") or {}
    default_font_size = float(style.get("fontSize", 18))
    default_color = resolve_color(style.get("color"), colors) or (0, 0, 0)
    paragraphs = RichTextParser().parse(content.get("text", ""))
    cursor_y = float(y0)
    for para in paragraphs:
        attrs = para.get("attrs", {})
        runs = para.get("runs") or [{"text": ""}]
        cursor_y += float(attrs.get("marginTop", 0)) * scale
        if cursor_y >= y1:
            break
        lh_mult = float(attrs.get("lineHeight") or style.get("lineHeight") or 1.25)
        stream: List[Tuple[str, Any, Tuple[int, int, int]]] = []
        for rd in runs:
            if rd.get("text") == "\x0b":
                stream.append(("\n", None, (0, 0, 0)))
                continue
            merged = dict(style)
            for key, value in rd.items():
                if key != "text" and value not in (None, False, ""):
                    merged[key] = value
            fs_raw = merged.get("fontSize", default_font_size)
            if isinstance(fs_raw, str):
                fs_raw = fs_raw.replace("px", "")
            fs = float(fs_raw) * scale
            bold = bool(merged.get("bold"))
            color = resolve_color(merged.get("color"), colors) or default_color
            font = _load_font(image_font, max(6, int(fs)), bold)
            for ch in rd.get("text", ""):
                stream.append((ch, font, color))
        if not stream:
            cursor_y += default_font_size * scale * lh_mult
            continue
        # character-level wrap (CJK-friendly)
        lines: List[List[Tuple[str, Any, Tuple[int, int, int]]]] = [[]]
        for item in stream:
            ch, font, color = item
            if ch == "\n":
                lines.append([])
                continue
            ch_w = draw.textlength(ch, font=font)
            cur_w = sum(draw.textlength(c[0], font=c[1]) for c in lines[-1])
            if lines[-1] and cur_w + ch_w > width:
                lines.append([])
            lines[-1].append(item)
        for line in lines:
            if not line:
                continue
            lh = max((f.size for _, f, _ in line if f is not None), default=default_font_size * scale)
            lh = lh * lh_mult
            if cursor_y + lh > y1:
                break
            lx = x0
            for ch, font, color in line:
                if font is None:
                    continue
                draw.text((lx, cursor_y), ch, font=font, fill=color)
                lx += draw.textlength(ch, font=font)
            cursor_y += lh


def _render_element(
    draw: Any,
    image_cls: Any,
    image_font: Any,
    el: Dict[str, Any],
    theme: Dict[str, Any],
    size: List[float],
    root: Path,
    scale: float,
) -> None:
    element_type = el.get("elementType")
    bounds = [float(v) * scale for v in el["bounds"]]
    box = (bounds[0], bounds[1], bounds[0] + bounds[2], bounds[1] + bounds[3])
    colors = theme.get("colors") or {}

    if element_type == "text":
        content = el.get("content", {})
        _draw_rich_text(draw, image_font, box, content, theme, scale)
    elif element_type == "shape":
        shape_name = el.get("shapeName", "rect")
        fill_color = _draw_fill(draw, el.get("fill"), theme, box)
        border = el.get("border")
        outline = None
        if isinstance(border, dict):
            bc = resolve_color(border.get("color"), colors)
            if bc is not None:
                outline = bc
        if shape_name == "roundRect":
            radius = int(min(bounds[2], bounds[3]) * 0.15)
            draw.rounded_rectangle(box, radius=radius, fill=fill_color, outline=outline)
        elif shape_name == "ellipse":
            draw.ellipse(box, fill=fill_color, outline=outline)
        elif shape_name == "star5":
            import math as _math

            cx, cy = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
            rx, ry = (box[2] - box[0]) / 2, (box[3] - box[1]) / 2
            pts = []
            for i in range(10):
                rad = rx if i % 2 == 0 else rx * 0.45
                ang = -_math.pi / 2 + i * _math.pi / 5
                pts.append((cx + rad * _math.cos(ang), cy + ry / rx * rad * _math.sin(ang)))
            draw.polygon(pts, fill=fill_color, outline=outline)
        else:
            draw.rectangle(box, fill=fill_color, outline=outline)
    elif element_type == "line":
        raw = [float(n) for n in re.findall(r"-?\d+(?:\.\d+)?", el.get("points", ""))]
        if len(raw) >= 4:
            view_box = el.get("viewBox", [1, 1])
            start = (raw[0] * bounds[2] / view_box[0] + bounds[0], raw[1] * bounds[3] / view_box[1] + bounds[1])
            end = (raw[-2] * bounds[2] / view_box[0] + bounds[0], raw[-1] * bounds[3] / view_box[1] + bounds[1])
            border = el.get("border")
            color = (0, 0, 0)
            width = 1
            if isinstance(border, dict):
                bc = resolve_color(border.get("color"), colors)
                if bc is not None:
                    color = bc
                width = int(max(1, float(border.get("width", 1)) * scale))
            draw.line([start, end], fill=color, width=width)
    elif element_type == "image":
        try:
            src = _resolve_image_source(el["src"], root)
            image = image_cls.open(src)
            if image.mode not in ("RGB", "RGBA"):
                image = image.convert("RGBA")
            image = _crop_image(image, el.get("crop"))
            image = _fit_image(image, (int(bounds[2]), int(bounds[3])), (el.get("fit") or {}).get("mode", "cover"))
            image = _apply_crop_shape(image, el.get("cropShape"))
            opacity = el.get("opacity")
            if isinstance(opacity, (int, float)) and opacity < 1.0 and opacity >= 0:
                if image.mode != "RGBA":
                    image = image.convert("RGBA")
                image.putalpha(image.getchannel("A").point(lambda value: int(value * opacity)))
            if image.mode == "RGBA":
                draw._image.paste(image, (int(bounds[0]), int(bounds[1])), image)
            else:
                draw.bitmap((int(bounds[0]), int(bounds[1])), image)
        except Exception as exc:
            log(f"warning: could not render image {el.get('src')}: {exc}")
    elif element_type == "table":
        _render_table(draw, image_font, el, theme, bounds, scale)
    elif element_type == "icon":
        icon_name = str(el.get("iconName", ""))
        glyph_name = icon_name.split(":", 1)[-1] if ":" in icon_name else icon_name
        glyph = ICON_GLYPHS.get(glyph_name)
        if glyph:
            fill = el.get("fill")
            color = (0, 0, 0)
            if isinstance(fill, dict):
                resolved = resolve_color_rgba(fill.get("color"), colors)
                if resolved:
                    color = resolved[0]
            size = max(6, int(min(bounds[2], bounds[3]) * 0.7))
            font = _load_font(image_font, size)
            text_width = draw.textlength(glyph, font=font)
            x = bounds[0] + (bounds[2] - text_width) / 2
            y = bounds[1] + (bounds[3] - size) / 2
            draw.text((x, y), glyph, font=font, fill=color)
        else:
            draw.rectangle(box, outline=(180, 180, 185), fill=(240, 240, 242))
    elif element_type == "chart":
        _render_chart_placeholder(draw, image_font, el, theme, bounds, scale)


def _render_table(
    draw: Any,
    image_font: Any,
    el: Dict[str, Any],
    theme: Dict[str, Any],
    bounds: List[float],
    scale: float,
) -> None:
    rows = el.get("rows") or []
    if not rows:
        return
    column_count = max(len(row) for row in rows)
    row_count = len(rows)
    colors = theme.get("colors") or {}
    column_widths = el.get("columnWidths") or [1 / column_count] * column_count
    row_heights = el.get("rowHeights") or [1 / row_count] * row_count

    x0, y0 = bounds[0], bounds[1]
    x = x0
    col_x = [x0]
    for w in column_widths:
        x += bounds[2] * float(w) / (sum(float(c) for c in column_widths) or 1)
        col_x.append(x)
    y = y0
    row_y = [y0]
    for h in row_heights:
        y += bounds[3] * float(h) / (sum(float(r) for r in row_heights) or 1)
        row_y.append(y)

    table_style = el.get("style")
    if isinstance(table_style, str) and table_style.startswith("$"):
        table_style = (theme.get("tableStyles") or {}).get(table_style[1:])
    if not isinstance(table_style, dict):
        table_style = {}
    first_row_fill = (table_style.get("firstRowStyle") or {}).get("fill")
    body_styles = table_style.get("bodyStyles") or []

    # Skip grid positions covered by earlier rowSpan/colSpan merges (spec:
    # covered cells are omitted from `rows` with no null placeholder).
    covered = set()
    for r, row in enumerate(rows):
        c = 0
        for cell_data in row:
            while c < column_count and (r, c) in covered:
                c += 1
            if c >= column_count:
                break
            if not isinstance(cell_data, dict):
                cell_data = {"text": str(cell_data)}
            box = (col_x[c], row_y[r], col_x[c + 1], row_y[r + 1])
            fill = cell_data.get("fill") or (first_row_fill if r == 0 else None)
            if fill is None and body_styles and r not in (0, row_count - 1):
                body_style = body_styles[(r - 1) % len(body_styles)]
                if isinstance(body_style, dict):
                    fill = body_style.get("fill")
            fill_color = None
            if isinstance(fill, dict) and fill.get("type") == "solid":
                fc = resolve_color(fill.get("color"), colors)
                if fc is not None:
                    fill_color = fc
                    draw.rectangle(box, fill=fc)
            draw.rectangle(box, outline=(200, 200, 205))
            text = _flatten_text(cell_data.get("text", ""))
            if text:
                style = resolve_text_style(cell_data, theme)
                text_color = resolve_color(style.get("color"), colors) or (0, 0, 0)
                font = _load_font(image_font, max(6, int(float(style.get("fontSize", 18)) * scale)))
                _draw_wrapped_text(draw, box, text, font, text_color, "left")
            row_span = cell_data.get("rowSpan")
            col_span = cell_data.get("colSpan")
            rs = row_span if isinstance(row_span, int) and row_span > 1 else 1
            cs = col_span if isinstance(col_span, int) and col_span > 1 else 1
            rs = min(rs, row_count - r)
            cs = min(cs, column_count - c)
            for rr in range(r, r + rs):
                for cc in range(c, c + cs):
                    covered.add((rr, cc))
            c += 1


def _render_chart_placeholder(
    draw: Any,
    image_font: Any,
    el: Dict[str, Any],
    theme: Dict[str, Any],
    bounds: List[float],
    scale: float,
) -> None:
    """Draw a labeled bounding box so chart positions are reviewable in QA.

    The QA preview intentionally does not re-render the chart pixels — the
    real chart is verified in the exported PPTX. The box shows the chart
    title and series types so layout problems (overlap, overflow) stay
    visible.
    """
    x0, y0 = bounds[0], bounds[1]
    x1, y1 = bounds[0] + bounds[2], bounds[1] + bounds[3]
    draw.rectangle((x0, y0, x1, y1), fill=(247, 248, 250), outline=(170, 175, 185))
    series_types = [str(spec.get("type")) for spec in el.get("series") or []]
    title = el.get("title")
    if isinstance(title, dict):
        title = title.get("text")
    label = str(title or "") + (f" [{', '.join(series_types)}]" if series_types else "")
    if label:
        font = _load_font(image_font, max(10, int(12 * scale)))
        draw.text((x0 + 8, y0 + 6), label, font=font, fill=(70, 75, 85))


def render_page(
    page_path: Path,
    theme: Dict[str, Any],
    size: List[float],
    root: Path,
    scale: float,
    image_cls: Any,
    draw_cls: Any,
    image_font: Any,
) -> Any:
    _text, page_data = read_yaml_mapping(page_path)
    width = int(size[0] * scale)
    height = int(size[1] * scale)
    canvas = image_cls.new("RGB", (width, height), (255, 255, 255))
    draw = draw_cls.Draw(canvas)

    background = page_data.get("background")
    if not isinstance(background, dict):
        background = {"type": "solid", "color": "#FFFFFF"}
    if background.get("type") == "image" and background.get("src"):
        try:
            src = _resolve_image_source(background["src"], root)
            image = image_cls.open(src)
            if image.mode not in ("RGB", "RGBA"):
                image = image.convert("RGBA")
            image = _crop_image(image, background.get("crop"))
            image = _fit_image(
                image, (width, height),
                (background.get("fit") or {}).get("mode", "cover"),
            )
            if image.mode == "RGBA":
                canvas.paste(image, (0, 0), image)
            else:
                draw.bitmap((0, 0), image)
        except Exception as exc:
            log(f"warning: could not preview background image: {exc}")
    else:
        _draw_fill(draw, background, theme, (0, 0, width, height))

    for el in page_data.get("elements", []):
        try:
            _render_element(draw, image_cls, image_font, el, theme, size, root, scale)
        except Exception as exc:
            log(f"warning: could not preview element '{el.get('elementId')}': {exc}")
    return canvas


def label_font(image_font: Any) -> Any:
    try:
        return image_font.load_default(size=18)
    except TypeError:
        return image_font.load_default()


def stitch_overview(
    images: Sequence[Path],
    output: Path,
    image_cls: Any,
    draw_cls: Any,
    image_font: Any,
) -> Path:
    thumbs: List[Tuple[str, Any]] = []
    for index, path in enumerate(images, start=1):
        with image_cls.open(path) as opened:
            frame = opened.convert("RGB")
            ratio = OVERVIEW_THUMB_WIDTH / frame.width
            thumb = frame.resize(
                (OVERVIEW_THUMB_WIDTH, max(1, round(frame.height * ratio)))
            )
        thumbs.append((f"P{index}", thumb))

    columns = OVERVIEW_COLUMNS
    rows = math.ceil(len(thumbs) / columns)
    cell_height = OVERVIEW_LABEL_HEIGHT + max(thumb.height for _, thumb in thumbs)
    width = columns * OVERVIEW_THUMB_WIDTH + (columns + 1) * OVERVIEW_GAP
    height = rows * cell_height + (rows + 1) * OVERVIEW_GAP

    overview = image_cls.new("RGB", (width, height), "#e5e7eb")
    draw = draw_cls.Draw(overview)
    font = label_font(image_font)
    for position, (label, thumb) in enumerate(thumbs):
        column = position % columns
        row = position // columns
        x = OVERVIEW_GAP + column * (OVERVIEW_THUMB_WIDTH + OVERVIEW_GAP)
        y = OVERVIEW_GAP + row * (cell_height + OVERVIEW_GAP)
        draw.rectangle(
            (x, y, x + OVERVIEW_THUMB_WIDTH, y + OVERVIEW_LABEL_HEIGHT - 4),
            fill="#111827",
        )
        draw.text((x + 8, y + 5), label, fill="#ffffff", font=font)
        overview.paste(thumb, (x, y + OVERVIEW_LABEL_HEIGHT))

    overview.save(output, "JPEG", quality=85)
    return output


def export_images(
    source: Path,
    output: Path,
    force: bool = False,
    scale: float = 1.5,
) -> Dict[str, Any]:
    _manifest, data, root = load_deck(source)
    theme = data.get("theme") or {}
    size = data.get("size") or [960, 540]
    if not isinstance(size, list) or len(size) < 2:
        size = [960, 540]

    output = output.expanduser().resolve()
    if output.exists() and any(output.iterdir()) and not force:
        raise ExportError(
            f"output directory already exists (pass --force to replace it): {output}"
        )

    image_cls, draw_cls, image_font = ensure_pillow()

    pages_dir = output / "pages"
    pages_dir.mkdir(parents=True, exist_ok=True)
    images: List[Path] = []
    for index, entry in enumerate(data["pages"], start=1):
        page_file = safe_project_path(root, entry)
        if not page_file.is_file():
            raise ExportError(f"missing page file: {entry}")
        log(f"rendering page preview {index}: {entry}")
        canvas = render_page(page_file, theme, size, root, scale, image_cls, draw_cls, image_font)
        target = pages_dir / f"{index}.jpeg"
        canvas.save(target, "JPEG", quality=90)
        images.append(target)

    overview = stitch_overview(images, output / "overview.jpg", image_cls, draw_cls, image_font)

    gate_reminder = (
        "HUMAN GATE (per SKILL.md step4): show this overview to the user and "
        "STOP — end your turn. Do not run final QA or polish pages until the "
        "user approves the draft."
    )
    log(gate_reminder)

    mapping = [
        {"index": index, "image": f"pages/{path.name}", "page": data["pages"][index - 1]}
        for index, path in enumerate(images, start=1)
    ]
    return {
        "pages": len(images),
        "overview": str(overview),
        "output": str(output),
        "images": mapping,
        "reminder": gate_reminder,
    }


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Render PPTD pages locally to images and stitch a QA overview."
    )
    parser.add_argument("input", type=Path, help=".pptd manifest or project directory")
    parser.add_argument(
        "--output",
        "-o",
        type=Path,
        help="output directory (default: <project>/.qa-images)",
    )
    parser.add_argument(
        "--scale",
        type=float,
        default=1.5,
        help="render scale multiplier for page previews (default: 1.5)",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="replace an existing output directory",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    try:
        manifest = find_manifest(args.input)
        output = args.output or manifest.parent / ".qa-images"
        summary = export_images(args.input, output, args.force, args.scale)
    except (ExportError, OSError, subprocess.SubprocessError) as exc:
        print(f"HXMPPT image export failed: {exc}", file=sys.stderr)
        return 1
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
