#!/usr/bin/env python3
"""PPTD chart rendering (see reference/pptd.md §5 for the chart schema).

Common chart types (bar / line / area / scatter / bubble / pie / radar) are
rendered as **native** PowerPoint charts through python-pptx, so they stay
fully editable inside PowerPoint. Types OOXML has no native equivalent for
(candlestick / waterfall / heatmap / treemap / sunburst / sankey) — plus
mixed-type combos that python-pptx cannot express in a single chart group —
are rendered to a static PNG via matplotlib and placed as an image element.

The PPTD chart schema follows the ECharts philosophy: every series carries its
own ``type`` and references data columns through ``encode``. This module
validates the common data-integrity constraints from the spec and degrades
gracefully (clear warnings, no crashes) on anything it cannot express.
"""

from __future__ import annotations

import io
import math
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (
    XL_CHART_TYPE,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
    XL_TICK_LABEL_POSITION,
)
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.util import Pt

from export_pptx import (
    ExportError,
    _apply_color_alpha,
    ensure_package,
    font_name,
    log,
    resolve_color_rgba,
)

from pptx.oxml.ns import qn as chart_qn  # noqa: E402

NATIVE_TYPES = ("bar", "line", "area", "scatter", "bubble", "pie", "radar")

# Theme-driven chart series palette: explicit `chart1..chartN` theme tokens
# win; otherwise a deck defining ≥3 brand tokens (primary/secondary/accent/
# seriesAlt...) uses them as the cycle; else the default Tableau 10. This is
# what makes charts match each design system instead of generic AI colors.
_BRAND_TOKEN_ORDER = ("primary", "secondary", "accent", "seriesAlt", "third", "fourth", "fifth")


def _default_series_color(theme: Dict[str, Any], idx: int) -> str:
    palette = _series_palette(theme)
    return palette[idx % len(palette)]


def _series_palette(theme: Dict[str, Any]) -> List[str]:
    colors = theme.get("colors") if isinstance(theme, dict) else None
    if not isinstance(colors, dict):
        return DEFAULT_SERIES_COLORS
    explicit = [colors[f"chart{i}"] for i in range(1, 9) if colors.get(f"chart{i}")]
    if explicit:
        return explicit
    brand = [colors[k] for k in _BRAND_TOKEN_ORDER if colors.get(k)]
    if len(brand) >= 3:
        return brand
    return DEFAULT_SERIES_COLORS

# Tableau 10 palette — high contrast, prints well, no "AI default" look.
DEFAULT_SERIES_COLORS = [
    "#4E79A7",
    "#F28E2B",
    "#59A14F",
    "#E15759",
    "#76B7B2",
    "#EDC948",
    "#B07AA1",
    "#FF9DA7",
    "#9C755F",
    "#BAB0AC",
]

LEGEND_POSITIONS = {
    "top": XL_LEGEND_POSITION.TOP,
    "bottom": XL_LEGEND_POSITION.BOTTOM,
    "left": XL_LEGEND_POSITION.LEFT,
    "right": XL_LEGEND_POSITION.RIGHT,
}


# ---------------------------------------------------------------------------
# Data normalization and validation
# ---------------------------------------------------------------------------

def _chart_frame(el: Dict[str, Any]) -> Tuple[List[str], List[List[Any]], Dict[str, int]]:
    data = el.get("data") or {}
    cols = data.get("cols") or []
    rows = data.get("rows") or []
    if not cols:
        raise ExportError("chart data.cols is missing or empty")
    col_index = {name: idx for idx, name in enumerate(cols)}
    if len(col_index) != len(cols):
        raise ExportError("chart data.cols contains duplicate column names")
    for row_idx, row in enumerate(rows):
        if len(row) != len(cols):
            raise ExportError(
                f"chart data row {row_idx} has {len(row)} cells but {len(cols)} columns"
            )
    return cols, rows, col_index


def _col_values(rows: List[List[Any]], col_index: Dict[str, int], name: str) -> List[Any]:
    if name not in col_index:
        raise ExportError(f"chart encode references unknown column '{name}'")
    idx = col_index[name]
    return [row[idx] for row in rows]


def _to_number(value: Any, col_name: str) -> Optional[float]:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.strip().replace(",", "").replace("%", ""))
        except ValueError:
            raise ExportError(f"non-numeric value in column '{col_name}': {value!r}")
    raise ExportError(f"non-numeric value in column '{col_name}': {value!r}")


def _merge_series_defaults(el: Dict[str, Any]) -> List[Dict[str, Any]]:
    defaults = el.get("seriesDefaults") or {}
    merged: List[Dict[str, Any]] = []
    for spec in el.get("series") or []:
        if not isinstance(spec, dict):
            continue
        base = dict(defaults.get(spec.get("type")) or {})
        base.update(spec)
        merged.append(base)
    return merged


def _resolve_hex_color(value: Any, theme: Dict[str, Any], default: str) -> RGBColor:
    """Resolve a PPTD color (hex / $theme / gradient dict) to an RGBColor."""
    if isinstance(value, dict):  # gradient fills are not expressible natively
        value = None
    resolved = resolve_color_rgba(value, theme.get("colors") or {})
    return resolved[0] if resolved else RGBColor.from_string(default)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def render_chart(
    slide: Any,
    el: Dict[str, Any],
    theme: Dict[str, Any],
    root: Optional[Any] = None,
) -> None:
    bounds = el["bounds"]
    specs = _merge_series_defaults(el)
    if not specs:
        raise ExportError("chart has no series")
    types = sorted({str(spec.get("type")) for spec in specs})
    _warn_ignored_chart_fields(el, specs)

    # Secondary axes (array xAxis/yAxis) cannot be expressed by python-pptx.
    multi_axis = any(
        isinstance(el.get(key), list) and len(el.get(key) or []) > 1
        for key in ("xAxis", "yAxis")
    )
    if len(types) == 1 and types[0] in NATIVE_TYPES and not multi_axis:
        try:
            _render_native(slide, el, specs, theme, bounds, types[0])
        except ExportError as exc:
            # Spec-legal combos python-pptx cannot express (e.g. stacked and
            # unstacked series together) degrade to the image fallback.
            log(f"warning: native chart render failed ({exc}); using image fallback")
            _render_image_chart(slide, el, specs, theme, bounds)
    elif types == ["bar", "line"]:
        # bar+line is the workhorse business combo — render it as ONE native
        # editable chart via XML surgery (line series moved into a c:lineChart
        # group; yAxisIndex: 1 gets a secondary value axis). Any structural
        # failure falls back to the matplotlib image like every other combo.
        try:
            _native_combo(slide, el, specs, theme, bounds)
        except ExportError as exc:
            log(f"warning: native combo render failed ({exc}); using image fallback")
            _render_image_chart(slide, el, specs, theme, bounds)
    else:
        _render_image_chart(slide, el, specs, theme, bounds)


_IGNORED_CHART_FIELDS = (
    "spokeAxis",
    "axisLine",
    "levels",
    "sizeScale",
    "sizeRange",
    "dataFilter",
    "nodeAlign",
    "startAngle",
)


def _warn_ignored_chart_fields(el: Dict[str, Any], specs: List[Dict[str, Any]]) -> None:
    """Warn once per chart about known-but-approximated spec fields."""
    ignored: List[str] = []
    for key in _IGNORED_CHART_FIELDS:
        if el.get(key) is not None:
            ignored.append(key)
    for spec in specs:
        for key in _IGNORED_CHART_FIELDS:
            if spec.get(key) is not None and key not in ignored:
                ignored.append(key)
    if ignored:
        log(
            "warning: chart fields not fully honored by the local writer: "
            + ", ".join(ignored)
        )


# ---------------------------------------------------------------------------
# Native chart rendering (python-pptx)
# ---------------------------------------------------------------------------

def _chart_title_text(el: Dict[str, Any]) -> Optional[str]:
    title = el.get("title")
    if isinstance(title, dict):
        text = title.get("text")
    else:
        text = title
    return str(text) if text else None


def _add_chart_frame(slide: Any, chart_type: Any, chart_data: Any, bounds: List[float]) -> Any:
    return slide.shapes.add_chart(
        chart_type, Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3]), chart_data
    )


def _apply_chart_frame_fill(chart: Any, el: Dict[str, Any], theme: Dict[str, Any]) -> None:
    """Map chart ``fill``/``border`` onto the chartSpace spPr (best effort)."""
    fill = el.get("fill")
    border = el.get("border")
    if not isinstance(fill, dict) and not isinstance(border, dict):
        return
    try:
        from lxml import etree

        from pptx.oxml.ns import qn

        chart_space = chart._chartSpace
        existing = chart_space.find(qn("c:spPr"))
        if existing is not None:
            chart_space.remove(existing)
        sp_pr = etree.SubElement(chart_space, qn("c:spPr"))
        if isinstance(fill, dict) and fill.get("type") == "solid":
            resolved = resolve_color_rgba(fill.get("color"), theme.get("colors") or {})
            if resolved:
                solid = etree.SubElement(sp_pr, qn("a:solidFill"))
                srgb = etree.SubElement(solid, qn("a:srgbClr"))
                srgb.set("val", str(resolved[0]))
                if resolved[1] is not None:
                    alpha = etree.SubElement(srgb, qn("a:alpha"))
                    alpha.set("val", str(int(round(resolved[1] * 100000))))
        elif isinstance(fill, dict):
            etree.SubElement(sp_pr, qn("a:noFill"))
        else:
            etree.SubElement(sp_pr, qn("a:noFill"))
        if isinstance(border, dict):
            resolved = resolve_color_rgba(border.get("color"), theme.get("colors") or {})
            color = resolved[0] if resolved else RGBColor(0, 0, 0)
            ln = etree.SubElement(sp_pr, qn("a:ln"))
            ln.set("w", str(int(float(border.get("width", 1)) * 12700)))
            solid = etree.SubElement(ln, qn("a:solidFill"))
            srgb = etree.SubElement(solid, qn("a:srgbClr"))
            srgb.set("val", str(color))
            style = border.get("style", "solid")
            if style == "dash":
                etree.SubElement(ln, qn("a:prstDash")).set("val", "dash")
            elif style == "dot":
                etree.SubElement(ln, qn("a:prstDash")).set("val", "sysDot")
        # Schema order: spPr sits after c:chart; move it there if needed.
        chart_el = chart_space.find(qn("c:chart"))
        if chart_el is not None:
            chart_space.remove(sp_pr)
            chart_el.addnext(sp_pr)
    except Exception as exc:
        log(f"warning: chart frame fill/border not applied: {exc}")


def _apply_chart_common(
    chart: Any, el: Dict[str, Any], theme: Dict[str, Any], default_legend: bool
) -> None:
    title_text = _chart_title_text(el)
    if title_text:
        chart.has_title = True
        chart.chart_title.text_frame.text = title_text
        title = el.get("title")
        if isinstance(title, dict):
            run = chart.chart_title.text_frame.paragraphs[0].runs[0]
            _apply_text_style_to_run(run, title, theme)
    legend = el.get("legend")
    if isinstance(legend, bool):
        show_legend = legend
        legend_config: Dict[str, Any] = {}
    elif isinstance(legend, dict):
        show_legend = bool(legend.get("show", default_legend))
        legend_config = legend
    else:
        show_legend = default_legend
        legend_config = {}
    chart.has_legend = show_legend
    if show_legend:
        position = LEGEND_POSITIONS.get(str(legend_config.get("position", "bottom")))
        if position is not None:
            chart.legend.include_in_layout = True
            chart.legend.position = position
        _apply_chart_font(chart.legend.font, legend_config, theme)
    _apply_chart_font(chart.font, el, theme)


def _apply_text_style_to_run(run: Any, config: Dict[str, Any], theme: Dict[str, Any]) -> None:
    try:
        if config.get("fontSize"):
            run.font.size = Pt(float(config["fontSize"]))
        if config.get("fontFamily"):
            run.font.name = font_name(config["fontFamily"])
        resolved = resolve_color_rgba(config.get("color"), theme.get("colors") or {})
        if resolved:
            run.font.color.rgb = resolved[0]
            _apply_color_alpha(run.font.color, resolved[1])
    except Exception:
        pass


def _apply_chart_font(font: Any, config: Dict[str, Any], theme: Dict[str, Any]) -> None:
    try:
        if config.get("fontSize"):
            font.size = Pt(float(config["fontSize"]))
        # Locked font: always write 微软雅黑, including the East Asian
        # typeface (c:ea) so CJK labels render correctly.
        name = font_name(config.get("fontFamily"))
        font.name = name
        _set_chart_font_ea(font, name)
        resolved = resolve_color_rgba(config.get("color"), theme.get("colors") or {})
        if resolved:
            font.color.rgb = resolved[0]
    except Exception:
        pass


def _set_chart_font_ea(font: Any, name: str) -> None:
    """Write ``c:ea`` (East Asian typeface) into a chart font's rPr."""
    try:
        from lxml import etree

        from pptx.oxml.ns import qn

        r_pr = font._rPr
        for existing in r_pr.findall(qn("c:ea")):
            r_pr.remove(existing)
        ea = etree.SubElement(r_pr, qn("c:ea"))
        ea.set("typeface", name)
        latin = r_pr.find(qn("c:latin"))
        if latin is not None:
            r_pr.remove(ea)
            latin.addnext(ea)
    except Exception:
        pass


def _apply_native_labels(
    chart: Any, el: Dict[str, Any], specs: List[Dict[str, Any]], theme: Dict[str, Any]
) -> None:
    labels_config: Optional[Dict[str, Any]] = None
    for spec in specs:
        candidate = spec.get("dataLabels")
        if isinstance(candidate, dict) and candidate.get("show"):
            labels_config = candidate
            break
    if labels_config is None:
        candidate = el.get("dataLabels")
        if isinstance(candidate, dict) and candidate.get("show"):
            labels_config = candidate
    if not labels_config:
        return
    try:
        plot = chart.plots[0]
        plot.has_data_labels = True
        labels = plot.data_labels
        content = str(labels_config.get("content", "value"))
        labels.show_value = content == "value"
        labels.show_percentage = content == "percentage"
        labels.show_category_name = content == "category"
        number_format = labels_config.get("numberFormat")
        if number_format:
            labels.number_format = number_format
            labels.number_format_is_linked = False
        _apply_chart_font(labels.font, labels_config, theme)
    except Exception as exc:
        log(f"warning: chart data labels not applied: {exc}")


def _apply_axis_config(axis: Any, config: Any, theme: Dict[str, Any]) -> None:
    if not isinstance(config, dict):
        return
    axis.visible = bool(config.get("show", True))
    grid_line = config.get("gridLine", True)
    if isinstance(grid_line, dict):
        axis.has_major_gridlines = bool(grid_line.get("show", True))
    else:
        axis.has_major_gridlines = bool(grid_line)
    if config.get("show") is False:
        axis.visible = False
    if config.get("reverse"):
        axis.reverse_order = True
    if isinstance(config.get("label"), dict):
        label = config["label"]
        try:
            number_format = label.get("numberFormat")
            if number_format:
                axis.tick_labels.number_format = number_format
                axis.tick_labels.number_format_is_linked = False
            _apply_chart_font(axis.tick_labels.font, label, theme)
        except Exception:
            pass
    elif config.get("label") is False:
        try:
            axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        except Exception:
            pass
    if config.get("min") is not None:
        axis.minimum_scale = float(config["min"])
    if config.get("max") is not None:
        axis.maximum_scale = float(config["max"])
    # Axis line: false hides it; a dict styles it.
    axis_line = config.get("axisLine")
    if axis_line is False:
        try:
            axis.format.line.fill.background()
        except Exception:
            pass
    elif isinstance(axis_line, dict):
        try:
            line_color = axis_line.get("color")
            if line_color:
                resolved = resolve_color_rgba(line_color, theme.get("colors") or {})
                if resolved:
                    axis.format.line.color.rgb = resolved[0]
            if axis_line.get("width"):
                axis.format.line.width = Pt(float(axis_line["width"]))
        except Exception:
            pass
    # Gridline color when specified.
    if isinstance(grid_line, dict) and grid_line.get("color"):
        try:
            resolved = resolve_color_rgba(grid_line.get("color"), theme.get("colors") or {})
            if resolved:
                axis.major_gridlines.format.line.color.rgb = resolved[0]
        except Exception:
            pass
    title = config.get("title")
    if title:
        if isinstance(title, dict):
            title_text = title.get("text")
        else:
            title_text = title
        if title_text:
            axis.has_title = True
            axis.axis_title.text_frame.text = str(title_text)
            if isinstance(title, dict):
                run = axis.axis_title.text_frame.paragraphs[0].runs[0]
                _apply_text_style_to_run(run, title, theme)


def _apply_native_axes(chart: Any, el: Dict[str, Any], theme: Dict[str, Any]) -> None:
    _apply_axis_config(chart.category_axis, el.get("xAxis"), theme)
    _apply_axis_config(chart.value_axis, el.get("yAxis"), theme)


def _apply_series_fill(series: Any, color_value: Any, theme: Dict[str, Any]) -> None:
    resolved = resolve_color_rgba(color_value, theme.get("colors") or {})
    if not resolved:
        return
    series.format.fill.solid()
    series.format.fill.fore_color.rgb = resolved[0]
    _apply_color_alpha(series.format.fill.fore_color, resolved[1])


def _apply_series_line(series: Any, spec: Dict[str, Any], theme: Dict[str, Any]) -> None:
    default = _default_series_color(theme, 0)
    line_value = spec.get("lineColor", default)
    if isinstance(line_value, dict):
        line_value = default
    resolved = resolve_color_rgba(line_value, theme.get("colors") or {})
    if resolved:
        series.format.line.color.rgb = resolved[0]
    width = float(spec.get("width", 2) or 2)
    series.format.line.width = Pt(width)
    style = spec.get("lineStyle", "solid")
    if style == "dash":
        series.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    elif style == "dot":
        series.format.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT


def _render_native(
    slide: Any,
    el: Dict[str, Any],
    specs: List[Dict[str, Any]],
    theme: Dict[str, Any],
    bounds: List[float],
    chart_kind: str,
) -> None:
    cols, rows, col_index = _chart_frame(el)
    if chart_kind == "pie":
        _native_pie(slide, el, specs[0], theme, bounds, rows, col_index)
        return
    if chart_kind == "radar":
        _native_radar(slide, el, specs, theme, bounds, rows, col_index)
        return
    if chart_kind == "scatter":
        _native_xy(slide, el, specs, theme, bounds, rows, col_index, "scatter")
        return
    if chart_kind == "bubble":
        _native_xy(slide, el, specs, theme, bounds, rows, col_index, "bubble")
        return
    _native_category(slide, el, specs, theme, bounds, rows, col_index, chart_kind)


def _apply_series_trendline(series: Any, spec: Dict[str, Any]) -> None:
    """Series-level `trendline: {type, period?}` -> c:trendline XML.

    PowerPoint computes the fitted line itself; the XML only names the type
    (linear / exp / log / movingAvg / power, optional period for movingAvg).
    """
    trendline = spec.get("trendline")
    if not isinstance(trendline, dict):
        return
    kind = str(trendline.get("type", "linear"))
    aliases = {"movingaverage": "movingAvg", "moving-avg": "movingAvg",
               "exponential": "exp", "logarithmic": "log"}
    kind = aliases.get(kind.lower(), kind)
    if kind not in ("linear", "exp", "log", "movingAvg", "power"):
        log(f"warning: unknown trendline type '{trendline.get('type')}' ignored")
        return
    try:
        from lxml import etree

        ser = series._element
        trend_el = etree.Element(chart_qn("c:trendline"))
        ttype = etree.SubElement(trend_el, chart_qn("c:trendlineType"))
        ttype.set("val", kind)
        if kind == "movingAvg":
            period = max(2, int(float(trendline.get("period", 2) or 2)))
            period_el = etree.SubElement(trend_el, chart_qn("c:period"))
            period_el.set("val", str(period))
        anchor = None
        for tag in ("c:errBars", "c:cat", "c:val", "c:smooth"):
            anchor = ser.find(chart_qn(tag))
            if anchor is not None:
                break
        if anchor is not None:
            anchor.addprevious(trend_el)
        else:
            ser.append(trend_el)
    except Exception as exc:
        log(f"warning: trendline not applied: {exc}")


def _native_category(
    slide: Any,
    el: Dict[str, Any],
    specs: List[Dict[str, Any]],
    theme: Dict[str, Any],
    bounds: List[float],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    chart_kind: str,
) -> None:
    first_encode = specs[0].get("encode") or {}
    x_name, y_name = first_encode.get("x"), first_encode.get("y")
    y_values_raw = _col_values(rows, col_index, y_name) if y_name else []

    # Direction (pptd.md §Chart): determined by the axis TYPE — explicit
    # `xAxis.type` / `yAxis.type` win, then data-type inference (string column
    # = category). A numeric column used as categories needs explicit
    # `type: category`.
    x_axis_cfg = el.get("xAxis")
    y_axis_cfg = el.get("yAxis")
    x_type = x_axis_cfg.get("type") if isinstance(x_axis_cfg, dict) else None
    y_type = y_axis_cfg.get("type") if isinstance(y_axis_cfg, dict) else None
    if y_type == "category":
        horizontal = True
    elif x_type == "category":
        horizontal = False
    else:
        horizontal = bool(y_values_raw) and all(
            isinstance(v, str) or v is None for v in y_values_raw
        )
    category_values = y_values_raw if horizontal else (
        _col_values(rows, col_index, x_name) if x_name else []
    )
    categories = [str(v) if v is not None else "" for v in category_values]

    stack_modes = {str(spec.get("stack")) for spec in specs if spec.get("stack")}
    if stack_modes and len(stack_modes) > 1:
        raise ExportError("chart mixes incompatible stack modes; not renderable natively")
    percent = stack_modes == {"percent"}
    if percent and chart_kind not in ("bar", "area"):
        raise ExportError("percent stacking is only defined for bar/area charts")
    stream = stack_modes == {"stream"}
    if stream and chart_kind != "area":
        raise ExportError("stream stacking is only defined for area charts")
    stacked = bool(stack_modes)
    if stacked and any(not spec.get("stack") for spec in specs):
        # Spec allows stacked and unstacked series to coexist (pptd.md §area);
        # python-pptx cannot express that natively — let the image fallback
        # handle it instead of dropping the whole chart.
        raise ExportError("mixing stacked and unstacked series is not renderable natively")

    if chart_kind == "bar":
        if stacked:
            if percent:
                chart_type = (
                    XL_CHART_TYPE.BAR_STACKED_100 if horizontal
                    else XL_CHART_TYPE.COLUMN_STACKED_100
                )
            else:
                chart_type = (
                    XL_CHART_TYPE.BAR_STACKED if horizontal
                    else XL_CHART_TYPE.COLUMN_STACKED
                )
        else:
            chart_type = (
                XL_CHART_TYPE.BAR_CLUSTERED if horizontal
                else XL_CHART_TYPE.COLUMN_CLUSTERED
            )
    elif chart_kind == "line":
        markers = any(isinstance(spec.get("marker"), dict) for spec in specs)
        chart_type = XL_CHART_TYPE.LINE_MARKERS if markers else XL_CHART_TYPE.LINE
    elif chart_kind == "area":
        if stacked:
            if percent:
                chart_type = XL_CHART_TYPE.AREA_STACKED_100
            else:
                chart_type = XL_CHART_TYPE.AREA_STACKED
                if stream:
                    log("warning: area stream stacking approximated as plain stacked area")
        else:
            chart_type = XL_CHART_TYPE.AREA
    else:  # pragma: no cover - guarded by caller
        raise ExportError(f"unsupported native chart type: {chart_kind}")

    chart_data = CategoryChartData()
    chart_data.categories = categories
    for idx, spec in enumerate(specs):
        encode = spec.get("encode") or {}
        values_col = encode.get("x") if horizontal else encode.get("y")
        if not values_col:
            raise ExportError(f"series {idx + 1} is missing an encode column")
        raw_values = _col_values(rows, col_index, values_col)
        values = [_to_number(v, values_col) for v in raw_values]
        name = str(spec.get("name") or values_col)
        chart_data.add_series(name, values)

    graphic_frame = _add_chart_frame(slide, chart_type, chart_data, bounds)
    chart = graphic_frame.chart
    _apply_chart_frame_fill(chart, el, theme)
    _apply_chart_common(chart, el, theme, default_legend=True)
    _apply_native_axes(chart, el, theme)
    _apply_native_labels(chart, el, specs, theme)

    single_unstyled_bar = (
        chart_kind == "bar" and len(specs) == 1 and not specs[0].get("fill")
    )
    for idx, (spec, series) in enumerate(zip(specs, chart.series)):
        default_color = _default_series_color(theme, idx)
        if chart_kind == "bar":
            if not single_unstyled_bar:
                _apply_series_fill(series, spec.get("fill") or default_color, theme)
            _apply_series_trendline(series, spec)
        elif chart_kind == "area":
            area_color = spec.get("areaColor") or spec.get("lineColor") or default_color
            _apply_series_fill(series, area_color, theme)
            _apply_series_line(series, spec, theme)
        elif chart_kind == "line":
            line_color = spec.get("lineColor") or default_color
            spec_line = dict(spec)
            spec_line["lineColor"] = line_color
            _apply_series_line(series, spec_line, theme)
            _apply_series_trendline(series, spec)
            if spec.get("smooth"):
                try:
                    series.smooth = True
                except Exception:
                    pass
            marker = spec.get("marker")
            if isinstance(marker, dict):
                try:
                    series.marker.style = XL_MARKER_STYLE.CIRCLE
                    if marker.get("size"):
                        series.marker.size = int(float(marker["size"]))
                except Exception:
                    pass
    if chart_kind == "bar":
        try:
            plot = chart.plots[0]
            if single_unstyled_bar:
                # one unstyled series: let PowerPoint color each bar differently
                plot.vary_by_categories = True
            bar_width = el.get("barWidth")
            category_gap = el.get("categoryGap")
            if bar_width is not None:
                plot.gap_width = int(round((1.0 - float(bar_width)) * 500))
            elif category_gap is not None:
                cg = max(0.0, min(0.95, float(category_gap)))
                plot.gap_width = int(round(cg / max(0.05, 1.0 - cg) * 100))
            bar_gap = el.get("barGap")
            # ECharts barGap (0..1, gap between same-category bars) maps to
            # PowerPoint overlap (negative = gap); stacked bars must stay at 100.
            if bar_gap is not None and not stacked:
                plot.overlap = int(round(max(-100.0, min(100.0, -float(bar_gap) * 100))))
        except Exception:
            pass


def _native_xy(
    slide: Any,
    el: Dict[str, Any],
    specs: List[Dict[str, Any]],
    theme: Dict[str, Any],
    bounds: List[float],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    chart_kind: str,
) -> None:
    if chart_kind == "scatter":
        chart_data: Any = XyChartData()
        chart_type = XL_CHART_TYPE.XY_SCATTER
    else:
        chart_data = BubbleChartData()
        chart_type = XL_CHART_TYPE.BUBBLE
    series_count = 0
    for idx, spec in enumerate(specs):
        encode = spec.get("encode") or {}
        x_name, y_name = encode.get("x"), encode.get("y")
        if not x_name or not y_name:
            raise ExportError(f"series {idx + 1} needs encode x and y")
        xs = [_to_number(v, x_name) for v in _col_values(rows, col_index, x_name)]
        ys = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
        if chart_kind == "bubble":
            size_name = encode.get("size")
            if not size_name:
                raise ExportError(f"bubble series {idx + 1} needs encode size")
            sizes = [_to_number(v, size_name) for v in _col_values(rows, col_index, size_name)]
        else:
            sizes = None
        triples = [
            (x, y, s if sizes else 0.0)
            for x, y, s in zip(xs, ys, sizes if sizes else [0.0] * len(xs))
            if x is not None and y is not None and (chart_kind != "bubble" or s is not None)
        ]
        if not triples:
            continue
        name = str(spec.get("name") or y_name)
        series_data = chart_data.add_series(name)
        for x, y, size in triples:
            if chart_kind == "scatter":
                series_data.add_data_point(x, y)
            else:
                series_data.add_data_point(x, y, size)
        series_count += 1
    if series_count == 0:
        raise ExportError("chart has no plottable points")
    graphic_frame = _add_chart_frame(slide, chart_type, chart_data, bounds)
    chart = graphic_frame.chart
    _apply_chart_frame_fill(chart, el, theme)
    _apply_chart_common(chart, el, theme, default_legend=True)
    _apply_native_axes(chart, el, theme)
    _apply_native_labels(chart, el, specs, theme)
    for idx, (spec, series) in enumerate(zip(specs, chart.series)):
        default_color = _default_series_color(theme, idx)
        _apply_series_fill(series, spec.get("fill") or default_color, theme)
        marker = spec.get("marker")
        if isinstance(marker, dict) and marker.get("size"):
            try:
                series.marker.size = int(float(marker["size"]))
            except Exception:
                pass


def _native_pie(
    slide: Any,
    el: Dict[str, Any],
    spec: Dict[str, Any],
    theme: Dict[str, Any],
    bounds: List[float],
    rows: List[List[Any]],
    col_index: Dict[str, int],
) -> None:
    encode = spec.get("encode") or {}
    cat_name, val_name = encode.get("category"), encode.get("value")
    if not cat_name or not val_name:
        raise ExportError("pie series needs encode category and value")
    categories = [
        str(v) if v is not None else "" for v in _col_values(rows, col_index, cat_name)
    ]
    values = [_to_number(v, val_name) for v in _col_values(rows, col_index, val_name)]
    chart_data = CategoryChartData()
    chart_data.categories = categories
    chart_data.add_series(str(spec.get("name") or val_name), values)
    inner_radius = float(spec.get("innerRadius") or 0)
    chart_type = XL_CHART_TYPE.DOUGHNUT if inner_radius > 0 else XL_CHART_TYPE.PIE
    graphic_frame = _add_chart_frame(slide, chart_type, chart_data, bounds)
    chart = graphic_frame.chart
    if inner_radius > 0:
        try:
            from lxml import etree

            hole = chart._chartSpace.find(".//" + chart_qn("c:holeSize"))
            if hole is None:
                dough = chart._chartSpace.find(".//" + chart_qn("c:doughnutChart"))
                hole = etree.SubElement(dough, chart_qn("c:holeSize"))
            hole.set("val", str(int(round(inner_radius * 100))))
        except Exception as exc:
            log(f"warning: donut holeSize not applied: {exc}")
    _apply_chart_frame_fill(chart, el, theme)
    _apply_chart_common(chart, el, theme, default_legend=True)
    _apply_native_labels(chart, el, [spec], theme)
    series = chart.series[0]
    fill_value = spec.get("fill")
    if isinstance(fill_value, list):
        for idx, point in enumerate(series.points):
            color_value = fill_value[idx % len(fill_value)]
            resolved = resolve_color_rgba(color_value, theme.get("colors") or {})
            if resolved:
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = resolved[0]
                _apply_color_alpha(point.format.fill.fore_color, resolved[1])
    else:
        resolved = resolve_color_rgba(
            fill_value or _default_series_color(theme, 0), theme.get("colors") or {}
        )
        if resolved:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = resolved[0]
            _apply_color_alpha(series.format.fill.fore_color, resolved[1])


def _fresh_axid() -> str:
    import uuid

    return str(uuid.uuid4().int % 900_000_000 + 100_000_000)


def _axis_dict_config(el: Dict[str, Any], key: str) -> Optional[Dict[str, Any]]:
    """First dict of an axis config that the spec allows as a list."""
    value = el.get(key)
    if isinstance(value, list):
        value = value[0] if value else None
    return value if isinstance(value, dict) else None


def _native_combo(
    slide: Any,
    el: Dict[str, Any],
    specs: List[Dict[str, Any]],
    theme: Dict[str, Any],
    bounds: List[float],
) -> None:
    """bar + line combo as ONE native editable chart via XML surgery.

    python-pptx cannot create combo charts, so all series are first rendered
    as a clustered column chart; the line series' c:ser elements are then
    moved into a new c:lineChart group inside the same plotArea. Series with
    ``yAxisIndex: 1`` get a secondary value axis (right side) via a cloned
    axis pair. Raises ExportError on any structural surprise so the caller
    can fall back to the matplotlib image.
    """
    import copy
    from lxml import etree

    first_encode = specs[0].get("encode") or {}
    x_name = first_encode.get("x")
    if not x_name:
        raise ExportError("combo chart needs a shared category (x) column")
    for idx, spec in enumerate(specs):
        spec_x = (spec.get("encode") or {}).get("x")
        if spec_x not in (None, x_name):
            raise ExportError("combo chart series must share one x column")
        if spec.get("stack"):
            raise ExportError("stacked combo charts are not renderable natively")
        if spec.get("type") == "bar" and int(spec.get("yAxisIndex") or 0) == 1:
            raise ExportError("secondary axis is only supported on line series")
    y_axis_cfg = el.get("yAxis")
    secondary_cfg = None
    if isinstance(y_axis_cfg, list) and len(y_axis_cfg) > 1 and isinstance(y_axis_cfg[1], dict):
        secondary_cfg = y_axis_cfg[1]

    _data, rows, col_index = _chart_frame(el)
    categories = [
        str(v) if v is not None else "" for v in _col_values(rows, col_index, x_name)
    ]
    chart_data = CategoryChartData()
    chart_data.categories = categories
    for idx, spec in enumerate(specs):
        y_name = (spec.get("encode") or {}).get("y")
        if not y_name:
            raise ExportError(f"series {idx + 1} is missing encode y")
        values = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
        chart_data.add_series(str(spec.get("name") or y_name), values)

    graphic_frame = _add_chart_frame(
        slide, XL_CHART_TYPE.COLUMN_CLUSTERED, chart_data, bounds
    )
    chart = graphic_frame.chart

    # Style series BEFORE the surgery (python-pptx series accessors are built
    # from the original single-group layout).
    for idx, (spec, series) in enumerate(zip(specs, chart.series)):
        default_color = _default_series_color(theme, idx)
        if spec.get("type") == "bar":
            _apply_series_fill(series, spec.get("fill") or default_color, theme)
            _apply_series_trendline(series, spec)
        else:
            spec_line = dict(spec)
            spec_line["lineColor"] = spec.get("lineColor") or default_color
            _apply_series_line(series, spec_line, theme)
            _apply_series_trendline(series, spec)

    axis_el = dict(el)
    axis_el["xAxis"] = _axis_dict_config(el, "xAxis")
    axis_el["yAxis"] = _axis_dict_config(el, "yAxis")
    _apply_chart_frame_fill(chart, el, theme)
    _apply_chart_common(chart, el, theme, default_legend=True)
    _apply_native_axes(chart, axis_el, theme)
    _apply_native_labels(chart, el, specs, theme)

    plot_area = chart._chartSpace.find(".//" + chart_qn("c:plotArea"))
    bar_chart = plot_area.find(chart_qn("c:barChart"))
    if bar_chart is None:
        raise ExportError("combo surgery failed: no barChart group")
    primary_ax_ids = [e.get("val") for e in bar_chart.findall(chart_qn("c:axId"))]
    if len(primary_ax_ids) < 2:
        raise ExportError("combo surgery failed: missing primary axis ids")

    # -- secondary axis pair (hidden category axis + right-side value axis) --
    line_axes = list(primary_ax_ids)
    any_line_secondary = any(
        spec.get("type") == "line" and int(spec.get("yAxisIndex") or 0) == 1
        for spec in specs
    )
    mixed_lines = (
        any(spec.get("type") == "line" and int(spec.get("yAxisIndex") or 0) == 1 for spec in specs)
        and any(spec.get("type") == "line" and int(spec.get("yAxisIndex") or 0) == 0 for spec in specs)
    )
    if mixed_lines:
        log("warning: combo line series mix primary/secondary axes; all moved to secondary")
    if any_line_secondary:
        cat_ax = plot_area.find(chart_qn("c:catAx"))
        val_ax = plot_area.find(chart_qn("c:valAx"))
        if cat_ax is None or val_ax is None:
            raise ExportError("combo surgery failed: missing axes to clone")
        new_cat_id, new_val_id = _fresh_axid(), _fresh_axid()
        cat2 = copy.deepcopy(cat_ax)
        val2 = copy.deepcopy(val_ax)
        cat2.find(chart_qn("c:axId")).set("val", new_cat_id)
        cat2.find(chart_qn("c:crossAx")).set("val", new_val_id)
        cat2.find(chart_qn("c:delete")).set("val", "1")
        val2.find(chart_qn("c:axId")).set("val", new_val_id)
        val2.find(chart_qn("c:crossAx")).set("val", new_cat_id)
        val2.find(chart_qn("c:axPos")).set("val", "r")
        val2.find(chart_qn("c:crosses")).set("val", "max")
        for grid in val2.findall(chart_qn("c:majorGridlines")):
            val2.remove(grid)
        if secondary_cfg:
            scaling = val2.find(chart_qn("c:scaling"))
            if scaling is not None:
                if secondary_cfg.get("max") is not None:
                    etree.SubElement(scaling, chart_qn("c:max")).set(
                        "val", str(float(secondary_cfg["max"]))
                    )
                if secondary_cfg.get("min") is not None:
                    etree.SubElement(scaling, chart_qn("c:min")).set(
                        "val", str(float(secondary_cfg["min"]))
                    )
        plot_area.append(cat2)
        plot_area.append(val2)
        line_axes = [new_cat_id, new_val_id]

    # -- move line series into a c:lineChart group --
    line_chart = etree.Element(chart_qn("c:lineChart"))
    etree.SubElement(line_chart, chart_qn("c:grouping")).set("val", "standard")
    etree.SubElement(line_chart, chart_qn("c:varyColors")).set("val", "0")
    ser_elements = bar_chart.findall(chart_qn("c:ser"))
    moved_any = False
    for idx, spec in enumerate(specs):
        if spec.get("type") != "line":
            continue
        ser = ser_elements[idx]
        bar_chart.remove(ser)
        line_chart.append(ser)
        smooth = ser.find(chart_qn("c:smooth"))
        if smooth is None:
            etree.SubElement(ser, chart_qn("c:smooth")).set(
                "val", "1" if spec.get("smooth") else "0"
            )
        moved_any = True
    if not moved_any:
        raise ExportError("combo surgery failed: no line series found")
    markers = any(isinstance(s.get("marker"), dict) for s in specs if s.get("type") == "line")
    etree.SubElement(line_chart, chart_qn("c:marker")).set("val", "1" if markers else "0")
    for ax_id in line_axes:
        etree.SubElement(line_chart, chart_qn("c:axId")).set("val", ax_id)
    bar_chart.addnext(line_chart)

    # bar gap/overlap tuning on the (first) bar plot
    try:
        plot = chart.plots[0]
        bar_gap = el.get("barGap")
        if bar_gap is not None:
            plot.overlap = int(round(max(-100.0, min(100.0, -float(bar_gap) * 100))))
    except Exception:
        pass


def _native_radar(
    slide: Any,
    el: Dict[str, Any],
    specs: List[Dict[str, Any]],
    theme: Dict[str, Any],
    bounds: List[float],
    rows: List[List[Any]],
    col_index: Dict[str, int],
) -> None:
    first_encode = specs[0].get("encode") or {}
    cat_name, _y_name = first_encode.get("category"), first_encode.get("y")
    if not cat_name:
        raise ExportError("radar series needs encode category")
    spokes = [
        str(v) if v is not None else "" for v in _col_values(rows, col_index, cat_name)
    ]
    chart_data = CategoryChartData()
    chart_data.categories = spokes
    for idx, spec in enumerate(specs):
        encode = spec.get("encode") or {}
        y_name = encode.get("y")
        if not y_name:
            raise ExportError(f"radar series {idx + 1} needs encode y")
        values = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
        chart_data.add_series(str(spec.get("name") or y_name), values)
    chart_type = XL_CHART_TYPE.RADAR
    graphic_frame = _add_chart_frame(slide, chart_type, chart_data, bounds)
    chart = graphic_frame.chart
    _apply_chart_frame_fill(chart, el, theme)
    _apply_chart_common(chart, el, theme, default_legend=True)
    _apply_native_labels(chart, el, specs, theme)
    for idx, (spec, series) in enumerate(zip(specs, chart.series)):
        default_color = _default_series_color(theme, idx)
        line_color = spec.get("lineColor") or default_color
        spec_line = dict(spec)
        spec_line["lineColor"] = line_color
        _apply_series_line(series, spec_line, theme)


# ---------------------------------------------------------------------------
# Image fallback rendering (matplotlib)
# ---------------------------------------------------------------------------

_CJK_FONT_CANDIDATES = (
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


def _mpl_import() -> Tuple[Any, Any]:
    ensure_package("matplotlib", "matplotlib")
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    return matplotlib, plt


def _setup_cjk_font(plt: Any) -> None:
    import os

    from matplotlib import font_manager

    for candidate in _CJK_FONT_CANDIDATES:
        if os.path.isfile(candidate):
            try:
                font_manager.fontManager.addfont(candidate)
                name = font_manager.FontProperties(fname=candidate).get_name()
                plt.rcParams["font.sans-serif"] = [name, "DejaVu Sans"]
                break
            except Exception:
                continue
    plt.rcParams["axes.unicode_minus"] = False


def _mpl_figure(bounds: List[float], title: Optional[str]) -> Tuple[Any, Any, Any, Any]:
    matplotlib, plt = _mpl_import()
    _setup_cjk_font(plt)
    scale = 2
    figure, axes = plt.subplots(
        figsize=(bounds[2] / 100.0 * scale, bounds[3] / 100.0 * scale), dpi=100
    )
    figure.patch.set_alpha(0.0)
    if title:
        axes.set_title(title, fontsize=11 * scale, pad=6)
    return matplotlib, plt, figure, axes


def _finish_mpl_figure(slide: Any, figure: Any, plt: Any, bounds: List[float]) -> None:
    buffer = io.BytesIO()
    figure.savefig(
        buffer, format="png", dpi=220, bbox_inches="tight",
        pad_inches=0.05, transparent=True,
    )
    plt.close(figure)
    buffer.seek(0)
    slide.shapes.add_picture(
        buffer, Pt(bounds[0]), Pt(bounds[1]), Pt(bounds[2]), Pt(bounds[3])
    )


def _render_image_chart(
    slide: Any,
    el: Dict[str, Any],
    specs: List[Dict[str, Any]],
    theme: Dict[str, Any],
    bounds: List[float],
) -> None:
    cols, rows, col_index = _chart_frame(el)
    types = sorted({str(spec.get("type")) for spec in specs})
    matplotlib, plt, figure, axes = _mpl_figure(bounds, _chart_title_text(el))
    try:
        if types == ["candlestick"] or (
            "candlestick" in types and set(types) <= {"candlestick", "bar", "line", "area"}
        ):
            _mpl_candlestick(figure, axes, specs, rows, col_index, theme)
        elif types == ["waterfall"]:
            _mpl_waterfall(figure, axes, specs[0], rows, col_index, theme)
        elif types == ["heatmap"]:
            _mpl_heatmap(figure, axes, specs[0], rows, col_index, theme)
        elif types == ["treemap"]:
            _mpl_treemap(figure, axes, specs[0], rows, col_index, theme)
        elif types == ["sunburst"]:
            _mpl_sunburst(figure, axes, specs[0], rows, col_index, theme)
        elif types == ["sankey"]:
            _mpl_sankey(figure, axes, specs[0], rows, col_index, theme)
        else:
            _mpl_mixed_cartesian(figure, axes, specs, rows, col_index, theme)
    except Exception as exc:
        plt.close(figure)
        raise ExportError(f"matplotlib chart rendering failed: {exc}") from exc
    _finish_mpl_figure(slide, figure, plt, bounds)


def _mpl_resolve(value: Any, theme: Dict[str, Any], default: str) -> str:
    if isinstance(value, dict):
        value = None
    resolved = resolve_color_rgba(value, theme.get("colors") or {})
    return f"#{resolved[0]}" if resolved else default


def _mpl_mixed_cartesian(
    figure: Any,
    axes: Any,
    specs: List[Dict[str, Any]],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    theme: Dict[str, Any],
) -> None:
    x_name = None
    for spec in specs:
        encode = spec.get("encode") or {}
        candidate = encode.get("x") or encode.get("y")
        if candidate:
            x_name = candidate
            break
    categories = [str(v) if v is not None else "" for v in _col_values(rows, col_index, x_name)]
    positions = list(range(len(categories)))
    for idx, spec in enumerate(specs):
        kind = spec.get("type")
        encode = spec.get("encode") or {}
        default = _default_series_color(theme, idx)
        if kind == "bar":
            y_name = encode.get("y")
            values = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
            axes.bar(
                positions,
                [v if v is not None else 0 for v in values],
                color=_mpl_resolve(spec.get("fill"), theme, default),
                label=str(spec.get("name") or y_name),
            )
        elif kind == "line":
            y_name = encode.get("y")
            values = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
            style = spec.get("lineStyle", "solid")
            linestyle = {"solid": "-", "dash": "--", "dot": ":"}.get(style, "-")
            axes.plot(
                positions,
                values,
                color=_mpl_resolve(spec.get("lineColor"), theme, default),
                linestyle=linestyle,
                linewidth=float(spec.get("width", 2) or 2),
                label=str(spec.get("name") or y_name),
            )
        elif kind == "area":
            y_name = encode.get("y")
            values = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
            axes.fill_between(
                positions,
                [v if v is not None else 0 for v in values],
                color=_mpl_resolve(spec.get("areaColor") or spec.get("lineColor"), theme, default),
                alpha=0.6,
                label=str(spec.get("name") or y_name),
            )
        elif kind in ("scatter", "bubble"):
            x_col, y_col = encode.get("x"), encode.get("y")
            xs = [_to_number(v, x_col) for v in _col_values(rows, col_index, x_col)]
            ys = [_to_number(v, y_col) for v in _col_values(rows, col_index, y_col)]
            sizes = None
            if kind == "bubble":
                size_col = encode.get("size")
                raw_sizes = [_to_number(v, size_col) for v in _col_values(rows, col_index, size_col)]
                # Keep x/y/size triples aligned: drop points with a null size.
                triples = [
                    (x, y, max(0.0, s))
                    for x, y, s in zip(xs, ys, raw_sizes)
                    if x is not None and y is not None and s is not None
                ]
                xs = [t[0] for t in triples]
                ys = [t[1] for t in triples]
                sizes = [t[2] for t in triples] or None
            else:
                pairs = [(x, y) for x, y in zip(xs, ys) if x is not None and y is not None]
                xs = [p[0] for p in pairs]
                ys = [p[1] for p in pairs]
            axes.scatter(
                xs,
                ys,
                s=sizes,
                color=_mpl_resolve(spec.get("fill"), theme, default),
                label=str(spec.get("name") or y_col),
            )
        else:
            log(f"warning: chart type '{kind}' not supported in mixed mode; skipped")
    if any(spec.get("type") in ("bar", "line", "area", "scatter", "bubble") for spec in specs):
        axes.set_xticks(positions)
        axes.set_xticklabels(categories)
    if axes.get_legend_handles_labels()[0]:
        axes.legend(loc="best")
    axes.grid(axis="y", linestyle="--", alpha=0.3)


def _mpl_candlestick(
    figure: Any,
    axes: Any,
    specs: List[Dict[str, Any]],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    theme: Dict[str, Any],
) -> None:
    cand = next(spec for spec in specs if spec.get("type") == "candlestick")
    encode = cand.get("encode") or {}
    x_name = encode.get("x")
    categories = [str(v) if v is not None else "" for v in _col_values(rows, col_index, x_name)]
    highs = [_to_number(v, encode["high"]) for v in _col_values(rows, col_index, encode["high"])]
    lows = [_to_number(v, encode["low"]) for v in _col_values(rows, col_index, encode["low"])]
    closes = [_to_number(v, encode["close"]) for v in _col_values(rows, col_index, encode["close"])]
    open_name = encode.get("open")
    opens = (
        [_to_number(v, open_name) for v in _col_values(rows, col_index, open_name)]
        if open_name
        else None
    )
    up_color = _mpl_resolve((cand.get("upBars") or {}).get("fill"), theme, "#E15759")
    down_color = _mpl_resolve((cand.get("downBars") or {}).get("fill"), theme, "#4E79A7")
    wick_color = _mpl_resolve(
        (cand.get("wickStyle") or {}).get("color"), theme, "#666666"
    )
    from matplotlib.patches import Rectangle

    for i in range(len(categories)):
        high, low, close = highs[i], lows[i], closes[i]
        if high is None or low is None or close is None:
            continue
        axes.vlines(i, low, high, color=wick_color, linewidth=1)
        if opens is not None and opens[i] is not None:
            body_color = up_color if close >= opens[i] else down_color
            axes.add_patch(
                Rectangle(
                    (i - 0.35, min(opens[i], close)),
                    0.7,
                    abs(close - opens[i]),
                    facecolor=body_color,
                    edgecolor=body_color,
                    zorder=3,
                )
            )
        else:
            axes.plot(i, close, marker="o", markersize=4, color=wick_color, zorder=3)
    # Overlay series (bar / line / area) sharing the same category axis.
    for idx, spec in enumerate(specs):
        if spec.get("type") == "candlestick":
            continue
        encode = spec.get("encode") or {}
        y_name = encode.get("y")
        values = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
        default = _default_series_color(theme, idx)
        if spec.get("type") == "line":
            axes.plot(
                range(len(categories)),
                values,
                color=_mpl_resolve(spec.get("lineColor"), theme, default),
                linewidth=float(spec.get("width", 2) or 2),
                label=str(spec.get("name") or y_name),
            )
        elif spec.get("type") == "bar":
            axes.bar(
                range(len(categories)),
                [v if v is not None else 0 for v in values],
                color=_mpl_resolve(spec.get("fill"), theme, default),
                label=str(spec.get("name") or y_name),
                alpha=0.5,
            )
    axes.set_xticks(range(len(categories)))
    axes.set_xticklabels(categories)
    if axes.get_legend_handles_labels()[0]:
        axes.legend(loc="best")
    axes.grid(axis="y", linestyle="--", alpha=0.3)


def _mpl_waterfall(
    figure: Any,
    axes: Any,
    spec: Dict[str, Any],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    theme: Dict[str, Any],
) -> None:
    encode = spec.get("encode") or {}
    x_name, y_name = encode.get("x"), encode.get("y")
    categories = [str(v) if v is not None else "" for v in _col_values(rows, col_index, x_name)]
    values = [_to_number(v, y_name) for v in _col_values(rows, col_index, y_name)]
    total_name = encode.get("isTotal")
    totals: List[bool]
    if total_name:
        raw_totals = _col_values(rows, col_index, total_name)
        for value in raw_totals:
            if value is not None and not isinstance(value, bool):
                raise ExportError(
                    f"waterfall isTotal column '{total_name}' only accepts bool or null; "
                    f"got {value!r}"
                )
        totals = [bool(v) if v is not None else False for v in raw_totals]
    else:
        totals = [False] * len(values)
    total_color = _mpl_resolve(
        (spec.get("totalBars") or {}).get("fill"), theme, "#4E79A7"
    )
    increase_color = _mpl_resolve(
        (spec.get("increaseBars") or {}).get("fill"), theme, "#59A14F"
    )
    decrease_color = _mpl_resolve(
        (spec.get("decreaseBars") or {}).get("fill"), theme, "#E15759"
    )
    bottoms: List[float] = []
    running = 0.0
    for value, total_flag in zip(values, totals):
        value = value or 0.0
        if total_flag:
            bottoms.append(0.0)
            running = value
        else:
            bottoms.append(running)
            running += value
    colors = [
        total_color if totals[i] else (increase_color if (values[i] or 0) >= 0 else decrease_color)
        for i in range(len(values))
    ]
    axes.bar(
        range(len(categories)),
        [v if v is not None else 0 for v in values],
        bottom=bottoms,
        color=colors,
    )
    # connector lines between consecutive totals
    for i in range(1, len(values)):
        if totals[i]:
            axes.plot(
                [i - 1 + 0.4, i - 0.4],
                [bottoms[i - 1] + (values[i - 1] or 0), bottoms[i - 1] + (values[i - 1] or 0)],
                color="#999999",
                linewidth=0.8,
            )
    axes.set_xticks(range(len(categories)))
    axes.set_xticklabels(categories)
    axes.grid(axis="y", linestyle="--", alpha=0.3)


def _mpl_heatmap(
    figure: Any,
    axes: Any,
    spec: Dict[str, Any],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    theme: Dict[str, Any],
) -> None:
    import numpy as np
    from matplotlib.colors import LinearSegmentedColormap

    encode = spec.get("encode") or {}
    x_name, y_name, v_name = encode.get("x"), encode.get("y"), encode.get("value")
    x_raw = [v for v in _col_values(rows, col_index, x_name) if v is not None]
    y_raw = [v for v in _col_values(rows, col_index, y_name) if v is not None]
    x_order = list(dict.fromkeys(str(v) for v in x_raw))
    y_order = list(dict.fromkeys(str(v) for v in y_raw))
    x_index = {name: i for i, name in enumerate(x_order)}
    y_index = {name: i for i, name in enumerate(y_order)}
    matrix = np.full((len(y_order), len(x_order)), np.nan)
    for row in rows:
        x_val, y_val = row[col_index[x_name]], row[col_index[y_name]]
        if x_val is None or y_val is None:
            continue
        value = _to_number(row[col_index[v_name]], v_name)
        if value is not None:
            matrix[y_index[str(y_val)], x_index[str(x_val)]] = value
    scheme = spec.get("colorScheme") or ["#FFFFFF", "#4E79A7"]
    colors = [
        _mpl_resolve(c, theme, "#FFFFFF" if i == 0 else "#4E79A7")
        for i, c in enumerate(scheme)
    ]
    valid = matrix[~np.isnan(matrix)]
    scale_cfg = spec.get("colorScale") or {}
    domain = scale_cfg.get("domain")
    if not domain:
        domain = [float(np.nanmin(valid)) if len(valid) else 0.0,
                  float(np.nanmax(valid)) if len(valid) else 1.0]
    scale_type = str(scale_cfg.get("type", "linear"))
    if scale_type == "diverging" and len(colors) >= 3:
        # Diverging scale: three colors aligned at the midpoint (0 when the
        # domain straddles it, else the domain center).
        d0, d1 = float(domain[0]), float(domain[1])
        mid = 0.0 if d0 <= 0 <= d1 else (d0 + d1) / 2.0
        position = 0.5 if d1 == d0 else (mid - d0) / (d1 - d0)
        color_map = LinearSegmentedColormap.from_list(
            "pptd-heat-div",
            [(0.0, colors[0]), (position, colors[1]), (1.0, colors[2])],
        )
    else:
        color_map = LinearSegmentedColormap.from_list("pptd-heat", colors)
    image = axes.imshow(
        matrix, cmap=color_map, aspect="auto", vmin=domain[0], vmax=domain[1]
    )
    axes.set_xticks(range(len(x_order)))
    axes.set_xticklabels(x_order)
    axes.set_yticks(range(len(y_order)))
    axes.set_yticklabels(y_order)
    colorbar_cfg = spec.get("colorbar")
    if not isinstance(colorbar_cfg, bool) or colorbar_cfg:
        figure.colorbar(image, ax=axes, fraction=0.03)
    labels = spec.get("dataLabels")
    if isinstance(labels, dict) and labels.get("show"):
        for yi in range(len(y_order)):
            for xi in range(len(x_order)):
                value = matrix[yi, xi]
                if not np.isnan(value):
                    axes.text(xi, yi, str(value), ha="center", va="center", fontsize=8)


def _build_tree(
    categories: List[str], values: List[Optional[float]], parents: List[Any]
) -> List[Dict[str, Any]]:
    nodes: Dict[str, Dict[str, Any]] = {}
    for name, value, parent in zip(categories, values, parents):
        if name in nodes:
            continue
        nodes[name] = {
            "name": name,
            "value": value or 0.0,
            "parent": str(parent) if parent else None,
            "children": [],
        }
    roots: List[Dict[str, Any]] = []
    for name, node in nodes.items():
        parent = node["parent"]
        if parent and parent in nodes:
            nodes[parent]["children"].append(node)
        else:
            roots.append(node)
    if not roots and nodes:
        roots = list(nodes.values())
    return roots


def _node_weight(node: Dict[str, Any]) -> float:
    if node["children"]:
        weight = sum(_node_weight(child) for child in node["children"])
        if weight <= 0:
            weight = node["value"] or 0.0
        return weight
    return node["value"] or 0.0


def _squarify_layout(sizes: List[float]) -> List[Tuple[float, float, float, float]]:
    """Squarified treemap layout (Bruls et al.) in the unit square."""
    sizes = [max(0.0, s) for s in sizes]
    total = sum(sizes)
    if not sizes or total <= 0:
        return []
    sizes = [s / total for s in sizes]
    rects: List[Tuple[float, float, float, float]] = []

    def _worst(row: List[float], length: float) -> float:
        row_sum = sum(row)
        row_max = max(row) if row else 0.0
        row_min = min(row) if row else 0.0
        if row_sum <= 0 or length <= 0 or row_min <= 0:
            return float("inf")
        s2 = row_sum * row_sum
        return max((length * length * row_max) / s2, s2 / (length * length * row_min))

    queue = list(sizes)
    x, y, w, h = 0.0, 0.0, 1.0, 1.0
    while queue:
        side = min(w, h)
        row = [queue.pop(0)]
        while queue:
            candidate = row + [queue[0]]
            if _worst(candidate, side) <= _worst(row, side):
                row.append(queue.pop(0))
            else:
                break
        row_sum = sum(row)
        if w >= h:
            row_w = row_sum / h if h > 0 else 0.0
            for size in row:
                rect_h = size / row_w if row_w > 0 else 0.0
                rects.append((x, y, row_w, rect_h))
                y += rect_h
            x += row_w
            w -= row_w
        else:
            row_h = row_sum / w if w > 0 else 0.0
            for size in row:
                rect_w = size / row_h if row_h > 0 else 0.0
                rects.append((x, y, rect_w, row_h))
                x += rect_w
            y += row_h
            h -= row_h
    return rects


def _shift_lightness(hex_color: str, delta: float) -> str:
    """Shift the HSL lightness of #RRGGBB by ``delta`` (percentage points)."""
    hex_color = hex_color.lstrip("#")
    r = int(hex_color[0:2], 16) / 255.0
    g = int(hex_color[2:4], 16) / 255.0
    b = int(hex_color[4:6], 16) / 255.0
    max_c, min_c = max(r, g, b), min(r, g, b)
    lightness = (max_c + min_c) / 2.0
    new_lightness = max(0.0, min(1.0, lightness + delta / 100.0))
    if max_c == min_c:
        h = s = 0.0
    else:
        d = max_c - min_c
        s = d / (2.0 - max_c - min_c) if lightness > 0.5 else d / (max_c + min_c)
        if max_c == r:
            h = ((g - b) / d) % 6
        elif max_c == g:
            h = (b - r) / d + 2
        else:
            h = (r - g) / d + 4
        h /= 6.0
    if s == 0:
        r = g = b = new_lightness
    else:
        def _hue_to_rgb(p: float, q: float, t: float) -> float:
            if t < 0:
                t += 1
            if t > 1:
                t -= 1
            if t < 1 / 6:
                return p + (q - p) * 6 * t
            if t < 1 / 2:
                return q
            if t < 2 / 3:
                return p + (q - p) * (2 / 3 - t) * 6
            return p

        q = (
            new_lightness * (1 + s)
            if new_lightness < 0.5
            else new_lightness + s - new_lightness * s
        )
        p = 2 * new_lightness - q
        r = _hue_to_rgb(p, q, h + 1 / 3)
        g = _hue_to_rgb(p, q, h)
        b = _hue_to_rgb(p, q, h - 1 / 3)
    return "#{:02X}{:02X}{:02X}".format(
        int(round(r * 255)), int(round(g * 255)), int(round(b * 255))
    )


def _mpl_treemap(
    figure: Any,
    axes: Any,
    spec: Dict[str, Any],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    theme: Dict[str, Any],
) -> None:
    from matplotlib.patches import Rectangle

    encode = spec.get("encode") or {}
    cat_name, val_name = encode.get("category"), encode.get("value")
    parent_name = encode.get("parent")
    categories = [
        str(v) if v is not None else "" for v in _col_values(rows, col_index, cat_name)
    ]
    values = [_to_number(v, val_name) for v in _col_values(rows, col_index, val_name)]
    parents = (
        _col_values(rows, col_index, parent_name) if parent_name else [None] * len(categories)
    )
    roots = _build_tree(categories, values, parents)

    fill = spec.get("fill")
    if isinstance(fill, list) and fill and isinstance(fill[0], list):
        per_level = fill  # 2-D form: cycle roots x levels
    elif isinstance(fill, list):
        per_level = [fill]
    else:
        per_level = None

    rects: List[Tuple[str, Tuple[float, float, float, float], int, int]] = []

    def _layout(
        nodes: Sequence[Dict[str, Any]],
        x: float,
        y: float,
        w: float,
        h: float,
        depth: int,
        root_index: int,
    ) -> None:
        sizes = [_node_weight(node) for node in nodes]
        layout = _squarify_layout(sizes)
        for node, rect in zip(nodes, layout):
            rx, ry, rw, rh = rect
            abs_rect = (x + rx * w, y + ry * h, rw * w, rh * h)
            rects.append((node["name"], abs_rect, depth, root_index))
            if node["children"]:
                _layout(
                    node["children"],
                    abs_rect[0],
                    abs_rect[1],
                    abs_rect[2],
                    abs_rect[3],
                    depth + 1,
                    root_index,
                )

    for root_index, root in enumerate(roots):
        _layout([root], 0.0, 0.0, 1.0, 1.0, 0, root_index)

    def _color_for(depth: int, root_index: int) -> str:
        if per_level is not None:
            level_colors = per_level[root_index % len(per_level)]
            if depth < len(level_colors):
                return _mpl_resolve(
                    level_colors[depth],
                    theme,
                    _default_series_color(theme, root_index),
                )
            base = _mpl_resolve(
                level_colors[-1],
                theme,
                _default_series_color(theme, root_index),
            )
        else:
            base = _mpl_resolve(
                fill,
                theme,
                _default_series_color(theme, root_index),
            )
        if depth > 0:
            base = _shift_lightness(base, -10 * depth)
        return base

    for name, rect, depth, root_index in rects:
        color = _color_for(depth, root_index)
        axes.add_patch(
            Rectangle(
                (rect[0], 1 - rect[1] - rect[3]),
                rect[2],
                rect[3],
                facecolor=color,
                edgecolor="white",
                linewidth=0.8,
            )
        )
        labels = spec.get("dataLabels")
        if not (isinstance(labels, dict) and labels.get("show") is False):
            axes.text(
                rect[0] + rect[2] / 2,
                1 - rect[1] - rect[3] / 2,
                name,
                ha="center",
                va="center",
                fontsize=8,
                color="white",
            )
    axes.set_xlim(0, 1)
    axes.set_ylim(0, 1)
    axes.axis("off")


def _mpl_sunburst(
    figure: Any,
    axes: Any,
    spec: Dict[str, Any],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    theme: Dict[str, Any],
) -> None:
    from matplotlib.patches import Wedge

    encode = spec.get("encode") or {}
    cat_name, val_name = encode.get("category"), encode.get("value")
    parent_name = encode.get("parent")
    categories = [
        str(v) if v is not None else "" for v in _col_values(rows, col_index, cat_name)
    ]
    values = [_to_number(v, val_name) for v in _col_values(rows, col_index, val_name)]
    parents = (
        _col_values(rows, col_index, parent_name) if parent_name else [None] * len(categories)
    )
    roots = _build_tree(categories, values, parents)
    fill = spec.get("fill")
    fill_list = fill if isinstance(fill, list) else [fill]
    fill_list = [f for f in fill_list if f is not None] or _series_palette(theme)
    max_depth = 0

    def _measure(node: Dict[str, Any], depth: int) -> None:
        nonlocal max_depth
        max_depth = max(max_depth, depth)
        for child in node["children"]:
            _measure(child, depth + 1)

    for root in roots:
        _measure(root, 0)
    max_depth = max(max_depth, 1)

    def _draw(
        nodes: Sequence[Dict[str, Any]],
        depth: int,
        start_deg: float,
        end_deg: float,
        root_index: int,
    ) -> None:
        span = end_deg - start_deg
        nodes_weight = sum(_node_weight(node) for node in nodes) or 1.0
        for node in nodes:
            weight = _node_weight(node)
            share = weight / nodes_weight
            node_end = start_deg + share * span
            color = _mpl_resolve(
                fill_list[root_index % len(fill_list)],
                theme,
                _default_series_color(theme, root_index),
            )
            if depth > 0:
                color = _shift_lightness(color, -8 * depth)
            axes.add_patch(
                Wedge(
                    (0, 0),
                    depth + 1,
                    90 - node_end,
                    90 - start_deg,
                    width=1.0,
                    facecolor=color,
                    edgecolor="white",
                    linewidth=0.6,
                )
            )
            labels = spec.get("dataLabels")
            if not (isinstance(labels, dict) and labels.get("show") is False):
                mid = (start_deg + node_end) / 2.0
                angle = math.radians(90 - mid)
                label_r = depth + 0.5
                axes.text(
                    label_r * math.cos(angle),
                    label_r * math.sin(angle),
                    node["name"],
                    ha="center",
                    va="center",
                    fontsize=7,
                    color="white",
                )
            if node["children"]:
                _draw(node["children"], depth + 1, start_deg, node_end, root_index)
            start_deg = node_end

    axes.set_xlim(-max_depth - 0.5, max_depth + 0.5)
    axes.set_ylim(-max_depth - 0.5, max_depth + 0.5)
    axes.set_aspect("equal")
    axes.axis("off")
    for root_index, root in enumerate(roots):
        _draw([root], 0, 0.0, 360.0, root_index)


def _mpl_sankey(
    figure: Any,
    axes: Any,
    spec: Dict[str, Any],
    rows: List[List[Any]],
    col_index: Dict[str, int],
    theme: Dict[str, Any],
) -> None:
    from matplotlib.patches import PathPatch
    from matplotlib.path import Path

    encode = spec.get("encode") or {}
    source_name, target_name, flow_name = (
        encode.get("source"),
        encode.get("target"),
        encode.get("flow"),
    )
    edges: List[Tuple[str, str, float]] = []
    node_order: List[str] = []
    for row in rows:
        source, target = row[col_index[source_name]], row[col_index[target_name]]
        if source is None or target is None:
            continue
        flow = _to_number(row[col_index[flow_name]], flow_name) or 0.0
        edges.append((str(source), str(target), flow))
        for node in (str(source), str(target)):
            if node not in node_order:
                node_order.append(node)
    # Longest-path layering gives a stable DAG layout.
    layer = {node: 0 for node in node_order}
    for _ in range(len(node_order) + 1):
        changed = False
        for source, target, _flow in edges:
            if layer[target] < layer[source] + 1:
                layer[target] = layer[source] + 1
                changed = True
        if not changed:
            break
    max_layer = max(layer.values()) if layer else 0
    flow_sum = {node: 0.0 for node in node_order}
    for source, target, flow in edges:
        flow_sum[source] += flow
        flow_sum[target] += flow
    x_pos = {
        node: 0.08 + 0.84 * (layer[node] / max_layer if max_layer else 0.0)
        for node in node_order
    }
    y_pos: Dict[str, Tuple[float, float]] = {}
    for level in range(max_layer + 1):
        members = [node for node in node_order if layer[node] == level]
        total_flow = sum(flow_sum[node] for node in members) or 1.0
        cursor = 0.08
        for node in members:
            height = max(0.02, 0.84 * flow_sum[node] / total_flow)
            y_pos[node] = (cursor, cursor + height)
            cursor += height + 0.04
    fill = spec.get("fill")
    fill_map: Dict[str, str] = {}
    for idx, node in enumerate(node_order):
        if isinstance(fill, dict):
            color_value = fill.get(node) or _default_series_color(theme, idx)
        elif isinstance(fill, list):
            color_value = fill[idx % len(fill)] if fill else _default_series_color(theme, idx)
        else:
            color_value = fill
        fill_map[node] = _mpl_resolve(
            color_value, theme, _default_series_color(theme, idx)
        )
    # Stack ribbons inside each node column: track how much of the column
    # height is already consumed by earlier edges (outgoing and incoming
    # separately), so multiple edges sharing a node no longer overlap.
    out_cursor = {node: 0.0 for node in node_order}
    in_cursor = {node: 0.0 for node in node_order}
    for source, target, flow in edges:
        if flow <= 0:
            continue
        x0, x1 = x_pos[source], x_pos[target]
        y0a, y0b = y_pos[source]
        y1a, y1b = y_pos[target]
        source_flow = flow_sum[source] or 1.0
        total_flow = flow_sum[target] or 1.0
        # Share of the source/target column consumed by this ribbon, offset
        # below the ribbons drawn before it.
        y0_share = flow / source_flow
        y1_share = flow / total_flow
        y0_bottom = y0a + (y0b - y0a) * out_cursor[source]
        y0_top = y0_bottom + (y0b - y0a) * y0_share
        y1_bottom = y1a + (y1b - y1a) * in_cursor[target]
        y1_top = y1_bottom + (y1b - y1a) * y1_share
        out_cursor[source] += y0_share
        in_cursor[target] += y1_share
        ribbon = _ribbon_polygon(
            x0 + 0.02, y0_bottom, y0_top, x1 - 0.02, y1_bottom, y1_top
        )
        patch = PathPatch(Path(ribbon, [Path.MOVETO, Path.CURVE4, Path.CURVE4, Path.CURVE4, Path.LINETO, Path.CURVE4, Path.CURVE4, Path.CURVE4, Path.CLOSEPOLY]), facecolor=fill_map[source], alpha=0.45, edgecolor="none")
        axes.add_patch(patch)
    for node in node_order:
        y0, y1 = y_pos[node]
        axes.add_patch(
            PathPatch(
                Path(
                    [
                        (x_pos[node] - 0.015, y0),
                        (x_pos[node] + 0.015, y0),
                        (x_pos[node] + 0.015, y1),
                        (x_pos[node] - 0.015, y1),
                        (x_pos[node] - 0.015, y0),
                    ],
                    [Path.MOVETO, Path.LINETO, Path.LINETO, Path.LINETO, Path.CLOSEPOLY],
                ),
                facecolor=fill_map[node],
                edgecolor="none",
            )
        )
        axes.text(x_pos[node], (y0 + y1) / 2, node, ha="center", va="center", fontsize=7)
    axes.set_xlim(0, 1)
    axes.set_ylim(0, 1)
    axes.axis("off")


def _ribbon_polygon(
    x0: float, y0a: float, y0b: float, x1: float, y1a: float, y1b: float
) -> List[Tuple[float, float]]:
    """Ribbon outline with cubic-Bezier top/bottom edges for a Sankey flow."""
    cx0, cx1 = x0 + (x1 - x0) / 3.0, x0 + 2 * (x1 - x0) / 3.0
    return [
        (x0, y0a),
        (cx0, y0a),
        (cx1, y1a),
        (x1, y1a),
        (x1, y1b),
        (cx1, y1b),
        (cx0, y0b),
        (x0, y0b),
        (x0, y0a),
    ]
