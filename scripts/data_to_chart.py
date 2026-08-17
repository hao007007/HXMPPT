#!/usr/bin/env python3
"""Turn a data file into a ready-to-paste PPTD chart element.

Reads CSV / JSON / XLSX, infers column semantics (numeric / categorical /
date), recommends a chart type with the reasoning, and emits a `elementType:
chart` YAML block that follows reference/pptd.md. The block is printed to
stdout; pass --output to also write it to a file.

Usage:
  python3 scripts/data_to_chart.py sales.csv
  python3 scripts/data_to_chart.py report.xlsx --sheet Q3 --title "Q3 revenue"
  python3 scripts/data_to_chart.py metrics.json --type line --y revenue,cost

Chart type is inferred from the data shape (see _recommend_chart); override
with --type. Generated series colors reference deck theme tokens ($primary,
$accent) so the chart inherits the deck's palette; multi-series charts omit
explicit colors and fall back to the renderer's default palette.

XLSX support needs openpyxl, auto-installed on first use (opt out with
HXMPPT_NO_INSTALL=1, same as matplotlib for exotic charts).
"""

from __future__ import annotations

import argparse
import csv
import datetime as _dt
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from export_pptx import ExportError, ensure_package, log  # noqa: E402

# --- column-name vocabularies ------------------------------------------------

_OHLC_SETS = [
    {"open", "high", "low", "close"},
    {"开盘", "最高", "最低", "收盘"},
    {"开盘价", "最高价", "最低价", "收盘价"},
]
_FLOW_PAIRS = [("source", "target"), ("from", "to"), ("来源", "去向"), ("来源", "目标")]
_PARENT_NAMES = {"parent", "parentdept", "上级", "父级", "部门"}
_VALUE_HINTS = {
    "value", "values", "amount", "count", "users", "sales", "revenue", "budget",
    "数值", "数量", "金额", "用户数", "销售额", "收入", "预算",
}
_DATE_NAME_HINTS = ("date", "time", "month", "day", "year", "quarter", "week",
                    "日期", "时间", "月份", "年度", "季度", "周")
_MONTH_WORDS = {
    "jan", "january", "feb", "february", "mar", "march", "apr", "april",
    "may", "jun", "june", "jul", "july", "aug", "august", "sep", "september",
    "oct", "october", "nov", "november", "dec", "december",
    "一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月",
    "十月", "十一月", "十二月",
}
_TOTAL_MARKERS = ("total", "subtotal", "sum", "合计", "小计", "总计")

_THEME_SERIES_COLORS = ["$primary", "$accent", "$third", "$fourth", "$fifth"]
_QUARTER_RE = re.compile(r"^(19|20)\d{2}[Qq][1-4]$")
_YYYY_MM_RE = re.compile(r"^(19|20)\d{2}[-/年.](0?[1-9]|1[0-2])月?$")


class DataError(RuntimeError):
    pass


# --- input parsing -----------------------------------------------------------

def _to_number(value: Any) -> Optional[float]:
    """Coerce a cell to float, tolerating %, thousands separators, currency."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text.lower() in ("null", "none", "na", "n/a", "-", "—", "–"):
        return None
    cleaned = re.sub(r"[%,\s¥￥$€£]", "", text)
    if re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", cleaned):
        try:
            number = float(cleaned)
            if "%" in text:
                number /= 100.0
            return number
        except ValueError:
            return None
    return None


def _looks_like_date(value: Any) -> bool:
    if isinstance(value, (_dt.datetime, _dt.date)):
        return True
    if not isinstance(value, str):
        return False
    text = value.strip().lower()
    if not text:
        return False
    try:
        _dt.date.fromisoformat(text[:10])
        return True
    except ValueError:
        pass
    if _QUARTER_RE.match(text) or _YYYY_MM_RE.match(text):
        return True
    if text in _MONTH_WORDS:
        return True
    return False


def _cell_to_yaml(value: Any) -> Any:
    number = _to_number(value)
    if number is not None and not isinstance(value, str):
        if number.is_integer() and abs(number) < 1e15:
            return int(number)
        return number
    if isinstance(value, str):
        stripped = value.strip()
        if _to_number(stripped) is not None and re.search(r"\d", stripped):
            coerced = _to_number(stripped)
            if coerced is not None and coerced.is_integer() and abs(coerced) < 1e15:
                return int(coerced)
            return coerced
        return stripped if stripped else None
    if value is None:
        return None
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.isoformat()[:10]
    return str(value)


def read_csv_table(path: Path) -> Tuple[List[str], List[List[Any]]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = [row for row in csv.reader(handle) if any(cell.strip() for cell in row)]
    if not rows:
        raise DataError(f"{path.name}: file is empty")
    header = [cell.strip() for cell in rows[0]]
    body = rows[1:]
    width = len(header)
    normalized = []
    for row in body:
        row = list(row[:width]) + [""] * (width - len(row))
        normalized.append([_cell_to_yaml(cell) for cell in row])
    return header, normalized


def read_json_table(path: Path) -> Tuple[List[str], List[List[Any]]]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(payload, dict) and isinstance(payload.get("data"), (list, dict)):
        payload = payload["data"]
    if isinstance(payload, dict) and isinstance(payload.get("cols"), list) and isinstance(payload.get("rows"), list):
        cols = [str(c) for c in payload["cols"]]
        rows = [[_cell_to_yaml(cell) for cell in row] for row in payload["rows"]]
        return cols, rows
    if isinstance(payload, dict):
        # column-oriented {col: [values...]}
        cols = list(payload.keys())
        lengths = {len(v) for v in payload.values() if isinstance(v, list)}
        if lengths and lengths == {max(lengths)}:
            length = max(lengths)
            rows = []
            for index in range(length):
                rows.append([
                    _cell_to_yaml(payload[c][index]) if isinstance(payload[c], list) and index < len(payload[c]) else None
                    for c in cols
                ])
            return [str(c) for c in cols], rows
        raise DataError("JSON object must have cols/rows keys, or be a dict of equal-length lists")
    if isinstance(payload, list) and payload and all(isinstance(item, dict) for item in payload):
        cols: List[str] = []
        for item in payload:
            for key in item.keys():
                if key not in cols:
                    cols.append(key)
        rows = [[_cell_to_yaml(item.get(c)) for c in cols] for item in payload]
        return cols, rows
    raise DataError("JSON must be a list of objects, {cols, rows}, or a dict of column arrays")


def read_xlsx_table(path: Path, sheet: Optional[str]) -> Tuple[List[str], List[List[Any]]]:
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        ensure_package("openpyxl", "openpyxl")
        import openpyxl
    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        worksheet = workbook[sheet] if sheet else workbook.active
        matrix = [list(row) for row in worksheet.iter_rows(values_only=True)]
    finally:
        workbook.close()
    matrix = [row for row in matrix if any(cell is not None and str(cell).strip() for cell in row)]
    if not matrix:
        raise DataError(f"{path.name}: no data rows")
    header = [str(cell).strip() if cell is not None else "" for cell in matrix[0]]
    width = len(header)
    body = []
    for row in matrix[1:]:
        row = list(row[:width]) + [None] * (width - len(row))
        body.append([_cell_to_yaml(cell) for cell in row])
    return header, body


def read_table(path: Path, sheet: Optional[str]) -> Tuple[List[str], List[List[Any]]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return read_csv_table(path)
    if suffix == ".json":
        return read_json_table(path)
    if suffix in (".xlsx", ".xlsm"):
        return read_xlsx_table(path, sheet)
    raise DataError(f"unsupported input format '{suffix}' (expected .csv / .json / .xlsx)")


# --- column typing & recommendation ------------------------------------------

def infer_columns(cols: List[str], rows: List[List[Any]]) -> Dict[str, str]:
    """Return {column: 'numeric' | 'date' | 'categorical'}."""
    kinds: Dict[str, str] = {}
    for index, name in enumerate(cols):
        values = [row[index] for row in rows if index < len(row) and row[index] is not None]
        if not values:
            kinds[name] = "categorical"
            continue
        numeric = sum(1 for v in values if _to_number(v) is not None)
        dateish = sum(1 for v in values if _looks_like_date(v))
        lowered = name.lower()
        name_hints_date = any(h in lowered for h in _DATE_NAME_HINTS)
        if dateish / len(values) >= 0.6 and (name_hints_date or dateish == len(values)):
            kinds[name] = "date"
        elif numeric / len(values) >= 0.7:
            kinds[name] = "numeric"
        else:
            kinds[name] = "categorical"
    return kinds


def _find(columns: List[str], names: Sequence[str]) -> Optional[str]:
    lowered = {c.lower(): c for c in columns}
    for name in names:
        if name.lower() in lowered:
            return lowered[name.lower()]
    return None


def _pick_numeric(cols: List[str], kinds: Dict[str, str], exclude: Sequence[str]) -> List[str]:
    return [c for c in cols if kinds[c] == "numeric" and c not in exclude]


def _unique_values(rows: List[List[Any]], cols: List[str], name: str) -> List[Any]:
    index = cols.index(name)
    seen = []
    for row in rows:
        value = row[index]
        if value is not None and value not in seen:
            seen.append(value)
    return seen


def _totals_present(rows: List[List[Any]], cols: List[str], category: str) -> bool:
    values = [str(v).lower() for v in _unique_values(rows, cols, category)]
    return any(any(marker in v for marker in _TOTAL_MARKERS) for v in values)


def _ordered_categories(values: List[Any]) -> bool:
    texts = [str(v).lower() for v in values]
    return sum(1 for t in texts if _looks_like_date(t)) >= max(1, len(texts) // 2)


def _recommend_chart(
    cols: List[str], rows: List[List[Any]], kinds: Dict[str, str]
) -> Tuple[str, Dict[str, Any], str]:
    """Return (chart_type, plan, reason). plan keys: x/y/category/value/..."""
    lowered = [c.lower() for c in cols]
    numeric_cols = [c for c in cols if kinds[c] == "numeric"]
    date_cols = [c for c in cols if kinds[c] == "date"]
    cat_cols = [c for c in cols if kinds[c] == "categorical"]

    # 1. OHLC → candlestick
    for ohlc in _OHLC_SETS:
        if ohlc.issubset(set(lowered)):
            actual = {c: cols[lowered.index(c)] for c in ohlc}
            x = date_cols[0] if date_cols else (cat_cols[0] if cat_cols else cols[0])
            plan = {"x": x, "open": actual["open"], "high": actual["high"],
                    "low": actual["low"], "close": actual["close"]}
            return "candlestick", plan, "columns contain a full OHLC (open/high/low/close) set"

    # 2. source→target→flow → sankey
    for source_name, target_name in _FLOW_PAIRS:
        source = _find(cols, [source_name])
        target = _find(cols, [target_name])
        flow = _find(cols, list(_VALUE_HINTS)) or (numeric_cols[0] if numeric_cols else None)
        if source and target and flow and len(rows) >= 3:
            plan = {"source": source, "target": target, "flow": flow}
            return "sankey", plan, f"'{source}'/'{target}' form a flow relation with numeric '{flow}'"

    # 3. parent/child + value → treemap
    parent = _find(cols, list(_PARENT_NAMES))
    value_col = _find(cols, list(_VALUE_HINTS)) or (numeric_cols[0] if numeric_cols else None)
    if parent and value_col and cat_cols:
        child = next((c for c in cat_cols if c != parent), None)
        if child:
            parent_values = set(_unique_values(rows, cols, parent))
            child_values = set(_unique_values(rows, cols, child))
            if child_values & parent_values or None in parent_values:
                plan = {"category": child, "value": value_col, "parent": parent}
                return "treemap", plan, f"'{child}' values nest under '{parent}' (hierarchy detected)"

    # 4. dense two-categorical matrix + numeric → heatmap
    if len(cat_cols) >= 2 and numeric_cols:
        first, second = cat_cols[0], cat_cols[1]
        u1 = len(_unique_values(rows, cols, first))
        u2 = len(_unique_values(rows, cols, second))
        if u1 >= 3 and u2 >= 3 and len(rows) >= max(8, int(u1 * u2 * 0.5)):
            plan = {"x": first, "y": second, "value": numeric_cols[0]}
            return "heatmap", plan, (
                f"'{first}' x '{second}' forms a dense {u1}x{u2} grid of numeric '{numeric_cols[0]}'"
            )

    # 5. date + numeric → line
    if date_cols and numeric_cols:
        plan = {"x": date_cols[0], "y": numeric_cols}
        return "line", plan, f"'{date_cols[0]}' is a time axis with {len(numeric_cols)} numeric series"

    # 6. numeric-only table → scatter / bubble
    if not cat_cols and not date_cols and len(numeric_cols) >= 2:
        if len(numeric_cols) >= 3:
            plan = {"x": numeric_cols[0], "y": numeric_cols[1], "size": numeric_cols[2]}
            return "bubble", plan, "three numeric columns (x, y, size)"
        plan = {"x": numeric_cols[0], "y": numeric_cols[1]}
        return "scatter", plan, "two numeric columns with no category axis"

    # 7. categorical + numeric family
    if cat_cols and numeric_cols:
        category = cat_cols[0]
        values = _unique_values(rows, cols, category)
        numbers = [_to_number(v) for row in rows for v in [row[cols.index(numeric_cols[0])]]]
        numbers = [n for n in numbers if n is not None]
        all_positive = bool(numbers) and all(n > 0 for n in numbers)
        if _totals_present(rows, cols, category):
            plan = {"x": category, "y": numeric_cols[0]}
            return "waterfall", plan, f"'{category}' contains total/subtotal markers — contribution flow"
        if (
            len(numeric_cols) == 1
            and 2 <= len(values) <= 6
            and all_positive
            and len(values) == len(rows)
        ):
            plan = {"category": category, "value": numeric_cols[0]}
            return "pie", plan, (
                f"{len(values)} positive parts of a whole on '{numeric_cols[0]}' "
                "(switch to bar with --type bar for exact comparisons)"
            )
        if _ordered_categories(values) and len(values) >= 8 and len(numeric_cols) == 1:
            plan = {"x": category, "y": numeric_cols}
            return "line", plan, f"'{category}' is an ordered series of {len(values)} points"
        if len(numeric_cols) == 1 and len(values) > 8:
            plan = {"x": category, "y": numeric_cols[0]}
            return "bar", plan, f"{len(values)} categories on '{category}' compared by '{numeric_cols[0]}'"
        plan = {"x": category, "y": numeric_cols}
        return "bar", plan, f"'{category}' compared across {len(numeric_cols)} numeric series"

    raise DataError(
        "could not infer a chart: need at least one numeric column "
        f"(detected: {kinds})"
    )


# --- element building --------------------------------------------------------

def _aggregate_by_category(
    cols: List[str], rows: List[List[Any]], category: str, value: str
) -> Tuple[List[str], List[List[Any]]]:
    """Sum duplicate categories; keep first-seen order."""
    cat_index = cols.index(category)
    val_index = cols.index(value)
    totals: Dict[Any, float] = {}
    order: List[Any] = []
    for row in rows:
        key = row[cat_index]
        number = _to_number(row[val_index]) or 0.0
        if key not in totals:
            totals[key] = 0.0
            order.append(key)
        totals[key] += number
    out_cols = [category, value]
    out_rows = [[key, round(totals[key], 4)] for key in order]
    return out_cols, out_rows


def _cap_categorical(
    cols: List[str], rows: List[List[Any]], category: str, limit: int, other_label: str = "其他"
) -> Tuple[List[str], List[List[Any]]]:
    """Keep the top `limit` categories by row count; fold the rest into one."""
    cat_index = cols.index(category)
    counts: Dict[Any, int] = {}
    order: List[Any] = []
    for row in rows:
        key = row[cat_index]
        if key not in counts:
            counts[key] = 0
            order.append(key)
        counts[key] += 1
    keep = set(sorted(order, key=lambda k: -counts[k])[:limit])
    out_rows = [row for row in rows if row[cat_index] in keep]
    folded = [row for row in rows if row[cat_index] not in keep]
    if folded:
        first = list(folded[0])
        first[cat_index] = other_label
        out_rows.append(first)
    return cols, out_rows


def _cap_rows(
    rows: List[List[Any]], limit: int
) -> Tuple[List[List[Any]], bool]:
    if len(rows) <= limit:
        return rows, False
    return rows[:limit], True


def build_chart_element(
    chart_type: str,
    plan: Dict[str, Any],
    cols: List[str],
    rows: List[List[Any]],
    title: Optional[str],
    kinds: Dict[str, str],
    max_rows: int,
) -> Tuple[Dict[str, Any], List[str]]:
    notes: List[str] = []
    element: Dict[str, Any] = {
        "elementId": "chart-1",
        "elementType": "chart",
        "bounds": [80, 150, 800, 400],
    }
    if title:
        element["title"] = title

    keep_cols = list(cols)
    keep_rows = [list(row) for row in rows]

    if chart_type == "candlestick":
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "candlestick",
            "encode": {
                "x": plan["x"], "open": plan["open"], "close": plan["close"],
                "low": plan["low"], "high": plan["high"],
            },
        }]
    elif chart_type == "sankey":
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "sankey",
            "encode": {"source": plan["source"], "target": plan["target"], "flow": plan["flow"]},
        }]
    elif chart_type in ("treemap", "sunburst"):
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        encode = {"category": plan["category"], "value": plan["value"]}
        if plan.get("parent"):
            encode["parent"] = plan["parent"]
        element["series"] = [{"type": chart_type, "encode": encode}]
    elif chart_type == "heatmap":
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "heatmap",
            "encode": {"x": plan["x"], "y": plan["y"], "value": plan["value"]},
        }]
    elif chart_type in ("area",):
        series = []
        for y in plan["y"]:
            entry = {"type": "area", "encode": {"x": plan["x"], "y": y}, "name": str(y)}
            if len(plan["y"]) == 1:
                entry["fill"] = "$primary"
            series.append(entry)
        element["series"] = series
        element["legend"] = len(plan["y"]) > 1
        keep_rows, capped = _cap_rows(keep_rows, max_rows)
        if capped:
            notes.append(f"rows capped to the first {max_rows} (pass --max-rows to change)")
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
    elif chart_type == "donut":
        if len(set(r[keep_cols.index(plan["category"])] for r in keep_rows)) > 6:
            keep_cols, keep_rows = _aggregate_by_category(keep_cols, keep_rows, plan["category"], plan["value"])
            keep_cols, keep_rows = _cap_categorical(keep_cols, keep_rows, plan["category"], 5)
            notes.append("more than 6 slices were aggregated/rolled up into '其他' (donut stays readable)")
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "pie",
            "encode": {"category": plan["category"], "value": plan["value"]},
            "innerRadius": 0.55,
        }]
    elif chart_type == "radar":
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        category = plan.get("category") or plan.get("x")
        value = plan["y"][0] if isinstance(plan.get("y"), list) else plan.get("y")
        element["series"] = [{
            "type": "radar",
            "encode": {"category": category, "y": value},
        }]
    elif chart_type == "pie":
        if len(set(r[keep_cols.index(plan["category"])] for r in keep_rows)) > 6:
            keep_cols, keep_rows = _aggregate_by_category(keep_cols, keep_rows, plan["category"], plan["value"])
            keep_cols, keep_rows = _cap_categorical(keep_cols, keep_rows, plan["category"], 5)
            notes.append("more than 6 slices were aggregated/rolled up into '其他' (pie stays readable)")
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "pie",
            "encode": {"category": plan["category"], "value": plan["value"]},
            "fill": "$primary",
        }]
    elif chart_type == "waterfall":
        total_col = plan.get("isTotal")
        if not total_col:
            element["data"] = {"cols": keep_cols + ["isTotal"], "rows": [
                row + ([True] if any(m in str(row[keep_cols.index(plan["x"])]).lower() for m in _TOTAL_MARKERS) else [None])
                for row in keep_rows
            ]}
            total_col = "isTotal"
        else:
            element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "waterfall",
            "encode": {"x": plan["x"], "y": plan["y"], "isTotal": total_col},
            "dataLabels": {"show": True},
        }]
    elif chart_type == "scatter":
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "scatter",
            "encode": {"x": plan["x"], "y": plan["y"]},
            "fill": "$primary",
        }]
    elif chart_type == "bubble":
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
        element["series"] = [{
            "type": "bubble",
            "encode": {"x": plan["x"], "y": plan["y"], "size": plan["size"]},
        }]
    elif chart_type == "line":
        series = []
        for index, y in enumerate(plan["y"]):
            entry = {"type": "line", "encode": {"x": plan["x"], "y": y}, "name": str(y)}
            if len(plan["y"]) == 1:
                entry["lineColor"] = "$primary"
                entry["width"] = 2
                entry["smooth"] = True
            series.append(entry)
        element["series"] = series
        element["legend"] = len(plan["y"]) > 1
        keep_rows, capped = _cap_rows(keep_rows, max_rows)
        if capped:
            notes.append(f"rows capped to the first {max_rows} (pass --max-rows to change)")
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
    elif chart_type == "bar":
        series = []
        for y in plan["y"]:
            entry = {"type": "bar", "encode": {"x": plan["x"], "y": y}, "name": str(y)}
            if len(plan["y"]) == 1:
                entry["fill"] = "$primary"
            series.append(entry)
        element["series"] = series
        element["legend"] = len(plan["y"]) > 1
        category = plan["x"]
        uniques = len(set(r[keep_cols.index(category)] for r in keep_rows if r[keep_cols.index(category)] is not None))
        if uniques > 20 and len(plan["y"]) == 1:
            keep_cols, keep_rows = _aggregate_by_category(keep_cols, keep_rows, category, plan["y"][0])
            keep_cols, keep_rows = _cap_categorical(keep_cols, keep_rows, category, 19)
            notes.append(f"{uniques} categories were aggregated to the top 19 + '其他'")
        element["data"] = {"cols": keep_cols, "rows": keep_rows}
    else:
        raise DataError(f"unknown chart type '{chart_type}'")

    return element, notes


def emit_yaml(element: Dict[str, Any], comments: List[str]) -> str:
    import yaml

    body = yaml.safe_dump(
        element, allow_unicode=True, default_flow_style=None, sort_keys=False, width=110
    )
    lines = []
    for note in comments:
        lines.append(f"# {note}")
    lines.append(body.rstrip())
    return "\n".join(lines) + "\n"


# --- plan override -----------------------------------------------------------

def _apply_overrides(
    chart_type: str,
    plan: Dict[str, Any],
    cols: List[str],
    kinds: Dict[str, str],
    x: Optional[str],
    y: Optional[List[str]],
) -> Dict[str, Any]:
    if x:
        if x not in cols:
            raise DataError(f"--x column '{x}' not found (columns: {cols})")
        plan = dict(plan)
        if chart_type in ("pie", "donut", "treemap", "radar"):
            plan["category"] = x
        else:
            plan["x"] = x
    if y:
        for name in y:
            if name not in cols:
                raise DataError(f"--y column '{name}' not found (columns: {cols})")
        plan = dict(plan)
        if chart_type in ("pie", "donut", "heatmap", "treemap"):
            plan["value"] = y[0]
        elif chart_type in ("scatter", "radar"):
            plan["y"] = y[0]
        elif chart_type == "bubble":
            plan["y"] = y[0]
            if len(y) >= 2:
                plan["size"] = y[1]
        else:
            plan["y"] = y
    return plan


def _first_of(cols: List[str], kinds: Dict[str, str], kind: str, exclude: Sequence[str] = ()) -> Optional[str]:
    for c in cols:
        if kinds.get(c) == kind and c not in exclude:
            return c
    return None


def _adapt_plan_to_type(
    chart_type: str, plan: Dict[str, Any], cols: List[str], kinds: Dict[str, str]
) -> Dict[str, Any]:
    """Reshape the recommended plan when --type forces a different chart."""
    x = plan.get("x") or plan.get("category") or plan.get("source")
    raw_y = plan.get("y")
    y0 = raw_y[0] if isinstance(raw_y, list) and raw_y else (raw_y if isinstance(raw_y, str) else None)
    y0 = y0 or plan.get("value") or plan.get("flow")
    numeric_cols = [c for c in cols if kinds.get(c) == "numeric"]
    categorical = [c for c in cols if kinds.get(c) == "categorical"]

    if chart_type in ("pie", "donut", "treemap", "sunburst"):
        category = plan.get("category") or x or (categorical[0] if categorical else None)
        value = plan.get("value") or y0 or (numeric_cols[0] if numeric_cols else None)
        if category is None or value is None:
            raise DataError(f"{chart_type} needs a category column and a value column")
        adapted = {"category": category, "value": value}
        if chart_type in ("treemap", "sunburst") and plan.get("parent"):
            adapted["parent"] = plan["parent"]
        return adapted
    if chart_type == "heatmap":
        hx = plan.get("x") or x
        hy = plan.get("y") if isinstance(plan.get("y"), str) else None
        if hy is None:
            hy = next((c for c in categorical if c != hx), None)
        value = plan.get("value") or y0 or (numeric_cols[0] if numeric_cols else None)
        if not (hx and hy and value):
            raise DataError("heatmap needs two category columns and a numeric value column")
        return {"x": hx, "y": hy, "value": value}
    if chart_type == "sankey":
        source = plan.get("source") or x
        target = plan.get("target")
        flow = plan.get("flow") or y0
        if not (source and target and flow):
            raise DataError(
                "sankey needs source/target columns; name them source+target (or from+to), "
                "or pass --x <source> --y <flow> after ensuring a target column exists"
            )
        return {"source": source, "target": target, "flow": flow}
    if chart_type == "candlestick":
        lowered = {c.lower(): c for c in cols}
        for ohlc in _OHLC_SETS:
            if ohlc.issubset(lowered):
                open_name = next(c for c in ohlc if c in ("open", "开盘", "开盘价"))
                high_name = next(c for c in ohlc if c in ("high", "最高", "最高价"))
                low_name = next(c for c in ohlc if c in ("low", "最低", "最低价"))
                close_name = next(c for c in ohlc if c in ("close", "收盘", "收盘价"))
                return {
                    "x": plan.get("x") or x or lowered.get("date"),
                    "open": lowered[open_name],
                    "high": lowered[high_name],
                    "low": lowered[low_name],
                    "close": lowered[close_name],
                }
        raise DataError("candlestick needs open/high/low/close columns")
    if chart_type == "waterfall":
        axis = plan.get("x") or x
        value = plan.get("value") or y0 or (numeric_cols[0] if numeric_cols else None)
        if not (axis and value):
            raise DataError("waterfall needs a category column and a numeric value column")
        return {"x": axis, "y": value}
    if chart_type == "radar":
        category = plan.get("category") or x
        value = y0 or plan.get("value") or (numeric_cols[0] if numeric_cols else None)
        if not (category and value):
            raise DataError("radar needs a category column (spokes) and a value column")
        return {"category": category, "y": value}
    if chart_type == "bubble":
        bx = plan.get("x") or (numeric_cols[0] if numeric_cols else None)
        by = y0 or (numeric_cols[1] if len(numeric_cols) > 1 else None)
        size = plan.get("size") or (numeric_cols[2] if len(numeric_cols) > 2 else None)
        if not (bx and by and size):
            raise DataError("bubble needs three numeric columns (x, y, size)")
        return {"x": bx, "y": by, "size": size}
    if chart_type == "scatter":
        sx = plan.get("x") or (numeric_cols[0] if numeric_cols else None)
        sy = y0 or (numeric_cols[1] if len(numeric_cols) > 1 else None)
        if not (sx and sy):
            raise DataError("scatter needs two numeric columns")
        return {"x": sx, "y": sy}
    if chart_type in ("bar", "line", "area"):
        axis = plan.get("x") or x or (categorical[0] if categorical else cols[0])
        ys = plan.get("y")
        if not isinstance(ys, list):
            ys = [ys] if ys else ([plan.get("value")] if plan.get("value") else numeric_cols[:1])
        ys = [c for c in ys if c]
        if not ys:
            raise DataError(f"{chart_type} needs at least one numeric column")
        return {"x": axis, "y": ys}
    return plan


# --- CLI ---------------------------------------------------------------------

def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert CSV/JSON/XLSX data into a PPTD chart element (YAML)."
    )
    parser.add_argument("data_file", help="input .csv / .json / .xlsx file")
    parser.add_argument("--sheet", help="worksheet name for .xlsx inputs")
    parser.add_argument("--type", dest="chart_type", help="force a chart type instead of the recommendation")
    parser.add_argument("--title", help="chart title (defaults to the numeric column name)")
    parser.add_argument("--x", dest="x", help="override the category/x column")
    parser.add_argument("--y", dest="y", help="comma-separated y/value column(s)")
    parser.add_argument("--max-rows", type=int, default=200, help="row cap for time-series charts (default 200)")
    parser.add_argument("--output", help="also write the YAML block to this file")
    parser.add_argument("--json", action="store_true", help="print a JSON summary (recommended type, reason, columns)")
    args = parser.parse_args(argv)

    path = Path(args.data_file)
    if not path.is_file():
        log(f"error: no such file: {path}")
        return 2
    try:
        cols, rows = read_table(path, args.sheet)
        kinds = infer_columns(cols, rows)
        chart_type, plan, reason = _recommend_chart(cols, rows, kinds)
        if args.chart_type:
            chart_type = args.chart_type.lower()
            reason = f"forced with --type {chart_type} (data-shape recommendation was kept in the plan)"
        y_cols = [c.strip() for c in args.y.split(",")] if args.y else None
        plan = _apply_overrides(chart_type, plan, cols, kinds, args.x, y_cols)
        plan = _adapt_plan_to_type(chart_type, plan, cols, kinds)
        title = args.title
        if not title:
            if chart_type == "heatmap":
                title = f"{plan['value']} by {plan['x']}/{plan['y']}"
            elif "y" in plan:
                y = plan["y"]
                joined = " / ".join(str(v) for v in (y if isinstance(y, list) else [y]))
                axis = plan.get("x") or plan.get("category")
                title = f"{joined} by {axis}" if axis else joined
            elif "value" in plan:
                title = str(plan["value"])
            else:
                title = path.stem
        element, notes = build_chart_element(
            chart_type, plan, cols, rows, title, kinds, args.max_rows
        )
        yaml_block = emit_yaml(element, notes + ["adjust bounds/elementId to the page layout before use"])

        if args.json:
            print(json.dumps({
                "file": str(path),
                "columns": kinds,
                "recommended": chart_type,
                "reason": reason,
                "notes": notes,
                "yaml": yaml_block,
            }, ensure_ascii=False, indent=2))
        else:
            print(yaml_block)
        log(f"recommended chart: {chart_type} — {reason}")
        if args.output:
            Path(args.output).write_text(yaml_block, encoding="utf-8")
            log(f"wrote {args.output}")
        return 0
    except (DataError, ExportError) as exc:
        log(f"error: {exc}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
