#!/usr/bin/env python3
import importlib.util
import io
import json
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path


SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

SPEC = importlib.util.spec_from_file_location("data_to_chart", SCRIPTS_DIR / "data_to_chart.py")
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC and SPEC.loader
SPEC.loader.exec_module(MODULE)

# exporter is imported lazily by the round-trip tests (it auto-installs deps)
EXPORT_SPEC = importlib.util.spec_from_file_location("export_pptx", SCRIPTS_DIR / "export_pptx.py")
EXPORTER = importlib.util.module_from_spec(EXPORT_SPEC)
assert EXPORT_SPEC and EXPORT_SPEC.loader
EXPORT_SPEC.loader.exec_module(EXPORTER)


def _write(root: Path, name: str, content: str) -> Path:
    path = root / name
    path.write_text(content, encoding="utf-8")
    return path


def _run_cli(argv):
    """Run data_to_chart.main() and return (exit_code, json_payload_or_yaml_text)."""
    buffer = io.StringIO()
    with redirect_stdout(buffer):
        code = MODULE.main(argv)
    return code, buffer.getvalue()


BIZ_CSV = "quarter,revenue,cost\nQ1,120,220\nQ2,132,182\nQ3,101,191\nQ4,134,234\n"
TREND_CSV = (
    "date,users\n2026-01-01,1200\n2026-02-01,1350\n2026-03-01,1500\n"
    "2026-04-01,1480\n2026-05-01,1620\n"
)
OHLC_CSV = (
    "date,open,high,low,close\n2026-08-01,100,110,95,108\n"
    "2026-08-02,108,115,105,112\n2026-08-03,112,118,109,116\n"
)
FLOW_CSV = (
    "from,to,users\nAd,Landing,10000\nLanding,Signup,3000\n"
    "Signup,Order,1200\nAd,Direct,4000\nDirect,Order,2000\n"
)
HEAT_CSV = (
    "hour,day,count\n00:00,Mon,5\n00:00,Tue,8\n06:00,Mon,22\n06:00,Tue,25\n"
    "12:00,Mon,45\n12:00,Tue,50\n18:00,Mon,38\n18:00,Tue,41\n"
    "00:00,Wed,6\n06:00,Wed,20\n12:00,Wed,44\n18:00,Wed,36\n"
)
SHARE_CSV = "channel,share\nSearch,45\nDirect,25\nSocial,20\nEmail,10\n"
WATERFALL_CSV = "phase,amount\nOpening,500\nSales,300\nExpenses,-180\nTaxes,-60\nTotal,560\n"
SCATTER_CSV = "height,weight\n170,65\n175,72\n160,55\n180,80\n168,63\n"
TREE_CSV = (
    "dept,parentDept,budget\nEngineering,null,1000\nFrontend,Engineering,400\n"
    "Backend,Engineering,600\nSales,null,800\n"
)


class RecommendationTests(unittest.TestCase):
    def _recommended(self, name: str, content: str) -> dict:
        with tempfile.TemporaryDirectory() as tmp:
            path = _write(Path(tmp), name, content)
            code, out = _run_cli([str(path), "--json"])
            self.assertEqual(code, 0, out)
            return json.loads(out)

    def test_category_plus_two_numerics_recommends_bar(self):
        result = self._recommended("biz.csv", BIZ_CSV)
        self.assertEqual(result["recommended"], "bar")
        self.assertIn("type: bar", result["yaml"])
        # integral floats stay ints in the emitted YAML
        self.assertIn("[Q1, 120, 220]", result["yaml"])

    def test_date_axis_recommends_line(self):
        result = self._recommended("trend.csv", TREND_CSV)
        self.assertEqual(result["recommended"], "line")

    def test_ohlc_recommends_candlestick(self):
        result = self._recommended("ohlc.csv", OHLC_CSV)
        self.assertEqual(result["recommended"], "candlestick")
        self.assertIn("encode: {x: date, open: open", result["yaml"])

    def test_flow_columns_recommend_sankey(self):
        result = self._recommended("flow.csv", FLOW_CSV)
        self.assertEqual(result["recommended"], "sankey")

    def test_dense_matrix_recommends_heatmap(self):
        result = self._recommended("heat.csv", HEAT_CSV)
        self.assertEqual(result["recommended"], "heatmap")
        self.assertIn("count by hour/day", result["yaml"])

    def test_positive_parts_recommend_pie(self):
        result = self._recommended("share.csv", SHARE_CSV)
        self.assertEqual(result["recommended"], "pie")

    def test_total_markers_recommend_waterfall(self):
        result = self._recommended("wf.csv", WATERFALL_CSV)
        self.assertEqual(result["recommended"], "waterfall")
        self.assertIn("isTotal", result["yaml"])

    def test_two_numerics_recommend_scatter(self):
        result = self._recommended("body.csv", SCATTER_CSV)
        self.assertEqual(result["recommended"], "scatter")

    def test_parent_child_recommends_treemap(self):
        result = self._recommended("tree.csv", TREE_CSV)
        self.assertEqual(result["recommended"], "treemap")
        self.assertIn("parent: parentDept", result["yaml"])

    def test_json_records_input(self):
        payload = json.dumps([
            {"city": "北京", "sales": 320}, {"city": "上海", "sales": 410},
            {"city": "广州", "sales": 260}, {"city": "深圳", "sales": 380},
        ])
        result = self._recommended("cities.json", payload)
        self.assertEqual(result["recommended"], "pie")
        self.assertEqual(result["columns"]["city"], "categorical")

    def test_json_cols_rows_input(self):
        payload = json.dumps({
            "cols": ["month", "sales"],
            "rows": [["2026-01", 100], ["2026-02", 120], ["2026-03", 135]],
        })
        result = self._recommended("m.json", payload)
        self.assertEqual(result["recommended"], "line")


class OverrideTests(unittest.TestCase):
    def _yaml_for(self, name: str, content: str, *extra: str) -> str:
        with tempfile.TemporaryDirectory() as tmp:
            path = _write(Path(tmp), name, content)
            code, out = _run_cli([str(path)] + list(extra) + ["--json"])
            self.assertEqual(code, 0, out)
            return json.loads(out)["yaml"]

    def test_donut_override_adds_inner_radius(self):
        yaml_block = self._yaml_for("biz.csv", BIZ_CSV, "--type", "donut")
        self.assertIn("type: pie", yaml_block)
        self.assertIn("innerRadius", yaml_block)

    def test_sunburst_override_emits_hierarchy_encode(self):
        yaml_block = self._yaml_for("tree.csv", TREE_CSV, "--type", "sunburst")
        self.assertIn("type: sunburst", yaml_block)
        self.assertIn("parent: parentDept", yaml_block)

    def test_single_y_override(self):
        yaml_block = self._yaml_for("biz.csv", BIZ_CSV, "--y", "revenue")
        self.assertEqual(yaml_block.count("type: bar"), 1)

    def test_x_y_override_validation(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = _write(Path(tmp), "biz.csv", BIZ_CSV)
            code, _ = _run_cli([str(path), "--x", "nope"])
            self.assertEqual(code, 2)

    def test_unknown_type_errors(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = _write(Path(tmp), "biz.csv", BIZ_CSV)
            code, _ = _run_cli([str(path), "--type", "nope"])
            self.assertEqual(code, 2)

    def test_missing_file_errors(self):
        code, _ = _run_cli(["/definitely/not/here.csv"])
        self.assertEqual(code, 2)


class CoercionTests(unittest.TestCase):
    def test_currency_percent_thousands(self):
        self.assertEqual(MODULE._to_number("$1,234"), 1234.0)
        self.assertEqual(MODULE._to_number("12%"), 0.12)
        self.assertEqual(MODULE._to_number("¥3000"), 3000.0)
        self.assertIsNone(MODULE._to_number("n/a"))
        self.assertIsNone(MODULE._to_number(None))

    def test_bare_quarters_are_categorical(self):
        self.assertFalse(MODULE._looks_like_date("Q1"))
        self.assertTrue(MODULE._looks_like_date("2026Q1"))
        self.assertTrue(MODULE._looks_like_date("2026-03"))
        self.assertTrue(MODULE._looks_like_date("2026-03-14"))


class GeneratedYamlExportsTests(unittest.TestCase):
    """The emitted element must render through the real exporter."""

    def _export_generated(self, name: str, content: str, *extra: str) -> str:
        import yaml as yaml_lib

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data_path = _write(root, name, content)
            code, out = _run_cli([str(data_path)] + list(extra) + ["--json"])
            self.assertEqual(code, 0, out)
            element = yaml_lib.safe_load(json.loads(out)["yaml"])
            self.assertIsInstance(element, dict)
            pages = root / "pages"
            pages.mkdir()
            (root / "deck.pptd").write_text(
                "version: v2\ntitle: t\nsize: [960, 540]\npages:\n  - pages/01.page\n",
                encoding="utf-8",
            )
            page = {"pageType": "content", "elements": [element]}
            (pages / "01.page").write_text(
                yaml_lib.safe_dump(page, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )
            output = root / "out.pptx"
            summary = EXPORTER.export_pptx(root, output, transition="fade", embed_fonts=False)
            self.assertEqual(summary["slides"], 1)
            with zipfile.ZipFile(output) as archive:
                return " ".join(archive.namelist())

    def test_bar_element_exports_native_chart(self):
        parts = self._export_generated("biz.csv", BIZ_CSV)
        self.assertIn("ppt/charts/chart", parts)

    def test_line_element_exports_native_chart(self):
        parts = self._export_generated("trend.csv", TREND_CSV)
        self.assertIn("ppt/charts/chart", parts)

    def test_pie_element_exports_native_chart(self):
        parts = self._export_generated("share.csv", SHARE_CSV)
        self.assertIn("ppt/charts/chart", parts)

    def test_waterfall_element_exports_as_image(self):
        parts = self._export_generated("wf.csv", WATERFALL_CSV)
        self.assertIn("ppt/media/", parts)


if __name__ == "__main__":
    unittest.main()
