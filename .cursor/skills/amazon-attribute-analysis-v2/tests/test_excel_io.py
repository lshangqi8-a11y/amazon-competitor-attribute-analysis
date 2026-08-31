#!/usr/bin/env python3
"""Tests for v2: fixed sheet 「属性分析」 + five columns + core-attribute write."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from read_source import (  # noqa: E402
    MISSING_SHEET_MSG,
    REQUIRED_HEADERS,
    SHEET_NAME,
    ReadSourceError,
    read_source,
)
from write_results import (  # noqa: E402
    DETAIL_SHEET,
    RESULT_SHEETS,
    default_alt_output_path,
    write_results,
)

FIVE = list(REQUIRED_HEADERS)


def _build_workbook(
    path: Path,
    *,
    source_sheet: str = SHEET_NAME,
    headers: list[str] | None = None,
    rows: list[list] | None = None,
    extra_sheets: list[str] | None = None,
):
    wb = Workbook()
    wb.active.title = "_tmp"
    headers = headers or FIVE
    rows = rows or []
    ws = wb.create_sheet(source_sheet)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for name in extra_sheets or ["US", "Brands", "Note"]:
        other = wb.create_sheet(name)
        if name == "US":
            other.append(FIVE)
            other.append(["B0USONLYXX", "sku", "specs", "title", "bullets"])
        else:
            other.append(["marker", name])
    if "_tmp" in wb.sheetnames:
        del wb["_tmp"]
    wb.save(path)
    wb.close()


class ReadSourceTests(unittest.TestCase):
    def test_reads_attribute_analysis_five_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "s.xlsx"
            _build_workbook(
                path,
                rows=[
                    [
                        "B00AAAAAAA",
                        "Color: Pink | Size: 4 Pack",
                        "Brand: X | Head Material: microfiber | Item Weight: 0.14 kg",
                        "Pink mop pads",
                        "Compatible with Swiffer. Includes washable pads.",
                    ]
                ],
            )
            payload = read_source(path)
            self.assertEqual(payload["sheet_name"], SHEET_NAME)
            self.assertEqual(payload["asin_count"], 1)
            rec = payload["records"][0]
            self.assertEqual(rec["asin"], "B00AAAAAAA")
            self.assertIn("Pink", rec["sku"])
            self.assertIn("microfiber", rec["specs"])

    def test_ignores_us_even_if_five_columns_present(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "s.xlsx"
            _build_workbook(
                path,
                rows=[["B00AAAAAAA", "s", "p", "t", "b"]],
                extra_sheets=["US", "Brands"],
            )
            payload = read_source(path)
            self.assertEqual(payload["sheet_name"], SHEET_NAME)
            self.assertEqual(payload["asin_count"], 1)
            self.assertEqual(payload["records"][0]["asin"], "B00AAAAAAA")

    def test_stops_when_attribute_analysis_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "only_us.xlsx"
            wb = Workbook()
            wb.active.title = "US"
            wb.active.append(FIVE)
            wb.active.append(["B0USONLYXX", "s", "p", "t", "b"])
            wb.save(path)
            wb.close()
            with self.assertRaises(ReadSourceError) as ctx:
                read_source(path)
            self.assertIn("属性分析", str(ctx.exception))
            self.assertIn("已停止", str(ctx.exception))
            self.assertEqual(str(ctx.exception), MISSING_SHEET_MSG)

    def test_missing_five_headers_on_attribute_analysis(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "n.xlsx"
            wb = Workbook()
            wb.active.title = SHEET_NAME
            wb.active.append(["ASIN", "商品标题", "产品卖点"])
            wb.save(path)
            wb.close()
            with self.assertRaises(ReadSourceError) as ctx:
                read_source(path)
            self.assertIn("缺少必要字段", str(ctx.exception))


class WriteResultsTests(unittest.TestCase):
    def _analysis(self):
        return {
            "asin_profiles": [
                {
                    "asin": "B00AAAAAAA",
                    "core_attributes": ["粉色", "4件装", "超细纤维拖头", "兼容Swiffer"],
                },
                {
                    "asin": "B00BBBBBBB",
                    "core_attributes": ["超细纤维拖头", "可水洗"],
                },
            ],
            "product_attributes": [
                {
                    "category": "材质",
                    "attribute": "超细纤维拖头",
                    "supporting_asins": ["B00AAAAAAA", "B00BBBBBBB"],
                },
                {
                    "category": "数量",
                    "attribute": "4件装",
                    "supporting_asins": ["B00AAAAAAA"],
                },
            ],
            "function_attributes": [
                {
                    "category": "清洁",
                    "attribute": "可水洗",
                    "supporting_asins": ["B00BBBBBBB"],
                }
            ],
            "accessory_attributes": [],
        }

    def test_wide_core_attributes_no_sku_column(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "out.xlsx"
            _build_workbook(
                path,
                rows=[
                    ["B00AAAAAAA", "Color: Pink | Size: 4 Pack", "Head Material: microfiber", "T1", "B1"],
                    ["B00BBBBBBB", "Color: Blue", "Head Material: microfiber", "T2", "Washable"],
                ],
            )
            summary = write_results(path, self._analysis())
            self.assertEqual(summary["source_sheet"], SHEET_NAME)
            self.assertEqual(summary["core_attribute_columns"], 4)

            wb = load_workbook(path)
            idx = wb.sheetnames.index(SHEET_NAME)
            self.assertEqual(wb.sheetnames[idx + 1 : idx + 5], list(RESULT_SHEETS))

            detail = wb[DETAIL_SHEET]
            headers = [c.value for c in detail[1]]
            self.assertEqual(
                headers,
                ["ASIN", "核心属性1", "核心属性2", "核心属性3", "核心属性4"],
            )
            self.assertNotIn("SKU", headers)
            self.assertEqual(detail["B2"].value, "粉色")
            self.assertEqual(detail["D3"].value, "无")
            prod = wb["产品属性"]
            self.assertEqual(prod["C2"].value, 2)
            self.assertEqual(prod["D2"].value, 1.0)
            wb.close()

    def test_frequency_is_per_asin_not_per_column(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "out.xlsx"
            _build_workbook(
                path,
                rows=[["B00AAAAAAA", "Color: Pink", "Color: Pink", "Pink", "Pink pads"]],
            )
            analysis = {
                "asin_profiles": [
                    {"asin": "B00AAAAAAA", "core_attributes": ["粉色"]},
                ],
                "product_attributes": [
                    {
                        "category": "颜色",
                        "attribute": "粉色",
                        "supporting_asins": ["B00AAAAAAA", "B00AAAAAAA"],
                    }
                ],
                "function_attributes": [],
                "accessory_attributes": [],
            }
            write_results(path, analysis)
            wb = load_workbook(path)
            self.assertEqual(wb["产品属性"]["C2"].value, 1)
            self.assertEqual(wb["产品属性"]["D2"].value, 1.0)
            wb.close()

    def test_explicit_output_path(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "src.xlsx"
            out = Path(tmp) / "out.xlsx"
            _build_workbook(
                src,
                rows=[
                    ["B00AAAAAAA", "s", "p", "t", "b"],
                    ["B00BBBBBBB", "s", "p", "t", "b"],
                ],
            )
            summary = write_results(src, self._analysis(), output_path=out)
            self.assertTrue(out.exists())
            self.assertEqual(Path(summary["output_file"]), out.resolve())

    def test_alt_output_name(self):
        p = Path(r"C:\data\竞品.xlsx")
        self.assertEqual(default_alt_output_path(p).name, "竞品_属性分析结果.xlsx")


if __name__ == "__main__":
    unittest.main()
