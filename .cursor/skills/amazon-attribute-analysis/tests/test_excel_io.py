#!/usr/bin/env python3
"""Tests for core-attribute wide sheet + LLM summary write path."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from read_source import ReadSourceError, read_source  # noqa: E402
from write_results import (  # noqa: E402
    DETAIL_SHEET,
    RESULT_SHEETS,
    default_alt_output_path,
    write_results,
)


def _build_workbook(path: Path, *, headers: list[str], rows: list[list], sheet_order=None):
    wb = Workbook()
    wb.active.title = "_tmp"
    order = sheet_order or ["前置表", "属性分析", "后置表"]
    for name in order:
        ws = wb.create_sheet(name)
        if name == "属性分析":
            ws.append(headers)
            for row in rows:
                ws.append(row)
        elif name not in RESULT_SHEETS:
            ws.append(["marker", name])
    if "_tmp" in wb.sheetnames:
        del wb["_tmp"]
    wb.save(path)
    wb.close()


class ReadSourceTests(unittest.TestCase):
    def test_reads_by_header(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "s.xlsx"
            _build_workbook(
                path,
                headers=["品牌", "ASIN", "商品标题", "产品卖点"],
                rows=[["X", "B00AAAAAAA", "T", "B"]],
            )
            self.assertEqual(read_source(path)["asin_count"], 1)

    def test_missing_sheet(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "n.xlsx"
            wb = Workbook()
            wb.active.title = "其它"
            wb.save(path)
            wb.close()
            with self.assertRaises(ReadSourceError):
                read_source(path)


class WriteResultsTests(unittest.TestCase):
    def _analysis(self):
        return {
            "asin_profiles": [
                {
                    "asin": "B00AAAAAAA",
                    "core_attributes": ["毛绒外表", "含猫薄荷", "3件装", "含USB线"],
                },
                {
                    "asin": "B00BBBBBBB",
                    "core_attributes": ["毛绒填充", "自动模式"],
                },
            ],
            "product_attributes": [
                {
                    "category": "材质",
                    "attribute": "毛绒外表",
                    "supporting_asins": ["B00AAAAAAA", "B00BBBBBBB"],
                    "merged_from": ["毛绒外表", "毛绒填充"],
                },
                {
                    "category": "数量",
                    "attribute": "3件装",
                    "supporting_asins": ["B00AAAAAAA"],
                },
            ],
            "function_attributes": [
                {
                    "category": "工作模式",
                    "attribute": "自动模式",
                    "supporting_asins": ["B00BBBBBBB"],
                }
            ],
            "accessory_attributes": [
                {
                    "category": "包装内容",
                    "attribute": "含USB线",
                    "supporting_asins": ["B00AAAAAAA"],
                }
            ],
        }

    def test_wide_core_attributes_and_pad_wu(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "out.xlsx"
            _build_workbook(
                path,
                headers=["ASIN", "商品标题", "产品卖点"],
                rows=[
                    ["B00AAAAAAA", "A plush", "Includes USB"],
                    ["B00BBBBBBB", "B plush", "Auto mode"],
                ],
            )
            summary = write_results(path, self._analysis())
            self.assertEqual(summary["core_attribute_columns"], 4)
            self.assertEqual(summary["sheets"][DETAIL_SHEET], 2)

            wb = load_workbook(path)
            idx = wb.sheetnames.index("属性分析")
            self.assertEqual(wb.sheetnames[idx + 1 : idx + 5], list(RESULT_SHEETS))

            detail = wb[DETAIL_SHEET]
            headers = [c.value for c in detail[1]]
            self.assertEqual(
                headers,
                ["ASIN", "核心属性1", "核心属性2", "核心属性3", "核心属性4"],
            )
            # Row A has 4 attrs
            self.assertEqual(detail["A2"].value, "B00AAAAAAA")
            self.assertEqual(detail["B2"].value, "毛绒外表")
            self.assertEqual(detail["E2"].value, "含USB线")
            # Row B padded with 无
            self.assertEqual(detail["A3"].value, "B00BBBBBBB")
            self.assertEqual(detail["B3"].value, "毛绒填充")
            self.assertEqual(detail["C3"].value, "自动模式")
            self.assertEqual(detail["D3"].value, "无")
            self.assertEqual(detail["E3"].value, "无")

            prod = wb["产品属性"]
            self.assertEqual(prod["B2"].value, "毛绒外表")
            self.assertEqual(prod["C2"].value, 2)
            self.assertEqual(prod["D2"].value, 1.0)
            wb.close()

            write_results(path, self._analysis())
            wb2 = load_workbook(path)
            self.assertEqual(wb2.sheetnames.count(DETAIL_SHEET), 1)
            wb2.close()

    def test_requires_asin_profiles(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bad.xlsx"
            _build_workbook(
                path,
                headers=["ASIN", "商品标题", "产品卖点"],
                rows=[["B00AAAAAAA", "T", "B"]],
            )
            with self.assertRaises(Exception) as ctx:
                write_results(
                    path,
                    {
                        "product_attributes": [],
                        "function_attributes": [],
                        "accessory_attributes": [],
                    },
                )
            self.assertIn("asin_profiles", str(ctx.exception))

    def test_explicit_output_path(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "src.xlsx"
            out = Path(tmp) / "out.xlsx"
            _build_workbook(
                src,
                headers=["ASIN", "商品标题", "产品卖点"],
                rows=[
                    ["B00AAAAAAA", "A plush", "Includes USB"],
                    ["B00BBBBBBB", "B plush", "Auto mode"],
                ],
            )
            summary = write_results(src, self._analysis(), output_path=out)
            self.assertTrue(out.exists())
            self.assertEqual(Path(summary["output_file"]), out.resolve())
            self.assertTrue(summary["saved_as_alternate"])
            wb = load_workbook(out)
            self.assertIn(DETAIL_SHEET, wb.sheetnames)
            wb.close()

    def test_alt_output_name(self):
        p = Path(r"C:\data\竞品.xlsx")
        self.assertEqual(default_alt_output_path(p).name, "竞品_属性分析结果.xlsx")


if __name__ == "__main__":
    unittest.main()
