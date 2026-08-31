#!/usr/bin/env python3
"""Minimal Excel I/O tests for amazon-attribute-analysis (category-agnostic fixtures)."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from read_source import ReadSourceError, read_source  # noqa: E402
from write_results import HEADERS, RESULT_SHEETS, write_results  # noqa: E402


def _build_workbook(
    path: Path,
    *,
    headers: list[str],
    rows: list[list],
    sheet_order: list[str] | None = None,
) -> None:
    wb = Workbook()
    default = wb.active
    default.title = "_tmp"

    order = sheet_order or ["前置表", "属性分析", "后置表"]
    for name in order:
        ws = wb.create_sheet(name)
        if name == "属性分析":
            ws.append(headers)
            for row in rows:
                ws.append(row)
        elif name not in RESULT_SHEETS:
            ws.append(["marker", name])
            ws.append([1, name])

    if "_tmp" in wb.sheetnames:
        del wb["_tmp"]
    wb.save(path)
    wb.close()


class ReadSourceTests(unittest.TestCase):
    def test_finds_sheet_and_reads_by_header_name(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.xlsx"
            headers = ["图片", "价格", "商品标题", "品牌", "ASIN", "销量", "产品卖点", "评分"]
            rows = [
                ["img", 9.9, "Alpha Widget 10cm Steel", "BrandA", "B00AAAAAAA", 100, "Includes USB cable", 4.5],
                ["img", 12.0, "Beta Device Blue", "BrandB", "B00BBBBBBB", 80, "Auto mode supported", 4.2],
                ["img", 1.0, "Empty ASIN row", "X", "", 1, "Should skip", 1.0],
                ["img", 3.0, "", "Y", "B00CCCCCCC", 2, "Title empty but ASIN kept", 3.0],
            ]
            _build_workbook(path, headers=headers, rows=rows)

            data = read_source(path)
            self.assertEqual(data["sheet_name"], "属性分析")
            self.assertEqual(data["asin_count"], 3)
            asins = [r["asin"] for r in data["records"]]
            self.assertEqual(asins, ["B00AAAAAAA", "B00BBBBBBB", "B00CCCCCCC"])

    def test_missing_sheet(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "nosheet.xlsx"
            wb = Workbook()
            wb.active.title = "其他表"
            wb.save(path)
            wb.close()
            with self.assertRaises(ReadSourceError) as ctx:
                read_source(path)
            self.assertIn("未找到子表「属性分析」", str(ctx.exception))

    def test_missing_header(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "missing.xlsx"
            _build_workbook(
                path,
                headers=["ASIN", "商品标题"],
                rows=[["B00AAAAAAA", "Only title"]],
            )
            with self.assertRaises(ReadSourceError) as ctx:
                read_source(path)
            self.assertIn("缺少必要字段", str(ctx.exception))

    def test_non_xlsx(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "note.csv"
            path.write_text("a,b\n1,2\n", encoding="utf-8")
            with self.assertRaises(ReadSourceError) as ctx:
                read_source(path)
            self.assertIn("仅支持 .xlsx", str(ctx.exception))


class WriteResultsTests(unittest.TestCase):
    def _analysis(self) -> dict:
        return {
            "product_attributes": [
                {
                    "category": "尺寸",
                    "attribute": "长度 10cm",
                    "supporting_asins": ["B00AAAAAAA", "B00AAAAAAA", "B00FAKE000"],
                },
                {
                    "category": "材质",
                    "attribute": "Steel",
                    "supporting_asins": ["B00AAAAAAA", "B00BBBBBBB"],
                },
                {
                    "category": "尺寸",
                    "attribute": "宽度 5cm",
                    "supporting_asins": ["B00BBBBBBB"],
                },
            ],
            "function_attributes": [
                {
                    "category": "工作模式",
                    "attribute": "Auto mode",
                    "supporting_asins": ["B00BBBBBBB"],
                }
            ],
            "accessory_attributes": [
                {
                    "category": "包装内容",
                    "attribute": "USB cable included",
                    "supporting_asins": ["B00AAAAAAA"],
                }
            ],
        }

    def test_write_stats_order_and_rerun(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "out.xlsx"
            headers = ["ASIN", "商品标题", "产品卖点"]
            rows = [
                ["B00AAAAAAA", "Alpha Widget 10cm Steel", "Includes USB cable"],
                ["B00BBBBBBB", "Beta Device", "Auto mode supported"],
            ]
            _build_workbook(
                path,
                headers=headers,
                rows=rows,
                sheet_order=["前置表", "属性分析", "后置表"],
            )

            summary = write_results(path, self._analysis())
            self.assertEqual(summary["asin_count"], 2)

            wb = load_workbook(path)
            idx = wb.sheetnames.index("属性分析")
            self.assertEqual(wb.sheetnames[idx + 1 : idx + 4], list(RESULT_SHEETS))

            prod = wb["产品属性"]
            self.assertEqual([c.value for c in prod[1]], list(HEADERS))
            # Only 4 columns
            self.assertEqual(prod["E1"].value, None)

            # Category grouping: 材质 max freq 1.0 before 尺寸 max 0.5
            # Within 尺寸: 10cm (0.5) before 5cm (0.5) — same freq, then by count: 10cm count1, 5cm count1 → alpha 宽度 after 长度
            self.assertEqual(prod["A2"].value, "材质")
            self.assertEqual(prod["B2"].value, "Steel")
            self.assertEqual(prod["C2"].value, 2)
            self.assertEqual(prod["D2"].value, 1.0)
            self.assertEqual(prod["D2"].number_format, "0.00")

            self.assertEqual(prod["A3"].value, "尺寸")
            self.assertEqual(prod["A4"].value, "尺寸")

            self.assertEqual(wb["前置表"]["B1"].value, "前置表")
            wb.close()

            write_results(path, self._analysis())
            wb2 = load_workbook(path)
            self.assertEqual(wb2.sheetnames.count("产品属性"), 1)
            wb2.close()

    def test_rejects_bad_json_shape(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bad.json.xlsx"
            _build_workbook(
                path,
                headers=["ASIN", "商品标题", "产品卖点"],
                rows=[["B00AAAAAAA", "T", "B"]],
            )
            with self.assertRaises(Exception) as ctx:
                write_results(path, {"product_attributes": []})
            self.assertIn("缺少字段", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
