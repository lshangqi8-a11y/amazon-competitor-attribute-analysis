#!/usr/bin/env python3
"""Validate AI attribute JSON, compute stats, write result worksheets."""

from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from read_source import ReadSourceError, read_source  # noqa: E402

SOURCE_SHEET = "属性分析"
RESULT_SHEETS = ("产品属性", "功能属性", "配件属性")
RESULT_KEYS = (
    ("product_attributes", "产品属性"),
    ("function_attributes", "功能属性"),
    ("accessory_attributes", "配件属性"),
)
HEADERS = ("属性类别", "属性描述", "出现次数", "出现频率")
COL_WIDTHS = (16, 64, 12, 12)


class WriteResultsError(Exception):
    """User-facing write failure."""


def _load_analysis(path: Path) -> dict[str, Any]:
    try:
        raw = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise WriteResultsError(f"无法读取分析 JSON: {exc}") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise WriteResultsError(f"AI JSON 格式错误: {exc}") from exc
    if not isinstance(data, dict):
        raise WriteResultsError("AI JSON 格式错误: 根节点必须是对象")
    return data


def _normalize_items(
    items: Any,
    *,
    key_name: str,
    valid_asins: set[str],
) -> list[dict[str, Any]]:
    if items is None:
        return []
    if not isinstance(items, list):
        raise WriteResultsError(f"AI JSON 格式错误: {key_name} 必须是数组")

    normalized: list[dict[str, Any]] = []
    for i, item in enumerate(items):
        if not isinstance(item, dict):
            raise WriteResultsError(f"AI JSON 格式错误: {key_name}[{i}] 必须是对象")

        category = item.get("category")
        attribute = item.get("attribute")
        supporting = item.get("supporting_asins")

        if not isinstance(category, str) or not category.strip():
            raise WriteResultsError(f"AI JSON 格式错误: {key_name}[{i}].category 无效")
        if not isinstance(attribute, str) or not attribute.strip():
            raise WriteResultsError(f"AI JSON 格式错误: {key_name}[{i}].attribute 无效")
        if not isinstance(supporting, list):
            raise WriteResultsError(
                f"AI JSON 格式错误: {key_name}[{i}].supporting_asins 必须是数组"
            )

        seen: set[str] = set()
        cleaned: list[str] = []
        for asin in supporting:
            if not isinstance(asin, str):
                continue
            asin = asin.strip()
            if not asin or asin in seen:
                continue
            if asin not in valid_asins:
                continue
            seen.add(asin)
            cleaned.append(asin)

        if not cleaned:
            continue

        normalized.append(
            {
                "category": category.strip(),
                "attribute": attribute.strip(),
                "supporting_asins": cleaned,
                "count": len(cleaned),
            }
        )
    return normalized


def _sort_rows_by_category(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Group by 属性类别: categories ordered by max frequency, rows by frequency within."""
    by_cat: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in rows:
        by_cat[str(row["属性类别"])].append(row)

    for cat_rows in by_cat.values():
        cat_rows.sort(
            key=lambda r: (
                -float(r["出现频率"]),
                -int(r["出现次数"]),
                str(r["属性描述"]),
            )
        )

    cat_order = sorted(
        by_cat.keys(),
        key=lambda c: (
            -max(float(r["出现频率"]) for r in by_cat[c]),
            -sum(int(r["出现次数"]) for r in by_cat[c]),
            c,
        ),
    )
    ordered: list[dict[str, Any]] = []
    for cat in cat_order:
        ordered.extend(by_cat[cat])
    return ordered


def compute_result_rows(
    analysis: dict[str, Any],
    *,
    valid_asins: set[str],
    asin_count: int,
) -> dict[str, list[dict[str, Any]]]:
    if asin_count <= 0:
        raise WriteResultsError("没有有效 ASIN")

    missing_keys = [k for k, _ in RESULT_KEYS if k not in analysis]
    if missing_keys:
        raise WriteResultsError(
            f"AI JSON 格式错误: 缺少字段 {', '.join(missing_keys)}"
        )

    out: dict[str, list[dict[str, Any]]] = {}
    for key, sheet_name in RESULT_KEYS:
        items = _normalize_items(
            analysis[key], key_name=key, valid_asins=valid_asins
        )
        rows: list[dict[str, Any]] = []
        for item in items:
            count = item["count"]
            frequency = round(count / asin_count, 2)
            rows.append(
                {
                    "属性类别": item["category"],
                    "属性描述": item["attribute"],
                    "出现次数": count,
                    "出现频率": frequency,
                }
            )
        out[sheet_name] = _sort_rows_by_category(rows)
    return out


def _style_sheet(ws: Worksheet, row_count: int) -> None:
    bold = Font(bold=True)
    for col, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = bold

    for row_idx in range(2, row_count + 2):
        ws.cell(row=row_idx, column=4).number_format = "0.00"

    ws.freeze_panes = "A2"
    last_row = max(row_count + 1, 1)
    ws.auto_filter.ref = f"A1:D{last_row}"

    for idx, width in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def _write_sheet_rows(ws: Worksheet, rows: list[dict[str, Any]]) -> None:
    for r_idx, row in enumerate(rows, start=2):
        ws.cell(row=r_idx, column=1, value=row["属性类别"])
        ws.cell(row=r_idx, column=2, value=row["属性描述"])
        ws.cell(row=r_idx, column=3, value=row["出现次数"])
        ws.cell(row=r_idx, column=4, value=row["出现频率"])
    _style_sheet(ws, len(rows))


def write_results(xlsx_path: Path, analysis: dict[str, Any]) -> dict[str, Any]:
    """Write result sheets into the given workbook path (in-place source file)."""
    try:
        source = read_source(xlsx_path)
    except ReadSourceError as exc:
        raise WriteResultsError(str(exc)) from exc

    valid_asins = {r["asin"] for r in source["records"]}
    asin_count = source["asin_count"]
    sheet_rows = compute_result_rows(
        analysis, valid_asins=valid_asins, asin_count=asin_count
    )

    try:
        wb = load_workbook(xlsx_path)
    except Exception as exc:  # noqa: BLE001
        raise WriteResultsError(f"无法打开 Excel 文件: {exc}") from exc

    try:
        if SOURCE_SHEET not in wb.sheetnames:
            raise WriteResultsError(f"未找到子表「{SOURCE_SHEET}」")

        protected = [n for n in wb.sheetnames if n not in RESULT_SHEETS]

        for name in RESULT_SHEETS:
            if name in wb.sheetnames:
                del wb[name]

        if SOURCE_SHEET not in wb.sheetnames:
            raise WriteResultsError(f"未找到子表「{SOURCE_SHEET}」")

        base_idx = wb.sheetnames.index(SOURCE_SHEET)
        for offset, sheet_name in enumerate(RESULT_SHEETS):
            ws = wb.create_sheet(sheet_name, base_idx + 1 + offset)
            _write_sheet_rows(ws, sheet_rows[sheet_name])

        names = wb.sheetnames
        source_idx = names.index(SOURCE_SHEET)
        desired = list(RESULT_SHEETS)
        current_after = names[source_idx + 1 : source_idx + 1 + len(RESULT_SHEETS)]
        if current_after != list(desired):
            sheets = wb._sheets  # noqa: SLF001
            result_objs = [wb[n] for n in RESULT_SHEETS]
            for n in RESULT_SHEETS:
                sheets.remove(wb[n])
            insert_at = sheets.index(wb[SOURCE_SHEET]) + 1
            for i, obj in enumerate(result_objs):
                sheets.insert(insert_at + i, obj)

        remaining_protected = [n for n in wb.sheetnames if n not in RESULT_SHEETS]
        if remaining_protected != protected:
            raise WriteResultsError("写入失败: 检测到无关工作表被改动，已中止保存")

        try:
            wb.save(xlsx_path)
        except OSError as exc:
            raise WriteResultsError(f"文件写入失败: {exc}") from exc
    finally:
        wb.close()

    return {
        "source_file": str(xlsx_path.resolve()),
        "asin_count": asin_count,
        "sheets": {name: len(sheet_rows[name]) for name in RESULT_SHEETS},
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="将 AI 属性分析结果写回源 Excel（产品属性/功能属性/配件属性）"
    )
    parser.add_argument("xlsx_path", type=Path, help="源 Excel .xlsx 路径（原地写回）")
    parser.add_argument(
        "analysis_json",
        type=Path,
        help="AI 输出的分析 JSON 文件路径",
    )
    args = parser.parse_args(argv)

    try:
        analysis = _load_analysis(args.analysis_json)
        summary = write_results(args.xlsx_path, analysis)
    except WriteResultsError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
