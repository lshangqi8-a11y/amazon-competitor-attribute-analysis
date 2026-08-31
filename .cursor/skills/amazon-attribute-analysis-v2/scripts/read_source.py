#!/usr/bin/env python3
"""Read five columns from the fixed worksheet 「属性分析」. No other sheets."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

SHEET_NAME = "属性分析"
REQUIRED_HEADERS = ("ASIN", "SKU", "详细参数", "商品标题", "产品卖点")

MISSING_SHEET_MSG = (
    f"未找到子表「{SHEET_NAME}」，已停止运行。"
    f"请将五列数据（{', '.join(REQUIRED_HEADERS)}）放在「{SHEET_NAME}」子表后再试；"
    "不会读取 US 或其它工作表，避免与「属性分析」并存时重复或误跑。"
)


class ReadSourceError(Exception):
    """User-facing read failure."""


def _cell_str(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _header_map(header_row) -> dict[str, int]:
    mapping: dict[str, int] = {}
    if header_row is None:
        return mapping
    for idx, cell in enumerate(header_row):
        name = _cell_str(cell)
        if name and name not in mapping:
            mapping[name] = idx
    return mapping


def read_source(xlsx_path: Path) -> dict:
    if not xlsx_path.exists():
        raise ReadSourceError(f"文件不存在: {xlsx_path}")
    if xlsx_path.suffix.lower() != ".xlsx":
        raise ReadSourceError(f"仅支持 .xlsx 文件，当前为: {xlsx_path.suffix or '(无扩展名)'}")

    try:
        wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    except Exception as exc:  # noqa: BLE001
        raise ReadSourceError(f"无法打开 Excel 文件: {exc}") from exc

    try:
        if SHEET_NAME not in wb.sheetnames:
            raise ReadSourceError(MISSING_SHEET_MSG)

        ws = wb[SHEET_NAME]
        rows = ws.iter_rows(values_only=True)
        try:
            header_row = next(rows)
        except StopIteration as exc:
            raise ReadSourceError(f"子表「{SHEET_NAME}」为空，无法读取表头") from exc

        header_map = _header_map(header_row)
        missing = [h for h in REQUIRED_HEADERS if h not in header_map]
        if missing:
            raise ReadSourceError(
                f"子表「{SHEET_NAME}」缺少必要字段: {', '.join(missing)}"
            )

        asin_i = header_map["ASIN"]
        sku_i = header_map["SKU"]
        specs_i = header_map["详细参数"]
        title_i = header_map["商品标题"]
        bullets_i = header_map["产品卖点"]

        records: list[dict[str, str]] = []
        for row in rows:
            if row is None:
                continue

            def col(i: int) -> str:
                return _cell_str(row[i] if i < len(row) else None)

            asin = col(asin_i)
            if not asin:
                continue
            records.append(
                {
                    "asin": asin,
                    "sku": col(sku_i),
                    "specs": col(specs_i),
                    "title": col(title_i),
                    "bullets": col(bullets_i),
                }
            )

        if not records:
            raise ReadSourceError("没有有效 ASIN")

        return {
            "source_file": str(xlsx_path.resolve()),
            "sheet_name": SHEET_NAME,
            "asin_count": len(records),
            "records": records,
        }
    finally:
        wb.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="从「属性分析」读取 ASIN / SKU / 详细参数 / 商品标题 / 产品卖点"
    )
    parser.add_argument("xlsx_path", type=Path, help="Excel .xlsx 文件路径")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="可选：将 JSON 写入文件；默认打印到 stdout",
    )
    args = parser.parse_args(argv)

    try:
        payload = read_source(args.xlsx_path)
    except ReadSourceError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if args.output:
        args.output.write_text(text, encoding="utf-8")
    else:
        print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
