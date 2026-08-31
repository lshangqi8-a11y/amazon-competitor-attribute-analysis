#!/usr/bin/env python3
"""Read ASIN / title / bullets from the 「属性分析」 worksheet. No attribute analysis."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

SHEET_NAME = "属性分析"
REQUIRED_HEADERS = ("ASIN", "商品标题", "产品卖点")


class ReadSourceError(Exception):
    """User-facing read failure."""


def _cell_str(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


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
            raise ReadSourceError(f"未找到子表「{SHEET_NAME}」")

        ws = wb[SHEET_NAME]
        rows = ws.iter_rows(values_only=True)
        try:
            header_row = next(rows)
        except StopIteration as exc:
            raise ReadSourceError(f"子表「{SHEET_NAME}」为空，无法读取表头") from exc

        header_map: dict[str, int] = {}
        for idx, cell in enumerate(header_row):
            name = _cell_str(cell)
            if name and name not in header_map:
                header_map[name] = idx

        missing = [h for h in REQUIRED_HEADERS if h not in header_map]
        if missing:
            raise ReadSourceError(f"缺少必要字段: {', '.join(missing)}")

        asin_i = header_map["ASIN"]
        title_i = header_map["商品标题"]
        bullets_i = header_map["产品卖点"]

        records: list[dict[str, str]] = []
        for row in rows:
            if row is None:
                continue
            asin = _cell_str(row[asin_i] if asin_i < len(row) else None)
            if not asin:
                continue
            title = _cell_str(row[title_i] if title_i < len(row) else None)
            bullets = _cell_str(row[bullets_i] if bullets_i < len(row) else None)
            records.append({"asin": asin, "title": title, "bullets": bullets})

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
    parser = argparse.ArgumentParser(description="从「属性分析」读取 ASIN / 商品标题 / 产品卖点")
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
