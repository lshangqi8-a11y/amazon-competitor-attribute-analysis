#!/usr/bin/env python3
"""Write one-row-per-ASIN core-attribute wide sheet + LLM summary sheets."""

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
DETAIL_SHEET = "单ASIN属性分析"
DIMENSIONS = ("产品属性", "功能属性", "配件属性")
RESULT_SHEETS = (DETAIL_SHEET, *DIMENSIONS)
SUMMARY_KEYS = (
    ("product_attributes", "产品属性"),
    ("function_attributes", "功能属性"),
    ("accessory_attributes", "配件属性"),
)

EMPTY_VALUE = "无"
CORE_ATTR_PREFIX = "核心属性"

SUMMARY_HEADERS = ("属性类别", "属性描述", "出现次数", "出现频率")
SUMMARY_COL_WIDTHS = (16, 64, 12, 12)

MAX_CORE_ATTRIBUTES = 100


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


def normalize_asin_profiles(
    analysis: dict[str, Any],
    *,
    valid_asins: set[str],
    asin_order: list[str],
) -> tuple[list[dict[str, Any]], int]:
    """Return (profiles in source order, N=max core attr count)."""
    if "asin_profiles" not in analysis:
        raise WriteResultsError("AI JSON 格式错误: 缺少字段 asin_profiles")

    items = analysis["asin_profiles"]
    if not isinstance(items, list):
        raise WriteResultsError("AI JSON 格式错误: asin_profiles 必须是数组")

    by_asin: dict[str, list[str]] = {}
    for i, item in enumerate(items):
        if not isinstance(item, dict):
            raise WriteResultsError(f"AI JSON 格式错误: asin_profiles[{i}] 必须是对象")

        asin = item.get("asin")
        attrs = item.get("core_attributes")
        if not isinstance(asin, str) or not asin.strip():
            raise WriteResultsError(f"AI JSON 格式错误: asin_profiles[{i}].asin 无效")
        asin = asin.strip()
        if asin not in valid_asins:
            continue
        if not isinstance(attrs, list):
            raise WriteResultsError(
                f"AI JSON 格式错误: asin_profiles[{i}].core_attributes 必须是数组"
            )

        cleaned: list[str] = []
        seen: set[str] = set()
        for raw in attrs:
            if not isinstance(raw, str):
                continue
            text = raw.strip()
            if not text or text == EMPTY_VALUE:
                continue
            if text in seen:
                continue
            seen.add(text)
            cleaned.append(text)
            if len(cleaned) >= MAX_CORE_ATTRIBUTES:
                break

        # Later profile for same ASIN replaces earlier (last wins) or merge?
        # Prefer first non-empty; if duplicate ASIN entries, merge unique preserving order.
        if asin in by_asin:
            existing = by_asin[asin]
            for text in cleaned:
                if text not in existing and len(existing) < MAX_CORE_ATTRIBUTES:
                    existing.append(text)
        else:
            by_asin[asin] = cleaned

    max_n = max((len(v) for v in by_asin.values()), default=0)
    if max_n > MAX_CORE_ATTRIBUTES:
        max_n = MAX_CORE_ATTRIBUTES

    profiles: list[dict[str, Any]] = []
    for asin in asin_order:
        attrs = by_asin.get(asin, [])
        profiles.append({"asin": asin, "core_attributes": attrs})

    return profiles, max_n


def build_detail_headers(max_n: int) -> list[str]:
    return ["ASIN"] + [f"{CORE_ATTR_PREFIX}{i}" for i in range(1, max_n + 1)]


def build_detail_matrix(
    profiles: list[dict[str, Any]],
    max_n: int,
) -> tuple[list[str], list[list[str]]]:
    headers = build_detail_headers(max_n)
    rows: list[list[str]] = []
    for p in profiles:
        attrs = list(p["core_attributes"])[:max_n]
        while len(attrs) < max_n:
            attrs.append(EMPTY_VALUE)
        rows.append([p["asin"], *attrs])
    return headers, rows


def normalize_summary_dimension(
    items: Any,
    *,
    key_name: str,
    valid_asins: set[str],
    profiled_asins: set[str],
    asin_count: int,
) -> list[dict[str, Any]]:
    if items is None:
        return []
    if not isinstance(items, list):
        raise WriteResultsError(f"AI JSON 格式错误: {key_name} 必须是数组")

    rows: list[dict[str, Any]] = []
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
            if asin not in profiled_asins:
                continue
            seen.add(asin)
            cleaned.append(asin)

        if not cleaned:
            continue

        count = len(cleaned)
        rows.append(
            {
                "属性类别": category.strip(),
                "属性描述": attribute.strip(),
                "出现次数": count,
                "出现频率": round(count / asin_count, 2),
            }
        )
    return _sort_rows_by_category(rows)


def build_summary_rows(
    analysis: dict[str, Any],
    *,
    valid_asins: set[str],
    profiles: list[dict[str, Any]],
    asin_count: int,
) -> dict[str, list[dict[str, Any]]]:
    if asin_count <= 0:
        raise WriteResultsError("没有有效 ASIN")

    missing = [k for k, _ in SUMMARY_KEYS if k not in analysis]
    if missing:
        raise WriteResultsError(
            f"AI JSON 格式错误: 缺少字段 {', '.join(missing)}"
        )

    # All source ASINs appear in profiles (may have empty core_attributes).
    profiled_asins = {p["asin"] for p in profiles} or valid_asins

    out: dict[str, list[dict[str, Any]]] = {}
    for key, sheet_name in SUMMARY_KEYS:
        out[sheet_name] = normalize_summary_dimension(
            analysis[key],
            key_name=key,
            valid_asins=valid_asins,
            profiled_asins=profiled_asins,
            asin_count=asin_count,
        )
    return out


def _sort_rows_by_category(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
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


def _style_sheet(
    ws: Worksheet,
    *,
    headers: list[str],
    row_count: int,
    col_widths: list[float] | None = None,
    frequency_col: int | None = None,
) -> None:
    bold = Font(bold=True)
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = bold

    if frequency_col is not None:
        for row_idx in range(2, row_count + 2):
            ws.cell(row=row_idx, column=frequency_col).number_format = "0.00"

    ws.freeze_panes = "B2" if headers and headers[0] == "ASIN" else "A2"
    last_row = max(row_count + 1, 1)
    last_col = get_column_letter(len(headers)) if headers else "A"
    if headers:
        ws.auto_filter.ref = f"A1:{last_col}{last_row}"

    if col_widths is None:
        col_widths = [16] + [18] * max(0, len(headers) - 1)
    for idx, width in enumerate(col_widths[: len(headers)], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def _write_detail_sheet(
    ws: Worksheet,
    headers: list[str],
    rows: list[list[str]],
) -> None:
    for r_idx, row in enumerate(rows, start=2):
        for c_idx, value in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=value)
    widths = [16] + [18] * max(0, len(headers) - 1)
    _style_sheet(ws, headers=headers, row_count=len(rows), col_widths=widths)


def _write_summary_sheet(ws: Worksheet, rows: list[dict[str, Any]]) -> None:
    for r_idx, row in enumerate(rows, start=2):
        for c_idx, key in enumerate(SUMMARY_HEADERS, start=1):
            ws.cell(row=r_idx, column=c_idx, value=row[key])
    _style_sheet(
        ws,
        headers=list(SUMMARY_HEADERS),
        row_count=len(rows),
        col_widths=list(SUMMARY_COL_WIDTHS),
        frequency_col=4,
    )


def default_alt_output_path(xlsx_path: Path) -> Path:
    """同目录另存名：原名_属性分析结果.xlsx"""
    return xlsx_path.with_name(f"{xlsx_path.stem}_属性分析结果{xlsx_path.suffix}")


def _save_workbook(wb, primary: Path, *, alt: Path | None) -> Path:
    """优先写 primary；Permission denied / 占用时改写 alt。"""
    try:
        wb.save(primary)
        return primary
    except OSError as exc:
        err = str(exc).lower()
        locked = (
            getattr(exc, "errno", None) == 13
            or "permission denied" in err
            or "being used" in err
            or "access is denied" in err
        )
        if not locked or alt is None:
            raise WriteResultsError(f"文件写入失败: {exc}") from exc
        if alt.resolve() == primary.resolve():
            raise WriteResultsError(f"文件写入失败: {exc}") from exc
        try:
            wb.save(alt)
        except OSError as alt_exc:
            raise WriteResultsError(
                f"源文件可能被占用，且另存也失败。源: {exc}; 另存({alt}): {alt_exc}"
            ) from alt_exc
        return alt


def write_results(
    xlsx_path: Path,
    analysis: dict[str, Any],
    *,
    output_path: Path | None = None,
) -> dict[str, Any]:
    try:
        source = read_source(xlsx_path)
    except ReadSourceError as exc:
        raise WriteResultsError(str(exc)) from exc

    asin_order = [r["asin"] for r in source["records"]]
    valid_asins = set(asin_order)
    asin_count = source["asin_count"]

    profiles, max_n = normalize_asin_profiles(
        analysis, valid_asins=valid_asins, asin_order=asin_order
    )
    detail_headers, detail_rows = build_detail_matrix(profiles, max_n)
    summary_rows = build_summary_rows(
        analysis,
        valid_asins=valid_asins,
        profiles=profiles,
        asin_count=asin_count,
    )

    try:
        wb = load_workbook(xlsx_path)
    except Exception as exc:  # noqa: BLE001
        raise WriteResultsError(f"无法打开 Excel 文件: {exc}") from exc

    saved_to: Path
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

        ws_detail = wb.create_sheet(DETAIL_SHEET, base_idx + 1)
        _write_detail_sheet(ws_detail, detail_headers, detail_rows)

        for offset, dim in enumerate(DIMENSIONS):
            ws = wb.create_sheet(dim, base_idx + 2 + offset)
            _write_summary_sheet(ws, summary_rows[dim])

        names = wb.sheetnames
        source_idx = names.index(SOURCE_SHEET)
        desired = list(RESULT_SHEETS)
        current_after = names[source_idx + 1 : source_idx + 1 + len(RESULT_SHEETS)]
        if current_after != desired:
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

        if output_path is not None:
            saved_to = _save_workbook(wb, output_path, alt=None)
        else:
            saved_to = _save_workbook(
                wb, xlsx_path, alt=default_alt_output_path(xlsx_path)
            )
    finally:
        wb.close()

    return {
        "source_file": str(xlsx_path.resolve()),
        "output_file": str(saved_to.resolve()),
        "saved_as_alternate": saved_to.resolve() != xlsx_path.resolve(),
        "asin_count": asin_count,
        "core_attribute_columns": max_n,
        "sheets": {
            DETAIL_SHEET: len(detail_rows),
            **{d: len(summary_rows[d]) for d in DIMENSIONS},
        },
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="写回单ASIN核心属性宽表，并写入LLM三维同义合并汇总"
    )
    parser.add_argument("xlsx_path", type=Path, help="源 Excel .xlsx（读取源表；默认原地写回）")
    parser.add_argument("analysis_json", type=Path, help="AI 分析 JSON")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="可选：指定输出路径；默认写回源文件，占用失败则另存为「原名_属性分析结果.xlsx」",
    )
    args = parser.parse_args(argv)

    try:
        analysis = _load_analysis(args.analysis_json)
        summary = write_results(args.xlsx_path, analysis, output_path=args.output)
    except WriteResultsError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
