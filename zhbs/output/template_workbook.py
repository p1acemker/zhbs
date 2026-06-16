#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fill user-provided extraction templates with parsed tender data."""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Any, Dict, List

from zhbs.extraction.template import parse_extraction_template


BASIC_VALUE_ALIASES = ("提取值", "内容", "结果", "填写内容", "值")
SCORING_COLUMN_MAP = {
    "序号": "序号",
    "评分大类": "评分大类",
    "评审方面": "评分大类",
    "大类分值": "大类分值",
    "评审内容": "评审因素",
    "评审因素": "评审因素",
    "评价指标及权重": "评分标准",
    "评分标准": "评分标准",
    "评分细则": "评分标准",
    "分值": "分值",
    "来源页码": "来源页码",
    "校验结果": "校验结果",
    "校验说明": "校验说明",
}


def write_template_workbook(
    template_path: str,
    basic_info: Dict[str, Any],
    scoring: Dict[str, Any],
    output_path: str,
) -> str:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("需要安装 openpyxl 才能回填模板表格") from exc

    template = parse_extraction_template(template_path)
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(template_path, output)

    workbook = load_workbook(output)
    basic_sheet = workbook[template.basic_sheet_name]
    scoring_sheet = workbook[template.scoring_sheet_name]

    basic_values = _basic_value_map(basic_info)
    _ensure_basic_value_header(basic_sheet, template.basic_header_row, template.basic_fields)
    for field in template.basic_fields:
        basic_sheet.cell(field.row_index, field.value_column).value = basic_values.get(field.field_name, "")

    rows = _scoring_rows(scoring)
    _clear_existing_scoring_cells(
        scoring_sheet,
        template.scoring_header_row,
        [column.column_index for column in template.scoring_column_positions],
        len(rows),
    )
    for offset, row in enumerate(rows, start=1):
        target_row = template.scoring_header_row + offset
        for column in template.scoring_column_positions:
            scoring_sheet.cell(target_row, column.column_index).value = _mapped_scoring_value(column.header, row)

    workbook.save(output)
    return str(output)


def _basic_value_map(basic_info: Dict[str, Any]) -> Dict[str, str]:
    extraction = basic_info.get("提取结果", {}) if isinstance(basic_info, dict) else {}
    values: Dict[str, str] = {}
    for field_name, field_data in extraction.items():
        if isinstance(field_data, dict):
            values[field_name] = str(field_data.get("值", "") or "")
        else:
            values[field_name] = str(field_data or "")
    return values


def _ensure_basic_value_header(sheet: Any, header_row: int, fields: List[Any]) -> None:
    if not fields:
        return
    value_column = fields[0].value_column
    if not sheet.cell(header_row, value_column).value:
        sheet.cell(header_row, value_column).value = "提取值"


def _clear_existing_scoring_cells(sheet: Any, header_row: int, column_indexes: List[int], row_count: int) -> None:
    if not column_indexes:
        return
    last_row = max(sheet.max_row, header_row + row_count)
    for row_index in range(header_row + 1, last_row + 1):
        for column_index in column_indexes:
            sheet.cell(row_index, column_index).value = None


def _scoring_rows(scoring: Dict[str, Any]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    row_no = 1
    for category in (scoring or {}).get("评分详情", []):
        for item in category.get("评分项", []):
            rows.append(
                {
                    "序号": row_no,
                    "评分大类": category.get("类别名称", ""),
                    "大类分值": category.get("类别分值", ""),
                    "评审因素": item.get("评审因素", ""),
                    "分值": str(item.get("分值", "") or ""),
                    "评分标准": item.get("评分标准", ""),
                    "来源页码": _join_values(item.get("来源页码", [])),
                    "校验结果": item.get("校验结果", ""),
                    "校验说明": item.get("校验说明", ""),
                }
            )
            row_no += 1
    return rows


def _mapped_scoring_value(header: str, row: Dict[str, Any]) -> Any:
    key = SCORING_COLUMN_MAP.get(header)
    if key is None:
        return ""
    return row.get(key, "")


def _join_values(value: Any) -> str:
    if isinstance(value, list):
        return "；".join(str(item) for item in value)
    return str(value or "")
