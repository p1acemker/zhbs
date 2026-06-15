#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Convert extraction results into business-friendly tables."""

from pathlib import Path
from typing import Any, Dict, List, Optional


def _join_values(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, list):
        return "；".join(_join_values(item) for item in value if item is not None)
    if isinstance(value, dict):
        return "；".join(f"{k}:{_join_values(v)}" for k, v in value.items())
    return str(value)


def basic_info_to_rows(basic_info: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Flatten extract_basic_info() output into a 基础信息表."""
    extraction = basic_info.get("提取结果", {}) if isinstance(basic_info, dict) else {}
    rows = []
    for idx, (field_name, field_data) in enumerate(extraction.items(), 1):
        if isinstance(field_data, dict):
            rows.append({
                "序号": idx,
                "字段": field_name,
                "提取值": field_data.get("值", ""),
                "来源": _join_values(field_data.get("来源", "")),
                "置信度": field_data.get("置信度", ""),
                "提取说明": field_data.get("提取说明", ""),
                "所有候选值": _join_values(field_data.get("所有候选值", [])),
            })
        else:
            rows.append({
                "序号": idx,
                "字段": field_name,
                "提取值": _join_values(field_data),
                "来源": "",
                "置信度": "",
                "提取说明": "",
                "所有候选值": "",
            })
    return rows


def scoring_to_rows(scoring: Optional[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Flatten extract_scoring() output into a 评分标准表."""
    if not scoring or not isinstance(scoring, dict):
        return []

    rows = []
    row_no = 1
    for category in scoring.get("评分详情", []):
        category_name = category.get("类别名称", "")
        category_score = category.get("类别分值", "")
        for item in category.get("评分项", []):
            sub_items = item.get("子项", [])
            common = {
                "序号": row_no,
                "评分大类": category_name,
                "大类分值": category_score,
                "评审因素": item.get("评审因素", ""),
                "分值": item.get("分值", ""),
                "评分标准": item.get("评分标准", ""),
                "来源页码": _join_values(item.get("来源页码", [])),
                "校验结果": item.get("校验结果", ""),
                "校验说明": item.get("校验说明", ""),
            }
            if sub_items:
                common["子项"] = _join_values([
                    f"{sub.get('名称', '')}({sub.get('分值', '')}分)"
                    for sub in sub_items
                ])
            else:
                common["子项"] = ""
            rows.append(common)
            row_no += 1
    return rows


def _append_rows(sheet, rows: List[Dict[str, Any]], headers: List[str]):
    sheet.append(headers)
    for row in rows:
        sheet.append([row.get(header, "") for header in headers])

    sheet.freeze_panes = "A2"
    for column_cells in sheet.columns:
        max_len = 0
        column_letter = column_cells[0].column_letter
        for cell in column_cells:
            max_len = max(max_len, len(str(cell.value or "")))
        sheet.column_dimensions[column_letter].width = min(max(max_len + 2, 10), 60)


def write_extraction_tables(
    basic_info: Dict[str, Any],
    scoring: Optional[Dict[str, Any]],
    output_path: str,
) -> str:
    """Write 基础信息表 and 评分标准表 into one Excel workbook."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError as exc:
        raise RuntimeError("需要安装 openpyxl 才能导出表格：pip install openpyxl") from exc

    basic_rows = basic_info_to_rows(basic_info)
    scoring_rows = scoring_to_rows(scoring)

    workbook = Workbook()
    basic_sheet = workbook.active
    basic_sheet.title = "基础信息表"
    _append_rows(
        basic_sheet,
        basic_rows,
        ["序号", "字段", "提取值", "来源", "置信度", "提取说明", "所有候选值"],
    )

    scoring_sheet = workbook.create_sheet("评分标准表")
    _append_rows(
        scoring_sheet,
        scoring_rows,
        ["序号", "评分大类", "大类分值", "评审因素", "分值", "评分标准", "子项", "来源页码", "校验结果", "校验说明"],
    )

    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    for sheet in (basic_sheet, scoring_sheet):
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return str(path)

