#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Excel template parsing for tender document extraction."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, List, Optional


BASIC_SHEET_KEYWORDS = ("项目基础信息表", "基础信息表", "项目基础信息", "基础信息")
SCORING_SHEET_KEYWORDS = ("项目的评分信息表", "评分信息表", "评分标准表", "项目评分表", "评分")
BASIC_FIELD_HEADERS = ("字段", "字段名称", "信息项", "项目", "名称")
BASIC_VALUE_HEADERS = ("提取值", "内容", "结果", "填写内容", "值")


@dataclass
class BasicTemplateField:
    field_name: str
    row_index: int
    field_column: int
    value_column: int
    note: str = ""


@dataclass
class ScoringTemplateColumn:
    header: str
    column_index: int


@dataclass
class ExtractionTemplate:
    path: str
    basic_sheet_name: str
    scoring_sheet_name: str
    basic_header_row: int
    basic_fields: List[BasicTemplateField]
    scoring_columns: List[str]
    scoring_column_positions: List[ScoringTemplateColumn]
    scoring_header_row: int


def parse_extraction_template(path: str) -> ExtractionTemplate:
    source = Path(path)
    if source.suffix.lower() != ".xlsx":
        raise ValueError("模板文件仅支持 .xlsx")
    if not source.exists():
        raise FileNotFoundError(f"模板文件不存在: {source}")

    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("需要安装 openpyxl 才能解析模板文件") from exc

    workbook = load_workbook(source)
    basic_sheet = _find_sheet(workbook.sheetnames, BASIC_SHEET_KEYWORDS)
    if not basic_sheet:
        raise ValueError("模板缺少项目基础信息表")
    scoring_sheet = _find_sheet(workbook.sheetnames, SCORING_SHEET_KEYWORDS)
    if not scoring_sheet:
        raise ValueError("模板缺少评分信息表")

    basic_header_row, basic_fields = _parse_basic_fields(workbook[basic_sheet])
    scoring_header_row, scoring_column_positions = _parse_scoring_columns(workbook[scoring_sheet])
    scoring_columns = [column.header for column in scoring_column_positions]
    return ExtractionTemplate(
        path=str(source),
        basic_sheet_name=basic_sheet,
        scoring_sheet_name=scoring_sheet,
        basic_header_row=basic_header_row,
        basic_fields=basic_fields,
        scoring_columns=scoring_columns,
        scoring_column_positions=scoring_column_positions,
        scoring_header_row=scoring_header_row,
    )


def _find_sheet(sheet_names: List[str], keywords: Any) -> Optional[str]:
    normalized = {name: _normalize(name) for name in sheet_names}
    for keyword in keywords:
        key = _normalize(keyword)
        for original, candidate in normalized.items():
            if key in candidate:
                return original
    return None


def _parse_basic_fields(sheet: Any) -> tuple:
    header_row, field_column, value_column = _find_basic_header(sheet)
    fields: List[BasicTemplateField] = []
    for row_index in range(header_row + 1, sheet.max_row + 1):
        raw_name = sheet.cell(row_index, field_column).value
        field_name = _cell_text(raw_name)
        if not field_name or field_name in {"合计", "备注"}:
            continue
        fields.append(
            BasicTemplateField(
                field_name=field_name,
                row_index=row_index,
                field_column=field_column,
                value_column=value_column,
            )
        )
    if not fields:
        raise ValueError("项目基础信息表未识别到字段行")
    return header_row, fields


def _find_basic_header(sheet: Any) -> tuple:
    for row in range(1, min(sheet.max_row, 10) + 1):
        values = [_cell_text(sheet.cell(row, col).value) for col in range(1, sheet.max_column + 1)]
        field_col = _find_header_column(values, BASIC_FIELD_HEADERS)
        if field_col is None:
            continue
        value_col = _find_header_column(values, BASIC_VALUE_HEADERS)
        if value_col is None:
            value_col = sheet.max_column + 1
        return row, field_col, value_col
    raise ValueError("项目基础信息表未找到字段列")


def _parse_scoring_columns(sheet: Any) -> tuple:
    best_row = 1
    best_columns: List[str] = []
    best_score = 0
    for row in range(1, min(sheet.max_row, 10) + 1):
        columns = [_cell_text(sheet.cell(row, col).value) for col in range(1, sheet.max_column + 1)]
        score = sum(1 for value in columns if value)
        if score > best_score:
            best_score = score
            best_row = row
            best_columns = columns
    columns = [
        ScoringTemplateColumn(header=value, column_index=index)
        for index, value in enumerate(best_columns, start=1)
        if value
    ]
    if not columns:
        raise ValueError("评分信息表未找到表头")
    return best_row, columns


def _find_header_column(values: List[str], aliases: Any) -> Optional[int]:
    normalized_aliases = {_normalize(alias) for alias in aliases}
    for index, value in enumerate(values, start=1):
        normalized = _normalize(value)
        if normalized in normalized_aliases:
            return index
    return None


def _cell_text(value: Any) -> str:
    return str(value or "").strip()


def _normalize(value: str) -> str:
    return "".join(str(value or "").split()).lower()
