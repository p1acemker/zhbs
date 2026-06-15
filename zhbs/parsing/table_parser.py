#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""HTML/Markdown 表格解析工具"""

import re
from typing import List, Dict
from bs4 import BeautifulSoup


def html_table_to_markdown(html_table: str) -> str:
    """将 HTML 表格转换为 Markdown 格式"""
    soup = BeautifulSoup(html_table, "html.parser")
    table = soup.find("table")
    if not table:
        return ""

    rows = []
    for tr in table.find_all("tr"):
        cells = []
        for td in tr.find_all(["td", "th"]):
            text = td.get_text(separator=" ", strip=True)
            text = re.sub(r"\s+", " ", text)
            cells.append(text)
        if cells:
            rows.append(cells)

    if not rows:
        return ""

    max_cols = max(len(row) for row in rows)
    md_lines = []
    for i, row in enumerate(rows):
        while len(row) < max_cols:
            row.append("")
        md_lines.append("| " + " | ".join(row) + " |")
        if i == 0:
            md_lines.append("| " + " | ".join(["---"] * max_cols) + " |")

    return "\n".join(md_lines)


def table_to_text(html_table: str) -> str:
    """将 HTML 表格转换为纯文本（管道分隔）"""
    soup = BeautifulSoup(html_table, "html.parser")
    table = soup.find("table")
    if not table:
        return ""

    rows_text = []
    for tr in table.find_all("tr"):
        cells = []
        for td in tr.find_all(["td", "th"]):
            text = td.get_text(separator=" ", strip=True)
            text = re.sub(r"\s+", " ", text)
            cells.append(text)
        if cells:
            rows_text.append(" | ".join(cells))

    return "\n".join(rows_text)


def is_in_table(pos: int, tables: List[Dict]) -> bool:
    """检查位置是否在表格内"""
    for t in tables:
        start = t.get("start_pos", 0)
        end = t.get("end_pos", 0)
        if start <= pos <= end:
            return True
    return False


def extract_tables_from_markdown(filepath: str) -> List[Dict]:
    """从 Markdown 文件中提取所有 HTML 表格，返回列表"""
    with open(filepath, "r", encoding="utf-8") as f:
        content = f.read()

    table_pattern = re.compile(r"<table>.*?</table>", re.DOTALL | re.IGNORECASE)
    tables = []

    for idx, match in enumerate(table_pattern.finditer(content), 1):
        start_pos = match.start()
        context_start = max(0, start_pos - 500)
        context = content[context_start:start_pos]

        tables.append({
            "id": idx,
            "html": match.group(),
            "markdown": html_table_to_markdown(match.group()),
            "text": table_to_text(match.group()),
            "context": context
        })

    return tables


def parse_html_tables(html_content: str) -> List[Dict]:
    """解析 HTML 内容中的所有表格，返回结构化数据"""
    soup = BeautifulSoup(html_content, "html.parser")
    tables = soup.find_all("table")
    result = []

    for table in tables:
        rows = table.find_all("tr")
        if not rows:
            continue

        table_data = []
        for row in rows:
            cells = row.find_all(["td", "th"])
            row_data = [td.get_text(strip=True) for td in cells]
            if any(cell for cell in row_data if cell and cell != "NaN"):
                table_data.append(row_data)

        if table_data:
            result.append(table_data)

    return result
