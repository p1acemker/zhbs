#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DOCX 文件解析工具 — 使用 python-docx 提取文本和表格结构"""

import re
from typing import List, Dict

try:
    from docx import Document
    from docx.oxml.ns import qn
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


def _check_docx_support():
    if not HAS_DOCX:
        print("错误: python-docx 未安装，请运行 pip install python-docx")
        import sys
        sys.exit(1)


def _get_heading_level(paragraph) -> int:
    """获取段落的标题级别 (1-6)，非标题返回 0"""
    style_name = paragraph.style.name if paragraph.style else ""
    if style_name.startswith("Heading"):
        try:
            return int(style_name.replace("Heading", "").strip())
        except ValueError:
            return 1
    # 中文标题样式
    if style_name in ("标题 1", "标题 2", "标题 3", "标题 4"):
        return int(style_name[-1])
    return 0


def _table_to_text_rows(table) -> List[List[str]]:
    """将 python-docx Table 转为二维文本数组"""
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            text = cell.get_text(separator=" ", strip=True)
            text = re.sub(r"\s+", " ", text)
            cells.append(text)
        if cells:
            rows.append(cells)
    return rows


def _table_to_markdown(table) -> str:
    """将 python-docx Table 转为 Markdown 格式"""
    rows = _table_to_text_rows(table)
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


def _get_merge_info(table) -> List[Dict]:
    """获取表格的合并单元格信息 (rowSpan/colSpan)"""
    merge_info = []
    for row_idx, row in enumerate(table.rows):
        for cell_idx, cell in enumerate(row.cells):
            tc = cell._tc
            tc_pr = tc.find(qn('w:tcPr'))
            if tc_pr is not None:
                grid_span = tc_pr.find(qn('w:gridSpan'))
                v_merge = tc_pr.find(qn('w:vMerge'))
                span_info = {"row": row_idx, "col": cell_idx}
                if grid_span is not None:
                    span_info["colSpan"] = int(grid_span.get(qn('w:val'), '1'))
                if v_merge is not None:
                    val = v_merge.get(qn('w:val'), 'continue')
                    if val == 'restart':
                        span_info["rowSpan"] = 1  # start of vertical merge
                    else:
                        span_info["vMerge"] = "continue"
                if len(span_info) > 2:
                    merge_info.append(span_info)
    return merge_info


def docx_to_text(docx_path: str) -> List[str]:
    """从 DOCX 提取文本，按 Heading 1 分段。

    返回 List[str]，每个元素对应一个顶级章节的全部内容（含子标题和内嵌表格）。
    接口与 pdf_to_text() 对齐，供 extraction 模块使用。
    """
    _check_docx_support()
    doc = Document(docx_path)

    sections = []
    current_section_lines = []
    section_title = "前言"

    def flush_section():
        text = "\n".join(current_section_lines).strip()
        if text:
            sections.append(text)

    # 遍历 document body 的直接子元素，保持段落和表格的阅读顺序
    for element in doc.element.body:
        tag = element.tag.split('}')[-1] if '}' in element.tag else element.tag

        if tag == 'p':
            # 段落
            para = None
            for p in doc.paragraphs:
                if p._element is element:
                    para = p
                    break
            if para is None:
                continue

            level = _get_heading_level(para)
            text = para.get_text(strip=True)

            if level == 1 and text:
                # 新的顶级章节 → 刷新当前段落
                flush_section()
                current_section_lines = [f"# {text}"]
                section_title = text
            elif text:
                if level == 2:
                    current_section_lines.append(f"\n## {text}")
                elif level == 3:
                    current_section_lines.append(f"\n### {text}")
                else:
                    current_section_lines.append(text)

        elif tag == 'tbl':
            # 表格 — 找到对应的 Table 对象
            table = None
            for t in doc.tables:
                if t._element is element:
                    table = t
                    break
            if table:
                rows = _table_to_text_rows(table)
                for row in rows:
                    current_section_lines.append(" | ".join(row))

    flush_section()

    if not sections:
        # 无标题结构时，将全部内容作为一个段落返回
        all_text = "\n".join(p.get_text(strip=True) for p in doc.paragraphs if p.get_text(strip=True))
        if all_text:
            sections.append(all_text)

    return sections


def docx_to_tables(docx_path: str) -> List[Dict]:
    """提取 DOCX 中的所有原生表格，包含合并单元格信息。

    返回:
        [{id, rows, markdown, heading_context, merge_info}]
    """
    _check_docx_support()
    doc = Document(docx_path)

    tables_result = []

    for idx, table in enumerate(doc.tables):
        rows = _table_to_text_rows(table)
        markdown = _table_to_markdown(table)
        merge_info = _get_merge_info(table)

        # 查找表格前的标题作为上下文
        heading_context = ""
        table_element = table._element
        prev = table_element.getprevious()
        while prev is not None:
            prev_tag = prev.tag.split('}')[-1] if '}' in prev.tag else prev.tag
            if prev_tag == 'p':
                prev_text = prev.text_content().strip() if hasattr(prev, 'text_content') else ""
                # 通过 lxml 获取文本
                texts = [node.text for node in prev.iter() if node.text]
                prev_text = " ".join(texts).strip()
                if prev_text:
                    heading_context = prev_text[:200]
                    break
            prev = prev.getprevious()

        tables_result.append({
            "id": idx + 1,
            "rows": rows,
            "markdown": markdown,
            "heading_context": heading_context,
            "merge_info": merge_info
        })

    return tables_result
