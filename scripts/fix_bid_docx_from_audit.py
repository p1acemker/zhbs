#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Targeted second-pass DOCX formatter driven by audit JSON."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def iter_all_tables(tables) -> Iterable:
    for table in tables:
        yield table
        for row in table.rows:
            for cell in row.cells:
                yield from iter_all_tables(cell.tables)


def set_run(run, size: float, bold: bool) -> None:
    run.font.name = "宋体"
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(size)
    run.bold = bold


def format_body(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = paragraph.paragraph_format
    fmt.left_indent = Cm(0)
    fmt.right_indent = Cm(0)
    fmt.first_line_indent = Cm(0.74)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.5
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    for run in paragraph.runs:
        set_run(run, 10.5, False)


def format_table_header(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt = paragraph.paragraph_format
    fmt.left_indent = Cm(0)
    fmt.right_indent = Cm(0)
    fmt.first_line_indent = None
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.0
    fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    for run in paragraph.runs:
        set_run(run, 9, True)


def format_caption(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt = paragraph.paragraph_format
    fmt.left_indent = Cm(0)
    fmt.right_indent = Cm(0)
    fmt.first_line_indent = None
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.5
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    for run in paragraph.runs:
        set_run(run, 9, False)


def set_text(paragraph, text: str) -> None:
    paragraph.text = ""
    paragraph.add_run(text)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("docx")
    parser.add_argument("--audit-json", required=True)
    parser.add_argument("-o", "--output", required=True)
    args = parser.parse_args()

    doc = Document(args.docx)
    data = json.loads(Path(args.audit_json).read_text(encoding="utf-8"))

    body_para_numbers = set()
    for issue in data.get("issues", []):
        match = re.match(r"段落(\d+) 正文", issue.get("location", ""))
        if match:
            body_para_numbers.add(int(match.group(1)))

    para_no = 0
    image_caption_no = 1
    for paragraph in doc.paragraphs:
        para_no += 1
        if para_no in body_para_numbers:
            format_body(paragraph)
        text = re.sub(r"\s+", " ", paragraph.text or "").strip()
        if re.match(r"^图\s+\d+(?:\.\d+)*\s+\S+", text):
            set_text(paragraph, f"图 {image_caption_no} 图片名称")
            format_caption(paragraph)
            image_caption_no += 1
        elif re.match(r"^表\s+\d+(?:\.\d+)*\s+\S+", text):
            format_caption(paragraph)

    for table in iter_all_tables(doc.tables):
        if not table.rows:
            continue
        for cell in table.rows[0].cells:
            for paragraph in cell.paragraphs:
                format_table_header(paragraph)
            for nested in iter_all_tables(cell.tables):
                if nested.rows:
                    for nested_cell in nested.rows[0].cells:
                        for paragraph in nested_cell.paragraphs:
                            format_table_header(paragraph)

    doc.save(args.output)
    print(args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
