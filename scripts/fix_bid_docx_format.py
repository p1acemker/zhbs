#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Apply the bid-format requirements to an existing DOCX.

This is a pragmatic formatter paired with ``audit_bid_docx_format.py``. It keeps
the document content intact where possible and writes a new DOCX.
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Any, Iterable, Optional, Tuple

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph


EMU_PER_CM = 360000

CN_NUM = "一二三四五六七八九十百千万〇零两"

HEADING_PATTERNS = [
    (1, re.compile(rf"^[{CN_NUM}]+、\s*\S+")),
    (2, re.compile(rf"^（[{CN_NUM}]+）\s*\S+")),
    (3, re.compile(r"^[1-9]\d*[\.．、]\s*\S+")),
    (4, re.compile(r"^（[1-9]\d*）\s*\S+")),
    (5, re.compile(r"^\[[1-9]\d*\]\s*\S+")),
    (6, re.compile(r"^[a-zA-Z][\.．]\s*\S+")),
]

SIZE_PT = {
    "heading_1": 16,
    "heading_2": 15,
    "heading_3": 15,
    "heading_4": 14,
    "heading_5": 14,
    "heading_6": 12,
    "body": 10.5,
    "caption": 9,
    "catalog": 14,
}


def iter_block_items(doc: Document) -> Iterable[Tuple[str, Any]]:
    for child in doc.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            yield "paragraph", Paragraph(child, doc)
        elif tag == "tbl":
            yield "table", Table(child, doc)


def clean_text(paragraph: Paragraph) -> str:
    return re.sub(r"\s+", " ", paragraph.text or "").strip()


def detect_heading(text: str) -> int:
    if not text or len(text) > 160 or re.match(r"^(图|表)\s*\d", text):
        return 0
    for level, pattern in HEADING_PATTERNS:
        if pattern.match(text):
            return level
    return 0


def has_image(paragraph: Paragraph) -> bool:
    return bool(paragraph._p.xpath(".//w:drawing"))


def is_caption(text: str) -> bool:
    return bool(re.match(r"^(图|表)\s+\d+(?:\.\d+)*\s+\S+", text))


def is_catalog(text: str) -> bool:
    return text == "目录" or bool(re.match(r"^.+\.{2,}\s*[IVXLCDMivxlcdm\d]+$", text))


def set_run_font(run, size_pt: float, bold: bool, font_name: str = "宋体") -> None:
    run.font.name = font_name
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold


def set_para_common(
    paragraph: Paragraph,
    *,
    size_pt: float,
    bold: bool,
    alignment,
    first_line_cm: Optional[float] = None,
    hanging_cm: Optional[float] = None,
    line_spacing: float = 1.5,
    outline_level: Optional[int] = None,
) -> None:
    paragraph.alignment = alignment
    fmt = paragraph.paragraph_format
    fmt.left_indent = Cm(0)
    fmt.right_indent = Cm(0)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = line_spacing
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    fmt.first_line_indent = Cm(first_line_cm) if first_line_cm is not None else None
    if hanging_cm is not None:
        fmt.left_indent = Cm(hanging_cm)
        fmt.first_line_indent = Cm(-hanging_cm)
    for run in paragraph.runs:
        set_run_font(run, size_pt, bold)
    if outline_level is not None:
        set_outline_level(paragraph, outline_level)


def set_outline_level(paragraph: Paragraph, level: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    outline = ppr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        ppr.append(outline)
    outline.set(qn("w:val"), str(max(level - 1, 0)))


def format_paragraph(paragraph: Paragraph) -> None:
    text = clean_text(paragraph)
    if not text and not has_image(paragraph):
        return

    if has_image(paragraph):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = 1.5
        return

    level = detect_heading(text)
    if level:
        kwargs = {
            "size_pt": SIZE_PT[f"heading_{level}"],
            "bold": True,
            "alignment": WD_ALIGN_PARAGRAPH.LEFT,
            "line_spacing": 1.5,
            "outline_level": 1,
        }
        if level == 2:
            kwargs["hanging_cm"] = 0.74
        set_para_common(paragraph, **kwargs)
    elif is_caption(text):
        set_para_common(
            paragraph,
            size_pt=SIZE_PT["caption"],
            bold=False,
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            line_spacing=1.5,
        )
    elif is_catalog(text):
        set_para_common(
            paragraph,
            size_pt=SIZE_PT["catalog"],
            bold=True,
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            line_spacing=1.5,
        )
    else:
        set_para_common(
            paragraph,
            size_pt=SIZE_PT["body"],
            bold=False,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            first_line_cm=0.74,
            line_spacing=1.5,
        )


def set_cell_text_style(cell, *, header: bool) -> None:
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if header else WD_ALIGN_PARAGRAPH.LEFT
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
        fmt.left_indent = Cm(0)
        fmt.right_indent = Cm(0)
        fmt.first_line_indent = None
        for run in paragraph.runs:
            set_run_font(run, SIZE_PT["caption"], header)


def format_table(table: Table) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    try:
        table.style = "Table Grid"
    except Exception:
        pass
    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            set_cell_text_style(cell, header=row_idx == 0)


def insert_paragraph_before(element, text: str) -> Paragraph:
    new_p = OxmlElement("w:p")
    element.addprevious(new_p)
    paragraph = Paragraph(new_p, element.getparent())
    paragraph.add_run(text)
    return paragraph


def prev_text(blocks: list[Tuple[str, Any]], index: int) -> str:
    for i in range(index - 1, -1, -1):
        kind, obj = blocks[i]
        if kind == "paragraph":
            text = clean_text(obj)
            if text:
                return text
    return ""


def next_para(blocks: list[Tuple[str, Any]], index: int) -> Optional[Paragraph]:
    for i in range(index + 1, len(blocks)):
        kind, obj = blocks[i]
        if kind == "paragraph" and clean_text(obj):
            return obj
    return None


def ensure_captions(doc: Document) -> None:
    blocks = list(iter_block_items(doc))
    table_no = 1
    image_no = 1
    for idx, (kind, obj) in enumerate(blocks):
        if kind == "table":
            if not re.match(r"^表\s+\d+(?:\.\d+)*\s+\S+", prev_text(blocks, idx)):
                caption = insert_paragraph_before(obj._tbl, f"表 {table_no} 表格名称")
                set_para_common(caption, size_pt=9, bold=False, alignment=WD_ALIGN_PARAGRAPH.CENTER)
            table_no += 1
        elif kind == "paragraph" and has_image(obj):
            following = next_para(blocks, idx)
            if following is None or not re.match(r"^图\s+\d+(?:\.\d+)*\s+\S+", clean_text(following)):
                new_p = OxmlElement("w:p")
                obj._p.addnext(new_p)
                caption = Paragraph(new_p, obj._p.getparent())
                caption.add_run(f"图 {image_no} 图片名称")
                set_para_common(caption, size_pt=9, bold=False, alignment=WD_ALIGN_PARAGRAPH.CENTER)
            image_no += 1


def resize_images(doc: Document) -> None:
    for paragraph in doc.paragraphs:
        drawings = paragraph._p.xpath(".//w:drawing")
        if not drawings:
            continue
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if len(drawings) == 1:
            width_cm, height_cm = 8.69, 17.0
        else:
            width_cm, height_cm = 8.5, 5.6
        for drawing in drawings:
            for extent in drawing.xpath(".//wp:extent"):
                extent.set("cx", str(int(width_cm * EMU_PER_CM)))
                extent.set("cy", str(int(height_cm * EMU_PER_CM)))


def fix_docx(input_path: Path, output_path: Path) -> None:
    doc = Document(str(input_path))

    for section in doc.sections:
        section.left_margin = Cm(1.9)
        section.right_margin = Cm(1.9)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)

    for kind, obj in iter_block_items(doc):
        if kind == "paragraph":
            format_paragraph(obj)
        elif kind == "table":
            format_table(obj)

    ensure_captions(doc)
    resize_images(doc)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply bid DOCX formatting requirements.")
    parser.add_argument("input", help="Input DOCX")
    parser.add_argument("-o", "--output", required=True, help="Output DOCX")
    args = parser.parse_args()
    fix_docx(Path(args.input), Path(args.output))
    print(args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
