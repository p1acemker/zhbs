#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Final targeted fixes for remaining image caption and hanging-indent issues."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph


def clean(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def set_run(run, size: float, bold: bool) -> None:
    run.font.name = "宋体"
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(size)
    run.bold = bold


def format_caption(paragraph, text: str) -> None:
    paragraph.text = ""
    paragraph.add_run(text)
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


def format_level2_without_left_indent(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt = paragraph.paragraph_format
    fmt.left_indent = Cm(0)
    fmt.right_indent = Cm(0)
    fmt.first_line_indent = None
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.5
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    for run in paragraph.runs:
        set_run(run, 15, True)
    ppr = paragraph._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:left"), "0")
    ind.set(qn("w:right"), "0")
    ind.set(qn("w:hanging"), str(int(0.74 * 1440 / 2.54)))


def next_nonempty_paragraph(paragraphs, start_index: int):
    for idx in range(start_index + 1, len(paragraphs)):
        if clean(paragraphs[idx].text):
            return paragraphs[idx]
    return None


def paragraph_has_image(paragraph) -> bool:
    return bool(paragraph._p.xpath(".//w:drawing"))


def top_level_paragraphs(doc: Document):
    paragraphs = []
    for child in doc.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            paragraphs.append(Paragraph(child, doc))
    return paragraphs


def top_level_blocks(doc: Document):
    blocks = []
    for child in doc.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            blocks.append(("paragraph", Paragraph(child, doc)))
        else:
            blocks.append((tag, child))
    return blocks


def next_nonempty_block_paragraph(blocks, start_index: int):
    for idx in range(start_index + 1, len(blocks)):
        kind, obj = blocks[idx]
        if kind == "paragraph" and clean(obj.text):
            return obj
    return None


def convert_anchors_to_inline(doc: Document) -> None:
    for paragraph in doc.paragraphs:
        for anchor in paragraph._p.xpath(".//wp:anchor"):
            anchor.tag = qn("wp:inline")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("docx")
    parser.add_argument("--audit-json", required=True)
    parser.add_argument("-o", "--output", required=True)
    args = parser.parse_args()

    doc = Document(args.docx)
    data = json.loads(Path(args.audit_json).read_text(encoding="utf-8"))

    image_caption_expectations = {}
    level2_paragraph_numbers = set()
    for issue in data.get("issues", []):
        location = issue.get("location", "")
        if issue.get("code") == "IMAGE_CAPTION_NUMBER":
            match = re.search(r"(\d+)", location)
            if match:
                image_caption_expectations[int(match.group(1))] = issue.get("expected", "").replace("名称", "图片名称")
        elif issue.get("code") == "LEFT_INDENT":
            match = re.search(r"(\d+)", location)
            if match:
                level2_paragraph_numbers.add(int(match.group(1)))

    body_paragraphs = top_level_paragraphs(doc)
    body_blocks = top_level_blocks(doc)

    for para_no, paragraph in enumerate(body_paragraphs, start=1):
        if para_no in level2_paragraph_numbers:
            format_level2_without_left_indent(paragraph)

    for para_no, expected in image_caption_expectations.items():
        if not expected:
            continue
        idx = para_no - 1
        if 0 <= idx < len(body_blocks) and body_blocks[idx][0] == "paragraph" and paragraph_has_image(body_blocks[idx][1]):
            caption = next_nonempty_block_paragraph(body_blocks, idx)
            if caption is not None:
                format_caption(caption, expected)

    convert_anchors_to_inline(doc)
    doc.save(args.output)
    print(args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
