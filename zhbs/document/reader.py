#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Readers that build the shared DocumentIR."""

from __future__ import annotations

import re
from pathlib import Path
from typing import List

from zhbs.core.docx_reader import docx_to_tables, docx_to_text
from zhbs.core.pdf_reader import pdf_to_text
from zhbs.document.models import Block, DocumentIR


class DocumentReader:
    """Read PDF/DOCX files into a compact intermediate representation."""

    SUPPORTED_SUFFIXES = {".pdf", ".docx"}

    def read(self, path: str) -> DocumentIR:
        source = Path(path)
        if not source.exists():
            raise FileNotFoundError(f"文件不存在: {source}")
        suffix = source.suffix.lower()
        if suffix not in self.SUPPORTED_SUFFIXES:
            raise ValueError("仅支持 .pdf 和 .docx 文件")
        if suffix == ".pdf":
            return self._read_pdf(source)
        return self._read_docx(source)

    def _read_pdf(self, source: Path) -> DocumentIR:
        pages = pdf_to_text(str(source))
        blocks: List[Block] = []
        for index, text in enumerate(pages, 1):
            blocks.append(
                Block(
                    block_id=f"page-{index}",
                    kind="page",
                    text=text or "",
                    page_or_section=str(index),
                    metadata={"page": index},
                )
            )
        return DocumentIR(
            source_path=str(source),
            file_type="PDF",
            blocks=blocks,
            metadata={"page_count": len(pages), "reader": "pymupdf"},
        )

    def _read_docx(self, source: Path) -> DocumentIR:
        sections = docx_to_text(str(source))
        blocks: List[Block] = []
        for index, text in enumerate(sections, 1):
            title = _first_heading(text) or f"章节 {index}"
            blocks.append(
                Block(
                    block_id=f"section-{index}",
                    kind="section",
                    text=text or "",
                    page_or_section=str(index),
                    metadata={"section": index, "title": title},
                )
            )

        table_blocks: List[Block] = []
        try:
            for table in docx_to_tables(str(source)):
                table_text = table.get("markdown") or "\n".join(" | ".join(row) for row in table.get("rows", []))
                table_blocks.append(
                    Block(
                        block_id=f"table-{table.get('id', len(table_blocks) + 1)}",
                        kind="table",
                        text=table_text,
                        rows=table.get("rows", []),
                        page_or_section=table.get("heading_context", "")[:80],
                        metadata=table,
                    )
                )
        except Exception:
            table_blocks = []

        return DocumentIR(
            source_path=str(source),
            file_type="DOCX",
            blocks=blocks + table_blocks,
            tables=table_blocks,
            metadata={"section_count": len(sections), "table_count": len(table_blocks), "reader": "python-docx"},
        )


def _first_heading(text: str) -> str:
    for line in (text or "").splitlines():
        cleaned = re.sub(r"^#+\s*", "", line).strip()
        if cleaned:
            return cleaned[:120]
    return ""


def read_document(path: str) -> DocumentIR:
    return DocumentReader().read(path)
