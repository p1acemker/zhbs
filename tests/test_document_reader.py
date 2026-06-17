from __future__ import annotations

from pathlib import Path

from docx import Document

from zhbs.document.reader import DocumentReader


def test_document_reader_reads_docx_paragraphs_and_tables(tmp_path: Path) -> None:
    docx_path = tmp_path / "reader.docx"
    doc = Document()
    doc.add_paragraph("Plain heading")
    doc.add_paragraph("Paragraph body with delivery commitment.")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Field"
    table.cell(0, 1).text = "Value"
    table.cell(1, 0).text = "Total"
    table.cell(1, 1).text = "100"
    doc.save(docx_path)

    document = DocumentReader().read(str(docx_path))

    assert document.file_type == "DOCX"
    assert any("Paragraph body" in block.text for block in document.blocks)
    assert any("Field | Value" in block.text for block in document.tables)
