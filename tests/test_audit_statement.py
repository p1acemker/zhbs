from __future__ import annotations

from zhbs.audit.statement import EvidenceFinder
from zhbs.document.models import Block, DocumentIR


def _document() -> DocumentIR:
    return DocumentIR(
        source_path="bid.docx",
        file_type="DOCX",
        blocks=[
            Block(block_id="section-1", kind="section", text="一、商务响应\n我方承诺按招标文件要求提交投标保证金。", page_or_section="1", metadata={"title": "商务响应"}),
            Block(block_id="section-2", kind="section", text="二、质量保证\n我方会尽量满足供货要求。", page_or_section="2", metadata={"title": "质量保证"}),
            Block(block_id="table-1", kind="table", text="投标总价 | 100万元", page_or_section="报价表", rows=[["投标总价", "100万元"]]),
        ],
    )


def test_evidence_finder_finds_keyword_matches_with_limit() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_keywords(["投标保证金", "保证金"], limit=1)

    assert len(matches) == 1
    assert matches[0]["block_id"] == "section-1"
    assert matches[0]["page_or_section"] == "1"
    assert "投标保证金" in matches[0]["text"]


def test_evidence_finder_accepts_positional_limit() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_keywords(["投标保证金"], 1)

    assert len(matches) == 1
    assert matches[0]["block_id"] == "section-1"


def test_evidence_finder_finds_section_hint_before_keywords() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_section_hint("质量保证", limit=2)

    assert [match["block_id"] for match in matches] == ["section-2"]


def test_evidence_finder_finds_patterns_in_text() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_patterns(["尽量", "视情况"], limit=3)

    assert len(matches) == 1
    assert matches[0]["block_id"] == "section-2"
    assert matches[0]["matched"] == "尽量"
