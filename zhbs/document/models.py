#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Shared document intermediate representation."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional, Tuple


@dataclass
class Evidence:
    """A stable pointer to source content used by extraction and audit."""

    source: str
    page_or_section: str
    block_id: str
    text: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class Block:
    """One logical document block."""

    block_id: str
    kind: str
    text: str = ""
    page_or_section: str = ""
    level: Optional[int] = None
    rows: List[List[str]] = field(default_factory=list)
    metadata: Dict[str, Any] = field(default_factory=dict)

    def evidence(self, source: str) -> Evidence:
        return Evidence(
            source=source,
            page_or_section=self.page_or_section,
            block_id=self.block_id,
            text=self.text[:1000],
        )

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class DocumentIR:
    """Document-level representation shared by parsing and audit pipelines."""

    source_path: str
    file_type: str
    blocks: List[Block] = field(default_factory=list)
    tables: List[Block] = field(default_factory=list)
    images: List[Block] = field(default_factory=list)
    metadata: Dict[str, Any] = field(default_factory=dict)

    @property
    def text(self) -> str:
        return "\n\n".join(block.text for block in self.blocks if block.text)

    def text_pages(self) -> List[str]:
        """Return legacy page/section text list for existing extractors."""
        pages: Dict[str, List[str]] = {}
        for block in self.blocks:
            if block.text:
                pages.setdefault(block.page_or_section or "1", []).append(block.text)
        return ["\n".join(parts) for _, parts in sorted(pages.items(), key=lambda item: _sort_key(item[0]))]

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _sort_key(value: str) -> Tuple[int, str]:
    try:
        return (0, f"{int(value):08d}")
    except (TypeError, ValueError):
        return (1, str(value))
