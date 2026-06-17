"""Evidence lookup helpers for statement audit."""

from __future__ import annotations

import re
from typing import Any, Dict, List

from zhbs.document.models import Block, DocumentIR


class EvidenceFinder:
    """Find simple text evidence in document blocks."""

    def __init__(self, document: DocumentIR) -> None:
        self.document = document

    def find_by_keywords(self, keywords: List[str], *, limit: int = 3) -> List[Dict[str, Any]]:
        return self._find_matches(keywords, limit=limit)

    def find_by_section_hint(self, section_hint: str, *, limit: int = 3) -> List[Dict[str, Any]]:
        if not section_hint:
            return []
        matches: List[Dict[str, Any]] = []
        for block in self.document.blocks:
            heading = str(block.metadata.get("title", ""))
            if section_hint in heading or section_hint in block.text:
                matches.append(self._evidence(block, section_hint))
                if len(matches) >= limit:
                    break
        return matches

    def find_by_patterns(self, patterns: List[str], *, limit: int = 3) -> List[Dict[str, Any]]:
        return self._find_matches(patterns, limit=limit)

    def _find_matches(self, needles: List[str], *, limit: int) -> List[Dict[str, Any]]:
        matches: List[Dict[str, Any]] = []
        for block in self.document.blocks:
            for needle in needles:
                if needle and needle in block.text:
                    matches.append(self._evidence(block, needle))
                    break
            if len(matches) >= limit:
                break
        return matches

    def _evidence(self, block: Block, matched: str) -> Dict[str, Any]:
        return {
            "source": self.document.source_path,
            "block_id": block.block_id,
            "page_or_section": block.page_or_section,
            "heading": str(block.metadata.get("title", "")),
            "text": _clip_text(block.text),
            "matched": matched,
            "kind": block.kind,
        }


def _clip_text(text: str) -> str:
    compacted = re.sub(r"\s+", " ", text).strip()
    if len(compacted) <= 500:
        return compacted
    return f"{compacted[:500]}..."
