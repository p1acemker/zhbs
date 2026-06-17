"""Evidence lookup helpers for statement audit."""

from __future__ import annotations

from typing import Any, Dict, List

from zhbs.document.models import Block, DocumentIR


class EvidenceFinder:
    """Find simple text evidence in document blocks."""

    def __init__(self, document: DocumentIR) -> None:
        self.document = document

    def find_by_keywords(self, keywords: List[str], limit: int = 3) -> List[Dict[str, Any]]:
        if limit <= 0:
            return []
        return self._find_matches(keywords, limit=limit)

    def find_by_section_hint(self, section_hint: str, limit: int = 3) -> List[Dict[str, Any]]:
        if limit <= 0 or not section_hint:
            return []
        matches: List[Dict[str, Any]] = []
        for block in self.document.blocks:
            heading = str(block.metadata.get("title", ""))
            if section_hint in heading or section_hint in block.text:
                matches.append(self._evidence(block, section_hint))
                if len(matches) >= limit:
                    break
        return matches

    def find_by_patterns(self, patterns: List[str], limit: int = 3) -> List[Dict[str, Any]]:
        if limit <= 0:
            return []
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
            "text": _clip_text(block.text, matched),
            "matched": matched,
            "kind": block.kind,
        }


def _clip_text(text: str, matched: str = "") -> str:
    compacted = " ".join(str(text or "").split())
    if len(compacted) <= 500:
        return compacted

    if matched and matched in compacted:
        match_start = compacted.find(matched)
        match_end = match_start + len(matched)
        prefix_needed = match_start > 0
        suffix_needed = match_end < len(compacted)
        marker_length = (3 if prefix_needed else 0) + (3 if suffix_needed else 0)
        body_length = 500 - marker_length
        before_match = max(0, (body_length - len(matched)) // 2)
        start = max(0, match_start - before_match)
        end = start + body_length
        if end < match_end:
            end = match_end
            start = max(0, end - body_length)
        if end > len(compacted):
            end = len(compacted)
            start = max(0, end - body_length)
        prefix = "..." if start > 0 else ""
        suffix = "..." if end < len(compacted) else ""
        return f"{prefix}{compacted[start:end]}{suffix}"

    return f"{compacted[:497]}..."
