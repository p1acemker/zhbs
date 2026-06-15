#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""字段冲突裁决与置信度评分。"""

import re
from collections import Counter
from dataclasses import dataclass
from typing import Any, List, Optional


@dataclass
class ResolutionResult:
    """单个字段的冲突裁决结果。"""

    chosen_value: str
    confidence: float
    all_candidates: List[str]
    sources: List[str]
    is_conflict: bool
    conflict_detail: str
    resolution_method: str


_DATE_FIELDS = {"招标公告发布时间", "投标截止时间", "项目周期"}
_FULLNAME_FIELDS = {"项目名称", "招标单位", "投标产品"}
_BUDGET_FIELDS = {"项目预算（限价）", "项目资金来源"}
_INFERRED_WORDS = ["约", "大概", "左右", "估计", "可能", "预计"]

_DATE_PATTERN = re.compile(r"(\d{4})\s*[-年/]\s*(\d{1,2})\s*[-月/]\s*(\d{1,2})")


def _candidate_to_text(value: Any) -> str:
    """Normalize model-returned values into comparable text."""
    if value is None:
        return ""
    if isinstance(value, list):
        return "；".join(_candidate_to_text(item) for item in value if item is not None).strip()
    if isinstance(value, dict):
        return "；".join(f"{key}:{_candidate_to_text(val)}" for key, val in value.items()).strip()
    return str(value).strip()


def _parse_date(text: str) -> Optional[tuple]:
    match = _DATE_PATTERN.search(text)
    if match:
        return (int(match.group(1)), int(match.group(2)), int(match.group(3)))
    return None


def _extract_page_start(page_range_str: str) -> int:
    match = re.search(r"(\d+)", page_range_str or "")
    return int(match.group(1)) if match else 0


def _score_candidate(value: str, source_page_start: int, all_candidates: List[str]) -> float:
    score = 0.5
    score += max(0, 0.1 * (1 - source_page_start / 50))

    if len(value) > 2:
        score += min(0.15, len(value) * 0.005)

    for other in all_candidates:
        if other != value and other in value and len(value) > len(other):
            score += 0.1
            break

    if any(word in value for word in _INFERRED_WORDS):
        score -= 0.1

    return min(max(score, 0.0), 1.0)


def resolve_field(
    field_name: str,
    candidates: List[Any],
    sources: List[str],
    page_ranges: List[str],
) -> ResolutionResult:
    """Resolve multiple extraction candidates for one field."""
    text_candidates = [_candidate_to_text(value) for value in candidates]
    text_candidates = [value for value in text_candidates if value]

    if not text_candidates:
        return ResolutionResult(
            chosen_value="未在文档中找到",
            confidence=0.0,
            all_candidates=[],
            sources=[],
            is_conflict=False,
            conflict_detail="",
            resolution_method="未找到",
        )

    if len(text_candidates) == 1:
        return ResolutionResult(
            chosen_value=text_candidates[0],
            confidence=0.65,
            all_candidates=text_candidates,
            sources=sources,
            is_conflict=False,
            conflict_detail="",
            resolution_method="唯一值",
        )

    normalized = [_candidate_to_text(value) for value in text_candidates]
    if len(set(normalized)) == 1:
        return ResolutionResult(
            chosen_value=text_candidates[0],
            confidence=min(0.9 + 0.025 * len(text_candidates), 0.95),
            all_candidates=text_candidates,
            sources=sources,
            is_conflict=False,
            conflict_detail="",
            resolution_method="多数一致",
        )

    counter = Counter(normalized)
    most_common_val, most_common_count = counter.most_common(1)[0]
    if most_common_count >= 2 and most_common_count > len(text_candidates) / 2:
        originals = [value for value in text_candidates if _candidate_to_text(value) == most_common_val]
        chosen = max(originals, key=len)
        confidence = 0.75 + 0.1 * (most_common_count / len(text_candidates))
        return ResolutionResult(
            chosen_value=chosen,
            confidence=min(confidence, 0.85),
            all_candidates=text_candidates,
            sources=sources,
            is_conflict=False,
            conflict_detail="",
            resolution_method="多数一致",
        )

    if field_name in _DATE_FIELDS:
        dated = []
        for index, value in enumerate(text_candidates):
            parsed = _parse_date(value)
            if parsed:
                dated.append((parsed, index))
        if len(dated) >= 2:
            dated.sort(reverse=True)
            best_index = dated[0][1]
            return ResolutionResult(
                chosen_value=text_candidates[best_index],
                confidence=0.70,
                all_candidates=text_candidates,
                sources=sources,
                is_conflict=True,
                conflict_detail=f"日期不一致，选择最新日期: {text_candidates[best_index]}",
                resolution_method="最新日期优先",
            )

    if field_name in _FULLNAME_FIELDS or field_name in _BUDGET_FIELDS:
        longest = max(text_candidates, key=len)
        return ResolutionResult(
            chosen_value=longest,
            confidence=0.75,
            all_candidates=text_candidates,
            sources=sources,
            is_conflict=True,
            conflict_detail=f"候选值不一致，选择最完整版本（共{len(text_candidates)}个候选）",
            resolution_method="全称优先",
        )

    scored = []
    for index, value in enumerate(text_candidates):
        page_start = _extract_page_start(page_ranges[index]) if index < len(page_ranges) else 0
        scored.append((_score_candidate(value, page_start, text_candidates), index))

    scored.sort(reverse=True)
    best_score, best_index = scored[0]
    is_close = len(scored) >= 2 and abs(best_score - scored[1][0]) < 0.05
    all_different = len(set(normalized)) == len(normalized)

    return ResolutionResult(
        chosen_value=text_candidates[best_index],
        confidence=max(0.50, best_score),
        all_candidates=text_candidates,
        sources=sources,
        is_conflict=is_close or all_different,
        conflict_detail=(
            f"存在{len(text_candidates)}个不一致候选值，已按正文优先规则选择"
            if is_close or all_different
            else ""
        ),
        resolution_method="正文优先",
    )
