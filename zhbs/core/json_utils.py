#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""LLM response JSON parsing helpers."""

import json
import re
from typing import Any, Dict, List


def _to_text(content: Any) -> str:
    if content is None:
        return ""
    if isinstance(content, list):
        parts = []
        for item in content:
            if isinstance(item, dict):
                parts.append(str(item.get("text") or item.get("content") or item))
            else:
                parts.append(str(item))
        return "\n".join(parts)
    if isinstance(content, dict):
        return str(content.get("text") or content.get("content") or json.dumps(content, ensure_ascii=False))
    return str(content)


def clean_llm_response(content: Any) -> str:
    """Remove Markdown code fences and surrounding whitespace from an LLM response."""
    content = _to_text(content)
    if not content:
        return ""
    content = content.strip()
    if "```json" in content:
        content = content.split("```json", 1)[1].split("```", 1)[0]
    elif "```" in content:
        parts = content.split("```")
        if len(parts) >= 2:
            content = parts[1]
    return content.strip()


def parse_json_response(content: Any) -> Dict[str, Any]:
    """Extract a JSON object from an LLM response."""
    content = clean_llm_response(content)
    if not content:
        return {}

    try:
        parsed = json.loads(content)
        return parsed if isinstance(parsed, dict) else {"items": parsed}
    except (json.JSONDecodeError, ValueError, TypeError):
        pass

    json_match = re.search(r"\{[\s\S]*\}", content)
    if json_match:
        try:
            parsed = json.loads(json_match.group())
            return parsed if isinstance(parsed, dict) else {"items": parsed}
        except (json.JSONDecodeError, ValueError, TypeError):
            pass

    for pattern in [
        r'\{[^{}]*"评分项"[\s\S]*\}',
        r'\{[^{}]*"分值构成"[\s\S]*\}',
        r'\{[^{}]*"项目名称"[\s\S]*\}',
        r'\{[^{}]*"璇勫垎椤?' + r"[\s\S]*\}",
        r'\{[^{}]*"鍒嗗€兼瀯鎴?' + r"[\s\S]*\}",
        r'\{[^{}]*"椤圭洰鍚嶇О"' + r"[\s\S]*\}",
    ]:
        match = re.search(pattern, content)
        if match:
            try:
                parsed = json.loads(match.group())
                return parsed if isinstance(parsed, dict) else {"items": parsed}
            except (json.JSONDecodeError, ValueError, TypeError):
                pass

    return {}


def parse_json_array(content: Any) -> List:
    """Extract a JSON array from an LLM response."""
    content = clean_llm_response(content)
    if not content:
        return []

    try:
        parsed = json.loads(content)
        return parsed if isinstance(parsed, list) else [parsed]
    except (json.JSONDecodeError, ValueError, TypeError):
        pass

    array_match = re.search(r"\[[\s\S]*\]", content)
    if array_match:
        try:
            parsed = json.loads(array_match.group())
            return parsed if isinstance(parsed, list) else [parsed]
        except (json.JSONDecodeError, ValueError, TypeError):
            pass

    return []
