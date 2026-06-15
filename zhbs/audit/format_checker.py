#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Format audit adapter for the packaged DOCX audit implementation."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, Optional

import zhbs.audit.docx_format as docx_format


def audit_format_docx(
    docx_path: str,
    requirements_path: Optional[str] = None,
    rule_profile: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    result = docx_format.audit_docx(
        Path(docx_path),
        Path(requirements_path) if requirements_path else None,
        rule_profile=rule_profile,
    )
    return docx_format.result_to_jsonable(result)


def write_format_json(format_result: Dict[str, Any], path: str) -> None:
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(format_result, ensure_ascii=False, indent=2), encoding="utf-8")
