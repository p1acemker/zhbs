#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Service interface for bid document format audit."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional

from zhbs.audit.format_checker import audit_format_docx
from zhbs.audit.models import AuditReport
from zhbs.audit.report import (
    issue_suggestion,
    write_audit_docx,
    write_audit_json,
    write_audit_markdown,
)
from zhbs.audit.rules import load_rule_profile


def audit_bid_document(
    *,
    bid_file: str,
    output_dir: str,
    requirements_file: Optional[str] = None,
    return_detail: bool = True,
    generate_markdown: bool = True,
    generate_docx_report: bool = False,
) -> Dict[str, Any]:
    """Audit a bid DOCX format and write JSON/Markdown reports."""
    bid_path = Path(bid_file)
    if not bid_path.exists():
        raise FileNotFoundError(f"文件不存在: {bid_path}")
    if bid_path.suffix.lower() != ".docx":
        raise ValueError("审核投标文件仅支持 .docx")

    target_dir = Path(output_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    stem = bid_path.stem

    rules = load_rule_profile(requirements_file)
    notes = [f"审核规则配置: {rules.get('profile_path', '')}"]
    notes.extend(rules.get("notes", []))

    format_result = audit_format_docx(
        str(bid_path),
        requirements_file,
        rule_profile=rules,
    )
    sections = format_result.get("sections", [])
    issues = [_format_issue(issue) for issue in format_result.get("issues", [])]
    format_summary = format_result.get("summary", {})
    notes.extend(format_result.get("notes", []))

    errors = sum(1 for issue in issues if issue.get("severity") == "ERROR")
    warnings = sum(1 for issue in issues if issue.get("severity") == "WARN")
    summary = {
        "errors": errors,
        "warnings": warnings,
        "format_issues": len(issues),
        "headings": format_summary.get("headings", 0),
        "tables": format_summary.get("tables", 0),
        "images": format_summary.get("images", 0),
        "body_paragraphs": format_summary.get("body_paragraphs", 0),
    }
    report = AuditReport(
        docx_path=str(bid_path),
        passed=errors == 0,
        summary=summary,
        sections=sections,
        issues=issues,
        notes=notes,
    )

    files: Dict[str, Optional[str]] = {}
    json_path = target_dir / f"{stem}_格式审核.json"
    files["json"] = write_audit_json(report, str(json_path), return_detail=return_detail)
    if generate_markdown:
        md_path = target_dir / f"{stem}_格式审核.md"
        files["markdown"] = write_audit_markdown(report, str(md_path))
    if generate_docx_report:
        docx_report_path = target_dir / f"{stem}_格式审核报告.docx"
        files["docx_report"] = write_audit_docx(report, str(docx_report_path))

    return {
        "report": report.to_dict(return_detail=return_detail),
        "files": {label: value for label, value in files.items() if value},
    }


def _format_issue(issue: Dict[str, Any]) -> Dict[str, Any]:
    normalized = dict(issue)
    normalized["category"] = "format"
    normalized["suggestion"] = normalized.get("suggestion") or issue_suggestion(normalized)
    return normalized
