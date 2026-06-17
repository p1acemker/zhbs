#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Orchestrate format and statement audit checks."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional

from zhbs.audit.format_checker import audit_format_docx
from zhbs.audit.models import AuditReport
from zhbs.audit.report import issue_suggestion
from zhbs.audit.rules import load_rule_profile
from zhbs.audit.statement import audit_statements
from zhbs.audit.template import load_audit_template, resolve_template_path
from zhbs.document.reader import DocumentReader


ZERO_STATEMENT_SUMMARY = {
    "statement_rules": 0,
    "statement_passed": 0,
    "content_issues": 0,
    "pricing_rules": 0,
    "pricing_issues": 0,
}


class AuditOrchestrator:
    def __init__(self, reader: Optional[DocumentReader] = None, llm_judge: Any = None) -> None:
        self.reader = reader or DocumentReader()
        self.llm_judge = llm_judge

    def run(
        self,
        bid_file: str,
        requirements_file: Optional[str] = None,
        standard_template_file: Optional[str] = None,
        enable_statement_audit: bool = True,
    ) -> AuditReport:
        bid_path = Path(bid_file)
        rules = load_rule_profile(requirements_file)
        notes = [f"瀹℃牳瑙勫垯閰嶇疆: {rules.get('profile_path', '')}"]
        notes.extend(rules.get("notes", []))

        format_result = audit_format_docx(
            str(bid_path),
            requirements_file,
            rule_profile=rules,
        )
        sections = format_result.get("sections", [])
        issues = [_format_issue(issue) for issue in format_result.get("issues", [])]
        findings = []
        format_summary = format_result.get("summary", {})
        notes.extend(format_result.get("notes", []))

        summary: Dict[str, Any] = {
            "format_issues": len(issues),
            "headings": format_summary.get("headings", 0),
            "tables": format_summary.get("tables", 0),
            "images": format_summary.get("images", 0),
            "body_paragraphs": format_summary.get("body_paragraphs", 0),
        }

        if not enable_statement_audit:
            summary.update(ZERO_STATEMENT_SUMMARY)
        else:
            template_path = resolve_template_path(standard_template_file)
            if template_path is None:
                notes.append("未找到标准审核模板，已跳过语句级审核。")
                summary.update(ZERO_STATEMENT_SUMMARY)
            elif not template_path.exists():
                if standard_template_file:
                    raise FileNotFoundError(f"standard_template_file not found: {template_path}")
                notes.append("未找到标准审核模板，已跳过语句级审核。")
                summary.update(ZERO_STATEMENT_SUMMARY)
            else:
                notes.append(f"标准审核模板: {template_path}")
                template = load_audit_template(str(template_path))
                document = self.reader.read(str(bid_path))
                statement_findings, statement_summary, statement_notes = audit_statements(
                    document,
                    template,
                    enable_llm=enable_statement_audit,
                    llm_judge=self.llm_judge,
                )
                findings.extend(statement_findings)
                issues.extend(finding.to_issue() for finding in statement_findings)
                notes.extend(statement_notes)
                summary.update(statement_summary)

        errors = sum(1 for issue in issues if str(issue.get("severity", "")).upper() == "ERROR")
        warnings = sum(1 for issue in issues if str(issue.get("severity", "")).upper() == "WARN")
        summary["errors"] = errors
        summary["warnings"] = warnings

        return AuditReport(
            docx_path=str(bid_path),
            passed=errors == 0,
            summary=summary,
            sections=sections,
            findings=findings,
            issues=issues,
            notes=notes,
        )


def _format_issue(issue: Dict[str, Any]) -> Dict[str, Any]:
    normalized = dict(issue)
    normalized["category"] = "format"
    normalized["suggestion"] = normalized.get("suggestion") or issue_suggestion(normalized)
    return normalized
