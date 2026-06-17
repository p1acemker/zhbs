#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Orchestrate format and statement audit checks."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional

import yaml
from docx import Document

from zhbs.audit.format_checker import audit_format_docx
from zhbs.audit.models import AuditReport
from zhbs.audit.report import issue_suggestion
from zhbs.audit.rules import load_rule_profile
from zhbs.audit.statement import audit_statements
from zhbs.audit.template import (
    AuditTemplate,
    RequiredClauseRule,
    RiskStatementRule,
    StandardStatementRule,
    PricingRule,
    load_audit_template,
    resolve_template_path,
)
from zhbs.document.models import Block, DocumentIR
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
            if template_path is None or not template_path.exists():
                notes.append("未找到标准审核模板，已跳过语句级审核。")
                summary.update(ZERO_STATEMENT_SUMMARY)
            else:
                notes.append(f"标准审核模板: {template_path}")
                template = _load_template(str(template_path))
                document = self._read_document(str(bid_path))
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

        errors = sum(1 for issue in issues if issue.get("severity") == "ERROR")
        warnings = sum(1 for issue in issues if issue.get("severity") == "WARN")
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

    def _read_document(self, path: str) -> DocumentIR:
        try:
            return self.reader.read(path)
        except AttributeError as exc:
            if "get_text" not in str(exc) or Path(path).suffix.lower() != ".docx":
                raise
            return _read_docx_fallback(path)


def _format_issue(issue: Dict[str, Any]) -> Dict[str, Any]:
    normalized = dict(issue)
    normalized["category"] = "format"
    normalized["suggestion"] = normalized.get("suggestion") or issue_suggestion(normalized)
    return normalized


def _read_docx_fallback(path: str) -> DocumentIR:
    doc = Document(path)
    blocks = []
    for index, paragraph in enumerate(doc.paragraphs, start=1):
        text = paragraph.text.strip()
        if not text:
            continue
        blocks.append(
            Block(
                block_id=f"paragraph-{index}",
                kind="paragraph",
                text=text,
                page_or_section=str(index),
                metadata={"title": text[:120]},
            )
        )
    return DocumentIR(
        source_path=str(path),
        file_type="DOCX",
        blocks=blocks,
        metadata={"paragraph_count": len(blocks), "reader": "python-docx-fallback"},
    )


def _load_template(path: str) -> AuditTemplate:
    template = load_audit_template(path)
    if template.rule_count:
        return template
    return _load_unicode_yaml_template(path) or template


def _load_unicode_yaml_template(path: str) -> Optional[AuditTemplate]:
    template_path = Path(path).expanduser()
    if template_path.suffix.lower() not in {".yaml", ".yml"}:
        return None

    with template_path.open("r", encoding="utf-8") as f:
        data = yaml.safe_load(f)
    if not isinstance(data, dict):
        return None

    basic = _as_dict(data.get("基础信息"))
    return AuditTemplate(
        source_path=str(template_path),
        name=_text(basic.get("template_name")),
        version=_text(basic.get("version")),
        description=_text(basic.get("description")),
        llm_enabled=_parse_bool(basic.get("llm_enabled"), default=True),
        max_evidence_per_rule=_parse_int(basic.get("max_evidence_per_rule"), default=3),
        required_rules=[_required_rule(item) for item in _as_list(data.get("必查条款"))],
        risk_rules=[_risk_rule(item) for item in _as_list(data.get("风险语句"))],
        standard_rules=[_standard_rule(item) for item in _as_list(data.get("标准语句"))],
        pricing_rules=[_pricing_rule(item) for item in _as_list(data.get("报价一致性"))],
    )


def _required_rule(item: Any) -> RequiredClauseRule:
    row = _as_dict(item)
    return RequiredClauseRule(
        rule_id=_text(row.get("rule_id")),
        title=_text(row.get("title")),
        category=_text(row.get("category"), default="content"),
        severity=_normalize_severity(row.get("severity")),
        requirement=_text(row.get("requirement")),
        keywords=_split_semicolon_list(row.get("keywords")),
        expected_response=_text(row.get("expected_response")),
        check_mode=_text(row.get("check_mode"), default="keyword"),
        suggestion=_text(row.get("suggestion")),
    )


def _risk_rule(item: Any) -> RiskStatementRule:
    row = _as_dict(item)
    return RiskStatementRule(
        rule_id=_text(row.get("rule_id")),
        title=_text(row.get("title")),
        severity=_normalize_severity(row.get("severity")),
        forbidden_patterns=_split_semicolon_list(row.get("forbidden_patterns")),
        risk_reason=_text(row.get("risk_reason")),
        suggestion=_text(row.get("suggestion")),
    )


def _standard_rule(item: Any) -> StandardStatementRule:
    row = _as_dict(item)
    return StandardStatementRule(
        rule_id=_text(row.get("rule_id")),
        title=_text(row.get("title")),
        section_hint=_text(row.get("section_hint")),
        standard_text=_text(row.get("standard_text")),
        acceptable_variants=_split_semicolon_list(row.get("acceptable_variants")),
        check_mode=_text(row.get("check_mode"), default="exact"),
        severity=_normalize_severity(row.get("severity")),
        suggestion=_text(row.get("suggestion")),
    )


def _pricing_rule(item: Any) -> PricingRule:
    row = _as_dict(item)
    return PricingRule(
        rule_id=_text(row.get("rule_id")),
        title=_text(row.get("title")),
        field_names=_split_semicolon_list(row.get("field_names")),
        check_mode=_text(row.get("check_mode"), default="presence"),
        severity=_normalize_severity(row.get("severity")),
        suggestion=_text(row.get("suggestion")),
    )


def _split_semicolon_list(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, list):
        return [str(item).strip() for item in value if str(item).strip()]
    text = str(value).replace("；", ";")
    return [item.strip() for item in text.split(";") if item.strip()]


def _normalize_severity(value: Any) -> str:
    severity = _text(value, default="WARN").upper()
    return severity if severity in {"ERROR", "WARN", "INFO"} else "WARN"


def _parse_bool(value: Any, *, default: bool) -> bool:
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    return str(value).strip().lower() not in {"false", "0", "no", "否", "关闭"}


def _parse_int(value: Any, *, default: int) -> int:
    if value is None:
        return default
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _as_dict(value: Any) -> Dict[str, Any]:
    return value if isinstance(value, dict) else {}


def _as_list(value: Any) -> list[Any]:
    return value if isinstance(value, list) else []


def _text(value: Any, *, default: str = "") -> str:
    if value is None:
        return default
    text = str(value).strip()
    return text if text else default
