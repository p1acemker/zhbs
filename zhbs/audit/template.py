#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Audit template rule models and loading."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional

import yaml


DEFAULT_TEMPLATE_XLSX = Path(__file__).resolve().parents[2] / "config" / "audit_templates" / "default.xlsx"
DEFAULT_TEMPLATE_YAML = Path(__file__).resolve().parents[2] / "config" / "audit_templates" / "default.yaml"


@dataclass
class RequiredClauseRule:
    rule_id: str
    title: str = ""
    category: str = ""
    severity: str = "WARN"
    requirement: str = ""
    keywords: List[str] = field(default_factory=list)
    expected_response: str = ""
    check_mode: str = ""
    suggestion: str = ""


@dataclass
class RiskStatementRule:
    rule_id: str
    title: str = ""
    severity: str = "WARN"
    forbidden_patterns: List[str] = field(default_factory=list)
    risk_reason: str = ""
    suggestion: str = ""


@dataclass
class StandardStatementRule:
    rule_id: str
    title: str = ""
    section_hint: str = ""
    standard_text: str = ""
    acceptable_variants: List[str] = field(default_factory=list)
    check_mode: str = ""
    severity: str = "WARN"
    suggestion: str = ""


@dataclass
class PricingRule:
    rule_id: str
    title: str = ""
    field_names: List[str] = field(default_factory=list)
    check_mode: str = ""
    severity: str = "WARN"
    suggestion: str = ""


@dataclass
class AuditTemplate:
    source_path: str
    name: str = ""
    version: str = ""
    llm_enabled: bool = True
    max_evidence_per_rule: int = 3
    required_rules: List[RequiredClauseRule] = field(default_factory=list)
    risk_rules: List[RiskStatementRule] = field(default_factory=list)
    standard_rules: List[StandardStatementRule] = field(default_factory=list)
    pricing_rules: List[PricingRule] = field(default_factory=list)


def resolve_template_path(uploaded_path: Optional[str] = None) -> Optional[Path]:
    if uploaded_path:
        return Path(uploaded_path).expanduser()
    if DEFAULT_TEMPLATE_XLSX.exists():
        return DEFAULT_TEMPLATE_XLSX
    if DEFAULT_TEMPLATE_YAML.exists():
        return DEFAULT_TEMPLATE_YAML
    return None


def load_audit_template(path: str) -> AuditTemplate:
    template_path = Path(path).expanduser()
    suffix = template_path.suffix.lower()
    if suffix in {".yaml", ".yml"}:
        return _load_yaml_template(template_path)
    if suffix == ".xlsx":
        raise NotImplementedError("XLSX template loading is added in Task 2")
    raise ValueError("标准审核模板仅支持 .xlsx、.yaml 或 .yml")


def _load_yaml_template(path: Path) -> AuditTemplate:
    with path.open("r", encoding="utf-8") as f:
        data = yaml.safe_load(f) or {}

    basic = _as_dict(data.get("基础信息"))
    return AuditTemplate(
        source_path=str(path),
        name=str(basic.get("template_name") or ""),
        version=str(basic.get("version") or ""),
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
        rule_id=str(row.get("rule_id") or ""),
        title=str(row.get("title") or ""),
        category=str(row.get("category") or ""),
        severity=_normalize_severity(row.get("severity")),
        requirement=str(row.get("requirement") or ""),
        keywords=_split_semicolon_list(row.get("keywords")),
        expected_response=str(row.get("expected_response") or ""),
        check_mode=str(row.get("check_mode") or ""),
        suggestion=str(row.get("suggestion") or ""),
    )


def _risk_rule(item: Any) -> RiskStatementRule:
    row = _as_dict(item)
    return RiskStatementRule(
        rule_id=str(row.get("rule_id") or ""),
        title=str(row.get("title") or ""),
        severity=_normalize_severity(row.get("severity")),
        forbidden_patterns=_split_semicolon_list(row.get("forbidden_patterns")),
        risk_reason=str(row.get("risk_reason") or ""),
        suggestion=str(row.get("suggestion") or ""),
    )


def _standard_rule(item: Any) -> StandardStatementRule:
    row = _as_dict(item)
    return StandardStatementRule(
        rule_id=str(row.get("rule_id") or ""),
        title=str(row.get("title") or ""),
        section_hint=str(row.get("section_hint") or ""),
        standard_text=str(row.get("standard_text") or ""),
        acceptable_variants=_split_semicolon_list(row.get("acceptable_variants")),
        check_mode=str(row.get("check_mode") or ""),
        severity=_normalize_severity(row.get("severity")),
        suggestion=str(row.get("suggestion") or ""),
    )


def _pricing_rule(item: Any) -> PricingRule:
    row = _as_dict(item)
    return PricingRule(
        rule_id=str(row.get("rule_id") or ""),
        title=str(row.get("title") or ""),
        field_names=_split_semicolon_list(row.get("field_names")),
        check_mode=str(row.get("check_mode") or ""),
        severity=_normalize_severity(row.get("severity")),
        suggestion=str(row.get("suggestion") or ""),
    )


def _split_semicolon_list(value: Any) -> List[str]:
    if value is None:
        return []
    if isinstance(value, list):
        return [str(item).strip() for item in value if str(item).strip()]
    text = str(value).replace("；", ";")
    return [item.strip() for item in text.split(";") if item.strip()]


def _normalize_severity(value: Any) -> str:
    severity = str(value or "WARN").strip().upper()
    if severity in {"ERROR", "WARN", "INFO"}:
        return severity
    return "WARN"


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


def _as_list(value: Any) -> List[Any]:
    return value if isinstance(value, list) else []
