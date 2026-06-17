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
    category: str = "content"
    severity: str = "WARN"
    requirement: str = ""
    keywords: List[str] = field(default_factory=list)
    expected_response: str = ""
    check_mode: str = "keyword"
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
    check_mode: str = "exact"
    severity: str = "WARN"
    suggestion: str = ""


@dataclass
class PricingRule:
    rule_id: str
    title: str = ""
    field_names: List[str] = field(default_factory=list)
    check_mode: str = "presence"
    severity: str = "WARN"
    suggestion: str = ""


@dataclass
class AuditTemplate:
    source_path: str
    name: str = ""
    version: str = ""
    description: str = ""
    llm_enabled: bool = True
    max_evidence_per_rule: int = 3
    required_rules: List[RequiredClauseRule] = field(default_factory=list)
    risk_rules: List[RiskStatementRule] = field(default_factory=list)
    standard_rules: List[StandardStatementRule] = field(default_factory=list)
    pricing_rules: List[PricingRule] = field(default_factory=list)

    @property
    def rule_count(self) -> int:
        return (
            len(self.required_rules)
            + len(self.risk_rules)
            + len(self.standard_rules)
            + len(self.pricing_rules)
        )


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
        return _load_xlsx_template(template_path)
    raise ValueError("标准审核模板仅支持 .xlsx、.yaml 或 .yml")


def _load_yaml_template(path: Path) -> AuditTemplate:
    with path.open("r", encoding="utf-8") as f:
        data = yaml.safe_load(f)

    if data is None:
        data = {}
    if not isinstance(data, dict):
        raise ValueError("YAML template root must be a mapping")

    basic = _as_dict(data.get("基础信息"))
    return AuditTemplate(
        source_path=str(path),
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


def _load_xlsx_template(path: Path) -> AuditTemplate:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("需要安装 openpyxl 才能读取标准审核模板") from exc

    workbook = load_workbook(path, data_only=True)
    info = _read_info_sheet(workbook["基础信息"]) if "基础信息" in workbook.sheetnames else {}
    return AuditTemplate(
        source_path=str(path),
        name=_text(info.get("template_name")),
        version=_text(info.get("version")),
        description=_text(info.get("description")),
        llm_enabled=_parse_bool(info.get("llm_enabled"), default=True),
        max_evidence_per_rule=_parse_int(info.get("max_evidence_per_rule"), default=3),
        required_rules=[_required_rule(item) for item in _read_rule_sheet(workbook, "必查条款")],
        risk_rules=[_risk_rule(item) for item in _read_rule_sheet(workbook, "风险语句")],
        standard_rules=[_standard_rule(item) for item in _read_rule_sheet(workbook, "标准语句")],
        pricing_rules=[_pricing_rule(item) for item in _read_rule_sheet(workbook, "报价一致性")],
    )


def _read_info_sheet(sheet: Any) -> Dict[str, Any]:
    info: Dict[str, Any] = {}
    for key, value in sheet.iter_rows(min_row=2, max_col=2, values_only=True):
        key_text = _text(key)
        if key_text:
            info[key_text] = value
    return info


def _read_rule_sheet(workbook: Any, sheet_name: str) -> List[Dict[str, Any]]:
    if sheet_name not in workbook.sheetnames:
        return []

    rows = workbook[sheet_name].iter_rows(values_only=True)
    headers = [_text(header) for header in next(rows, ())]
    items: List[Dict[str, Any]] = []
    for values in rows:
        item = {header: value for header, value in zip(headers, values) if header}
        if _text(item.get("rule_id")):
            items.append(item)
    return items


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


def _split_semicolon_list(value: Any) -> List[str]:
    if value is None:
        return []
    if isinstance(value, list):
        return [str(item).strip() for item in value if str(item).strip()]
    text = str(value).replace("；", ";")
    return [item.strip() for item in text.split(";") if item.strip()]


def _normalize_severity(value: Any) -> str:
    severity = _text(value, default="WARN").upper()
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


def _text(value: Any, *, default: str = "") -> str:
    if value is None:
        return default
    text = str(value).strip()
    return text if text else default
