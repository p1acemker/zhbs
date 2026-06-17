from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook

from zhbs.audit.template import (
    AuditTemplate,
    PricingRule,
    RequiredClauseRule,
    StandardStatementRule,
    resolve_template_path,
    load_audit_template,
)


def test_load_yaml_audit_template_reads_basic_required_risk_and_standard_rules(tmp_path: Path) -> None:
    template_path = tmp_path / "template.yaml"
    template_path.write_text(
        """
基础信息:
  template_name: 公司默认审核模板
  version: "1.0"
  llm_enabled: false
  max_evidence_per_rule: 2
必查条款:
  - rule_id: REQ_BOND
    title: 投标保证金响应
    category: responsiveness
    severity: ERROR
    requirement: 投标文件必须响应投标保证金要求
    keywords: 投标保证金；保证金
    expected_response: 明确承诺按招标文件要求提交
    check_mode: keyword
    suggestion: 补充投标保证金响应承诺。
风险语句:
  - rule_id: RISK_UNCERTAIN
    title: 弱承诺表达
    severity: WARN
    forbidden_patterns: 尽量；原则上
    risk_reason: 承诺表达含糊
    suggestion: 改为明确承诺。
标准语句:
  - rule_id: STD_DELIVERY
    title: 交货期承诺
    section_hint: 商务响应
    standard_text: 我方承诺按招标文件要求完成供货。
    acceptable_variants: 按招标文件要求供货；满足招标文件供货要求
    check_mode: exact
    severity: ERROR
    suggestion: 补充标准交货期承诺。
报价一致性:
  - rule_id: PRICE_TOTAL
    title: 总价一致性
    field_names: 投标总价；报价合计
    check_mode: presence
    severity: WARN
    suggestion: 核对投标总价与报价合计。
""",
        encoding="utf-8",
    )

    template = load_audit_template(str(template_path))

    assert isinstance(template, AuditTemplate)
    assert template.source_path == str(template_path)
    assert template.name == "公司默认审核模板"
    assert template.version == "1.0"
    assert template.llm_enabled is False
    assert template.max_evidence_per_rule == 2
    assert template.required_rules[0].rule_id == "REQ_BOND"
    assert template.required_rules[0].keywords == ["投标保证金", "保证金"]
    assert template.risk_rules[0].forbidden_patterns == ["尽量", "原则上"]
    assert template.standard_rules[0].acceptable_variants == ["按招标文件要求供货", "满足招标文件供货要求"]
    assert template.pricing_rules[0].field_names == ["投标总价", "报价合计"]


def test_resolve_template_path_uses_uploaded_path_first(tmp_path: Path) -> None:
    uploaded = tmp_path / "uploaded.xlsx"
    uploaded.write_bytes(b"not-a-real-xlsx")

    assert resolve_template_path(str(uploaded)) == uploaded


def test_resolve_template_path_falls_back_to_default_yaml(tmp_path: Path, monkeypatch) -> None:
    default_xlsx = tmp_path / "default.xlsx"
    default_yaml = tmp_path / "default.yaml"
    default_yaml.write_text("基础信息:\n  template_name: 默认模板\n", encoding="utf-8")

    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_XLSX", default_xlsx)
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_YAML", default_yaml)

    assert resolve_template_path(None) == default_yaml


def test_resolve_template_path_returns_none_when_no_default_template(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_XLSX", tmp_path / "missing.xlsx")
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_YAML", tmp_path / "missing.yaml")

    assert resolve_template_path(None) is None


def test_load_audit_template_rejects_unknown_suffix(tmp_path: Path) -> None:
    template_path = tmp_path / "template.txt"
    template_path.write_text("bad", encoding="utf-8")

    with pytest.raises(ValueError, match="仅支持"):
        load_audit_template(str(template_path))


def test_load_yaml_audit_template_applies_defaults_description_rule_count_and_strips(tmp_path: Path) -> None:
    template_path = tmp_path / "template.yaml"
    template_path.write_text(
        """
基础信息:
  template_name: "  默认模板  "
  description: "  用于投标文件审核  "
必查条款:
  - rule_id: "  REQ_DEFAULT  "
    title: "  必查默认值  "
风险语句:
  - rule_id: "  RISK_DEFAULT  "
    title: "  风险默认值  "
标准语句:
  - rule_id: "  STD_DEFAULT  "
    title: "  标准默认值  "
报价一致性:
  - rule_id: "  PRICE_DEFAULT  "
    title: "  报价默认值  "
""",
        encoding="utf-8",
    )

    template = load_audit_template(str(template_path))

    assert template.name == "默认模板"
    assert template.description == "用于投标文件审核"
    assert template.rule_count == 4
    assert template.required_rules[0].rule_id == "REQ_DEFAULT"
    assert template.required_rules[0].title == "必查默认值"
    assert template.required_rules[0].category == "content"
    assert template.required_rules[0].check_mode == "keyword"
    assert template.standard_rules[0].check_mode == "exact"
    assert template.pricing_rules[0].check_mode == "presence"


def test_rule_dataclass_defaults_match_planned_interface() -> None:
    assert RequiredClauseRule(rule_id="REQ").category == "content"
    assert RequiredClauseRule(rule_id="REQ").check_mode == "keyword"
    assert StandardStatementRule(rule_id="STD").check_mode == "exact"
    assert PricingRule(rule_id="PRICE").check_mode == "presence"


def test_load_yaml_audit_template_rejects_non_mapping_root(tmp_path: Path) -> None:
    template_path = tmp_path / "template.yaml"
    template_path.write_text("- not-a-mapping\n", encoding="utf-8")

    with pytest.raises(ValueError, match="mapping"):
        load_audit_template(str(template_path))


@pytest.mark.parametrize("yaml_text", ["[]\n", "false\n", '""\n'])
def test_load_yaml_audit_template_rejects_falsey_non_mapping_roots(
    tmp_path: Path, yaml_text: str
) -> None:
    template_path = tmp_path / "template.yaml"
    template_path.write_text(yaml_text, encoding="utf-8")

    with pytest.raises(ValueError, match="mapping"):
        load_audit_template(str(template_path))


def test_load_xlsx_audit_template_reads_rule_sheets(tmp_path: Path) -> None:
    workbook = Workbook()
    info = workbook.active
    info.title = "基础信息"
    info.append(["字段", "值"])
    info.append(["template_name", "Excel审核模板"])
    info.append(["version", "2.0"])
    info.append(["llm_enabled", "false"])
    info.append(["max_evidence_per_rule", "1"])

    required = workbook.create_sheet("必查条款")
    required.append(["rule_id", "title", "category", "severity", "requirement", "keywords", "expected_response", "check_mode", "suggestion"])
    required.append(["REQ_DELIVERY", "交货期响应", "responsiveness", "ERROR", "必须响应交货期", "交货期；供货期", "明确响应", "keyword", "补充交货期响应。"])

    risk = workbook.create_sheet("风险语句")
    risk.append(["rule_id", "title", "severity", "forbidden_patterns", "risk_reason", "suggestion"])
    risk.append(["RISK_MAYBE", "模糊承诺", "WARN", "尽量；视情况", "表达含糊", "改为明确承诺。"])

    standard = workbook.create_sheet("标准语句")
    standard.append(["rule_id", "title", "section_hint", "standard_text", "acceptable_variants", "check_mode", "severity", "suggestion"])
    standard.append(["STD_QUALITY", "质量承诺", "质量保证", "我方承诺产品质量满足招标文件要求。", "质量满足招标要求", "exact", "ERROR", "补充质量承诺。"])

    pricing = workbook.create_sheet("报价一致性")
    pricing.append(["rule_id", "title", "field_names", "check_mode", "severity", "suggestion"])
    pricing.append(["PRICE_TOTAL", "报价总价", "投标总价；报价合计", "presence", "WARN", "核对报价字段。"])

    template_path = tmp_path / "standard.xlsx"
    workbook.save(template_path)

    template = load_audit_template(str(template_path))

    assert template.name == "Excel审核模板"
    assert template.version == "2.0"
    assert template.llm_enabled is False
    assert template.max_evidence_per_rule == 1
    assert template.required_rules[0].rule_id == "REQ_DELIVERY"
    assert template.risk_rules[0].forbidden_patterns == ["尽量", "视情况"]
    assert template.standard_rules[0].standard_text == "我方承诺产品质量满足招标文件要求。"
    assert template.pricing_rules[0].field_names == ["投标总价", "报价合计"]
