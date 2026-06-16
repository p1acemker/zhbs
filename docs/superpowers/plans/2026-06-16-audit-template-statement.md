# Audit Template Statement Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add optional Excel-based standard audit templates and statement-level bid document audit checks to the existing `/api/v1/audit` flow while preserving the current format-audit response contract.

**Architecture:** Introduce focused audit modules for template loading, evidence retrieval, statement rules, optional LLM judging, and report merging. Keep `audit_bid_document` as the public service entrypoint and have it call an orchestrator that runs format audit first, then statement/content audit when a template is available. All new findings are converted into the existing `AuditReport`/`issues` shape with `category` and evidence metadata.

**Tech Stack:** Python 3, FastAPI, pytest, python-docx, openpyxl, PyYAML, existing `zhbs.document.DocumentReader`, existing `zhbs.audit` report writers.

---

## File Structure

Create or modify these files:

- Create `zhbs/audit/template.py`: rule dataclasses, default-template path resolution, YAML and XLSX template loading.
- Create `zhbs/audit/statement.py`: evidence finder, keyword/risk/exact statement checks, optional semantic check orchestration, conversion to `AuditFinding`.
- Create `zhbs/audit/orchestrator.py`: runs format audit, loads template, reads document IR, runs statement audit, merges summary/issues/notes.
- Modify `zhbs/audit/service.py`: accept `standard_template_file` and `enable_statement_audit`, delegate to `AuditOrchestrator`.
- Modify `zhbs/api_server.py`: accept and validate `standard_template_file`, store task option, pass it to service.
- Modify `zhbs/audit/report.py`: add content/statement statistics in Markdown and DOCX reports without removing existing sections.
- Modify `docs/zhbs-openapi.yaml`: document new audit form fields.
- Modify `docs/标书解析与审核接口文档.md`: document new audit request parameters and report categories.
- Create `config/audit_templates/default.yaml`: deployable default statement-audit rules.
- Create `tests/test_audit_template.py`: loader tests for YAML/XLSX/default behavior.
- Create `tests/test_audit_statement.py`: evidence finder and statement audit tests.
- Modify `tests/test_audit_format.py`: integration/API/report regression tests for the new audit flow.

Do not touch unrelated untracked sample folders or scripts.

---

### Task 1: Template Rule Models And YAML Loading

**Files:**
- Create: `zhbs/audit/template.py`
- Create: `tests/test_audit_template.py`

- [ ] **Step 1: Write failing tests for YAML template loading**

Add this to `tests/test_audit_template.py`:

```python
from __future__ import annotations

from pathlib import Path

import pytest

from zhbs.audit.template import (
    AuditTemplate,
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


def test_load_audit_template_rejects_unknown_suffix(tmp_path: Path) -> None:
    template_path = tmp_path / "template.txt"
    template_path.write_text("bad", encoding="utf-8")

    with pytest.raises(ValueError, match="仅支持"):
        load_audit_template(str(template_path))
```

- [ ] **Step 2: Run tests to verify they fail**

Run:

```powershell
python -m pytest tests/test_audit_template.py -q
```

Expected: FAIL with `ModuleNotFoundError: No module named 'zhbs.audit.template'`.

- [ ] **Step 3: Implement minimal YAML loader and models**

Create `zhbs/audit/template.py`:

```python
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Standard audit template loading for bid document audits."""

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
    title: str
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
    title: str
    severity: str = "WARN"
    forbidden_patterns: List[str] = field(default_factory=list)
    risk_reason: str = ""
    suggestion: str = ""


@dataclass
class StandardStatementRule:
    rule_id: str
    title: str
    section_hint: str = ""
    standard_text: str = ""
    acceptable_variants: List[str] = field(default_factory=list)
    check_mode: str = "exact"
    severity: str = "WARN"
    suggestion: str = ""


@dataclass
class PricingRule:
    rule_id: str
    title: str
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
        return len(self.required_rules) + len(self.risk_rules) + len(self.standard_rules) + len(self.pricing_rules)


def resolve_template_path(uploaded_path: Optional[str] = None) -> Optional[Path]:
    if uploaded_path:
        return Path(uploaded_path)
    if DEFAULT_TEMPLATE_XLSX.exists():
        return DEFAULT_TEMPLATE_XLSX
    if DEFAULT_TEMPLATE_YAML.exists():
        return DEFAULT_TEMPLATE_YAML
    return None


def load_audit_template(path: str) -> AuditTemplate:
    template_path = Path(path)
    suffix = template_path.suffix.lower()
    if suffix in {".yaml", ".yml"}:
        return _load_yaml_template(template_path)
    if suffix == ".xlsx":
        return _load_xlsx_template(template_path)
    raise ValueError("标准审核模板仅支持 .xlsx、.yaml 或 .yml")


def _load_yaml_template(path: Path) -> AuditTemplate:
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    info = data.get("基础信息", {}) or {}
    return AuditTemplate(
        source_path=str(path),
        name=str(info.get("template_name", "") or ""),
        version=str(info.get("version", "") or ""),
        description=str(info.get("description", "") or ""),
        llm_enabled=_bool_value(info.get("llm_enabled", True)),
        max_evidence_per_rule=int(info.get("max_evidence_per_rule", 3) or 3),
        required_rules=[_required_rule(item) for item in data.get("必查条款", []) or []],
        risk_rules=[_risk_rule(item) for item in data.get("风险语句", []) or []],
        standard_rules=[_standard_rule(item) for item in data.get("标准语句", []) or []],
        pricing_rules=[_pricing_rule(item) for item in data.get("报价一致性", []) or []],
    )


def _load_xlsx_template(path: Path) -> AuditTemplate:
    raise NotImplementedError("XLSX template loading is added in Task 2")


def _required_rule(item: Dict[str, Any]) -> RequiredClauseRule:
    return RequiredClauseRule(
        rule_id=_text(item.get("rule_id")),
        title=_text(item.get("title")),
        category=_text(item.get("category") or "content"),
        severity=_severity(item.get("severity")),
        requirement=_text(item.get("requirement")),
        keywords=_split_list(item.get("keywords")),
        expected_response=_text(item.get("expected_response")),
        check_mode=_text(item.get("check_mode") or "keyword"),
        suggestion=_text(item.get("suggestion")),
    )


def _risk_rule(item: Dict[str, Any]) -> RiskStatementRule:
    return RiskStatementRule(
        rule_id=_text(item.get("rule_id")),
        title=_text(item.get("title")),
        severity=_severity(item.get("severity")),
        forbidden_patterns=_split_list(item.get("forbidden_patterns")),
        risk_reason=_text(item.get("risk_reason")),
        suggestion=_text(item.get("suggestion")),
    )


def _standard_rule(item: Dict[str, Any]) -> StandardStatementRule:
    return StandardStatementRule(
        rule_id=_text(item.get("rule_id")),
        title=_text(item.get("title")),
        section_hint=_text(item.get("section_hint")),
        standard_text=_text(item.get("standard_text")),
        acceptable_variants=_split_list(item.get("acceptable_variants")),
        check_mode=_text(item.get("check_mode") or "exact"),
        severity=_severity(item.get("severity")),
        suggestion=_text(item.get("suggestion")),
    )


def _pricing_rule(item: Dict[str, Any]) -> PricingRule:
    return PricingRule(
        rule_id=_text(item.get("rule_id")),
        title=_text(item.get("title")),
        field_names=_split_list(item.get("field_names")),
        check_mode=_text(item.get("check_mode") or "presence"),
        severity=_severity(item.get("severity")),
        suggestion=_text(item.get("suggestion")),
    )


def _split_list(value: Any) -> List[str]:
    if isinstance(value, list):
        return [_text(item) for item in value if _text(item)]
    return [_text(item) for item in str(value or "").replace("；", ";").split(";") if _text(item)]


def _severity(value: Any) -> str:
    text = _text(value).upper()
    return text if text in {"ERROR", "WARN", "INFO"} else "WARN"


def _bool_value(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() not in {"false", "0", "no", "否", "关闭"}


def _text(value: Any) -> str:
    return str(value or "").strip()
```

- [ ] **Step 4: Run tests to verify Task 1 passes**

Run:

```powershell
python -m pytest tests/test_audit_template.py -q
```

Expected: PASS for the 3 tests in `tests/test_audit_template.py`.

- [ ] **Step 5: Commit Task 1**

Run:

```powershell
git add zhbs/audit/template.py tests/test_audit_template.py
git commit -m "Add audit template yaml loader"
```

---

### Task 2: Excel Template Loading

**Files:**
- Modify: `zhbs/audit/template.py`
- Modify: `tests/test_audit_template.py`

- [ ] **Step 1: Write failing XLSX loader test**

Append this test to `tests/test_audit_template.py`:

```python
from openpyxl import Workbook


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
```

- [ ] **Step 2: Run test to verify it fails**

Run:

```powershell
python -m pytest tests/test_audit_template.py::test_load_xlsx_audit_template_reads_rule_sheets -q
```

Expected: FAIL with `NotImplementedError: XLSX template loading is added in Task 2`.

- [ ] **Step 3: Implement XLSX loader**

Modify `zhbs/audit/template.py` by replacing `_load_xlsx_template` and adding helper functions:

```python
def _load_xlsx_template(path: Path) -> AuditTemplate:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("需要安装 openpyxl 才能读取标准审核模板") from exc

    workbook = load_workbook(path, data_only=True)
    info = _read_info_sheet(workbook["基础信息"]) if "基础信息" in workbook.sheetnames else {}
    return AuditTemplate(
        source_path=str(path),
        name=str(info.get("template_name", "") or ""),
        version=str(info.get("version", "") or ""),
        description=str(info.get("description", "") or ""),
        llm_enabled=_bool_value(info.get("llm_enabled", True)),
        max_evidence_per_rule=int(info.get("max_evidence_per_rule", 3) or 3),
        required_rules=[_required_rule(item) for item in _read_rule_sheet(workbook, "必查条款")],
        risk_rules=[_risk_rule(item) for item in _read_rule_sheet(workbook, "风险语句")],
        standard_rules=[_standard_rule(item) for item in _read_rule_sheet(workbook, "标准语句")],
        pricing_rules=[_pricing_rule(item) for item in _read_rule_sheet(workbook, "报价一致性")],
    )


def _read_info_sheet(sheet: Any) -> Dict[str, Any]:
    values: Dict[str, Any] = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        key = _text(row[0] if row else "")
        if key:
            values[key] = row[1] if len(row) > 1 else ""
    return values


def _read_rule_sheet(workbook: Any, sheet_name: str) -> List[Dict[str, Any]]:
    if sheet_name not in workbook.sheetnames:
        return []
    sheet = workbook[sheet_name]
    headers = [_text(cell.value) for cell in sheet[1]]
    rows: List[Dict[str, Any]] = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        item = {headers[index]: value for index, value in enumerate(row) if index < len(headers) and headers[index]}
        if _text(item.get("rule_id")):
            rows.append(item)
    return rows
```

Also update imports at the top of `zhbs/audit/template.py`:

```python
from typing import Any, Dict, List, Optional
```

- [ ] **Step 4: Run template tests**

Run:

```powershell
python -m pytest tests/test_audit_template.py -q
```

Expected: PASS for all template tests.

- [ ] **Step 5: Commit Task 2**

Run:

```powershell
git add zhbs/audit/template.py tests/test_audit_template.py
git commit -m "Add audit template xlsx loader"
```

---

### Task 3: Default Template Fallback

**Files:**
- Create: `config/audit_templates/default.yaml`
- Modify: `tests/test_audit_template.py`

- [ ] **Step 1: Write failing default fallback tests**

Append to `tests/test_audit_template.py`:

```python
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
```

- [ ] **Step 2: Run fallback tests**

Run:

```powershell
python -m pytest tests/test_audit_template.py::test_resolve_template_path_falls_back_to_default_yaml tests/test_audit_template.py::test_resolve_template_path_returns_none_when_no_default_template -q
```

Expected: PASS if Task 1 already implemented `resolve_template_path` correctly. If either test fails, fix `resolve_template_path` before continuing.

- [ ] **Step 3: Add deployable default YAML template**

Create `config/audit_templates/default.yaml`:

```yaml
基础信息:
  template_name: 公司默认投标文件审核模板
  version: "1.0"
  description: 默认启用响应性、风险语句和标准承诺检查
  llm_enabled: true
  max_evidence_per_rule: 3

必查条款:
  - rule_id: REQ_BID_BOND
    title: 投标保证金响应
    category: responsiveness
    severity: ERROR
    requirement: 投标文件应明确响应投标保证金要求。
    keywords: 投标保证金；保证金
    expected_response: 明确说明按招标文件要求提交投标保证金。
    check_mode: keyword_then_semantic
    suggestion: 补充“我方承诺按招标文件要求提交投标保证金”的明确响应。
  - rule_id: REQ_DELIVERY
    title: 交货期响应
    category: responsiveness
    severity: ERROR
    requirement: 投标文件应明确响应交货期或供货期。
    keywords: 交货期；供货期；供货时间
    expected_response: 明确承诺满足招标文件交货期要求。
    check_mode: keyword_then_semantic
    suggestion: 补充交货期响应承诺，并避免使用模糊时间表述。

风险语句:
  - rule_id: RISK_WEAK_COMMITMENT
    title: 弱承诺表达
    severity: WARN
    forbidden_patterns: 尽量；原则上；视情况；酌情
    risk_reason: 这些表达会削弱投标承诺的确定性。
    suggestion: 将弱承诺表达改为明确承诺。

标准语句:
  - rule_id: STD_QUALITY
    title: 质量承诺
    section_hint: 质量保证
    standard_text: 我方承诺所供产品质量满足招标文件及合同要求。
    acceptable_variants: 所供产品质量满足招标文件要求；产品质量满足合同要求
    check_mode: semantic
    severity: ERROR
    suggestion: 补充明确的质量承诺语句。

报价一致性:
  - rule_id: PRICE_TOTAL_PRESENT
    title: 报价总价字段存在
    field_names: 投标总价；报价合计
    check_mode: presence
    severity: WARN
    suggestion: 核对投标总价、报价合计等金额字段是否完整一致。
```

- [ ] **Step 4: Run template tests**

Run:

```powershell
python -m pytest tests/test_audit_template.py -q
```

Expected: PASS for all template tests.

- [ ] **Step 5: Commit Task 3**

Run:

```powershell
git add config/audit_templates/default.yaml tests/test_audit_template.py
git commit -m "Add default audit template fallback"
```

---

### Task 4: Evidence Finder

**Files:**
- Create: `zhbs/audit/statement.py`
- Create: `tests/test_audit_statement.py`

- [ ] **Step 1: Write failing evidence finder tests**

Create `tests/test_audit_statement.py`:

```python
from __future__ import annotations

from zhbs.audit.statement import EvidenceFinder
from zhbs.document.models import Block, DocumentIR


def _document() -> DocumentIR:
    return DocumentIR(
        source_path="bid.docx",
        file_type="DOCX",
        blocks=[
            Block(block_id="section-1", kind="section", text="一、商务响应\n我方承诺按招标文件要求提交投标保证金。", page_or_section="1", metadata={"title": "商务响应"}),
            Block(block_id="section-2", kind="section", text="二、质量保证\n我方会尽量满足供货要求。", page_or_section="2", metadata={"title": "质量保证"}),
            Block(block_id="table-1", kind="table", text="投标总价 | 100万元", page_or_section="报价表", rows=[["投标总价", "100万元"]]),
        ],
    )


def test_evidence_finder_finds_keyword_matches_with_limit() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_keywords(["投标保证金", "保证金"], limit=1)

    assert len(matches) == 1
    assert matches[0]["block_id"] == "section-1"
    assert matches[0]["page_or_section"] == "1"
    assert "投标保证金" in matches[0]["text"]


def test_evidence_finder_finds_section_hint_before_keywords() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_section_hint("质量保证", limit=2)

    assert [match["block_id"] for match in matches] == ["section-2"]


def test_evidence_finder_finds_patterns_in_text() -> None:
    finder = EvidenceFinder(_document())

    matches = finder.find_by_patterns(["尽量", "视情况"], limit=3)

    assert len(matches) == 1
    assert matches[0]["block_id"] == "section-2"
    assert matches[0]["matched"] == "尽量"
```

- [ ] **Step 2: Run tests to verify they fail**

Run:

```powershell
python -m pytest tests/test_audit_statement.py -q
```

Expected: FAIL with `ModuleNotFoundError: No module named 'zhbs.audit.statement'`.

- [ ] **Step 3: Implement `EvidenceFinder`**

Create `zhbs/audit/statement.py`:

```python
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Statement-level bid document audit checks."""

from __future__ import annotations

from typing import Any, Dict, List

from zhbs.document.models import Block, DocumentIR


class EvidenceFinder:
    """Find compact evidence snippets from a DocumentIR."""

    def __init__(self, document: DocumentIR) -> None:
        self.document = document

    def find_by_keywords(self, keywords: List[str], *, limit: int = 3) -> List[Dict[str, Any]]:
        matches: List[Dict[str, Any]] = []
        for block in self._blocks():
            text = block.text or ""
            matched = next((keyword for keyword in keywords if keyword and keyword in text), "")
            if matched:
                matches.append(self._evidence(block, matched))
            if len(matches) >= limit:
                break
        return matches

    def find_by_section_hint(self, section_hint: str, *, limit: int = 3) -> List[Dict[str, Any]]:
        if not section_hint:
            return []
        matches: List[Dict[str, Any]] = []
        for block in self._blocks():
            title = str(block.metadata.get("title", "") or "")
            text = block.text or ""
            if section_hint in title or section_hint in text:
                matches.append(self._evidence(block, section_hint))
            if len(matches) >= limit:
                break
        return matches

    def find_by_patterns(self, patterns: List[str], *, limit: int = 3) -> List[Dict[str, Any]]:
        matches: List[Dict[str, Any]] = []
        for block in self._blocks():
            text = block.text or ""
            matched = next((pattern for pattern in patterns if pattern and pattern in text), "")
            if matched:
                matches.append(self._evidence(block, matched))
            if len(matches) >= limit:
                break
        return matches

    def _blocks(self) -> List[Block]:
        return list(self.document.blocks or [])

    def _evidence(self, block: Block, matched: str) -> Dict[str, Any]:
        return {
            "source": self.document.source_path,
            "block_id": block.block_id,
            "page_or_section": block.page_or_section,
            "heading": block.metadata.get("title", ""),
            "text": _clip(block.text),
            "matched": matched,
            "kind": block.kind,
        }


def _clip(text: str, limit: int = 500) -> str:
    cleaned = " ".join(str(text or "").split())
    return cleaned if len(cleaned) <= limit else cleaned[: limit - 1] + "…"
```

- [ ] **Step 4: Run statement tests**

Run:

```powershell
python -m pytest tests/test_audit_statement.py -q
```

Expected: PASS for the evidence finder tests.

- [ ] **Step 5: Commit Task 4**

Run:

```powershell
git add zhbs/audit/statement.py tests/test_audit_statement.py
git commit -m "Add statement audit evidence finder"
```

---

### Task 5: Keyword, Risk, Standard, And Pricing Statement Checks

**Files:**
- Modify: `zhbs/audit/statement.py`
- Modify: `tests/test_audit_statement.py`

- [ ] **Step 1: Write failing statement audit tests**

Append to `tests/test_audit_statement.py`:

```python
from zhbs.audit.statement import audit_statements
from zhbs.audit.template import AuditTemplate, PricingRule, RequiredClauseRule, RiskStatementRule, StandardStatementRule


def test_audit_statements_reports_missing_required_clause() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_DELIVERY",
                title="交货期响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须响应交货期",
                keywords=["交货期", "供货期"],
                expected_response="明确响应交货期",
                check_mode="keyword",
                suggestion="补充交货期响应。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 0
    assert len(findings) == 1
    issue = findings[0].to_issue()
    assert issue["code"] == "REQ_DELIVERY"
    assert issue["category"] == "responsiveness"
    assert issue["severity"] == "ERROR"
    assert "未找到" in issue["message"]


def test_audit_statements_reports_risk_statement_match() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        risk_rules=[
            RiskStatementRule(
                rule_id="RISK_WEAK",
                title="弱承诺",
                severity="WARN",
                forbidden_patterns=["尽量", "视情况"],
                risk_reason="承诺不明确",
                suggestion="改为明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "RISK_WEAK"
    assert findings[0].location["matched"] == "尽量"


def test_audit_statements_treats_standard_variant_as_passed() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        standard_rules=[
            StandardStatementRule(
                rule_id="STD_BOND",
                title="保证金承诺",
                section_hint="商务响应",
                standard_text="我方承诺按招标文件要求提交投标保证金。",
                acceptable_variants=["按招标文件要求提交投标保证金"],
                check_mode="exact",
                severity="ERROR",
                suggestion="补充保证金承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert findings == []
    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 1


def test_audit_statements_reports_missing_pricing_field() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        pricing_rules=[
            PricingRule(
                rule_id="PRICE_TAX",
                title="税率字段",
                field_names=["税率"],
                check_mode="presence",
                severity="WARN",
                suggestion="补充税率字段。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=False)

    assert notes == []
    assert summary["pricing_rules"] == 1
    assert findings[0].check_id == "PRICE_TAX"
    assert findings[0].category == "pricing"
```

- [ ] **Step 2: Run tests to verify they fail**

Run:

```powershell
python -m pytest tests/test_audit_statement.py -q
```

Expected: FAIL with `ImportError` for `audit_statements` or assertion failures because the function is not implemented.

- [ ] **Step 3: Implement local statement checks**

Append to `zhbs/audit/statement.py`:

```python
from typing import Tuple

from zhbs.audit.models import AuditFinding
from zhbs.audit.template import AuditTemplate, PricingRule, RequiredClauseRule, RiskStatementRule, StandardStatementRule


def audit_statements(
    document: DocumentIR,
    template: AuditTemplate,
    *,
    enable_llm: bool = True,
    llm_judge: Any = None,
) -> Tuple[List[AuditFinding], Dict[str, int], List[str]]:
    finder = EvidenceFinder(document)
    findings: List[AuditFinding] = []
    notes: List[str] = []
    statement_rules = len(template.required_rules) + len(template.risk_rules) + len(template.standard_rules)
    pricing_rules = len(template.pricing_rules)
    passed = 0

    for rule in template.required_rules:
        result = _check_required_rule(rule, finder, template.max_evidence_per_rule)
        if result is None:
            passed += 1
        else:
            findings.append(result)

    for rule in template.risk_rules:
        result = _check_risk_rule(rule, finder, template.max_evidence_per_rule)
        if result is None:
            passed += 1
        else:
            findings.append(result)

    for rule in template.standard_rules:
        result = _check_standard_rule(rule, finder, template.max_evidence_per_rule)
        if result is None:
            passed += 1
        else:
            findings.append(result)

    for rule in template.pricing_rules:
        result = _check_pricing_rule(rule, finder, template.max_evidence_per_rule)
        if result is None:
            passed += 1
        else:
            findings.append(result)

    summary = {
        "statement_rules": statement_rules,
        "statement_passed": passed,
        "content_issues": len([finding for finding in findings if finding.category != "pricing"]),
        "pricing_rules": pricing_rules,
        "pricing_issues": len([finding for finding in findings if finding.category == "pricing"]),
    }
    return findings, summary, notes


def _check_required_rule(rule: RequiredClauseRule, finder: EvidenceFinder, limit: int) -> AuditFinding | None:
    evidence = finder.find_by_keywords(rule.keywords, limit=limit)
    if evidence:
        return None
    return AuditFinding(
        check_id=rule.rule_id,
        category=rule.category or "content",
        severity=rule.severity,
        location={"rule_id": rule.rule_id, "rule_title": rule.title, "template_source": finder.document.source_path},
        expected=rule.expected_response or rule.requirement,
        actual="未找到匹配语句",
        suggestion=rule.suggestion,
        confidence=1.0,
        message=f"未找到“{rule.title}”相关响应内容。",
    )


def _check_risk_rule(rule: RiskStatementRule, finder: EvidenceFinder, limit: int) -> AuditFinding | None:
    evidence = finder.find_by_patterns(rule.forbidden_patterns, limit=limit)
    if not evidence:
        return None
    first = evidence[0]
    first.update({"rule_id": rule.rule_id, "rule_title": rule.title})
    return AuditFinding(
        check_id=rule.rule_id,
        category="statement",
        severity=rule.severity,
        location=first,
        expected=f"避免出现：{'；'.join(rule.forbidden_patterns)}",
        actual=first.get("matched", ""),
        suggestion=rule.suggestion,
        confidence=1.0,
        message=rule.risk_reason or f"发现风险语句：{first.get('matched', '')}",
    )


def _check_standard_rule(rule: StandardStatementRule, finder: EvidenceFinder, limit: int) -> AuditFinding | None:
    candidates = finder.find_by_section_hint(rule.section_hint, limit=limit) or finder.find_by_keywords([rule.standard_text] + rule.acceptable_variants, limit=limit)
    haystack = "\n".join(candidate.get("text", "") for candidate in candidates)
    accepted = [rule.standard_text] + rule.acceptable_variants
    if any(text and text in haystack for text in accepted):
        return None
    location = candidates[0] if candidates else {"rule_id": rule.rule_id, "rule_title": rule.title}
    location.update({"rule_id": rule.rule_id, "rule_title": rule.title})
    return AuditFinding(
        check_id=rule.rule_id,
        category="statement",
        severity=rule.severity,
        location=location,
        expected=rule.standard_text,
        actual="未找到标准语句或可接受变体",
        suggestion=rule.suggestion,
        confidence=0.9,
        message=f"未找到“{rule.title}”的标准承诺表达。",
    )


def _check_pricing_rule(rule: PricingRule, finder: EvidenceFinder, limit: int) -> AuditFinding | None:
    evidence = finder.find_by_keywords(rule.field_names, limit=limit)
    if evidence:
        return None
    return AuditFinding(
        check_id=rule.rule_id,
        category="pricing",
        severity=rule.severity,
        location={"rule_id": rule.rule_id, "rule_title": rule.title},
        expected=f"应出现字段：{'；'.join(rule.field_names)}",
        actual="未找到字段",
        suggestion=rule.suggestion,
        confidence=1.0,
        message=f"未找到报价一致性字段“{rule.title}”。",
    )
```

- [ ] **Step 4: Run statement tests**

Run:

```powershell
python -m pytest tests/test_audit_statement.py -q
```

Expected: PASS for all statement tests.

- [ ] **Step 5: Commit Task 5**

Run:

```powershell
git add zhbs/audit/statement.py tests/test_audit_statement.py
git commit -m "Add local statement audit checks"
```

---

### Task 6: Semantic LLM Judge

**Files:**
- Modify: `zhbs/audit/statement.py`
- Modify: `tests/test_audit_statement.py`

- [ ] **Step 1: Write failing semantic audit tests**

Append to `tests/test_audit_statement.py`:

```python
class FakeJudge:
    def judge(self, rule, evidence):
        return {
            "passed": False,
            "severity": "ERROR",
            "reason": "交货期承诺弱化，没有明确承诺满足招标文件要求。",
            "evidence_text": evidence[0]["text"] if evidence else "",
            "suggestion": "改为明确承诺满足招标文件交货期要求。",
            "confidence": 0.82,
        }


class FailingJudge:
    def judge(self, rule, evidence):
        raise RuntimeError("llm unavailable")


def test_audit_statements_uses_llm_for_semantic_required_rule() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=FakeJudge())

    assert notes == []
    assert summary["statement_rules"] == 1
    assert summary["statement_passed"] == 0
    assert findings[0].check_id == "REQ_BOND"
    assert findings[0].confidence == 0.82
    assert "弱化" in findings[0].message


def test_audit_statements_downgrades_llm_failure_to_warning() -> None:
    template = AuditTemplate(
        source_path="template.yaml",
        llm_enabled=True,
        required_rules=[
            RequiredClauseRule(
                rule_id="REQ_BOND",
                title="投标保证金响应",
                category="responsiveness",
                severity="ERROR",
                requirement="必须明确响应投标保证金",
                keywords=["投标保证金"],
                expected_response="明确承诺提交投标保证金",
                check_mode="keyword_then_semantic",
                suggestion="补充明确承诺。",
            )
        ],
    )

    findings, summary, notes = audit_statements(_document(), template, enable_llm=True, llm_judge=FailingJudge())

    assert summary["statement_rules"] == 1
    assert findings[0].check_id == "STATEMENT_LLM_FAILED"
    assert findings[0].severity == "WARN"
    assert "llm unavailable" in notes[0]
```

- [ ] **Step 2: Run semantic tests to verify they fail**

Run:

```powershell
python -m pytest tests/test_audit_statement.py::test_audit_statements_uses_llm_for_semantic_required_rule tests/test_audit_statement.py::test_audit_statements_downgrades_llm_failure_to_warning -q
```

Expected: FAIL because semantic modes currently behave like local keyword checks.

- [ ] **Step 3: Implement semantic judge path**

Modify `audit_statements` in `zhbs/audit/statement.py` so required and standard rules call the judge when `check_mode` contains `semantic`, `enable_llm` is true, `template.llm_enabled` is true, and `llm_judge` is provided:

```python
    for rule in template.required_rules:
        if _needs_semantic(rule.check_mode, enable_llm, template, llm_judge):
            result = _judge_semantic_rule(rule, finder.find_by_keywords(rule.keywords, limit=template.max_evidence_per_rule), llm_judge, rule.category or "content", notes)
        else:
            result = _check_required_rule(rule, finder, template.max_evidence_per_rule)
        if result is None:
            passed += 1
        else:
            findings.append(result)
```

Add helpers to `zhbs/audit/statement.py`:

```python
def _needs_semantic(check_mode: str, enable_llm: bool, template: AuditTemplate, llm_judge: Any) -> bool:
    return "semantic" in str(check_mode or "") and enable_llm and template.llm_enabled and llm_judge is not None


def _judge_semantic_rule(rule: Any, evidence: List[Dict[str, Any]], llm_judge: Any, category: str, notes: List[str]) -> AuditFinding | None:
    try:
        decision = llm_judge.judge(rule, evidence)
    except Exception as exc:
        notes.append(f"语义审核失败：{getattr(rule, 'rule_id', '')} {exc}")
        return AuditFinding(
            check_id="STATEMENT_LLM_FAILED",
            category=category,
            severity="WARN",
            location={"rule_id": getattr(rule, "rule_id", ""), "rule_title": getattr(rule, "title", "")},
            expected=getattr(rule, "expected_response", "") or getattr(rule, "standard_text", ""),
            actual="大模型语义判断失败",
            suggestion=getattr(rule, "suggestion", ""),
            confidence=0.0,
            message=str(exc),
        )
    if bool(decision.get("passed")):
        return None
    location = evidence[0] if evidence else {"rule_id": getattr(rule, "rule_id", ""), "rule_title": getattr(rule, "title", "")}
    location.update({"rule_id": getattr(rule, "rule_id", ""), "rule_title": getattr(rule, "title", "")})
    return AuditFinding(
        check_id=getattr(rule, "rule_id", ""),
        category=category,
        severity=str(decision.get("severity") or getattr(rule, "severity", "WARN")),
        location=location,
        expected=getattr(rule, "expected_response", "") or getattr(rule, "standard_text", ""),
        actual=str(decision.get("evidence_text", "") or location.get("text", "")),
        suggestion=str(decision.get("suggestion") or getattr(rule, "suggestion", "")),
        confidence=float(decision.get("confidence", 0.7) or 0.7),
        message=str(decision.get("reason") or "语义审核未通过"),
    )
```

Apply the same `_needs_semantic` path to `template.standard_rules`.

- [ ] **Step 4: Run statement tests**

Run:

```powershell
python -m pytest tests/test_audit_statement.py -q
```

Expected: PASS for all statement tests.

- [ ] **Step 5: Commit Task 6**

Run:

```powershell
git add zhbs/audit/statement.py tests/test_audit_statement.py
git commit -m "Add semantic statement audit path"
```

---

### Task 7: Audit Orchestrator And Service Integration

**Files:**
- Create: `zhbs/audit/orchestrator.py`
- Modify: `zhbs/audit/service.py`
- Modify: `tests/test_audit_format.py`

- [ ] **Step 1: Write failing service integration tests**

Append to `tests/test_audit_format.py`:

```python
def test_audit_bid_document_runs_statement_audit_with_standard_template(tmp_path: Path, monkeypatch) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    template = tmp_path / "standard.yaml"
    template.write_text(
        """
基础信息:
  template_name: 测试模板
  llm_enabled: false
必查条款:
  - rule_id: REQ_DELIVERY
    title: 交货期响应
    category: responsiveness
    severity: ERROR
    requirement: 必须响应交货期
    keywords: 交货期
    expected_response: 明确响应交货期
    check_mode: keyword
    suggestion: 补充交货期响应。
""",
        encoding="utf-8",
    )

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
        standard_template_file=str(template),
        enable_statement_audit=True,
    )

    report = result["report"]
    assert "content_issues" in report["summary"]
    assert report["summary"]["statement_rules"] == 1
    assert any(issue["code"] == "REQ_DELIVERY" for issue in report["issues"])
    assert any(issue["category"] == "responsiveness" for issue in report["issues"])


def test_audit_bid_document_skips_statement_audit_when_disabled(tmp_path: Path) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    template = tmp_path / "standard.yaml"
    template.write_text(
        """
基础信息:
  template_name: 测试模板
必查条款:
  - rule_id: REQ_DELIVERY
    title: 交货期响应
    keywords: 交货期
""",
        encoding="utf-8",
    )

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
        standard_template_file=str(template),
        enable_statement_audit=False,
    )

    report = result["report"]
    assert report["summary"]["statement_rules"] == 0
    assert not any(issue["code"] == "REQ_DELIVERY" for issue in report["issues"])
```

- [ ] **Step 2: Run integration tests to verify they fail**

Run:

```powershell
python -m pytest tests/test_audit_format.py::test_audit_bid_document_runs_statement_audit_with_standard_template tests/test_audit_format.py::test_audit_bid_document_skips_statement_audit_when_disabled -q
```

Expected: FAIL with `TypeError: audit_bid_document() got an unexpected keyword argument 'standard_template_file'`.

- [ ] **Step 3: Implement orchestrator**

Create `zhbs/audit/orchestrator.py`:

```python
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Audit orchestration for format and statement checks."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional

from zhbs.audit.format_checker import audit_format_docx
from zhbs.audit.models import AuditFinding, AuditReport
from zhbs.audit.report import issue_suggestion
from zhbs.audit.rules import load_rule_profile
from zhbs.audit.statement import audit_statements
from zhbs.audit.template import load_audit_template, resolve_template_path
from zhbs.document.reader import DocumentReader


class AuditOrchestrator:
    def __init__(self, *, reader: Optional[DocumentReader] = None, llm_judge: Any = None) -> None:
        self.reader = reader or DocumentReader()
        self.llm_judge = llm_judge

    def run(
        self,
        *,
        bid_file: str,
        requirements_file: Optional[str] = None,
        standard_template_file: Optional[str] = None,
        enable_statement_audit: bool = True,
    ) -> AuditReport:
        bid_path = Path(bid_file)
        rules = load_rule_profile(requirements_file)
        notes = [f"审核规则配置: {rules.get('profile_path', '')}"]
        notes.extend(rules.get("notes", []))

        format_result = audit_format_docx(str(bid_path), requirements_file, rule_profile=rules)
        sections = format_result.get("sections", [])
        issues = [_format_issue(issue) for issue in format_result.get("issues", [])]
        notes.extend(format_result.get("notes", []))
        summary = _base_summary(issues, format_result.get("summary", {}))
        findings: List[AuditFinding] = []

        template_path = resolve_template_path(standard_template_file) if enable_statement_audit else None
        if enable_statement_audit and template_path is None:
            notes.append("未找到标准审核模板，已跳过语句级审核。")
        if enable_statement_audit and template_path is not None:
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
            notes.append(f"标准审核模板: {template.source_path}")
            notes.extend(statement_notes)
            summary.update(statement_summary)
        else:
            summary.update({"statement_rules": 0, "statement_passed": 0, "content_issues": 0, "pricing_rules": 0, "pricing_issues": 0})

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


def _base_summary(issues: List[Dict[str, Any]], format_summary: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "errors": sum(1 for issue in issues if issue.get("severity") == "ERROR"),
        "warnings": sum(1 for issue in issues if issue.get("severity") == "WARN"),
        "format_issues": len(issues),
        "headings": format_summary.get("headings", 0),
        "tables": format_summary.get("tables", 0),
        "images": format_summary.get("images", 0),
        "body_paragraphs": format_summary.get("body_paragraphs", 0),
    }


def _format_issue(issue: Dict[str, Any]) -> Dict[str, Any]:
    normalized = dict(issue)
    normalized["category"] = "format"
    normalized["suggestion"] = normalized.get("suggestion") or issue_suggestion(normalized)
    return normalized
```

- [ ] **Step 4: Update service entrypoint**

Modify `zhbs/audit/service.py`:

```python
from zhbs.audit.orchestrator import AuditOrchestrator
```

Change `audit_bid_document` signature:

```python
def audit_bid_document(
    *,
    bid_file: str,
    output_dir: str,
    requirements_file: Optional[str] = None,
    standard_template_file: Optional[str] = None,
    enable_statement_audit: bool = True,
    return_detail: bool = True,
    generate_markdown: bool = True,
    generate_docx_report: bool = False,
) -> Dict[str, Any]:
```

Replace direct format-audit construction with:

```python
    report = AuditOrchestrator().run(
        bid_file=str(bid_path),
        requirements_file=requirements_file,
        standard_template_file=standard_template_file,
        enable_statement_audit=enable_statement_audit,
    )
```

Keep the existing file writing block:

```python
    files: Dict[str, Optional[str]] = {}
    json_path = target_dir / f"{stem}_格式审核.json"
    files["json"] = write_audit_json(report, str(json_path), return_detail=return_detail)
```

Remove the old `_format_issue` helper from `service.py` after orchestrator owns it.

- [ ] **Step 5: Run service integration tests**

Run:

```powershell
python -m pytest tests/test_audit_format.py::test_audit_bid_document_runs_statement_audit_with_standard_template tests/test_audit_format.py::test_audit_bid_document_skips_statement_audit_when_disabled -q
```

Expected: PASS for the two integration tests.

- [ ] **Step 6: Commit Task 7**

Run:

```powershell
git add zhbs/audit/orchestrator.py zhbs/audit/service.py tests/test_audit_format.py
git commit -m "Integrate statement audit orchestrator"
```

---

### Task 8: API Standard Template Upload

**Files:**
- Modify: `zhbs/api_server.py`
- Modify: `tests/test_audit_format.py`

- [ ] **Step 1: Write failing API tests**

Append to `tests/test_audit_format.py`:

```python
def test_audit_api_accepts_standard_template_file(tmp_path: Path, monkeypatch) -> None:
    api_server.store = TaskStore(base_dir=tmp_path / "store-template")
    api_server._ensure_dirs()
    docx = _simple_docx(tmp_path / "bid.docx")
    template = tmp_path / "standard.xlsx"
    template.write_bytes(b"xlsx")
    captured = {}

    def fake_audit_bid_document(**kwargs):
        captured.update(kwargs)
        output_dir = Path(kwargs["output_dir"])
        output_dir.mkdir(parents=True, exist_ok=True)
        report_path = output_dir / "audit.json"
        report_path.write_text("{}", encoding="utf-8")
        return {
            "report": {
                "passed": True,
                "summary": {"statement_rules": 0},
                "sections": [],
                "findings": [],
                "issues": [],
                "notes": [],
                "downloads": [],
            },
            "files": {"json": str(report_path)},
        }

    monkeypatch.setattr(api_server, "audit_bid_document", fake_audit_bid_document)
    client = TestClient(api_server.app)

    with docx.open("rb") as f, template.open("rb") as template_file:
        response = client.post(
            "/api/v1/audit",
            files={
                "file": ("bid.docx", f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                "standard_template_file": ("standard.xlsx", template_file, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            },
            data={"enable_statement_audit": "true"},
        )

    assert response.status_code == 200
    audit_id = response.json()["audit_id"]
    import time

    for _ in range(40):
        status = client.get(f"/api/v1/audits/{audit_id}").json()
        if status["status"] == "succeeded":
            break
        time.sleep(0.1)

    assert captured["standard_template_file"].endswith("standard_template_standard.xlsx")
    assert captured["enable_statement_audit"] is True


def test_audit_api_rejects_non_xlsx_standard_template_file(tmp_path: Path) -> None:
    api_server.store = TaskStore(base_dir=tmp_path / "store-bad-template")
    api_server._ensure_dirs()
    docx = _simple_docx(tmp_path / "bid.docx")
    template = tmp_path / "standard.csv"
    template.write_text("bad", encoding="utf-8")
    client = TestClient(api_server.app)

    with docx.open("rb") as f, template.open("rb") as template_file:
        response = client.post(
            "/api/v1/audit",
            files={
                "file": ("bid.docx", f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                "standard_template_file": ("standard.csv", template_file, "text/csv"),
            },
        )

    assert response.status_code == 400
    assert ".xlsx" in response.json()["detail"]
```

- [ ] **Step 2: Run API tests to verify they fail**

Run:

```powershell
python -m pytest tests/test_audit_format.py::test_audit_api_accepts_standard_template_file tests/test_audit_format.py::test_audit_api_rejects_non_xlsx_standard_template_file -q
```

Expected: first test fails because `standard_template_file` is not passed; second fails because non-XLSX template is not rejected.

- [ ] **Step 3: Update API endpoint signature and task data**

Modify `zhbs/api_server.py` `create_audit_task` signature:

```python
def create_audit_task(
    file: UploadFile = File(...),
    requirements_file: Optional[UploadFile] = File(None),
    standard_template_file: Optional[UploadFile] = File(None),
    return_detail: bool = Form(True),
    generate_markdown: bool = Form(True),
    generate_docx_report: bool = Form(False),
    enable_statement_audit: bool = Form(True),
) -> Dict[str, Any]:
```

After `requirements_path` handling, add:

```python
    standard_template_path = None
    if standard_template_file is not None and standard_template_file.filename:
        template_name = safe_filename(standard_template_file.filename)
        template_path_obj = store.upload_path(
            audit_id, f"standard_template_{template_name}", task_type="audit"
        )
        _assert_suffix(template_path_obj, {".xlsx"}, "标准审核模板仅支持 .xlsx")
        _save_upload(standard_template_file, template_path_obj)
        standard_template_path = str(template_path_obj)
```

Add to `options`:

```python
        "enable_statement_audit": enable_statement_audit,
```

Add to task:

```python
        "standard_template_file": standard_template_path,
```

Modify `_run_audit` service call:

```python
            standard_template_file=task.get("standard_template_file"),
            enable_statement_audit=task["options"].get("enable_statement_audit", True),
```

- [ ] **Step 4: Run API tests**

Run:

```powershell
python -m pytest tests/test_audit_format.py::test_audit_api_accepts_standard_template_file tests/test_audit_format.py::test_audit_api_rejects_non_xlsx_standard_template_file -q
```

Expected: PASS for both API tests.

- [ ] **Step 5: Commit Task 8**

Run:

```powershell
git add zhbs/api_server.py tests/test_audit_format.py
git commit -m "Add audit standard template upload"
```

---

### Task 9: Report Output For Content Issues

**Files:**
- Modify: `zhbs/audit/report.py`
- Modify: `tests/test_audit_format.py`

- [ ] **Step 1: Write failing report tests**

Append to `tests/test_audit_format.py`:

```python
def test_audit_docx_report_includes_content_issue_summary(tmp_path: Path) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    template = tmp_path / "standard.yaml"
    template.write_text(
        """
基础信息:
  template_name: 测试模板
  llm_enabled: false
必查条款:
  - rule_id: REQ_DELIVERY
    title: 交货期响应
    category: responsiveness
    severity: ERROR
    requirement: 必须响应交货期
    keywords: 交货期
    expected_response: 明确响应交货期
    check_mode: keyword
    suggestion: 补充交货期响应。
""",
        encoding="utf-8",
    )

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
        standard_template_file=str(template),
        generate_docx_report=True,
    )

    from docx import Document

    report_path = result["files"]["docx_report"]
    report_text = "\n".join(paragraph.text for paragraph in Document(report_path).paragraphs)
    assert "内容审核问题" in report_text
    assert "交货期响应" in report_text
```

- [ ] **Step 2: Run report test to verify it fails**

Run:

```powershell
python -m pytest tests/test_audit_format.py::test_audit_docx_report_includes_content_issue_summary -q
```

Expected: FAIL because DOCX report does not yet include a dedicated content audit section.

- [ ] **Step 3: Update Markdown and DOCX report writers**

Modify `write_audit_markdown` in `zhbs/audit/report.py` so the summary list includes:

```python
        f"- 内容/语句问题：{report.summary.get('content_issues', 0)}",
        f"- 语句审核规则：{report.summary.get('statement_rules', 0)}",
```

Modify `write_audit_docx` summary table rows to include:

```python
            ["内容/语句问题", report.summary.get("content_issues", 0)],
            ["语句审核规则", report.summary.get("statement_rules", 0)],
            ["报价问题", report.summary.get("pricing_issues", 0)],
```

Before the full issue table in `write_audit_docx`, add a content section:

```python
    content_issues = [issue for issue in issues if issue.get("category") != "format"]
    heading = doc.add_paragraph()
    run = heading.add_run("内容审核问题")
    _set_run_font(run, size=13, bold=True, color="1F4E79")
    if content_issues:
        _add_table(
            doc,
            ["序号", "分类", "级别", "审核项", "位置", "问题", "建议"],
            [
                [
                    idx,
                    issue.get("category", ""),
                    issue.get("severity", ""),
                    issue.get("code", ""),
                    _clip(issue.get("location"), 70),
                    _clip(issue.get("message"), 100),
                    _clip(issue.get("suggestion") or issue_suggestion(issue), 140),
                ]
                for idx, issue in enumerate(content_issues, start=1)
            ],
        )
    else:
        paragraph = doc.add_paragraph()
        run = paragraph.add_run("未发现内容审核问题。")
        _set_run_font(run, size=10)
```

- [ ] **Step 4: Run report test**

Run:

```powershell
python -m pytest tests/test_audit_format.py::test_audit_docx_report_includes_content_issue_summary -q
```

Expected: PASS.

- [ ] **Step 5: Commit Task 9**

Run:

```powershell
git add zhbs/audit/report.py tests/test_audit_format.py
git commit -m "Add content audit report sections"
```

---

### Task 10: API Documentation

**Files:**
- Modify: `docs/zhbs-openapi.yaml`
- Modify: `docs/标书解析与审核接口文档.md`

- [ ] **Step 1: Update OpenAPI form schema**

In `docs/zhbs-openapi.yaml`, locate the `/api/v1/audit` multipart schema and add:

```yaml
                standard_template_file:
                  type: string
                  format: binary
                  description: 可选，Excel 标准审核模板；不上传时使用公司默认模板
                enable_statement_audit:
                  type: boolean
                  default: true
                  description: 是否启用语句级/内容审核
```

- [ ] **Step 2: Update interface document**

In `docs/标书解析与审核接口文档.md`, update `/api/v1/audit` parameters to include:

```markdown
| `standard_template_file` | file | 否 | Excel 标准审核模板；未上传时使用公司默认模板 |
| `enable_statement_audit` | bool | 否 | 是否启用语句级/内容审核，默认 `true` |
```

Add report category notes:

```markdown
审核问题通过 `issues[].category` 区分来源：

- `format`：格式审核问题
- `statement`：标准语句、风险语句等语句级问题
- `responsiveness`：响应性审核问题
- `qualification`：资格材料相关问题
- `pricing`：报价一致性相关问题
```

- [ ] **Step 3: Verify docs diff only touches intended docs**

Run:

```powershell
git diff -- docs/zhbs-openapi.yaml "docs/标书解析与审核接口文档.md"
```

Expected: diff only documents the new audit parameters and categories.

- [ ] **Step 4: Commit Task 10**

Run:

```powershell
git add docs/zhbs-openapi.yaml "docs/标书解析与审核接口文档.md"
git commit -m "Document audit statement template api"
```

---

### Task 11: Full Regression Verification

**Files:**
- No code files changed in this task.

- [ ] **Step 1: Run all tests**

Run:

```powershell
python -m pytest -q
```

Expected: all tests pass. Current baseline before this plan was `14 passed, 2 warnings`; after implementation the total count increases with new template and statement tests.

- [ ] **Step 2: Run compile check**

Run:

```powershell
python -m compileall -q zhbs tests
```

Expected: command exits with code 0 and no output.

- [ ] **Step 3: Inspect final Git status**

Run:

```powershell
git status -sb
```

Expected: current branch is `feature/audit-optimization`; tracked changes are committed. Existing local sample folders may still appear as untracked and must not be added.

- [ ] **Step 4: Push branch**

Run:

```powershell
git push origin feature/audit-optimization
```

Expected: remote branch updates successfully.

---

## Self-Review Notes

- Spec coverage: tasks cover optional `standard_template_file`, default template fallback, statement-level checks, LLM semantic path, API compatibility, report integration, docs, and verification.
- Scope: first implementation intentionally keeps PDF audit and automatic DOCX repair out of scope, matching the design.
- Type consistency: the plan consistently uses `AuditTemplate`, `RequiredClauseRule`, `RiskStatementRule`, `StandardStatementRule`, `PricingRule`, `EvidenceFinder`, `audit_statements`, and `AuditOrchestrator`.
- Compatibility: existing `audit_bid_document` behavior remains available because new parameters have defaults.
