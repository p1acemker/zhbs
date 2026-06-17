from __future__ import annotations

import time
import zipfile
from pathlib import Path
from typing import Set

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from fastapi.testclient import TestClient

from zhbs import api_server
from zhbs.audit import audit_bid_document
from zhbs.audit.format_checker import audit_format_docx
from zhbs.audit.models import AuditFinding
from zhbs.document.models import Block, DocumentIR
from zhbs.tasks import TaskStore


def _simple_docx(path: Path, margin_cm: float = 2.5) -> Path:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(margin_cm)
    section.bottom_margin = Cm(margin_cm)
    section.left_margin = Cm(margin_cm)
    section.right_margin = Cm(margin_cm)
    doc.add_paragraph("一、 测试章节")
    doc.add_paragraph("这是用于格式审核的正文段落。")
    doc.save(path)
    return path


def _issue_codes(result: dict) -> Set[str]:
    return {issue.get("code") for issue in result.get("issues", [])}


def _table_rows(table) -> list[list[str]]:
    return [[cell.text for cell in row.cells] for row in table.rows]


def _find_table_with_headers(document: Document, headers: list[str]):
    for table in document.tables:
        rows = _table_rows(table)
        if rows and rows[0] == headers:
            return table
    raise AssertionError(f"table with headers not found: {headers}")


def _set_outline_level(paragraph, level: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    outline = OxmlElement("w:outlineLvl")
    outline.set(qn("w:val"), str(level - 1))
    ppr.append(outline)


def _patch_document_reader(monkeypatch, docx: Path, text: str = "无匹配响应内容") -> None:
    def fake_read(self, path: str) -> DocumentIR:
        assert path == str(docx)
        return DocumentIR(
            source_path=path,
            file_type="DOCX",
            blocks=[
                Block(
                    block_id="section-1",
                    kind="section",
                    text=text,
                    page_or_section="1",
                    metadata={"title": "测试章节"},
                )
            ],
        )

    monkeypatch.setattr("zhbs.document.reader.DocumentReader.read", fake_read)


def test_fake_docx_returns_package_error(tmp_path: Path) -> None:
    fake = tmp_path / "fake.docx"
    fake.write_text("not a real docx", encoding="utf-8")

    result = audit_format_docx(str(fake))

    assert result["passed"] is False
    assert "DOCX_PACKAGE" in _issue_codes(result)


def test_requirements_yaml_drives_page_margin_rule(tmp_path: Path) -> None:
    docx = _simple_docx(tmp_path / "bid.docx", margin_cm=3.0)
    requirements = tmp_path / "rules.yaml"
    requirements.write_text(
        """
format:
  page:
    margins_cm:
      top: 3.0
      bottom: 3.0
      left: 3.0
      right: 3.0
""".strip(),
        encoding="utf-8",
    )

    default_result = audit_format_docx(str(docx))
    custom_result = audit_format_docx(str(docx), str(requirements))

    assert "PAGE_MARGIN" in _issue_codes(default_result)
    assert "PAGE_MARGIN" not in _issue_codes(custom_result)


def test_heading_detection_uses_style_and_outline_before_number_text(tmp_path: Path) -> None:
    doc = Document()

    h1 = doc.add_paragraph()
    run = h1.add_run("一、 项目概况")
    run.bold = True
    run.font.size = Pt(16)

    h2 = doc.add_paragraph()
    run = h2.add_run("（一）资格要求")
    run.bold = True
    run.font.size = Pt(15)

    body_item = doc.add_paragraph("（1）提供营业执照复印件")
    body_item.paragraph_format.first_line_indent = Cm(0.74)
    body_item.runs[0].font.size = Pt(10.5)

    ascii_body_item = doc.add_paragraph("(2) 提供近三年业绩证明")
    ascii_body_item.paragraph_format.first_line_indent = Cm(0.74)
    ascii_body_item.runs[0].font.size = Pt(10.5)

    styled_h3 = doc.add_paragraph("（1）技术响应", style="Heading 3")

    outline_h4 = doc.add_paragraph("四级大纲标题")
    _set_outline_level(outline_h4, 4)

    docx = tmp_path / "headings.docx"
    doc.save(docx)

    result = audit_format_docx(str(docx))
    section_texts = [section["text"] for section in result["sections"]]
    section_levels = {section["text"]: section["level"] for section in result["sections"]}

    assert "一、 项目概况" in section_texts
    assert "（一）资格要求" in section_texts
    assert "（1）提供营业执照复印件" not in section_texts
    assert "(2) 提供近三年业绩证明" not in section_texts
    assert section_levels["（1）技术响应"] == 3
    assert section_levels["四级大纲标题"] == 4


def test_audit_bid_document_can_generate_docx_report(tmp_path: Path, monkeypatch) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_XLSX", tmp_path / "missing.xlsx")
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_YAML", tmp_path / "missing.yaml")

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
        generate_docx_report=True,
    )

    report_path = Path(result["files"]["docx_report"])
    assert report_path.exists()
    assert zipfile.is_zipfile(report_path)
    assert "issues" in result["report"]
    assert "summary" in result["report"]


def test_audit_docx_report_includes_content_issue_summary(tmp_path: Path, monkeypatch) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    _patch_document_reader(monkeypatch, docx)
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

    def fake_audit_statements(document, template, *, enable_llm=True, llm_judge=None):
        return (
            [
                AuditFinding(
                    check_id="REQ_DELIVERY",
                    category="responsiveness",
                    severity="ERROR",
                    location={
                        "page_or_section": "1",
                        "heading": "测试章节",
                        "rule_title": "交货期响应",
                    },
                    expected="明确响应交货期",
                    suggestion="补充交货期响应。",
                    message="未找到交货期响应：明确响应交货期",
                ),
                AuditFinding(
                    check_id="PRICE_TOTAL",
                    category="pricing",
                    severity="ERROR",
                    location={
                        "page_or_section": "报价表",
                        "rule_title": "投标报价",
                    },
                    expected="提供总报价",
                    suggestion="补充报价。",
                    message="未找到报价字段：投标报价",
                ),
            ],
            {
                "statement_rules": 2,
                "statement_passed": 0,
                "content_issues": 1,
                "pricing_rules": 1,
                "pricing_issues": 1,
            },
            [],
        )

    monkeypatch.setattr("zhbs.audit.orchestrator.audit_statements", fake_audit_statements)

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
        standard_template_file=str(template),
        generate_docx_report=True,
    )

    from docx import Document

    report_path = result["files"]["docx_report"]
    document = Document(report_path)
    report_text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    assert "内容审核问题" in report_text
    assert "交货期响应" in report_text

    content_table = _find_table_with_headers(document, ["序号", "分类", "级别", "审核项", "位置", "问题", "建议"])
    content_rows = _table_rows(content_table)
    content_text = "\n".join("\t".join(row) for row in content_rows)
    assert "REQ_DELIVERY 交货期响应" in content_text
    assert "responsiveness" in content_text
    assert "补充交货期响应。" in content_text
    assert "PRICE_TOTAL" not in content_text
    assert "投标报价" not in content_text
    assert "补充报价。" not in content_text


def test_audit_bid_document_runs_statement_audit_with_standard_template(tmp_path: Path, monkeypatch) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    _patch_document_reader(monkeypatch, docx)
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


def test_audit_bid_document_rejects_missing_standard_template_file(tmp_path: Path) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")

    with pytest.raises(FileNotFoundError, match="standard_template_file"):
        audit_bid_document(
            bid_file=str(docx),
            output_dir=str(tmp_path / "out"),
            standard_template_file=str(tmp_path / "missing.yaml"),
        )


def test_audit_bid_document_counts_lowercase_statement_severities(tmp_path: Path, monkeypatch) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    _patch_document_reader(monkeypatch, docx)
    template = tmp_path / "standard.yaml"
    template.write_text(
        """
基础信息:
  template_name: 测试模板
  llm_enabled: false
""",
        encoding="utf-8",
    )

    def fake_audit_statements(document, template, *, enable_llm=True, llm_judge=None):
        return (
            [
                AuditFinding(
                    check_id="LOWER_ERROR",
                    category="content",
                    severity="error",
                    location={},
                    message="lowercase error",
                ),
                AuditFinding(
                    check_id="LOWER_WARN",
                    category="content",
                    severity="warn",
                    location={},
                    message="lowercase warn",
                ),
            ],
            {
                "statement_rules": 2,
                "statement_passed": 0,
                "content_issues": 2,
                "pricing_rules": 0,
                "pricing_issues": 0,
            },
            [],
        )

    monkeypatch.setattr(
        "zhbs.audit.orchestrator.audit_format_docx",
        lambda *args, **kwargs: {
            "sections": [],
            "issues": [],
            "summary": {"headings": 0, "tables": 0, "images": 0, "body_paragraphs": 0},
            "notes": [],
        },
    )
    monkeypatch.setattr("zhbs.audit.orchestrator.audit_statements", fake_audit_statements)

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
        standard_template_file=str(template),
    )

    report = result["report"]
    assert report["summary"]["errors"] == 1
    assert report["summary"]["warnings"] == 1
    assert report["passed"] is False


def test_audit_bid_document_uses_default_standard_template_when_no_upload(tmp_path: Path, monkeypatch) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    _patch_document_reader(monkeypatch, docx)
    default_template = tmp_path / "default.yaml"
    default_template.write_text(
        """
基础信息:
  template_name: 默认测试模板
  llm_enabled: false
必查条款:
  - rule_id: REQ_DEFAULT_DELIVERY
    title: 默认交货期响应
    category: responsiveness
    severity: ERROR
    requirement: 必须响应默认交货期
    keywords: 默认交货期关键字
    expected_response: 明确响应默认交货期
    check_mode: keyword
    suggestion: 补充默认交货期响应。
""",
        encoding="utf-8",
    )
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_XLSX", tmp_path / "missing.xlsx")
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_YAML", default_template)

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
    )

    report = result["report"]
    assert report["summary"]["statement_rules"] == 1
    assert any(issue["code"] == "REQ_DEFAULT_DELIVERY" for issue in report["issues"])
    assert any(note.startswith("审核规则配置:") for note in report["notes"])
    assert any(str(default_template) in note for note in report["notes"])


def test_audit_bid_document_skips_statement_audit_when_no_template_available(tmp_path: Path, monkeypatch) -> None:
    docx = _simple_docx(tmp_path / "bid.docx")
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_XLSX", tmp_path / "missing.xlsx")
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_YAML", tmp_path / "missing.yaml")

    result = audit_bid_document(
        bid_file=str(docx),
        output_dir=str(tmp_path / "out"),
        enable_statement_audit=True,
    )

    report = result["report"]
    assert report["summary"]["statement_rules"] == 0
    assert report["summary"]["content_issues"] == 0
    assert report["summary"]["pricing_rules"] == 0
    assert report["summary"]["pricing_issues"] == 0
    assert "未找到标准审核模板，已跳过语句级审核。" in report["notes"]


def test_audit_api_returns_docx_report_download(tmp_path: Path, monkeypatch) -> None:
    api_server.store = TaskStore(base_dir=tmp_path / "store")
    api_server._ensure_dirs()
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_XLSX", tmp_path / "missing.xlsx")
    monkeypatch.setattr("zhbs.audit.template.DEFAULT_TEMPLATE_YAML", tmp_path / "missing.yaml")
    docx = _simple_docx(tmp_path / "bid.docx")
    client = TestClient(api_server.app)

    with docx.open("rb") as f:
        response = client.post(
            "/api/v1/audit",
            files={"file": ("bid.docx", f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            data={"generate_docx_report": "true"},
        )

    assert response.status_code == 200
    audit_id = response.json()["audit_id"]
    result = None
    for _ in range(40):
        status = client.get(f"/api/v1/audits/{audit_id}")
        assert status.status_code == 200
        if status.json()["status"] == "succeeded":
            result_response = client.get(f"/api/v1/audits/{audit_id}/result")
            assert result_response.status_code == 200
            result = result_response.json()
            break
        time.sleep(0.1)

    assert result is not None
    assert "docx_report" in result["files"]
    assert any(item["label"] == "docx_report" for item in result["downloads"])


def test_audit_api_uses_default_template_with_real_docx_reader(tmp_path: Path) -> None:
    api_server.store = TaskStore(base_dir=tmp_path / "store-default-template")
    api_server._ensure_dirs()
    docx = _simple_docx(tmp_path / "bid.docx")
    client = TestClient(api_server.app)

    with docx.open("rb") as f:
        response = client.post(
            "/api/v1/audit",
            files={"file": ("bid.docx", f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
        )

    assert response.status_code == 200
    audit_id = response.json()["audit_id"]
    result = None
    last_status = None
    for _ in range(40):
        status = client.get(f"/api/v1/audits/{audit_id}")
        assert status.status_code == 200
        last_status = status.json()
        if last_status["status"] == "succeeded":
            result_response = client.get(f"/api/v1/audits/{audit_id}/result")
            assert result_response.status_code == 200
            result = result_response.json()
            break
        if last_status["status"] == "failed":
            break
        time.sleep(0.1)

    assert result is not None, last_status
    assert result["summary"]["statement_rules"] > 0
    assert any("audit_templates" in note for note in result["notes"])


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
