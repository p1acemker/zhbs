from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook
from fastapi.testclient import TestClient

from zhbs import api_server
from zhbs.document.models import Block, DocumentIR
from zhbs.extraction.template import parse_extraction_template
from zhbs.output.template_workbook import write_template_workbook
from zhbs.services.extract_usecase import ExtractBidDocumentUseCase
from zhbs.tasks import TaskStore


def _write_template(path: Path) -> Path:
    workbook = Workbook()
    basic = workbook.active
    basic.title = "项目基础信息表"
    basic.append(["序号", "字段", "提取值", "备注"])
    basic.append([1, "项目名称", "", ""])
    basic.append([2, "招标单位", "", ""])

    scoring = workbook.create_sheet("项目的评分信息表")
    scoring.append(["序号", "评审方面", "评审内容", "评价指标及权重", "分值", "评分细则", "责任人"])
    workbook.save(path)
    return path


def test_parse_extraction_template_reads_basic_fields_and_scoring_columns(tmp_path: Path) -> None:
    template_path = _write_template(tmp_path / "template.xlsx")

    template = parse_extraction_template(str(template_path))

    assert template.basic_sheet_name == "项目基础信息表"
    assert template.scoring_sheet_name == "项目的评分信息表"
    assert [field.field_name for field in template.basic_fields] == ["项目名称", "招标单位"]
    assert template.basic_fields[0].row_index == 2
    assert template.basic_fields[0].value_column == 3
    assert template.scoring_header_row == 1
    assert template.scoring_columns[:5] == ["序号", "评审方面", "评审内容", "评价指标及权重", "分值"]


def test_parse_extraction_template_requires_two_sheets(tmp_path: Path) -> None:
    workbook = Workbook()
    workbook.active.title = "项目基础信息表"
    path = tmp_path / "bad.xlsx"
    workbook.save(path)

    with pytest.raises(ValueError, match="评分"):
        parse_extraction_template(str(path))


def test_write_template_workbook_fills_basic_info_and_scoring_rows(tmp_path: Path) -> None:
    template_path = _write_template(tmp_path / "template.xlsx")
    output_path = tmp_path / "filled.xlsx"
    basic_info = {
        "提取结果": {
            "项目名称": {"值": "智慧水务采购项目"},
            "招标单位": {"值": "某某有限公司"},
        }
    }
    scoring = {
        "评分详情": [
            {
                "类别名称": "商务部分",
                "类别分值": "20",
                "评分项": [
                    {"评审因素": "企业业绩", "分值": "10", "评分标准": "每提供一项业绩得2分。"}
                ],
            }
        ]
    }

    write_template_workbook(str(template_path), basic_info, scoring, str(output_path))

    from openpyxl import load_workbook

    workbook = load_workbook(output_path)
    basic = workbook["项目基础信息表"]
    scoring_sheet = workbook["项目的评分信息表"]
    assert basic["C2"].value == "智慧水务采购项目"
    assert basic["C3"].value == "某某有限公司"
    assert scoring_sheet["B2"].value == "商务部分"
    assert scoring_sheet["C2"].value == "企业业绩"
    assert scoring_sheet["E2"].value == "10"


def test_write_template_workbook_adds_value_column_when_basic_sheet_has_only_fields(tmp_path: Path) -> None:
    workbook = Workbook()
    basic = workbook.active
    basic.title = "项目基础信息表"
    basic.append(["字段"])
    basic.append(["项目名称"])
    scoring = workbook.create_sheet("项目的评分信息表")
    scoring.append(["序号", "评审内容", "分值"])
    template_path = tmp_path / "single-basic-column.xlsx"
    output_path = tmp_path / "filled.xlsx"
    workbook.save(template_path)

    write_template_workbook(
        str(template_path),
        {"提取结果": {"项目名称": {"值": "智慧水务采购项目"}}},
        {"评分详情": []},
        str(output_path),
    )

    from openpyxl import load_workbook

    filled = load_workbook(output_path)["项目基础信息表"]
    assert filled["A1"].value == "字段"
    assert filled["A2"].value == "项目名称"
    assert filled["B1"].value == "提取值"
    assert filled["B2"].value == "智慧水务采购项目"


def test_write_template_workbook_preserves_scoring_column_positions_with_blank_columns(tmp_path: Path) -> None:
    workbook = Workbook()
    basic = workbook.active
    basic.title = "项目基础信息表"
    basic.append(["字段", "提取值"])
    basic.append(["项目名称", ""])
    scoring = workbook.create_sheet("项目的评分信息表")
    scoring.append(["", "序号", "", "评审内容", "分值"])
    template_path = tmp_path / "blank-scoring-columns.xlsx"
    output_path = tmp_path / "filled.xlsx"
    workbook.save(template_path)

    write_template_workbook(
        str(template_path),
        {"提取结果": {}},
        {
            "评分详情": [
                {
                    "类别名称": "商务部分",
                    "评分项": [
                        {"评审因素": "企业业绩", "分值": "10", "评分标准": "每提供一项业绩得2分。"}
                    ],
                }
            ]
        },
        str(output_path),
    )

    from openpyxl import load_workbook

    filled = load_workbook(output_path)["项目的评分信息表"]
    assert filled["A2"].value is None
    assert filled["B2"].value == 1
    assert filled["C2"].value is None
    assert filled["D2"].value == "企业业绩"
    assert filled["E2"].value == "10"


def test_write_template_workbook_preserves_non_scoring_cells_below_header(tmp_path: Path) -> None:
    workbook = Workbook()
    basic = workbook.active
    basic.title = "项目基础信息表"
    basic.append(["字段", "提取值"])
    basic.append(["项目名称", ""])
    scoring = workbook.create_sheet("项目的评分信息表")
    scoring.append(["序号", "评审内容", "分值"])
    scoring["G2"] = "=1+1"
    template_path = tmp_path / "preserve-rows.xlsx"
    output_path = tmp_path / "filled.xlsx"
    workbook.save(template_path)

    write_template_workbook(
        str(template_path),
        {"提取结果": {}},
        {
            "评分详情": [
                {
                    "类别名称": "商务部分",
                    "评分项": [
                        {"评审因素": "企业业绩", "分值": "10", "评分标准": "每提供一项业绩得2分。"}
                    ],
                }
            ]
        },
        str(output_path),
    )

    from openpyxl import load_workbook

    filled = load_workbook(output_path, data_only=False)["项目的评分信息表"]
    assert filled["A2"].value == 1
    assert filled["B2"].value == "企业业绩"
    assert filled["G2"].value == "=1+1"


def test_extract_usecase_uses_template_fields_and_outputs_filled_workbook(tmp_path: Path, monkeypatch) -> None:
    template_path = _write_template(tmp_path / "template.xlsx")
    source = tmp_path / "tender.docx"
    source.write_bytes(b"fake-docx-content")
    captured = {}

    class FakeReader:
        def read(self, path: str) -> DocumentIR:
            return DocumentIR(
                source_path=path,
                file_type="DOCX",
                blocks=[Block(block_id="section-1", kind="section", text="招标单位：某某有限公司", page_or_section="1")],
            )

    def fake_extract_basic_info(*args, **kwargs):
        captured["fields"] = kwargs["fields"]
        return {
            "提取结果": {
                "项目名称": {"值": "智慧水务采购项目"},
                "招标单位": {"值": "某某有限公司"},
            }
        }

    def fake_extract_scoring(*args, **kwargs):
        return {
            "评分详情": [
                {
                    "类别名称": "商务部分",
                    "类别分值": "20",
                    "评分项": [
                        {"评审因素": "企业业绩", "分值": "10", "评分标准": "每提供一项业绩得2分。"}
                    ],
                }
            ]
        }

    monkeypatch.setattr("zhbs.services.extract_usecase.extract_basic_info", fake_extract_basic_info)
    monkeypatch.setattr("zhbs.services.extract_usecase.extract_scoring", fake_extract_scoring)
    monkeypatch.setattr("zhbs.services.extract_usecase.LLMClient.from_config", lambda config: object())

    result = ExtractBidDocumentUseCase(
        {
            "llm": {"base_url": "http://example.test/v1", "model": "fake"},
            "extraction": {"max_workers": 1, "pages_per_batch": 10},
            "paths": {"output_dir": str(tmp_path / "out")},
        },
        reader=FakeReader(),
    ).run(
        file_path=str(source),
        output_dir=str(tmp_path / "out"),
        template_file=str(template_path),
    )

    assert captured["fields"] == ["项目名称", "招标单位"]
    assert "模板回填表" in result["文件"]
    from openpyxl import load_workbook

    workbook = load_workbook(result["文件"]["模板回填表"])
    assert workbook["项目基础信息表"]["C2"].value == "智慧水务采购项目"
    assert workbook["项目的评分信息表"]["C2"].value == "企业业绩"


def test_extract_api_accepts_template_file_and_returns_template_download(tmp_path: Path, monkeypatch) -> None:
    api_server.store = TaskStore(base_dir=tmp_path / "store")
    api_server._ensure_dirs()
    template_path = _write_template(tmp_path / "template.xlsx")
    source = tmp_path / "tender.docx"
    source.write_bytes(b"fake-docx-content")

    def fake_extract_bid_document(**kwargs):
        output_dir = Path(kwargs["output_dir"])
        output_dir.mkdir(parents=True, exist_ok=True)
        filled = output_dir / "filled.xlsx"
        filled.write_bytes(b"xlsx")
        assert kwargs["template_file"]
        return {
            "结果": {"项目基础信息": {}, "评分标准": {}},
            "文件": {"模板回填表": str(filled)},
        }

    monkeypatch.setattr(api_server, "extract_bid_document", fake_extract_bid_document)
    client = TestClient(api_server.app)

    with source.open("rb") as f, template_path.open("rb") as template:
        response = client.post(
            "/api/v1/extract",
            files={
                "file": ("tender.docx", f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                "template_file": ("template.xlsx", template, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            },
        )

    assert response.status_code == 200
    task_id = response.json()["task_id"]
    result = None
    import time

    for _ in range(40):
        status = client.get(f"/api/v1/tasks/{task_id}")
        assert status.status_code == 200
        if status.json()["status"] == "succeeded":
            result_response = client.get(f"/api/v1/tasks/{task_id}/result")
            assert result_response.status_code == 200
            result = result_response.json()
            break
        time.sleep(0.1)

    assert result is not None
    assert "模板回填表" in result["files"]
    assert any(item["label"] == "模板回填表" for item in result["downloads"])


def test_extract_api_rejects_non_xlsx_template_file(tmp_path: Path) -> None:
    api_server.store = TaskStore(base_dir=tmp_path / "store-invalid-template")
    api_server._ensure_dirs()
    source = tmp_path / "tender.docx"
    source.write_bytes(b"fake-docx-content")
    bad_template = tmp_path / "template.csv"
    bad_template.write_text("字段,提取值\n项目名称,\n", encoding="utf-8")
    client = TestClient(api_server.app)

    with source.open("rb") as f, bad_template.open("rb") as template:
        response = client.post(
            "/api/v1/extract",
            files={
                "file": ("tender.docx", f, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                "template_file": ("template.csv", template, "text/csv"),
            },
        )

    assert response.status_code == 400
    assert ".xlsx" in response.json()["detail"]
