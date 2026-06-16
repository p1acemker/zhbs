#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Use case orchestration for bid document extraction."""

from __future__ import annotations

import json
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional

from zhbs.core.llm_client import LLMClient
from zhbs.document import DocumentIR, DocumentReader
from zhbs.extraction.basic_info import extract_basic_info, extract_basic_info_vl
from zhbs.extraction.scoring import extract_scoring
from zhbs.extraction.template import parse_extraction_template
from zhbs.output import write_extraction_tables
from zhbs.output.template_workbook import write_template_workbook


@dataclass
class ExtractionResult:
    metadata: Dict[str, Any]
    basic_info: Dict[str, Any]
    scoring: Dict[str, Any]
    files: Dict[str, Any] = field(default_factory=dict)

    def to_public_payload(self) -> Dict[str, Any]:
        result = {
            "元数据": self.metadata,
            "项目基础信息": self.basic_info,
            "评分标准": self.scoring,
        }
        return {"结果": result, "文件": self.files}


class ExtractBidDocumentUseCase:
    """Coordinate document reading, extraction, and core outputs."""

    def __init__(self, config: Dict[str, Any], reader: Optional[DocumentReader] = None):
        self.config = config
        self.reader = reader or DocumentReader()

    def run(
        self,
        *,
        file_path: str,
        output_dir: Optional[str] = None,
        use_vl: bool = False,
        template_file: Optional[str] = None,
    ) -> Dict[str, Any]:
        source = Path(file_path)
        if not source.exists():
            raise FileNotFoundError(f"文件不存在: {source}")

        target_dir = Path(output_dir or self.config["paths"]["output_dir"])
        target_dir.mkdir(parents=True, exist_ok=True)

        file_type = source.suffix.lower()
        if file_type not in {".pdf", ".docx"}:
            raise ValueError("仅支持 .pdf 和 .docx 文件")
        template = parse_extraction_template(template_file) if template_file else None

        print(f"处理: {source.name} ({file_type})")
        document = self.reader.read(str(source))
        text_pages = _legacy_text_pages(document)
        if file_type == ".docx":
            print(f"  DOCX 解析为 {len(text_pages)} 个章节")

        llm_client = LLMClient.from_config(self.config["llm"])
        metadata = {
            ("DOCX文件" if file_type == ".docx" else "PDF文件"): str(source),
            "文件类型": document.file_type,
            "提取时间": time.strftime("%Y-%m-%d %H:%M:%S"),
            "文档块数": len(document.blocks),
            "表格数": len(document.tables),
        }

        if use_vl and file_type == ".pdf":
            vl_client = LLMClient.from_config(self.config["vl"])
            basic_info = extract_basic_info_vl(
                str(source),
                vl_client,
                fields=[field.field_name for field in template.basic_fields] if template else None,
            )
        else:
            basic_info = extract_basic_info(
                str(source),
                llm_client,
                fields=[field.field_name for field in template.basic_fields] if template else None,
                max_workers=self.config["extraction"]["max_workers"],
                pages_per_batch=self.config["extraction"]["pages_per_batch"],
                text_pages=text_pages,
            )

        scoring = extract_scoring(str(source), llm_client, text_pages=text_pages)
        public_result = {
            "元数据": metadata,
            "项目基础信息": basic_info,
            "评分标准": scoring,
        }
        _clean_internal_fields(public_result)

        stem = source.stem
        json_path = target_dir / f"{stem}_提取结果.json"
        with json_path.open("w", encoding="utf-8") as f:
            json.dump(public_result, f, ensure_ascii=False, indent=2)

        table_path = target_dir / f"{stem}_提取表.xlsx"
        write_extraction_tables(
            public_result["项目基础信息"],
            public_result["评分标准"],
            str(table_path),
        )
        files = {
            "json": str(json_path),
            "基础信息表和评分标准表": str(table_path),
        }
        if template_file:
            template_table_path = target_dir / f"{stem}_模板回填表.xlsx"
            files["模板回填表"] = write_template_workbook(
                template_file,
                public_result["项目基础信息"],
                public_result["评分标准"],
                str(template_table_path),
            )

        bundle = ExtractionResult(
            metadata=metadata,
            basic_info=public_result["项目基础信息"],
            scoring=public_result["评分标准"],
            files=files,
        )
        return bundle.to_public_payload()


def _legacy_text_pages(document: DocumentIR) -> List[str]:
    pages = document.text_pages()
    return pages if pages else [document.text]


def _clean_internal_fields(result: Dict[str, Any]) -> None:
    info = result.get("项目基础信息", {})
    if "提取结果" in info:
        for field_data in info["提取结果"].values():
            if isinstance(field_data, dict):
                field_data.pop("_is_conflict", None)
                field_data.pop("_conflict_detail", None)

    scoring = result.get("评分标准")
    if isinstance(scoring, dict):
        scoring.pop("_validation_issues", None)
