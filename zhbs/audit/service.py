#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Service interface for bid document audit."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional

from zhbs.audit.orchestrator import AuditOrchestrator
from zhbs.audit.report import (
    write_audit_docx,
    write_audit_json,
    write_audit_markdown,
)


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
    """Audit a bid DOCX and write JSON/Markdown reports."""
    bid_path = Path(bid_file)
    if not bid_path.exists():
        raise FileNotFoundError(f"文件不存在: {bid_path}")
    if bid_path.suffix.lower() != ".docx":
        raise ValueError("审核投标文件仅支持 .docx")

    target_dir = Path(output_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    stem = bid_path.stem

    report = AuditOrchestrator().run(
        str(bid_path),
        requirements_file,
        standard_template_file,
        enable_statement_audit,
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
