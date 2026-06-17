#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Format audit report writers."""

from __future__ import annotations

import json
import re
from collections import Counter
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

from zhbs.audit.models import AuditReport


ISSUE_SUGGESTIONS = {
    "IMAGE_WRAPPING": "将图片版式改为“嵌入型/嵌入文字行中”，并确认图片仍位于原段落且居中。",
    "TABLE_CAPTION": "将表格上方段落改为“表 N 表名”的规范表题；不要使用“图 N …”作为表题。",
    "TABLE_CAPTION_MISSING": "在表格上方增加“表 N 表名”的规范表题。",
    "IMAGE_CAPTION": "将图片下方段落改为“图 N 图片名称”的规范图题。",
    "IMAGE_CAPTION_MISSING": "在图片下方增加“图 N 图片名称”的规范图题。",
    "COVER_PAGE_BREAK": "在封面、目录和正文之间插入明确分页符，确保正文从新页开始。",
    "DOCX_PACKAGE": "请使用 Word/WPS 将文件另存为标准 .docx 后重试。",
}


CONTENT_ISSUE_CATEGORIES = {
    "statement",
    "content",
    "compliance",
    "responsiveness",
    "qualification",
    "commercial",
    "technical",
}


def issue_suggestion(issue: Dict[str, Any]) -> str:
    code = issue.get("code", "")
    expected = str(issue.get("expected", "") or "")
    actual = str(issue.get("actual", "") or "")
    if code == "IMAGE_CAPTION_NUMBER":
        name = actual
        match = re.match(r"^图\s+\d+(?:\.\d+)*\s+(.*)$", actual)
        if match:
            name = match.group(1)
        expected_no = expected.replace("名称", "").strip()
        return f"将图题编号改为“{expected_no} {name}”，保持图题名称不变。"
    if code == "FONT_SIZE":
        return f"将字号调整为 {expected}；当前为 {actual}。"
    if code == "BOLD":
        return f"将字形调整为 {expected}；当前为 {actual}。"
    if code == "ALIGNMENT":
        return f"将对齐方式调整为 {expected}；当前为 {actual}。"
    if code == "LINE_SPACING":
        return f"将行距调整为 {expected}；当前为 {actual}。"
    if code in {"LEFT_INDENT", "RIGHT_INDENT", "FIRST_LINE_INDENT", "HANGING_INDENT"}:
        return f"将缩进调整为 {expected}；当前为 {actual}。"
    if code == "IMAGE_SIZE":
        return f"将图片尺寸调整为 {expected}；当前为 {actual}。"
    return ISSUE_SUGGESTIONS.get(code) or issue.get("suggestion") or "按期望值调整该处格式。"


def write_audit_json(report: AuditReport, path: str, *, return_detail: bool = True) -> str:
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(
        json.dumps(report.to_dict(return_detail=return_detail), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return str(output)


def write_audit_markdown(report: AuditReport, path: str) -> str:
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    data = report.to_dict(return_detail=True)
    lines = [
        "# 投标文件格式审核报告",
        "",
        f"- 文件：`{report.docx_path}`",
        f"- 结论：{'通过' if report.passed else '不通过'}",
        f"- 错误：{report.summary.get('errors', 0)}",
        f"- 警告：{report.summary.get('warnings', 0)}",
        f"- 格式问题：{report.summary.get('format_issues', 0)}",
        f"- 内容/语句问题：{report.summary.get('content_issues', 0)}",
        f"- 语句审核规则：{report.summary.get('statement_rules', 0)}",
        "",
    ]
    if report.notes:
        lines.append("## 说明")
        lines.extend(f"- {note}" for note in report.notes)
        lines.append("")

    lines.extend(["## 问题清单", ""])
    issues = data.get("issues", [])
    if not issues:
        lines.append("未发现审核问题。")
    else:
        lines.append("| 级别 | 类型 | 位置 | 问题 | 期望 | 实际 | 建议 |")
        lines.append("|---|---|---|---|---|---|---|")
        for issue in issues:
            row = [
                issue.get("severity", ""),
                issue.get("category", ""),
                issue.get("location", ""),
                issue.get("message", ""),
                issue.get("expected", ""),
                issue.get("actual", ""),
                issue.get("suggestion", "") or issue_suggestion(issue),
            ]
            safe = [str(item).replace("|", "\\|").replace("\n", " ") for item in row]
            lines.append("| " + " | ".join(safe) + " |")
    output.write_text("\n".join(lines), encoding="utf-8")
    return str(output)


def _clip(value: Any, limit: int = 120) -> str:
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _issue_audit_item(issue: Dict[str, Any]) -> str:
    evidence = issue.get("evidence")
    title = evidence.get("rule_title") if isinstance(evidence, dict) else ""
    title = title or issue.get("heading") or ""
    code = str(issue.get("code", "") or "")
    if title and code:
        return f"{code} {title}"
    return str(title or code)


def _is_content_issue(issue: Dict[str, Any]) -> bool:
    return str(issue.get("category", "")).lower() in CONTENT_ISSUE_CATEGORIES


def _set_run_font(run: Any, *, size: int = 9, bold: bool = False, color: Optional[str] = None) -> None:
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    run.font.name = "SimSun"
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = rpr._add_rFonts()
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
        rfonts.set(qn(attr), "SimSun")


def _cell_text(cell: Any, text: Any, *, bold: bool = False, color: Optional[str] = None) -> None:
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.shared import Pt

    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(str(text or ""))
    _set_run_font(run, size=8, bold=bold, color=color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP


def _shade(cell: Any, fill: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def _add_table(doc: Any, headers: List[str], rows: Iterable[Iterable[Any]]) -> Any:
    from docx.enum.table import WD_TABLE_ALIGNMENT

    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, header in enumerate(headers):
        _cell_text(table.rows[0].cells[idx], header, bold=True, color="FFFFFF")
        _shade(table.rows[0].cells[idx], "1F4E79")
    for row in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row):
            _cell_text(cells[idx], value)
    return table


def write_audit_docx(report: AuditReport, path: str) -> str:
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)

    data = report.to_dict(return_detail=True)
    issues = data.get("issues", [])
    counts = Counter(issue.get("code", "") for issue in issues)

    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.2)
    section.right_margin = Cm(1.2)

    normal = doc.styles["Normal"]
    normal.font.name = "SimSun"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")
    normal.font.size = Pt(9)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("投标文件格式审核报告")
    _set_run_font(run, size=18, bold=True, color="1F4E79")

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("包含统计摘要、问题类型分布和完整问题清单")
    _set_run_font(run, size=9, color="64748B")

    for label, value in (
        ("被审核文件", report.docx_path),
        ("审核结论", "通过" if report.passed else "不通过"),
    ):
        paragraph = doc.add_paragraph()
        run = paragraph.add_run(f"{label}：")
        _set_run_font(run, size=10, bold=True)
        run = paragraph.add_run(str(value))
        _set_run_font(run, size=10)

    _add_table(
        doc,
        ["指标", "数量"],
        [
            ["错误", report.summary.get("errors", 0)],
            ["警告", report.summary.get("warnings", 0)],
            ["格式问题总数", report.summary.get("format_issues", len(issues))],
            ["内容/语句问题", report.summary.get("content_issues", 0)],
            ["语句审核规则", report.summary.get("statement_rules", 0)],
            ["报价问题", report.summary.get("pricing_issues", 0)],
            ["标题", report.summary.get("headings", 0)],
            ["表格", report.summary.get("tables", 0)],
            ["图片", report.summary.get("images", 0)],
            ["正文段落", report.summary.get("body_paragraphs", 0)],
        ],
    )

    heading = doc.add_paragraph()
    run = heading.add_run("问题类型分布")
    _set_run_font(run, size=13, bold=True, color="1F4E79")
    _add_table(doc, ["问题代码", "数量", "建议"], [[code, count, issue_suggestion({"code": code})] for code, count in counts.most_common()])

    heading = doc.add_paragraph()
    run = heading.add_run("内容审核问题")
    _set_run_font(run, size=13, bold=True, color="1F4E79")
    content_issues = [issue for issue in issues if _is_content_issue(issue)]
    if content_issues:
        audit_items = [_issue_audit_item(issue) for issue in content_issues]
        summary_text = "；".join(item for item in audit_items if item)
        if summary_text:
            paragraph = doc.add_paragraph()
            run = paragraph.add_run(summary_text)
            _set_run_font(run, size=9)
        rows = []
        for idx, issue in enumerate(content_issues, start=1):
            rows.append(
                [
                    idx,
                    issue.get("category", ""),
                    issue.get("severity", ""),
                    _issue_audit_item(issue),
                    _clip(issue.get("location"), 70),
                    _clip(issue.get("message"), 90),
                    _clip(issue.get("suggestion") or issue_suggestion(issue), 140),
                ]
            )
        _add_table(doc, ["序号", "分类", "级别", "审核项", "位置", "问题", "建议"], rows)
    else:
        paragraph = doc.add_paragraph()
        run = paragraph.add_run("未发现内容审核问题。")
        _set_run_font(run, size=9)

    heading = doc.add_paragraph()
    run = heading.add_run("完整问题清单")
    _set_run_font(run, size=13, bold=True, color="1F4E79")
    rows = []
    for idx, issue in enumerate(issues, start=1):
        rows.append(
            [
                idx,
                issue.get("severity", ""),
                issue.get("code", ""),
                _clip(issue.get("location"), 70),
                _clip(issue.get("heading"), 90),
                _clip(issue.get("message"), 90),
                _clip(issue.get("expected"), 90),
                _clip(issue.get("actual"), 120),
                _clip(issue.get("suggestion") or issue_suggestion(issue), 140),
            ]
        )
    _add_table(doc, ["序号", "级别", "代码", "位置", "所属标题", "问题", "期望", "实际", "建议"], rows)

    doc.save(str(output))
    return str(output)
