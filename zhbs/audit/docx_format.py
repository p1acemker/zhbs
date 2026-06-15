#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Audit a bid DOCX against the local formatting requirements.

The checks are based on C:/Users/meide/Downloads/标书文件格式要求.md.
They are intentionally explainable: every mismatch is tied to a page,
heading, body paragraph, table, image, or caption location.
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
import zipfile
from collections import defaultdict
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

import yaml

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.opc.exceptions import PackageNotFoundError
    from docx.shared import Length
    from docx.table import Table, _Cell
    from docx.text.paragraph import Paragraph
except ImportError as exc:  # pragma: no cover - import guard for CLI users
    raise SystemExit("缺少依赖 python-docx，请先运行: pip install python-docx") from exc


EMU_PER_CM = 360000
TWIPS_PER_CM = 1440 / 2.54
DEFAULT_REQUIREMENTS = Path(r"C:\Users\meide\Downloads\标书文件格式要求.md")
DEFAULT_RULE_PROFILE = Path(__file__).resolve().parents[2] / "config" / "audit_rules" / "default.yaml"
PAGE_MARGINS_CM = {"top": 2.5, "bottom": 2.5, "left": 1.9, "right": 1.9}
IMAGE_SINGLE_CM = (8.69, 17.0)
IMAGE_MULTI_CM = (8.5, 5.6)

SIZE_PT = {
    "三号": 16.0,
    "小三号": 15.0,
    "四号": 14.0,
    "小四号": 12.0,
    "五号": 10.5,
    "小五": 9.0,
}

CN_NUM = {
    "零": 0,
    "〇": 0,
    "一": 1,
    "二": 2,
    "两": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
}

FONT_ALIASES = {
    "宋体": {"宋体", "SimSun", "NSimSun", "新宋体"},
}


@dataclass
class FormatProfile:
    name: str
    font: Optional[str] = "宋体"
    size_pt: Optional[float] = None
    bold: Optional[bool] = None
    alignment: Optional[str] = None
    line_spacing: Optional[float] = None
    before_pt: Optional[float] = 0.0
    after_pt: Optional[float] = 0.0
    left_indent_cm: Optional[float] = 0.0
    right_indent_cm: Optional[float] = 0.0
    first_line_indent_cm: Optional[float] = None
    hanging_indent_cm: Optional[float] = None
    outline_level: Optional[int] = None


@dataclass
class Issue:
    severity: str
    code: str
    location: str
    message: str
    expected: str = ""
    actual: str = ""
    heading: str = ""


@dataclass
class HeadingSection:
    index: int
    level: int
    text: str
    number_path: str
    paragraph_no: int
    body_paragraphs: int = 0
    tables: int = 0
    images: int = 0
    image_captions: int = 0
    table_captions: int = 0
    issues: int = 0


@dataclass
class AuditResult:
    docx_path: str
    requirements_path: str
    passed: bool = True
    summary: Dict[str, Any] = field(default_factory=dict)
    sections: List[HeadingSection] = field(default_factory=list)
    issues: List[Issue] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)


PROFILES = {
    "catalog": FormatProfile(
        name="目录",
        size_pt=SIZE_PT["四号"],
        bold=True,
        alignment="center",
        line_spacing=1.5,
    ),
    "body": FormatProfile(
        name="正文",
        size_pt=SIZE_PT["五号"],
        bold=False,
        alignment="justify",
        line_spacing=1.5,
        first_line_indent_cm=0.74,
    ),
    "heading_1": FormatProfile(
        name="一级标题",
        size_pt=SIZE_PT["三号"],
        bold=True,
        alignment="left",
        line_spacing=1.5,
        outline_level=1,
    ),
    "heading_2": FormatProfile(
        name="二级标题",
        size_pt=SIZE_PT["小三号"],
        bold=True,
        alignment="left",
        line_spacing=1.5,
        hanging_indent_cm=0.74,
        outline_level=1,
    ),
    "heading_3": FormatProfile(
        name="三级标题",
        size_pt=SIZE_PT["小三号"],
        bold=True,
        alignment="left",
        line_spacing=1.5,
        outline_level=1,
    ),
    "heading_4": FormatProfile(
        name="四级标题",
        size_pt=SIZE_PT["四号"],
        bold=True,
        alignment="left",
        line_spacing=1.5,
        outline_level=1,
    ),
    "heading_5": FormatProfile(
        name="五级标题",
        size_pt=SIZE_PT["四号"],
        bold=True,
        alignment="left",
        line_spacing=1.5,
        outline_level=1,
    ),
    "heading_6": FormatProfile(
        name="六级标题",
        size_pt=SIZE_PT["小四号"],
        bold=True,
        alignment="left",
        line_spacing=1.5,
        outline_level=1,
    ),
    "caption": FormatProfile(
        name="图题/表题",
        size_pt=SIZE_PT["小五"],
        bold=False,
        alignment="center",
        line_spacing=1.5,
    ),
    "table_header": FormatProfile(
        name="表格首行",
        size_pt=SIZE_PT["小五"],
        bold=True,
        alignment="center",
        line_spacing=1.0,
    ),
}


HEADING_PATTERNS = [
    (1, re.compile(r"^([一二三四五六七八九十百千万〇零两]+)、\s*\S+")),
    (2, re.compile(r"^（([一二三四五六七八九十百千万〇零两]+)）\s*\S+")),
    (3, re.compile(r"^([1-9]\d*)[\.．、]\s*\S+")),
    (4, re.compile(r"^（([1-9]\d*)）\s*\S+")),
    (4, re.compile(r"^\(([1-9]\d*)\)\s*\S+")),
    (5, re.compile(r"^\[([1-9]\d*)\]\s*\S+")),
    (6, re.compile(r"^([a-zA-Z])[\.．]\s*\S+")),
]
HEADING_STYLE_NAMES = {
    level: {
        f"标题 {level}",
        f"标题{level}",
        f"Heading {level}",
        f"heading {level}",
    }
    for level in range(1, 7)
}
ALLOW_TEXT_ONLY_HEADING_LEVELS = {1, 2}
REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL = 3

_DEFAULT_PROFILES = copy.deepcopy(PROFILES)
_DEFAULT_HEADING_PATTERNS = list(HEADING_PATTERNS)
_DEFAULT_HEADING_STYLE_NAMES = copy.deepcopy(HEADING_STYLE_NAMES)
_DEFAULT_ALLOW_TEXT_ONLY_HEADING_LEVELS = set(ALLOW_TEXT_ONLY_HEADING_LEVELS)
_DEFAULT_REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL = REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL
_DEFAULT_PAGE_MARGINS_CM = dict(PAGE_MARGINS_CM)
_DEFAULT_IMAGE_SINGLE_CM = IMAGE_SINGLE_CM
_DEFAULT_IMAGE_MULTI_CM = IMAGE_MULTI_CM


def reset_rules() -> None:
    """Restore packaged default rules before applying a request-specific profile."""
    global PROFILES, HEADING_PATTERNS, HEADING_STYLE_NAMES
    global ALLOW_TEXT_ONLY_HEADING_LEVELS, REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL
    global PAGE_MARGINS_CM, IMAGE_SINGLE_CM, IMAGE_MULTI_CM

    PROFILES = copy.deepcopy(_DEFAULT_PROFILES)
    HEADING_PATTERNS = list(_DEFAULT_HEADING_PATTERNS)
    HEADING_STYLE_NAMES = copy.deepcopy(_DEFAULT_HEADING_STYLE_NAMES)
    ALLOW_TEXT_ONLY_HEADING_LEVELS = set(_DEFAULT_ALLOW_TEXT_ONLY_HEADING_LEVELS)
    REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL = _DEFAULT_REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL
    PAGE_MARGINS_CM = dict(_DEFAULT_PAGE_MARGINS_CM)
    IMAGE_SINGLE_CM = _DEFAULT_IMAGE_SINGLE_CM
    IMAGE_MULTI_CM = _DEFAULT_IMAGE_MULTI_CM


def _load_rule_profile(path: Optional[Path]) -> Dict[str, Any]:
    profile = path or DEFAULT_RULE_PROFILE
    if not profile.exists() or profile.suffix.lower() not in {".yaml", ".yml"}:
        return {"profile_path": str(profile), "format": {}}
    with profile.open("r", encoding="utf-8") as f:
        data = yaml.safe_load(f) or {}
    data["profile_path"] = str(profile)
    return data


def _maybe_float(value: Any) -> Optional[float]:
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _set_profile(name: str, values: Dict[str, Any]) -> None:
    profile = PROFILES.get(name)
    if profile is None or not values:
        return
    if "font" in values:
        profile.font = values.get("font")
    if "size_pt" in values:
        profile.size_pt = _maybe_float(values.get("size_pt"))
    if "bold" in values:
        profile.bold = bool(values.get("bold"))
    if "alignment" in values:
        profile.alignment = values.get("alignment")
    if "line_spacing" in values:
        profile.line_spacing = _maybe_float(values.get("line_spacing"))
    if "before_pt" in values:
        profile.before_pt = _maybe_float(values.get("before_pt"))
    if "after_pt" in values:
        profile.after_pt = _maybe_float(values.get("after_pt"))
    if "left_indent_cm" in values:
        profile.left_indent_cm = _maybe_float(values.get("left_indent_cm"))
    if "right_indent_cm" in values:
        profile.right_indent_cm = _maybe_float(values.get("right_indent_cm"))
    if "first_line_indent_cm" in values:
        profile.first_line_indent_cm = _maybe_float(values.get("first_line_indent_cm"))
    if "hanging_indent_cm" in values:
        profile.hanging_indent_cm = _maybe_float(values.get("hanging_indent_cm"))
    if "outline_level" in values:
        outline = values.get("outline_level")
        profile.outline_level = int(outline) if outline is not None else None


def apply_rule_profile(rule_profile: Dict[str, Any]) -> None:
    """Apply a YAML rule profile to the module-level audit rules."""
    global HEADING_PATTERNS, HEADING_STYLE_NAMES
    global ALLOW_TEXT_ONLY_HEADING_LEVELS, REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL
    global PAGE_MARGINS_CM, IMAGE_SINGLE_CM, IMAGE_MULTI_CM

    fmt = rule_profile.get("format", {}) if isinstance(rule_profile, dict) else {}

    margins = fmt.get("page", {}).get("margins_cm", {})
    for key in ("top", "bottom", "left", "right"):
        value = _maybe_float(margins.get(key))
        if value is not None:
            PAGE_MARGINS_CM[key] = value

    fonts = fmt.get("fonts", {})
    family = fonts.get("family")
    body_size = _maybe_float(fonts.get("body_size_pt"))
    line_spacing = _maybe_float(fonts.get("line_spacing"))
    if family:
        for profile in PROFILES.values():
            profile.font = family
    if body_size is not None:
        PROFILES["body"].size_pt = body_size
    if line_spacing is not None:
        for profile in PROFILES.values():
            if profile.name != "表格首行":
                profile.line_spacing = line_spacing

    for profile_name, values in fmt.get("profiles", {}).items():
        if isinstance(values, dict):
            _set_profile(profile_name, values)

    heading_rules = fmt.get("headings", {})
    patterns = heading_rules.get("patterns")
    if patterns:
        compiled = []
        for idx, pattern in enumerate(patterns, start=1):
            pattern_levels = heading_rules.get("pattern_levels", [])
            level = idx
            if isinstance(pattern_levels, list) and idx <= len(pattern_levels):
                try:
                    level = int(pattern_levels[idx - 1])
                except (TypeError, ValueError):
                    level = idx
            if 1 <= level <= 6:
                compiled.append((level, re.compile(pattern)))
        HEADING_PATTERNS = compiled

    style_names = heading_rules.get("style_names", {})
    if isinstance(style_names, dict):
        for raw_level, names in style_names.items():
            level_match = re.search(r"([1-6])", str(raw_level))
            if not level_match or not isinstance(names, list):
                continue
            level = int(level_match.group(1))
            HEADING_STYLE_NAMES.setdefault(level, set()).update(str(name) for name in names)

    allow_text_only = heading_rules.get("allow_text_only_levels")
    if isinstance(allow_text_only, list):
        ALLOW_TEXT_ONLY_HEADING_LEVELS = {
            int(level) for level in allow_text_only if str(level).isdigit() and 1 <= int(level) <= 6
        }

    require_from = heading_rules.get("require_style_or_outline_from_level")
    if require_from is not None:
        try:
            REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL = int(require_from)
        except (TypeError, ValueError):
            pass

    images = fmt.get("images", {})
    single = images.get("single_cm")
    multiple = images.get("multiple_cm")
    if isinstance(single, (list, tuple)) and len(single) == 2:
        width, height = _maybe_float(single[0]), _maybe_float(single[1])
        if width is not None and height is not None:
            IMAGE_SINGLE_CM = (width, height)
    if isinstance(multiple, (list, tuple)) and len(multiple) == 2:
        width, height = _maybe_float(multiple[0]), _maybe_float(multiple[1])
        if width is not None and height is not None:
            IMAGE_MULTI_CM = (width, height)


def cn_to_int(text: str) -> int:
    """Convert common Chinese numerals used in headings to an int."""
    if not text:
        return 0
    if text in CN_NUM:
        return CN_NUM[text]
    total = 0
    section = 0
    number = 0
    units = {"十": 10, "百": 100, "千": 1000, "万": 10000}
    for char in text:
        if char in CN_NUM:
            number = CN_NUM[char]
        elif char in units:
            unit = units[char]
            if unit == 10000:
                section = (section + (number or 1)) * unit
                total += section
                section = 0
            else:
                section += (number or 1) * unit
            number = 0
    return total + section + number


def cm_from_length(value: Optional[Length]) -> Optional[float]:
    if value is None:
        return None
    return float(value.cm)


def pt_from_length(value: Optional[Length]) -> Optional[float]:
    if value is None:
        return None
    return float(value.pt)


def cm_from_twips(value: Optional[str]) -> Optional[float]:
    if value is None:
        return None
    try:
        return int(value) / TWIPS_PER_CM
    except (TypeError, ValueError):
        return None


def nearly_equal(actual: Optional[float], expected: float, tolerance: float) -> bool:
    return actual is not None and abs(actual - expected) <= tolerance


def normalize_ws(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def paragraph_text(paragraph: Paragraph) -> str:
    return normalize_ws(paragraph.text)


def iter_block_items(doc: Document) -> Iterable[Tuple[str, Any]]:
    for child in doc.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            yield "paragraph", Paragraph(child, doc)
        elif tag == "tbl":
            yield "table", Table(child, doc)


def style_chain(style: Any) -> Iterable[Any]:
    seen = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        yield style
        style = getattr(style, "base_style", None)


def rpr_font_name(rpr: Any) -> Optional[str]:
    if rpr is None:
        return None
    r_fonts = rpr.find(qn("w:rFonts"))
    if r_fonts is None:
        return None
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
        value = r_fonts.get(qn(attr))
        if value:
            return value
    return None


def get_normal_style(doc: Document) -> Any:
    try:
        return doc.styles["Normal"]
    except Exception:
        return None


def effective_font_name(run: Any, paragraph: Paragraph, doc: Document) -> Optional[str]:
    direct = rpr_font_name(run._element.rPr)
    if direct:
        return direct
    if run.style is not None:
        direct = rpr_font_name(run.style.element.rPr)
        if direct:
            return direct
    for style in style_chain(paragraph.style):
        direct = rpr_font_name(style.element.rPr)
        if direct:
            return direct
    normal = get_normal_style(doc)
    if normal is not None:
        return rpr_font_name(normal.element.rPr) or normal.font.name
    return run.font.name


def effective_font_size_pt(run: Any, paragraph: Paragraph, doc: Document) -> Optional[float]:
    for source in (
        run.font,
        getattr(run.style, "font", None),
    ):
        size = pt_from_length(getattr(source, "size", None))
        if size is not None:
            return size
    for style in style_chain(paragraph.style):
        size = pt_from_length(style.font.size)
        if size is not None:
            return size
    normal = get_normal_style(doc)
    if normal is not None:
        return pt_from_length(normal.font.size)
    return None


def effective_bold(run: Any, paragraph: Paragraph, doc: Document) -> bool:
    if run.bold is not None:
        return bool(run.bold)
    if run.style is not None and run.style.font.bold is not None:
        return bool(run.style.font.bold)
    for style in style_chain(paragraph.style):
        if style.font.bold is not None:
            return bool(style.font.bold)
    normal = get_normal_style(doc)
    if normal is not None and normal.font.bold is not None:
        return bool(normal.font.bold)
    return False


def effective_paragraph_value(paragraph: Paragraph, attr: str) -> Any:
    value = getattr(paragraph.paragraph_format, attr)
    if value is not None:
        return value
    for style in style_chain(paragraph.style):
        value = getattr(style.paragraph_format, attr)
        if value is not None:
            return value
    return None


def effective_alignment(paragraph: Paragraph) -> str:
    value = paragraph.alignment
    if value is None:
        for style in style_chain(paragraph.style):
            value = style.paragraph_format.alignment
            if value is not None:
                break
    mapping = {
        WD_ALIGN_PARAGRAPH.LEFT: "left",
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
        WD_ALIGN_PARAGRAPH.DISTRIBUTE: "justify",
    }
    return mapping.get(value, "left")


def get_ppr_ind(paragraph: Paragraph, attr: str) -> Optional[str]:
    candidates = [paragraph._p.pPr]
    candidates.extend(style.element.pPr for style in style_chain(paragraph.style))
    for ppr in candidates:
        if ppr is None:
            continue
        ind = ppr.find(qn("w:ind"))
        if ind is None:
            continue
        value = ind.get(qn(attr))
        if value is not None:
            return value
    return None


def effective_first_line_indent_cm(paragraph: Paragraph) -> Optional[float]:
    char_indent = get_ppr_ind(paragraph, "w:firstLineChars")
    if char_indent is not None:
        try:
            return int(char_indent) / 100 * 0.37
        except ValueError:
            pass
    return cm_from_length(effective_paragraph_value(paragraph, "first_line_indent"))


def effective_hanging_indent_cm(paragraph: Paragraph) -> Optional[float]:
    char_indent = get_ppr_ind(paragraph, "w:hangingChars")
    if char_indent is not None:
        try:
            return int(char_indent) / 100 * 0.37
        except ValueError:
            pass
    hanging = cm_from_twips(get_ppr_ind(paragraph, "w:hanging"))
    if hanging is not None:
        return hanging
    first_line = cm_from_length(effective_paragraph_value(paragraph, "first_line_indent"))
    if first_line is not None and first_line < 0:
        return abs(first_line)
    return None


def effective_outline_level(paragraph: Paragraph) -> Optional[int]:
    candidates = [paragraph._p.pPr]
    candidates.extend(style.element.pPr for style in style_chain(paragraph.style))
    for ppr in candidates:
        if ppr is None:
            continue
        outline = ppr.find(qn("w:outlineLvl"))
        if outline is not None:
            value = outline.get(qn("w:val"))
            if value is not None:
                try:
                    return int(value) + 1
                except ValueError:
                    return None
    return None


def line_spacing_value(paragraph: Paragraph) -> Optional[float]:
    value = effective_paragraph_value(paragraph, "line_spacing")
    if isinstance(value, (int, float)):
        return float(value)
    return None


def compatible_font(actual: Optional[str], expected: str) -> bool:
    if actual is None:
        return False
    return actual in FONT_ALIASES.get(expected, {expected})


def add_issue(
    issues: List[Issue],
    severity: str,
    code: str,
    location: str,
    message: str,
    expected: str = "",
    actual: str = "",
    heading: str = "",
) -> None:
    issues.append(Issue(severity, code, location, message, expected, actual, heading))


def check_paragraph_format(
    paragraph: Paragraph,
    profile: FormatProfile,
    doc: Document,
    location: str,
    issues: List[Issue],
    heading: str = "",
) -> None:
    text_runs = [run for run in paragraph.runs if normalize_ws(run.text)]
    if text_runs:
        names = [effective_font_name(run, paragraph, doc) for run in text_runs]
        if profile.font:
            known_names = [name for name in names if name]
            if not known_names:
                add_issue(
                    issues,
                    "WARN",
                    "FONT_UNKNOWN",
                    location,
                    f"无法确认{profile.name}字体",
                    profile.font,
                    "未在直接格式或样式中找到字体",
                    heading,
                )
            elif any(not compatible_font(name, profile.font) for name in known_names):
                add_issue(
                    issues,
                    "ERROR",
                    "FONT",
                    location,
                    f"{profile.name}字体不符合要求",
                    profile.font,
                    ", ".join(sorted({str(n) for n in known_names})),
                    heading,
                )

        sizes = [effective_font_size_pt(run, paragraph, doc) for run in text_runs]
        known_sizes = [size for size in sizes if size is not None]
        if profile.size_pt is not None:
            if not known_sizes:
                add_issue(
                    issues,
                    "WARN",
                    "FONT_SIZE_UNKNOWN",
                    location,
                    f"无法确认{profile.name}字号",
                    f"{profile.size_pt:g} pt",
                    "未在直接格式或样式中找到字号",
                    heading,
                )
            elif any(not nearly_equal(size, profile.size_pt, 0.25) for size in known_sizes):
                add_issue(
                    issues,
                    "ERROR",
                    "FONT_SIZE",
                    location,
                    f"{profile.name}字号不符合要求",
                    f"{profile.size_pt:g} pt",
                    ", ".join(sorted({f"{size:g} pt" for size in known_sizes})),
                    heading,
                )

        if profile.bold is not None:
            bold_values = [effective_bold(run, paragraph, doc) for run in text_runs]
            if any(value != profile.bold for value in bold_values):
                add_issue(
                    issues,
                    "ERROR",
                    "BOLD",
                    location,
                    f"{profile.name}字形不符合要求",
                    "加粗" if profile.bold else "不加粗",
                    ", ".join(sorted({"加粗" if value else "不加粗" for value in bold_values})),
                    heading,
                )

    if profile.alignment:
        actual_alignment = effective_alignment(paragraph)
        if actual_alignment != profile.alignment:
            add_issue(
                issues,
                "ERROR",
                "ALIGNMENT",
                location,
                f"{profile.name}对齐方式不符合要求",
                profile.alignment,
                actual_alignment,
                heading,
            )

    if profile.line_spacing is not None:
        actual_line = line_spacing_value(paragraph)
        if actual_line is None:
            if not nearly_equal(profile.line_spacing, 1.0, 0.01):
                add_issue(
                    issues,
                    "WARN",
                    "LINE_SPACING_UNKNOWN",
                    location,
                    f"无法确认{profile.name}行距",
                    f"{profile.line_spacing:g}倍",
                    "未在直接格式或样式中找到行距",
                    heading,
                )
        elif not nearly_equal(actual_line, profile.line_spacing, 0.03):
            add_issue(
                issues,
                "ERROR",
                "LINE_SPACING",
                location,
                f"{profile.name}行距不符合要求",
                f"{profile.line_spacing:g}倍",
                f"{actual_line:g}倍",
                heading,
            )

    before = pt_from_length(effective_paragraph_value(paragraph, "space_before"))
    after = pt_from_length(effective_paragraph_value(paragraph, "space_after"))
    if profile.before_pt is not None and before is not None and not nearly_equal(before, profile.before_pt, 0.25):
        add_issue(issues, "ERROR", "SPACE_BEFORE", location, f"{profile.name}段前不符合要求", "0 pt", f"{before:g} pt", heading)
    if profile.after_pt is not None and after is not None and not nearly_equal(after, profile.after_pt, 0.25):
        add_issue(issues, "ERROR", "SPACE_AFTER", location, f"{profile.name}段后不符合要求", "0 pt", f"{after:g} pt", heading)

    left = cm_from_length(effective_paragraph_value(paragraph, "left_indent"))
    right = cm_from_length(effective_paragraph_value(paragraph, "right_indent"))
    if profile.left_indent_cm is not None and left is not None and not nearly_equal(left, profile.left_indent_cm, 0.05):
        add_issue(issues, "ERROR", "LEFT_INDENT", location, f"{profile.name}左缩进不符合要求", f"{profile.left_indent_cm:g} cm", f"{left:.2f} cm", heading)
    if profile.right_indent_cm is not None and right is not None and not nearly_equal(right, profile.right_indent_cm, 0.05):
        add_issue(issues, "ERROR", "RIGHT_INDENT", location, f"{profile.name}右缩进不符合要求", f"{profile.right_indent_cm:g} cm", f"{right:.2f} cm", heading)

    if profile.first_line_indent_cm is not None:
        actual = effective_first_line_indent_cm(paragraph)
        if actual is None or not nearly_equal(actual, profile.first_line_indent_cm, 0.12):
            add_issue(
                issues,
                "ERROR",
                "FIRST_LINE_INDENT",
                location,
                f"{profile.name}首行缩进不符合要求",
                "2字符（约0.74cm）",
                "未设置" if actual is None else f"{actual:.2f} cm",
                heading,
            )

    if profile.hanging_indent_cm is not None:
        actual = effective_hanging_indent_cm(paragraph)
        if actual is None or not nearly_equal(actual, profile.hanging_indent_cm, 0.12):
            add_issue(
                issues,
                "ERROR",
                "HANGING_INDENT",
                location,
                f"{profile.name}悬挂缩进不符合要求",
                f"{profile.hanging_indent_cm:g} cm",
                "未设置" if actual is None else f"{actual:.2f} cm",
                heading,
            )

    if profile.outline_level is not None:
        actual = effective_outline_level(paragraph)
        if actual is not None and actual != profile.outline_level:
            add_issue(
                issues,
                "WARN",
                "OUTLINE_LEVEL",
                location,
                f"{profile.name}大纲级别与要求不一致",
                f"{profile.outline_level}级",
                f"{actual}级",
                heading,
            )


def normalize_style_name(name: str) -> str:
    return re.sub(r"\s+", "", name or "").lower()


def heading_level_from_style(paragraph: Paragraph) -> Optional[int]:
    style_names_by_level = {
        level: {normalize_style_name(name) for name in names}
        for level, names in HEADING_STYLE_NAMES.items()
    }
    for style in style_chain(paragraph.style):
        style_name = normalize_style_name(getattr(style, "name", "") or "")
        if not style_name:
            continue
        for level, names in style_names_by_level.items():
            if style_name in names:
                return level
    return None


def detect_heading_text(text: str) -> Tuple[int, Optional[int]]:
    if not text or len(text) > 120:
        return 0, None
    if re.match(r"^(图|表)\s*\d", text):
        return 0, None
    for level, pattern in HEADING_PATTERNS:
        match = pattern.match(text)
        if not match:
            continue
        raw = match.group(1)
        if level in (1, 2):
            return level, cn_to_int(raw)
        if level == 6:
            return level, ord(raw.lower()) - ord("a") + 1
        return level, int(raw)
    return 0, None


def has_bold_text(paragraph: Paragraph, doc: Document) -> bool:
    return any(
        effective_bold(run, paragraph, doc)
        for run in paragraph.runs
        if normalize_ws(run.text)
    )


def known_font_sizes(paragraph: Paragraph, doc: Document) -> List[float]:
    return [
        size
        for size in (
            effective_font_size_pt(run, paragraph, doc)
            for run in paragraph.runs
            if normalize_ws(run.text)
        )
        if size is not None
    ]


def is_body_like_paragraph(paragraph: Paragraph, doc: Document) -> bool:
    first_indent = effective_first_line_indent_cm(paragraph)
    body_indent = PROFILES["body"].first_line_indent_cm
    indent_is_body = (
        first_indent is not None
        and body_indent is not None
        and nearly_equal(first_indent, body_indent, 0.12)
    )
    sizes = known_font_sizes(paragraph, doc)
    body_size = PROFILES["body"].size_pt
    size_is_body = (
        body_size is not None
        and bool(sizes)
        and all(nearly_equal(size, body_size, 0.35) for size in sizes)
    )
    return indent_is_body and (size_is_body or not has_bold_text(paragraph, doc))


def has_text_heading_format_signal(paragraph: Paragraph, level: int, doc: Document) -> bool:
    if has_bold_text(paragraph, doc):
        return True
    first_indent = effective_first_line_indent_cm(paragraph)
    if first_indent is None or nearly_equal(first_indent, 0.0, 0.12):
        return True
    sizes = known_font_sizes(paragraph, doc)
    expected_size = PROFILES.get(f"heading_{level}", FormatProfile(name="")).size_pt
    if expected_size is not None and any(nearly_equal(size, expected_size, 0.5) for size in sizes):
        return True
    return False


def detect_heading(paragraph: Paragraph, text: str, doc: Document) -> Tuple[int, Optional[int]]:
    text_level, number = detect_heading_text(text)
    if not text and text_level == 0:
        return 0, None

    style_level = heading_level_from_style(paragraph)
    if style_level is not None:
        return style_level, number

    outline_level = effective_outline_level(paragraph)
    if outline_level is not None and 1 <= outline_level <= 6:
        return outline_level, number

    if not text_level:
        return 0, None
    if text_level >= REQUIRE_STYLE_OR_OUTLINE_FROM_LEVEL:
        return 0, None
    if text_level not in ALLOW_TEXT_ONLY_HEADING_LEVELS:
        return 0, None
    if is_body_like_paragraph(paragraph, doc):
        return 0, None
    if text_level == 2 and not has_text_heading_format_signal(paragraph, text_level, doc):
        return 0, None
    return text_level, number


def has_page_break(paragraph: Paragraph) -> bool:
    return bool(paragraph._p.xpath('.//w:br[@w:type="page"]'))


def image_infos(paragraph: Paragraph) -> List[Dict[str, Any]]:
    infos = []
    for drawing in paragraph._p.xpath(".//w:drawing"):
        inline_nodes = drawing.xpath(".//wp:inline")
        anchor_nodes = drawing.xpath(".//wp:anchor")
        wrapping = "embedded" if inline_nodes else "floating" if anchor_nodes else "unknown"
        extent_nodes = drawing.xpath(".//wp:extent")
        width_cm = height_cm = None
        if extent_nodes:
            extent = extent_nodes[0]
            try:
                width_cm = int(extent.get("cx")) / EMU_PER_CM
                height_cm = int(extent.get("cy")) / EMU_PER_CM
            except (TypeError, ValueError):
                pass
        infos.append({"wrapping": wrapping, "width_cm": width_cm, "height_cm": height_cm})
    return infos


def caption_number(text: str, kind: str) -> Optional[str]:
    match = re.match(rf"^{kind}\s+(\d+(?:\.\d+)*)\s+\S+", text)
    return match.group(1) if match else None


def is_numbered_caption(text: str, kind: str) -> bool:
    return caption_number(text, kind) is not None


def prev_caption_candidate(
    blocks: List[Tuple[str, Any]],
    idx: int,
    kind: str,
    max_scan: int = 6,
) -> Optional[Tuple[int, Paragraph, str]]:
    """Return the nearest paragraph above a table/image that could be its caption."""
    scanned = 0
    for pos in range(idx - 1, -1, -1):
        scanned += 1
        if scanned > max_scan:
            return None
        block_kind, obj = blocks[pos]
        if block_kind == "table":
            return None
        if block_kind != "paragraph":
            continue
        text = paragraph_text(obj)
        if not text:
            continue
        return pos, obj, text
    return None


def next_caption_candidate(
    blocks: List[Tuple[str, Any]],
    idx: int,
    kind: str,
    max_scan: int = 6,
) -> Optional[Tuple[int, Paragraph, str]]:
    """Return the nearest paragraph below an image that could be its caption."""
    other_kind = "表" if kind == "图" else "图"
    scanned = 0
    for pos in range(idx + 1, len(blocks)):
        scanned += 1
        if scanned > max_scan:
            return None
        block_kind, obj = blocks[pos]
        if block_kind == "table":
            return None
        if block_kind != "paragraph":
            continue
        text = paragraph_text(obj)
        if not text:
            continue
        if is_numbered_caption(text, other_kind):
            return None
        return pos, obj, text
    return None


def block_text(block: Tuple[str, Any]) -> str:
    kind, obj = block
    if kind == "paragraph":
        return paragraph_text(obj)
    if kind == "table":
        return "[表格]"
    return ""


def prev_nonempty_paragraph(blocks: List[Tuple[str, Any]], idx: int) -> Optional[Tuple[int, Paragraph, str]]:
    for pos in range(idx - 1, -1, -1):
        kind, obj = blocks[pos]
        if kind != "paragraph":
            continue
        text = paragraph_text(obj)
        if text:
            return pos, obj, text
    return None


def next_nonempty_paragraph(blocks: List[Tuple[str, Any]], idx: int) -> Optional[Tuple[int, Paragraph, str]]:
    for pos in range(idx + 1, len(blocks)):
        kind, obj = blocks[pos]
        if kind != "paragraph":
            continue
        text = paragraph_text(obj)
        if text:
            return pos, obj, text
    return None


def check_page_setup(doc: Document, issues: List[Issue]) -> None:
    for idx, section in enumerate(doc.sections, start=1):
        location = f"第{idx}节 页面设置"
        expected = PAGE_MARGINS_CM
        actual = {
            "left": section.left_margin.cm,
            "right": section.right_margin.cm,
            "top": section.top_margin.cm,
            "bottom": section.bottom_margin.cm,
        }
        for key, expected_cm in expected.items():
            if not nearly_equal(actual[key], expected_cm, 0.08):
                add_issue(
                    issues,
                    "ERROR",
                    "PAGE_MARGIN",
                    location,
                    "页边距不符合要求",
                    f"{key}={expected_cm:g} cm",
                    f"{key}={actual[key]:.2f} cm",
                )


def inspect_page_numbers(docx_path: Path, issues: List[Issue], notes: List[str]) -> None:
    try:
        with zipfile.ZipFile(docx_path) as zf:
            xml_files = [name for name in zf.namelist() if name.startswith("word/footer") or name == "word/document.xml"]
            combined = "\n".join(zf.read(name).decode("utf-8", errors="ignore") for name in xml_files)
    except zipfile.BadZipFile:
        add_issue(issues, "ERROR", "DOCX_ZIP", "文件", "DOCX 文件无法作为 ZIP 读取")
        return

    if "PAGE" not in combined and "NUMPAGES" not in combined:
        add_issue(
            issues,
            "WARN",
            "PAGE_NUMBER",
            "页码",
            "未检测到页码字段，无法确认正文页码从 1 开始且页脚居中",
            "页脚居中页码",
            "未找到 PAGE 字段",
        )
    if 'w:fmt="upperRoman"' not in combined and 'w:fmt="lowerRoman"' not in combined:
        add_issue(
            issues,
            "WARN",
            "TOC_PAGE_NUMBER_STYLE",
            "目录页码",
            "未检测到罗马数字页码设置",
            "目录页码 I、II、III…",
            "未找到 upperRoman/lowerRoman",
        )
    if 'w:start="1"' not in combined:
        notes.append("未在 OOXML 中检测到 w:start=\"1\"；若正文页码由 Word 域或模板继承生成，静态脚本可能无法确认。")


def check_table(
    table: Table,
    blocks: List[Tuple[str, Any]],
    idx: int,
    table_no: int,
    section: Optional[HeadingSection],
    doc: Document,
    issues: List[Issue],
) -> None:
    heading_text = section.text if section else ""
    location = f"表格{table_no}"
    prev_para = prev_caption_candidate(blocks, idx, "表")
    if prev_para is None:
        add_issue(issues, "ERROR", "TABLE_CAPTION_MISSING", location, "表格上方缺少表题", "表 X 名称", "未找到", heading_text)
    else:
        _, caption_para, text = prev_para
        if caption_number(text, "表") is None:
            add_issue(issues, "ERROR", "TABLE_CAPTION", location, "表格上方段落不是规范表题", "表 X 名称", text[:80], heading_text)
        else:
            if section:
                section.table_captions += 1
            check_paragraph_format(caption_para, PROFILES["caption"], doc, f"{location} 表题", issues, heading_text)

    if not table.rows:
        add_issue(issues, "ERROR", "TABLE_EMPTY", location, "表格为空", heading=heading_text)
        return

    first_row = table.rows[0]
    for col_no, cell in enumerate(first_row.cells, start=1):
        cell_location = f"{location} 首行第{col_no}列"
        for para_no, para in enumerate(cell.paragraphs, start=1):
            if paragraph_text(para):
                check_paragraph_format(para, PROFILES["table_header"], doc, f"{cell_location} 段落{para_no}", issues, heading_text)

    for row_no, row in enumerate(table.rows, start=1):
        for col_no, cell in enumerate(row.cells, start=1):
            for para_no, para in enumerate(cell.paragraphs, start=1):
                if paragraph_text(para):
                    actual_line = line_spacing_value(para)
                    if actual_line is not None and not nearly_equal(actual_line, 1.0, 0.03):
                        add_issue(
                            issues,
                            "ERROR",
                            "TABLE_LINE_SPACING",
                            f"{location} 第{row_no}行第{col_no}列段落{para_no}",
                            "表格行距不符合要求",
                            "单倍间距",
                            f"{actual_line:g}倍",
                            heading_text,
                        )


def expected_caption_prefix(section: Optional[HeadingSection], count: int) -> Optional[str]:
    if section is None or not section.number_path:
        return None
    return f"{section.number_path}.{count}"


def check_images(
    paragraph: Paragraph,
    blocks: List[Tuple[str, Any]],
    idx: int,
    image_no_start: int,
    section: Optional[HeadingSection],
    doc: Document,
    issues: List[Issue],
) -> int:
    infos = image_infos(paragraph)
    if not infos:
        return image_no_start

    heading_text = section.text if section else ""
    location = f"图片段落{idx + 1}"
    if effective_alignment(paragraph) != "center":
        add_issue(issues, "ERROR", "IMAGE_ALIGNMENT", location, "图片所在段落未居中", "居中", effective_alignment(paragraph), heading_text)

    expected_size = IMAGE_SINGLE_CM if len(infos) == 1 else IMAGE_MULTI_CM
    for local_no, info in enumerate(infos, start=1):
        image_no = image_no_start + local_no - 1
        img_location = f"图片{image_no}"
        if info["wrapping"] != "embedded":
            add_issue(issues, "ERROR", "IMAGE_WRAPPING", img_location, "图片版式不符合要求", "嵌入型", info["wrapping"], heading_text)
        width, height = info["width_cm"], info["height_cm"]
        exp_w, exp_h = expected_size
        if width is None or height is None:
            add_issue(issues, "WARN", "IMAGE_SIZE_UNKNOWN", img_location, "无法读取图片尺寸", f"{exp_w:g}cm x {exp_h:g}cm", "未知", heading_text)
        elif not (nearly_equal(width, exp_w, 0.25) and nearly_equal(height, exp_h, 0.25)):
            add_issue(
                issues,
                "ERROR",
                "IMAGE_SIZE",
                img_location,
                "图片尺寸不符合要求",
                f"宽 {exp_w:g}cm，高 {exp_h:g}cm",
                f"宽 {width:.2f}cm，高 {height:.2f}cm",
                heading_text,
            )

    next_para = next_caption_candidate(blocks, idx, "图")
    if next_para is None:
        add_issue(issues, "ERROR", "IMAGE_CAPTION_MISSING", location, "图片下方缺少图题", "图 X 名称", "未找到", heading_text)
    else:
        _, caption_para, text = next_para
        number = caption_number(text, "图")
        if number is None:
            add_issue(issues, "ERROR", "IMAGE_CAPTION", location, "图片下方段落不是规范图题", "图 X 名称", text[:80], heading_text)
        else:
            if section:
                section.image_captions += 1
            expected_prefix = expected_caption_prefix(section, image_no_start)
            if expected_prefix and number != expected_prefix:
                add_issue(
                    issues,
                    "ERROR",
                    "IMAGE_CAPTION_NUMBER",
                    f"{location} 图题",
                    "图题编号未按所在标题层级和图片序号编号",
                    f"图 {expected_prefix} 名称",
                    text[:80],
                    heading_text,
                )
            check_paragraph_format(caption_para, PROFILES["caption"], doc, f"{location} 图题", issues, heading_text)

    return image_no_start + len(infos)


def is_caption_text(text: str) -> bool:
    return bool(re.match(r"^(图|表)\s+\d+(?:\.\d+)*\s+\S+", text))


def is_catalog_paragraph(text: str) -> bool:
    if text == "目录":
        return True
    return bool(re.match(r"^.+\.{2,}\s*[IVXLCDMivxlcdm\d]+$", text))


def audit_docx(
    docx_path: Path,
    requirements_path: Optional[Path] = None,
    rule_profile: Optional[Dict[str, Any]] = None,
) -> AuditResult:
    requirements = requirements_path or DEFAULT_REQUIREMENTS
    reset_rules()
    apply_rule_profile(rule_profile or _load_rule_profile(requirements_path))
    result = AuditResult(str(docx_path), str(requirements))
    issues = result.issues
    notes = result.notes

    if not zipfile.is_zipfile(docx_path):
        add_issue(
            issues,
            "ERROR",
            "DOCX_PACKAGE",
            "文件",
            "文件不是标准 OOXML DOCX 包，无法读取正文、表格和图片格式",
            "标准 .docx ZIP 包",
            "非 ZIP/OOXML 文件；请用 Word/WPS 另存为 .docx 后重试",
        )
        result.passed = False
        result.summary = {"errors": 1, "warnings": 0, "headings": 0, "tables": 0, "images": 0, "body_paragraphs": 0}
        return result

    try:
        doc = Document(str(docx_path))
    except PackageNotFoundError:
        add_issue(
            issues,
            "ERROR",
            "DOCX_PACKAGE",
            "文件",
            "python-docx 无法打开该文件",
            "标准 .docx 文件",
            "文件不存在或不是有效 OOXML 包",
        )
        result.passed = False
        result.summary = {"errors": 1, "warnings": 0, "headings": 0, "tables": 0, "images": 0, "body_paragraphs": 0}
        return result

    if requirements.exists():
        notes.append(f"审核规则来源：{requirements}")
    else:
        notes.append("未找到外部格式要求文件，已使用脚本内置规则。")

    check_page_setup(doc, issues)
    inspect_page_numbers(docx_path, issues, notes)

    blocks = list(iter_block_items(doc))
    sections: List[HeadingSection] = []
    current_numbers: Dict[int, int] = {}
    current_section: Optional[HeadingSection] = None
    image_counts_by_path: Dict[str, int] = defaultdict(int)
    paragraph_no = 0
    table_no = 0
    saw_page_break_before_first_heading = False
    first_heading_seen = False

    for idx, (kind, obj) in enumerate(blocks):
        if kind == "paragraph":
            paragraph_no += 1
            text = paragraph_text(obj)
            if not text and not image_infos(obj):
                if has_page_break(obj) and not first_heading_seen:
                    saw_page_break_before_first_heading = True
                continue

            if has_page_break(obj) and not first_heading_seen:
                saw_page_break_before_first_heading = True

            if is_catalog_paragraph(text):
                check_paragraph_format(obj, PROFILES["catalog"], doc, f"段落{paragraph_no} 目录", issues)
                continue

            level, number = detect_heading(obj, text, doc)
            if level:
                first_heading_seen = True
                for stale in [key for key in current_numbers if key >= level]:
                    del current_numbers[stale]
                current_numbers[level] = number or 0
                path_numbers = [str(current_numbers[key]) for key in sorted(current_numbers) if current_numbers[key]]
                section = HeadingSection(
                    index=len(sections) + 1,
                    level=level,
                    text=text,
                    number_path=".".join(path_numbers),
                    paragraph_no=paragraph_no,
                )
                sections.append(section)
                current_section = section
                check_paragraph_format(obj, PROFILES[f"heading_{level}"], doc, f"段落{paragraph_no} {PROFILES[f'heading_{level}'].name}", issues, text)
                continue

            infos = image_infos(obj)
            if infos:
                if current_section:
                    current_section.images += len(infos)
                    path = current_section.number_path or f"section-{current_section.index}"
                    image_counts_by_path[path] += 1
                    image_no_start = image_counts_by_path[path]
                else:
                    image_no_start = 1
                check_images(obj, blocks, idx, image_no_start, current_section, doc, issues)
                continue

            if current_section and text and not is_caption_text(text):
                current_section.body_paragraphs += 1
                check_paragraph_format(obj, PROFILES["body"], doc, f"段落{paragraph_no} 正文", issues, current_section.text)

        elif kind == "table":
            table_no += 1
            if current_section:
                current_section.tables += 1
            check_table(obj, blocks, idx, table_no, current_section, doc, issues)

    if not saw_page_break_before_first_heading:
        add_issue(
            issues,
            "WARN",
            "COVER_PAGE_BREAK",
            "封面/目录",
            "未在首个标题前检测到分页符，无法确认封面和目录是否单独分页",
            "封面页、目录页插入分页符",
            "未检测到",
        )

    for section in sections:
        section.issues = sum(1 for issue in issues if issue.heading == section.text)

    result.sections = sections
    errors = sum(1 for issue in issues if issue.severity == "ERROR")
    warnings = sum(1 for issue in issues if issue.severity == "WARN")
    result.passed = errors == 0
    result.summary = {
        "errors": errors,
        "warnings": warnings,
        "headings": len(sections),
        "tables": table_no,
        "images": sum(section.images for section in sections),
        "body_paragraphs": sum(section.body_paragraphs for section in sections),
    }
    return result


def result_to_jsonable(result: AuditResult) -> Dict[str, Any]:
    data = asdict(result)
    data["sections"] = [asdict(section) for section in result.sections]
    data["issues"] = [asdict(issue) for issue in result.issues]
    return data


def write_json(result: AuditResult, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(result_to_jsonable(result), ensure_ascii=False, indent=2), encoding="utf-8")


def write_markdown(result: AuditResult, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = []
    lines.append("# DOCX 格式审核报告")
    lines.append("")
    lines.append(f"- 文件：`{result.docx_path}`")
    lines.append(f"- 结论：{'通过' if result.passed else '不通过'}")
    lines.append(f"- 错误：{result.summary.get('errors', 0)}")
    lines.append(f"- 警告：{result.summary.get('warnings', 0)}")
    lines.append(f"- 识别标题：{result.summary.get('headings', 0)}")
    lines.append(f"- 正文段落：{result.summary.get('body_paragraphs', 0)}")
    lines.append(f"- 表格：{result.summary.get('tables', 0)}")
    lines.append(f"- 图片：{result.summary.get('images', 0)}")
    lines.append("")
    if result.notes:
        lines.append("## 说明")
        for note in result.notes:
            lines.append(f"- {note}")
        lines.append("")

    lines.append("## 标题区块")
    lines.append("| 序号 | 层级 | 编号路径 | 标题 | 正文 | 表格 | 图片 | 图题 | 表题 | 问题 |")
    lines.append("|---:|---:|---|---|---:|---:|---:|---:|---:|---:|")
    for section in result.sections:
        title = section.text.replace("|", "\\|")
        lines.append(
            f"| {section.index} | {section.level} | {section.number_path} | {title} | "
            f"{section.body_paragraphs} | {section.tables} | {section.images} | "
            f"{section.image_captions} | {section.table_captions} | {section.issues} |"
        )
    lines.append("")

    lines.append("## 问题清单")
    if not result.issues:
        lines.append("未发现格式问题。")
    else:
        lines.append("| 级别 | 位置 | 问题 | 期望 | 实际 | 所属标题 |")
        lines.append("|---|---|---|---|---|---|")
        for issue in result.issues:
            row = [
                issue.severity,
                issue.location,
                issue.message,
                issue.expected,
                issue.actual,
                issue.heading,
            ]
            safe = [str(item).replace("|", "\\|").replace("\n", " ") for item in row]
            lines.append("| " + " | ".join(safe) + " |")
    lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")


def print_summary(result: AuditResult) -> None:
    status = "通过" if result.passed else "不通过"
    print(f"审核结论: {status}")
    print(
        "统计: "
        f"错误 {result.summary.get('errors', 0)}，"
        f"警告 {result.summary.get('warnings', 0)}，"
        f"标题 {result.summary.get('headings', 0)}，"
        f"正文段落 {result.summary.get('body_paragraphs', 0)}，"
        f"表格 {result.summary.get('tables', 0)}，"
        f"图片 {result.summary.get('images', 0)}"
    )
    if result.issues:
        print("前 10 个问题:")
        for issue in result.issues[:10]:
            print(f"- [{issue.severity}] {issue.location}: {issue.message} | 期望: {issue.expected} | 实际: {issue.actual}")


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="审核投标 DOCX 是否符合指定格式要求")
    parser.add_argument("docx", help="待审核的 .docx 文件路径")
    parser.add_argument("--requirements", default=str(DEFAULT_REQUIREMENTS), help="格式要求 Markdown 文件路径，仅记录来源")
    parser.add_argument("--json", dest="json_path", help="输出 JSON 报告路径")
    parser.add_argument("--md", dest="md_path", help="输出 Markdown 报告路径")
    parser.add_argument("--fail-on-error", action="store_true", help="存在 ERROR 时返回非 0 退出码")
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    args = build_arg_parser().parse_args(argv)
    docx_path = Path(args.docx)
    if not docx_path.exists():
        print(f"文件不存在: {docx_path}", file=sys.stderr)
        return 2
    if docx_path.suffix.lower() != ".docx":
        print("当前脚本只支持 .docx；.doc 请先另存为 .docx。", file=sys.stderr)
        return 2

    result = audit_docx(docx_path, Path(args.requirements) if args.requirements else None)
    if args.json_path:
        write_json(result, Path(args.json_path))
        print(f"JSON 报告: {args.json_path}")
    if args.md_path:
        write_markdown(result, Path(args.md_path))
        print(f"Markdown 报告: {args.md_path}")
    print_summary(result)
    if args.fail_on_error and not result.passed:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
