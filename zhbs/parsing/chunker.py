#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""招标文档分段工具"""

import re
import json
from dataclasses import dataclass, field
from typing import List, Dict
from .table_parser import extract_tables_from_markdown, is_in_table


@dataclass
class Chunk:
    """文档分段"""
    chunk_id: int
    title: str
    level: int = 1
    content: str = ""
    tables: List[Dict] = field(default_factory=list)
    start_line: int = 0
    end_line: int = 0
    char_count: int = 0
    has_table: bool = False


def _find_section_boundaries(content: str, tables: List[Dict] = None) -> List[Dict]:
    """找到文档的章节边界"""
    lines = content.split("\n")
    sections = []

    md_heading = re.compile(r"^(#{1,3})\s+(.+)$")
    anchor_heading = re.compile(r"<span[^>]*></span>\*\*(.+?)\*\*")
    chapter_pattern = re.compile(r"(第[一二三四五六七八九十]+[章节卷])")

    prev_line_end = 0
    for line_num, line in enumerate(lines, 1):
        line_start = prev_line_end
        line_end = line_start + len(line) + 1
        prev_line_end = line_end

        if tables and is_in_table(line_start, tables):
            continue

        stripped = line.strip()
        if stripped.startswith("[") and "](#" in stripped:
            continue

        match = md_heading.match(line)
        if match:
            level = len(match.group(1))
            title = match.group(2).strip()
            if any(kw in title for kw in ["卷", "章", "节", "附件", "招标", "投标", "合同", "供货", "评标"]):
                sections.append({"line": line_num, "pos": line_start, "title": title, "level": level})
                continue

        match = anchor_heading.search(line)
        if match:
            title = match.group(1).strip()
            if "章" in title or "卷" in title:
                sections.append({"line": line_num, "pos": line_start, "title": title, "level": 1})
                continue

        match = chapter_pattern.search(line)
        if match:
            title = re.sub(r"<[^>]+>", "", line.strip())
            title = re.sub(r"\*\*", "", title).strip().lstrip("#").strip()
            sections.append({"line": line_num, "pos": line_start, "title": title, "level": 1})

    return sections


def split_by_chapter(filepath: str, max_size: int = 10000) -> List[Chunk]:
    """按主要章节分段"""
    with open(filepath, "r", encoding="utf-8") as f:
        content = f.read()

    tables_info = extract_tables_from_markdown(filepath)
    tables_with_pos = []
    for t in tables_info:
        start_pos = content.find(t["html"])
        if start_pos >= 0:
            tables_with_pos.append({
                **t,
                "start_pos": start_pos,
                "end_pos": start_pos + len(t["html"])
            })

    lines = content.split("\n")
    sections = _find_section_boundaries(content, tables_with_pos)
    sections.append({"line": len(lines) + 1, "pos": len(content), "title": "__END__", "level": 0})

    chunks = []
    for i, section in enumerate(sections[:-1]):
        next_section = sections[i + 1]
        start_line = section["line"]
        end_line = next_section["line"] - 1

        section_content = "\n".join(lines[start_line - 1:end_line])
        if len(section_content.strip()) < 200 and i > 0 and chunks:
            chunks[-1].content += "\n\n" + section_content
            chunks[-1].end_line = end_line
            chunks[-1].char_count = len(chunks[-1].content)
            continue

        section_start_pos = sum(len(l) + 1 for l in lines[:start_line - 1])
        section_end_pos = sum(len(l) + 1 for l in lines[:end_line])

        section_tables = []
        for t in tables_with_pos:
            if section_start_pos <= t["start_pos"] <= section_end_pos:
                section_tables.append({"id": t["id"], "markdown": t["markdown"]})

        chunks.append(Chunk(
            chunk_id=len(chunks) + 1,
            title=section["title"],
            level=section.get("level", 1),
            content=section_content[:max_size],
            tables=section_tables,
            start_line=start_line,
            end_line=end_line,
            char_count=len(section_content),
            has_table=len(section_tables) > 0
        ))

    return chunks


def split_by_section(filepath: str, min_size: int = 200) -> List[Chunk]:
    """按小节分段（更细粒度）"""
    return split_by_chapter(filepath, max_size=8000)


def generate_chunks_markdown(chunks: List[Chunk], output_path: str) -> None:
    """生成分段后的 Markdown 文件"""
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("# 招标文件分段文档\n\n")
        f.write(f"> 总分段数: {len(chunks)}\n\n")
        f.write("---\n\n")
        for chunk in chunks:
            f.write(f"## Chunk {chunk.chunk_id}: {chunk.title}\n\n")
            f.write(f"> 字数: {chunk.char_count}\n\n")
            f.write(chunk.content)
            f.write("\n\n---\n\n")


def generate_chunks_json(chunks: List[Chunk], output_path: str) -> None:
    """生成分段后的 JSON 文件"""
    data = {
        "total_chunks": len(chunks),
        "chunks": [
            {
                "id": c.chunk_id, "title": c.title, "level": c.level,
                "char_count": c.char_count, "has_table": c.has_table,
                "tables": c.tables, "start_line": c.start_line, "end_line": c.end_line,
                "content": c.content[:10000]
            }
            for c in chunks
        ]
    }
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
