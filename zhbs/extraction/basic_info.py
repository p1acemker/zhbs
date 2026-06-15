#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""招标文件项目基础信息提取"""

import time
import json
from typing import List, Dict, Any
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading

from zhbs.core.llm_client import LLMClient
from zhbs.core.pdf_reader import pdf_to_text, pdf_to_images
from zhbs.core.json_utils import parse_json_response

# 默认提取字段
DEFAULT_FIELDS = [
    "项目名称", "招标单位", "项目类别", "投标产品", "项目资金来源",
    "项目预算（限价）", "项目地点", "项目周期", "招标公告发布时间",
    "投标截止时间", "评分方法", "中标人确定方式", "付款方式及付款周期",
]


def _build_extraction_prompt(fields: List[str], text: str, page_range: str) -> str:
    """构建基础信息提取 prompt"""
    fields_str = "\n".join([f"{i+1}. {f}" for i, f in enumerate(fields)])
    return f"""你是招标文件分析专家。请从以下招标文件内容中提取关键信息。

文件内容（第{page_range}页）:
{text}

请提取以下信息：
{fields_str}

请以JSON格式返回提取结果：
{{{chr(10).join(f'    "{f}": "提取的值"' for f in fields)}}}

注意：
1. 如果某项信息在当前内容中未找到，填写"未找到"
2. 保持信息准确性，直接引用原文关键内容
3. 只返回JSON，不要有其他解释文字"""


def _merge_results(fields, merged):
    """合并多批次提取结果，使用冲突裁决和置信度评分"""
    from zhbs.extraction.conflict_resolution import resolve_field

    final = {}
    for field in fields:
        values = merged[field]["values"]
        sources = merged[field]["sources"]
        page_ranges = sources  # 来源格式如 "页1-10"

        resolution = resolve_field(field, values, sources, page_ranges)
        final[field] = {
            "值": resolution.chosen_value,
            "所有候选值": resolution.all_candidates,
            "来源": resolution.sources,
            "置信度": round(resolution.confidence, 2),
            "提取说明": resolution.resolution_method,
            "_is_conflict": resolution.is_conflict,
            "_conflict_detail": resolution.conflict_detail,
        }
    return final


def extract_basic_info(pdf_path: str, client: LLMClient,
                       fields: List[str] = None,
                       pages_per_batch: int = 10,
                       max_workers: int = 3,
                       text_pages: List[str] = None) -> Dict[str, Any]:
    """从 PDF/DOCX 提取项目基础信息（文本模式）"""
    if fields is None:
        fields = DEFAULT_FIELDS

    if text_pages is None:
        text_pages = pdf_to_text(pdf_path)
    if not text_pages:
        return {"错误": "文本提取失败"}

    batches = [text_pages[i:i + pages_per_batch] for i in range(0, len(text_pages), pages_per_batch)]

    results = []
    stats = {"completed": 0, "failed": 0, "lock": threading.Lock()}

    def process_batch(batch_id, batch_text):
        page_start = batch_id * pages_per_batch
        page_range = f"{page_start + 1}-{page_start + len(batch_text)}"
        combined = "\n\n".join(f"第 {page_start + i + 1} 页\n\n{text}"
                                for i, text in enumerate(batch_text))[:12000]
        prompt = _build_extraction_prompt(fields, combined, page_range)
        try:
            response = client.chat([{"role": "user", "content": prompt}])
            data = parse_json_response(response)
            with stats["lock"]:
                stats["completed"] += 1
                print(f"  [完成] 批次 {batch_id + 1} (页 {page_range}) - {stats['completed']}/{len(batches)}")
            return {"batch_id": batch_id, "page_range": page_range, "success": True, "data": data}
        except Exception as e:
            with stats["lock"]:
                stats["failed"] += 1
                stats["completed"] += 1
            return {"batch_id": batch_id, "page_range": page_range, "success": False, "error": str(e)}

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = [executor.submit(process_batch, i, batch) for i, batch in enumerate(batches)]
        for future in as_completed(futures):
            results.append(future.result())

    results.sort(key=lambda x: x["batch_id"])

    # 合并结果
    merged = {field: {"values": [], "sources": []} for field in fields}
    for r in results:
        if not r["success"]:
            continue
        for field in fields:
            value = r["data"].get(field, "")
            if value and value != "未找到" and value not in merged[field]["values"]:
                merged[field]["values"].append(value)
                merged[field]["sources"].append(f"页{r['page_range']}")

    final = _merge_results(fields, merged)

    is_docx = str(pdf_path).lower().endswith(".docx")
    return {
        "元数据": {
            ("DOCX文件" if is_docx else "PDF文件"): str(pdf_path),
            "文件类型": "DOCX" if is_docx else "PDF",
            "识别模式": "OpenXML" if is_docx else "Text",
            "模型": client.model,
            "总页数": len(text_pages),
            "成功批次": stats["completed"] - stats["failed"],
            "失败批次": stats["failed"]
        },
        "提取结果": final
    }


def extract_basic_info_vl(pdf_path: str, client: LLMClient,
                          fields: List[str] = None,
                          pages_per_batch: int = 5,
                          max_workers: int = 3) -> Dict[str, Any]:
    """从 PDF 提取项目基础信息（VL 视觉模式）"""
    if fields is None:
        fields = DEFAULT_FIELDS

    images = pdf_to_images(pdf_path)
    if not images:
        return {"错误": "PDF图片转换失败"}

    batches = [images[i:i + pages_per_batch] for i in range(0, len(images), pages_per_batch)]

    fields_str = "\n".join([f"{i+1}. {f}" for i, f in enumerate(fields)])

    results = []

    for batch_id, batch_imgs in enumerate(batches):
        page_range = f"{batch_id * pages_per_batch + 1}-{batch_id * pages_per_batch + len(batch_imgs)}"

        content = []
        for img in batch_imgs:
            content.append({"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{img}"}})
        content.append({"type": "text", "text": f"""你是招标文件分析专家。请提取以下信息：
{fields_str}
以JSON格式返回，未找到填"未找到"。"""})

        try:
            response = client.chat([{"role": "user", "content": content}])
            data = parse_json_response(response)
            print(f"  [完成] 批次 {batch_id + 1} (页 {page_range})")
            results.append({"batch_id": batch_id, "page_range": page_range, "success": True, "data": data})
        except Exception as e:
            print(f"  [失败] 批次 {batch_id + 1}: {e}")
            results.append({"batch_id": batch_id, "page_range": page_range, "success": False, "error": str(e)})

        time.sleep(0.3)

    # 合并
    merged = {field: {"values": [], "sources": []} for field in fields}
    for r in results:
        if not r["success"]:
            continue
        for field in fields:
            value = r["data"].get(field, "")
            if value and value != "未找到" and value not in merged[field]["values"]:
                merged[field]["values"].append(value)
                merged[field]["sources"].append(f"页{r['page_range']}")

    final = _merge_results(fields, merged)

    return {
        "元数据": {
            "PDF文件": str(pdf_path),
            "文件类型": "PDF",
            "识别模式": "VL",
            "模型": client.model,
            "总页数": len(images)
        },
        "提取结果": final
    }
