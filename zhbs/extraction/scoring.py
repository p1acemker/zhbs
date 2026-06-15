#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""招标文件评分标准提取"""

import json
import time
import re
from typing import List, Dict, Any
from dataclasses import dataclass, field

from zhbs.core.llm_client import LLMClient
from zhbs.core.pdf_reader import pdf_to_text
from zhbs.core.json_utils import parse_json_response, parse_json_array
from zhbs.parsing.table_parser import extract_tables_from_markdown, table_to_text

# 评分关键词
SCORING_KEYWORDS = [
    "评分", "评审", "分值", "得分", "评标", "综合评分",
    "技术评分", "商务评分", "价格评分", "评分标准",
    "评审因素", "评分细则", "评标办法"
]

# 评分类别关键词映射
CATEGORY_KEYWORDS = {
    "商务部分": ["商务", "业绩", "资质", "认证", "财务", "信用", "履约", "企业"],
    "技术部分": ["技术", "方案", "性能", "质量", "设备", "工艺", "检测", "售后", "生产", "制造"],
    "投标报价": ["报价", "价格", "基准价", "偏差", "评标价", "投标价"]
}


@dataclass
class ScoringItem:
    """评分项"""
    序号: str = ""
    评审方面: str = ""
    评审内容: str = ""
    评价指标及权重: str = ""
    分值: str = ""
    评分细则: str = ""
    我司评估分析: str = ""
    我司预计得分: str = ""
    竞品A得分: str = ""
    竞品B得分: str = ""
    响应行动计划: str = ""
    责任人: str = ""
    完成时间: str = ""
    来源页码: List[int] = field(default_factory=list)
    所属类别: str = ""
    子项: List[Dict] = field(default_factory=list)


def _find_scoring_pages(text_pages: List[str]) -> List[int]:
    """查找包含评分标准的页面索引"""
    indices = []
    for i, text in enumerate(text_pages):
        count = sum(1 for kw in SCORING_KEYWORDS if kw in text)
        if count >= 2:
            indices.append(i)
    return indices


def _extract_score_structure(client: LLMClient, text_pages: List[str]) -> Dict:
    """提取评分分值构成"""
    combined = "\n\n".join([f"第{i+1}页\n{p}" for i, p in enumerate(text_pages[:15])])[:18000]

    prompt = f"""你是招标文件分析专家。请从以下内容中提取评分分值构成。

{combined}

返回JSON格式：
{{
    "分值构成": [
        {{"类别": "商务部分", "分值": "20", "说明": ""}},
        {{"类别": "技术部分", "分值": "50", "说明": ""}},
        {{"类别": "投标报价", "分值": "30", "说明": ""}}
    ],
    "总分": "100",
    "评分方法": "综合评估法"
}}

确保各类别分值之和等于总分。只返回JSON。"""

    response = client.chat([{"role": "user", "content": prompt}])
    result = parse_json_response(response)

    if not result.get("分值构成"):
        result = {
            "分值构成": [
                {"类别": "商务部分", "分值": "20", "说明": ""},
                {"类别": "技术部分", "分值": "50", "说明": ""},
                {"类别": "投标报价", "分值": "30", "说明": ""}
            ],
            "总分": "100",
            "评分方法": "综合评估法"
        }
    return result


def _extract_items_by_category(client: LLMClient, text_pages: List[str],
                               scoring_indices: List[int],
                               category: Dict) -> tuple:
    """按类别提取评分项"""
    cat_name = category.get("类别", "")
    cat_score = category.get("分值", "")
    keywords = CATEGORY_KEYWORDS.get(cat_name, [])

    relevant = []
    for idx in scoring_indices:
        if idx < len(text_pages):
            text = text_pages[idx]
            if any(kw in text for kw in keywords) or not keywords:
                relevant.append((idx + 1, text))

    if not relevant:
        relevant = [(idx + 1, text_pages[idx]) for idx in scoring_indices[:10] if idx < len(text_pages)]

    combined = "\n\n".join([f"第{p[0]}页\n\n{p[1]}" for p in relevant[:10]])[:20000]

    prompt = f"""你是招标文件分析专家。请从以下内容中提取【{cat_name}】的评分项。

该类别总分：{cat_score}分

{combined}

返回JSON格式：
{{
    "评分项": [
        {{"序号": "1", "评审因素": "企业业绩", "分值": "10", "评分标准": "...", "子项": []}},
        {{"序号": "2", "评审因素": "体系认证", "分值": "3", "评分标准": "...",
         "子项": [{{"名称": "ISO9001", "分值": "1"}}]}}
    ],
    "提取的分值合计": "13"
}}

规则：只提取【{cat_name}】的项，子项列在子项数组中，确保合计接近{cat_score}分。只返回JSON。"""

    response = client.chat([{"role": "user", "content": prompt}], max_tokens=6000)
    result = parse_json_response(response)

    items = result.get("评分项", [])
    for item in items:
        item["来源页码"] = [p[0] for p in relevant[:3]]
        item["所属类别"] = cat_name

    return items, result.get("提取的分值合计", "0")


def _validate_and_build(structure: Dict, all_items: Dict[str, list]) -> Dict:
    """验证分值并构建最终结构（含逐项校验）"""
    result = {
        "评分方法": structure.get("评分方法", "综合评估法"),
        "总分": structure.get("总分", "100"),
        "分值构成": [],
        "评分详情": [],
        "验证结果": {"是否有效": True, "问题列表": [], "子项总分": "0"},
        "_validation_issues": []  # 内部使用，供风险检测模块
    }

    total_extracted = 0
    for cat in structure.get("分值构成", []):
        cat_name = cat.get("类别", "")
        cat_score = cat.get("分值", "0")
        items = all_items.get(cat_name, [])

        # 去重
        seen = set()
        unique = []
        for item in items:
            name = item.get("评审因素", "")
            if name and name not in seen:
                seen.add(name)
                unique.append(item)

        items_total = 0
        pass_count = 0
        fail_count = 0
        for item in unique:
            try:
                items_total += float(item.get("分值", 0))
            except (ValueError, TypeError):
                pass

            # 逐项校验：子项分值合计 vs 声明分值
            sub_items = item.get("子项", [])
            declared_score = item.get("分值", "0")

            if sub_items:
                sub_total = 0
                for sub in sub_items:
                    try:
                        sub_total += float(sub.get("分值", 0))
                    except (ValueError, TypeError):
                        pass

                try:
                    declared = float(declared_score)
                    match = abs(sub_total - declared) < 0.5
                except (ValueError, TypeError):
                    match = True

                item["校验结果"] = "Pass" if match else "Fail"
                if not match:
                    item["校验说明"] = f"子项合计{sub_total}分与声明分值{declared_score}分不符"
                    fail_count += 1
                    result["_validation_issues"].append(
                        f"【{cat_name}】{item.get('评审因素', '未知')} 分值不匹配: "
                        f"子项合计{sub_total}，声明{declared_score}"
                    )
                else:
                    pass_count += 1
            else:
                item["校验结果"] = "Pass"
                pass_count += 1

        total_extracted += items_total

        actual_score = str(int(items_total)) if items_total > 0 else cat_score

        try:
            score_match = abs(items_total - float(cat_score)) < 1 if cat_score else True
        except (ValueError, TypeError):
            score_match = True

        result["评分详情"].append({
            "类别名称": cat_name, "类别分值": actual_score,
            "评分项": unique, "子项合计分值": str(int(items_total)),
            "分值是否匹配": score_match,
            "校验详情": {"通过项数": pass_count, "失败项数": fail_count}
        })
        result["分值构成"].append({
            "类别": cat_name, "分值": actual_score,
            "子项数": len(unique), "子项合计": str(int(items_total))
        })

    if abs(total_extracted - 100) >= 1:
        result["验证结果"]["问题列表"].append(f"子项总分({int(total_extracted)})与总分(100)不匹配")
    result["验证结果"]["是否有效"] = len(result["验证结果"]["问题列表"]) == 0
    result["验证结果"]["子项总分"] = str(int(total_extracted))
    return result


def extract_scoring(pdf_path: str, client: LLMClient,
                    text_pages: List[str] = None) -> Dict:
    """从 PDF/DOCX 提取评分标准（含层级结构和分值验证）"""
    print(f"正在处理: {pdf_path}")
    if text_pages is None:
        text_pages = pdf_to_text(pdf_path)
    if not text_pages:
        return {"错误": "文本提取失败"}

    scoring_indices = _find_scoring_pages(text_pages)
    print(f"  找到 {len(scoring_indices)} 个评分相关页面")

    structure = _extract_score_structure(client, text_pages)
    print(f"  评分方法: {structure.get('评分方法', 'N/A')}")

    all_items = {}
    for cat in structure.get("分值构成", []):
        cat_name = cat.get("类别", "")
        print(f"  提取【{cat_name}】...")
        items, total = _extract_items_by_category(client, text_pages, scoring_indices, cat)
        all_items[cat_name] = items
        print(f"    提取到 {len(items)} 项, 合计 {total} 分")
        time.sleep(0.3)

    return _validate_and_build(structure, all_items)


def extract_scoring_from_markdown(md_path: str, client: LLMClient) -> List[ScoringItem]:
    """从 Markdown 文件提取评分标准（表格模式）"""
    tables = extract_tables_from_markdown(md_path)
    print(f"共找到 {len(tables)} 个表格")

    items = []
    for table in tables:
        table_text = table["text"]
        if not table_text:
            continue

        prompt = f"""分析以下表格，判断是否与招标评分标准相关。

{table_text[:1500]}

上下文: {table['context'][:300]}

仅用JSON回答：{{"is_scoring": true/false, "type": "商务评分/技术评分/报价评分/分值构成/其他"}}"""

        try:
            response = client.chat([
                {"role": "system", "content": "你是招标文件分析专家。严格按JSON格式回答。"},
                {"role": "user", "content": prompt}
            ])
            result = parse_json_response(response)
            if not result.get("is_scoring"):
                continue
            table_type = result.get("type", "其他")
        except Exception:
            if not any(kw in table_text for kw in ["评分", "分值", "得分", "评审", "满分"]):
                continue
            table_type = "其他"

        print(f"  表格 {table['id']}: {table_type}")

        extract_prompt = f"""从以下评分表格提取所有评分项。

表格类型: {table_type}
{table_text}

返回JSON数组：
[{{"评审方面": "{table_type}", "评审内容": "...", "评价指标及权重": "...", "分值": "3", "评分细则": "..."}}]

只返回JSON数组。"""

        try:
            response = client.chat([
                {"role": "system", "content": "你是招标文件分析专家。严格按JSON数组格式输出。"},
                {"role": "user", "content": extract_prompt}
            ], max_tokens=4000)

            parsed = parse_json_array(response)
            for data in parsed:
                items.append(ScoringItem(
                    评审方面=data.get("评审方面", table_type),
                    评审内容=data.get("评审内容", "")[:50],
                    评价指标及权重=data.get("评价指标及权重", "")[:300],
                    分值=str(data.get("分值", "")),
                    评分细则=data.get("评分细则", "")[:300]
                ))
        except Exception as e:
            print(f"    提取失败: {e}")

        time.sleep(0.3)

    for idx, item in enumerate(items, 1):
        item.序号 = idx

    return items
