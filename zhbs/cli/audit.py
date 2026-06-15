#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""投标文件格式审核 CLI."""

import argparse
from pathlib import Path

from zhbs.audit import audit_bid_document


def main() -> int:
    parser = argparse.ArgumentParser(description="审核投标 DOCX 文件格式")
    parser.add_argument("file", help="待审核投标文件 .docx")
    parser.add_argument("-o", "--output-dir", default="output/audit", help="输出目录")
    parser.add_argument("--requirements-file", help="格式要求 Markdown/YAML 文件")
    parser.add_argument("--no-detail", action="store_true", help="JSON 中不返回完整问题清单")
    parser.add_argument("--no-markdown", action="store_true", help="不生成 Markdown 报告")
    args = parser.parse_args()

    result = audit_bid_document(
        bid_file=args.file,
        requirements_file=args.requirements_file,
        output_dir=args.output_dir,
        return_detail=not args.no_detail,
        generate_markdown=not args.no_markdown,
    )
    report = result["report"]
    print(f"审核结论: {'通过' if report.get('passed') else '不通过'}")
    print(f"错误: {report.get('summary', {}).get('errors', 0)}")
    print(f"警告: {report.get('summary', {}).get('warnings', 0)}")
    print("输出文件:")
    for label, value in result.get("files", {}).items():
        print(f"  {label}: {Path(value)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
