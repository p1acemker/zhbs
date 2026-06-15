#!/usr/bin/env python3
"""单文件提取：服务接口的命令行包装"""

import argparse
from pathlib import Path

from zhbs.services import extract_bid_document


def main():
    parser = argparse.ArgumentParser(description="从招标文件中提取信息（支持 PDF 和 DOCX）")
    parser.add_argument("file", help="文件路径 (.pdf 或 .docx)")
    parser.add_argument("-c", "--config", default="config.yaml", help="配置文件路径")
    parser.add_argument("-o", "--output-dir", help="输出目录")
    parser.add_argument("--vl", action="store_true", help="使用 VL 视觉模式提取基础信息（仅 PDF）")
    args = parser.parse_args()

    service_result = extract_bid_document(
        file_path=args.file,
        config_path=args.config,
        output_dir=args.output_dir,
        use_vl=args.vl,
    )

    files = service_result["文件"]
    print("\n结果已保存:")
    print(f"  JSON: {Path(files['json'])}")
    print(f"  表格: {Path(files['基础信息表和评分标准表'])}")


if __name__ == "__main__":
    main()
