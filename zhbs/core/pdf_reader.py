#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PDF 文件读取工具"""

import base64
import sys
from typing import List


def pdf_to_text(pdf_path: str) -> List[str]:
    """提取 PDF 各页文本，返回每页一个字符串"""
    try:
        import fitz
    except ImportError:
        print("错误：需要安装 PyMuPDF")
        print("请运行: pip install pymupdf")
        sys.exit(1)

    doc = fitz.open(pdf_path)
    text_pages = [doc[page_num].get_text() for page_num in range(len(doc))]
    doc.close()
    return text_pages


def pdf_to_images(pdf_path: str, scale: float = 1.2, quality: int = 65) -> List[str]:
    """将 PDF 转为 base64 编码 JPEG 图片列表"""
    try:
        import fitz
    except ImportError:
        print("错误：需要安装 PyMuPDF")
        print("请运行: pip install pymupdf")
        sys.exit(1)

    doc = fitz.open(pdf_path)
    images = []
    for page_num in range(len(doc)):
        page = doc[page_num]
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat)
        img_bytes = pix.tobytes("jpeg", jpg_quality=quality)
        images.append(base64.b64encode(img_bytes).decode("utf-8"))
    doc.close()
    return images
