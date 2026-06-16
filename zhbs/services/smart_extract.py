#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""A compact service interface for bid document smart extraction."""

from typing import Any, Dict, Optional

import yaml

from zhbs.services.extract_usecase import ExtractBidDocumentUseCase


def load_config(config_path: str = "config.yaml") -> dict:
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def extract_bid_document(
    file_path: str,
    config_path: str = "config.yaml",
    output_dir: Optional[str] = None,
    use_vl: bool = False,
    template_file: Optional[str] = None,
) -> Dict[str, Any]:
    """Run the current smart extraction as one service interface.

    Output files:
    - JSON full result
    - XLSX workbook with 基础信息表 and 评分标准表
    """
    config = load_config(config_path)
    return ExtractBidDocumentUseCase(config).run(
        file_path=file_path,
        output_dir=output_dir,
        use_vl=use_vl,
        template_file=template_file,
    )
