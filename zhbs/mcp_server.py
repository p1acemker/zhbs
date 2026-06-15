#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""MCP server for core zhbs bid document extraction and format audit.

The extraction implementation stays in ``zhbs.services.smart_extract``.
This module only exposes it as MCP tools and adds light deployment guards.
"""

from __future__ import annotations

import os
import traceback
from pathlib import Path
from typing import Any, Dict, List, Optional

from mcp.server.fastmcp import FastMCP

from zhbs.audit import audit_bid_document
from zhbs.services.smart_extract import extract_bid_document, load_config


def _create_mcp() -> FastMCP:
    kwargs: Dict[str, Any] = {}
    host = os.getenv("ZHBS_MCP_HOST")
    port = os.getenv("ZHBS_MCP_PORT")
    if host:
        kwargs["host"] = host
    if port:
        kwargs["port"] = int(port)

    try:
        return FastMCP("zhbs-bid-extraction", **kwargs)
    except TypeError:
        # Older SDK builds may not accept host/port in the constructor.
        return FastMCP("zhbs-bid-extraction")


mcp = _create_mcp()


def _split_allowed_roots(value: Optional[str]) -> List[Path]:
    if not value:
        return [Path.cwd().resolve()]
    roots = []
    for raw in value.split(os.pathsep):
        raw = raw.strip()
        if raw:
            roots.append(Path(raw).expanduser().resolve())
    return roots or [Path.cwd().resolve()]


def _resolve_under_allowed_roots(path: str, allowed_roots: List[Path], *, must_exist: bool) -> Path:
    candidate = Path(path).expanduser()
    if not candidate.is_absolute():
        candidate = Path.cwd() / candidate
    resolved = candidate.resolve()

    if must_exist and not resolved.exists():
        raise FileNotFoundError(f"文件不存在: {resolved}")

    for root in allowed_roots:
        if resolved == root or root in resolved.parents:
            return resolved

    roots_text = "; ".join(str(root) for root in allowed_roots)
    raise PermissionError(f"路径不在允许目录内: {resolved}; 允许目录: {roots_text}")


def _default_config_path(config_path: Optional[str]) -> Path:
    return Path(config_path or os.getenv("ZHBS_CONFIG", "config.yaml")).expanduser().resolve()


@mcp.tool()
def zhbs_health(config_path: Optional[str] = None) -> Dict[str, Any]:
    """检查 zhbs MCP 服务、配置文件和允许目录是否可用。"""
    allowed_roots = _split_allowed_roots(os.getenv("ZHBS_ALLOWED_ROOTS"))
    config = _default_config_path(config_path)
    payload: Dict[str, Any] = {
        "ok": True,
        "service": "zhbs-bid-extraction",
        "cwd": str(Path.cwd()),
        "config_path": str(config),
        "config_exists": config.exists(),
        "allowed_roots": [str(root) for root in allowed_roots],
    }
    if config.exists():
        try:
            loaded = load_config(str(config))
            payload["llm_base_url"] = loaded.get("llm", {}).get("base_url")
            payload["output_dir"] = loaded.get("paths", {}).get("output_dir")
        except Exception as exc:  # noqa: BLE001 - return diagnostics to the MCP caller
            payload["ok"] = False
            payload["config_error"] = str(exc)
    else:
        payload["ok"] = False
        payload["config_error"] = "配置文件不存在"
    return payload


@mcp.tool()
def zhbs_extract_bid_document(
    file_path: str,
    config_path: Optional[str] = None,
    output_dir: Optional[str] = None,
    use_vl: bool = False,
) -> Dict[str, Any]:
    """提取 PDF/DOCX 招标文件的基础信息、评分标准并生成结果文件。

    Args:
        file_path: 服务器上的 PDF 或 DOCX 文件路径。建议位于上传目录。
        config_path: zhbs 配置文件路径；默认读取 ZHBS_CONFIG 或 config.yaml。
        output_dir: 输出目录；默认读取 config.yaml 中 paths.output_dir。
        use_vl: PDF 是否使用视觉模型提取基础信息。
    """
    allowed_roots = _split_allowed_roots(os.getenv("ZHBS_ALLOWED_ROOTS"))
    try:
        source = _resolve_under_allowed_roots(file_path, allowed_roots, must_exist=True)
        config = _resolve_under_allowed_roots(str(_default_config_path(config_path)), allowed_roots, must_exist=True)

        target_dir = None
        if output_dir:
            target_dir = _resolve_under_allowed_roots(output_dir, allowed_roots, must_exist=False)
            target_dir.mkdir(parents=True, exist_ok=True)

        result = extract_bid_document(
            file_path=str(source),
            config_path=str(config),
            output_dir=str(target_dir) if target_dir else None,
            use_vl=use_vl,
        )
        return {
            "ok": True,
            "input_file": str(source),
            "files": result.get("文件", {}),
            "result": result.get("结果", {}),
        }
    except Exception as exc:  # noqa: BLE001 - tool responses should stay structured
        return {
            "ok": False,
            "error": str(exc),
            "error_type": type(exc).__name__,
            "traceback": traceback.format_exc(limit=5),
        }


@mcp.tool()
def zhbs_audit_bid_document(
    bid_file_path: str,
    requirements_file_path: Optional[str] = None,
    output_dir: Optional[str] = None,
) -> Dict[str, Any]:
    """审核投标 DOCX 文件格式，输出 JSON/Markdown 问题报告。

    Args:
        bid_file_path: 服务器上的投标 DOCX 文件路径。
        requirements_file_path: 可选格式规则文件路径。
        output_dir: 输出目录；默认写入配置 output_dir/audit。
    """
    allowed_roots = _split_allowed_roots(os.getenv("ZHBS_ALLOWED_ROOTS"))
    try:
        bid_file = _resolve_under_allowed_roots(bid_file_path, allowed_roots, must_exist=True)
        if bid_file.suffix.lower() != ".docx":
            raise ValueError("审核投标文件仅支持 .docx")

        requirements_file = None
        if requirements_file_path:
            requirements_file = _resolve_under_allowed_roots(requirements_file_path, allowed_roots, must_exist=True)

        target_dir = None
        if output_dir:
            target_dir = _resolve_under_allowed_roots(output_dir, allowed_roots, must_exist=False)
        else:
            config = _default_config_path(None)
            loaded = load_config(str(config)) if config.exists() else {"paths": {"output_dir": "data/output"}}
            target_dir = Path(loaded.get("paths", {}).get("output_dir", "data/output")) / "audit"
            if not target_dir.is_absolute():
                target_dir = Path.cwd() / target_dir
            target_dir = _resolve_under_allowed_roots(str(target_dir), allowed_roots, must_exist=False)
        target_dir.mkdir(parents=True, exist_ok=True)

        result = audit_bid_document(
            bid_file=str(bid_file),
            requirements_file=str(requirements_file) if requirements_file else None,
            output_dir=str(target_dir),
        )
        return {
            "ok": True,
            "input_file": str(bid_file),
            "files": result.get("files", {}),
            "result": result.get("report", {}),
        }
    except Exception as exc:  # noqa: BLE001 - tool responses should stay structured
        return {
            "ok": False,
            "error": str(exc),
            "error_type": type(exc).__name__,
            "traceback": traceback.format_exc(limit=5),
        }


def main() -> None:
    # stdio is useful for local clients; streamable-http is the default for server deployment.
    transport = os.getenv("ZHBS_MCP_TRANSPORT", "streamable-http")
    if transport in {"http", "streamable_http"}:
        transport = "streamable-http"
    mcp.run(transport=transport)


if __name__ == "__main__":
    main()
