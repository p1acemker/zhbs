#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Small JSON-backed task repository used by the v1 API."""

from __future__ import annotations

import json
import os
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional


class TaskNotFoundError(FileNotFoundError):
    """Raised when a task JSON file does not exist."""


def now_text() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def safe_filename(filename: str) -> str:
    name = Path(filename or "upload").name
    name = name.replace("\\", "_").replace("/", "_").strip()
    return name or "upload"


def assert_child(path: Path, root: Path) -> Path:
    resolved = path.expanduser().resolve()
    root = root.expanduser().resolve()
    if resolved != root and root not in resolved.parents:
        raise PermissionError(f"路径不在允许目录内: {resolved}")
    return resolved


class TaskStore:
    """JSON-backed task and output directory manager."""

    def __init__(
        self,
        *,
        base_dir: Optional[Path] = None,
        upload_dir: Optional[Path] = None,
        output_dir: Optional[Path] = None,
        task_dir: Optional[Path] = None,
        audit_upload_dir: Optional[Path] = None,
        audit_output_dir: Optional[Path] = None,
        audit_task_dir: Optional[Path] = None,
    ):
        base = Path(base_dir or os.getenv("ZHBS_DATA_DIR", "/workspace/data/zhbs")).expanduser().resolve()
        self.base_dir = base
        self.upload_dir = Path(upload_dir or os.getenv("ZHBS_UPLOAD_DIR", str(base / "uploads"))).expanduser().resolve()
        self.output_dir = Path(output_dir or os.getenv("ZHBS_OUTPUT_DIR", str(base / "output"))).expanduser().resolve()
        self.task_dir = Path(task_dir or os.getenv("ZHBS_TASK_DIR", str(base / "tasks"))).expanduser().resolve()
        self.audit_upload_dir = Path(
            audit_upload_dir or os.getenv("ZHBS_AUDIT_UPLOAD_DIR", str(base / "audit-uploads"))
        ).expanduser().resolve()
        self.audit_output_dir = Path(
            audit_output_dir or os.getenv("ZHBS_AUDIT_OUTPUT_DIR", str(base / "audit-output"))
        ).expanduser().resolve()
        self.audit_task_dir = Path(
            audit_task_dir or os.getenv("ZHBS_AUDIT_TASK_DIR", str(base / "audit-tasks"))
        ).expanduser().resolve()

    def ensure_dirs(self) -> None:
        for path in (
            self.upload_dir,
            self.output_dir,
            self.task_dir,
            self.audit_upload_dir,
            self.audit_output_dir,
            self.audit_task_dir,
        ):
            path.mkdir(parents=True, exist_ok=True)

    def new_id(self) -> str:
        return uuid.uuid4().hex

    def task_file(self, task_id: str, *, task_type: str = "extract") -> Path:
        root = self.audit_task_dir if task_type == "audit" else self.task_dir
        return assert_child(root / f"{task_id}.json", root)

    def read(self, task_id: str, *, task_type: str = "extract") -> Dict[str, Any]:
        path = self.task_file(task_id, task_type=task_type)
        if not path.exists():
            raise TaskNotFoundError(f"任务不存在: {task_id}")
        return json.loads(path.read_text(encoding="utf-8"))

    def write(self, task: Dict[str, Any], *, task_type: Optional[str] = None) -> None:
        real_type = task_type or task.get("task_type", "extract")
        path = self.task_file(task["task_id"], task_type=real_type)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(task, ensure_ascii=False, indent=2), encoding="utf-8")

    def update(self, task_id: str, *, task_type: str = "extract", **fields: Any) -> Dict[str, Any]:
        task = self.read(task_id, task_type=task_type)
        task.update(fields)
        self.write(task, task_type=task_type)
        return task

    def output_for(self, task_id: str, *, task_type: str = "extract") -> Path:
        root = self.audit_output_dir if task_type == "audit" else self.output_dir
        path = assert_child(root / task_id, root)
        path.mkdir(parents=True, exist_ok=True)
        return path

    def upload_path(self, task_id: str, filename: str, *, task_type: str = "extract") -> Path:
        root = self.audit_upload_dir if task_type == "audit" else self.upload_dir
        return assert_child(root / f"{task_id}_{safe_filename(filename)}", root)

    def public_files(self, task_id: str, files: Dict[str, Any], *, task_type: str = "extract") -> List[Dict[str, Any]]:
        prefix = "audits" if task_type == "audit" else "tasks"
        items = []
        for label, value in (files or {}).items():
            if not value:
                continue
            path = Path(str(value))
            items.append(
                {
                    "label": label,
                    "filename": path.name,
                    "path": str(path),
                    "download_url": f"/api/v1/{prefix}/{task_id}/files/{path.name}",
                }
            )
        return items

    def find_file(self, task: Dict[str, Any], filename: str, *, task_type: str = "extract") -> Path:
        root = self.audit_output_dir if task_type == "audit" else self.output_dir
        safe_name = safe_filename(filename)
        for value in (task.get("files") or {}).values():
            if not value:
                continue
            path = Path(str(value)).resolve()
            if path.name == safe_name:
                assert_child(path, root)
                if not path.exists():
                    raise FileNotFoundError("结果文件不存在")
                return path
        raise FileNotFoundError("文件不属于该任务")
