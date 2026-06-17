#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""HTTP API server for core zhbs bid document extraction and format audit."""

from __future__ import annotations

import os
import shutil
import traceback
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any, Dict, Optional, Set

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse

from zhbs.audit import audit_bid_document
from zhbs.services.smart_extract import extract_bid_document, load_config
from zhbs.tasks import TaskNotFoundError, TaskStore, safe_filename
from zhbs.tasks.store import now_text

APP_NAME = "zhbs-api"
EXTRACT_SUFFIXES = {".pdf", ".docx"}
AUDIT_SUFFIXES = {".docx"}

app = FastAPI(
    title="zhbs 标书智能服务 API",
    description="上传 PDF/DOCX 招标文件执行解析，或上传 DOCX 投标文件执行格式审核。",
    version="1.0.0",
)

executor = ThreadPoolExecutor(max_workers=int(os.getenv("ZHBS_API_WORKERS", "2")))
store = TaskStore()


def _config_path() -> Path:
    return (
        Path(os.getenv("ZHBS_CONFIG", "/workspace/zhbs/config.yaml"))
        .expanduser()
        .resolve()
    )


def _ensure_dirs() -> None:
    store.ensure_dirs()


def _http_exception(exc: Exception) -> HTTPException:
    if isinstance(exc, TaskNotFoundError):
        return HTTPException(status_code=404, detail="任务不存在")
    if isinstance(exc, PermissionError):
        return HTTPException(status_code=403, detail=str(exc))
    if isinstance(exc, FileNotFoundError):
        return HTTPException(status_code=404, detail=str(exc))
    if isinstance(exc, ValueError):
        return HTTPException(status_code=400, detail=str(exc))
    return HTTPException(status_code=500, detail=str(exc))


def _assert_suffix(path: Path, allowed: Set[str], message: str) -> None:
    if path.suffix.lower() not in allowed:
        raise HTTPException(status_code=400, detail=message)


def _save_upload(upload: UploadFile, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("wb") as out:
        shutil.copyfileobj(upload.file, out)


def _run_extract(task_id: str) -> None:
    try:
        task = store.update(
            task_id,
            task_type="extract",
            status="running",
            started_at=now_text(),
            progress=0.05,
        )
        task_output_dir = store.output_for(task_id, task_type="extract")
        result = extract_bid_document(
            file_path=task["input_file"],
            config_path=task["config_path"],
            output_dir=str(task_output_dir),
            use_vl=task["options"]["use_vl"],
            template_file=task.get("template_file"),
        )
        files = result.get("文件", result.get("鏂囦欢", {}))
        store.update(
            task_id,
            task_type="extract",
            status="succeeded",
            finished_at=now_text(),
            progress=1.0,
            result=result.get("结果", result.get("缁撴灉", {})),
            files=files,
            downloads=store.public_files(task_id, files, task_type="extract"),
        )
    except Exception as exc:  # noqa: BLE001 - persist task failure for API clients
        try:
            store.update(
                task_id,
                task_type="extract",
                status="failed",
                finished_at=now_text(),
                error=str(exc),
                error_type=type(exc).__name__,
                traceback=traceback.format_exc(limit=8),
            )
        except Exception:
            pass


def _run_audit(audit_id: str) -> None:
    try:
        task = store.update(
            audit_id,
            task_type="audit",
            status="running",
            started_at=now_text(),
            progress=0.05,
        )
        task_output_dir = store.output_for(audit_id, task_type="audit")
        result = audit_bid_document(
            bid_file=task["input_file"],
            requirements_file=task.get("requirements_file"),
            standard_template_file=task.get("standard_template_file"),
            output_dir=str(task_output_dir),
            return_detail=task["options"]["return_detail"],
            generate_markdown=task["options"]["generate_markdown"],
            generate_docx_report=task["options"].get("generate_docx_report", False),
            enable_statement_audit=task["options"].get("enable_statement_audit", True),
        )
        files = result.get("files", {})
        report = result.get("report", {})
        store.update(
            audit_id,
            task_type="audit",
            status="succeeded",
            finished_at=now_text(),
            progress=1.0,
            result=report,
            files=files,
            downloads=store.public_files(audit_id, files, task_type="audit"),
        )
    except Exception as exc:  # noqa: BLE001 - persist task failure for API clients
        try:
            store.update(
                audit_id,
                task_type="audit",
                status="failed",
                finished_at=now_text(),
                error=str(exc),
                error_type=type(exc).__name__,
                traceback=traceback.format_exc(limit=8),
            )
        except Exception:
            pass


@app.on_event("startup")
def startup() -> None:
    _ensure_dirs()


@app.get("/health")
def health() -> Dict[str, Any]:
    config = _config_path()
    payload: Dict[str, Any] = {
        "ok": config.exists(),
        "service": APP_NAME,
        "config_path": str(config),
        "upload_dir": str(store.upload_dir),
        "output_dir": str(store.output_dir),
        "task_dir": str(store.task_dir),
        "audit_upload_dir": str(store.audit_upload_dir),
        "audit_output_dir": str(store.audit_output_dir),
        "audit_task_dir": str(store.audit_task_dir),
        "allowed_suffixes": sorted(EXTRACT_SUFFIXES),
        "audit_allowed_suffixes": sorted(AUDIT_SUFFIXES),
    }
    if config.exists():
        try:
            loaded = load_config(str(config))
            payload["llm_base_url"] = loaded.get("llm", {}).get("base_url")
            payload["configured_output_dir"] = loaded.get("paths", {}).get("output_dir")
        except (
            Exception
        ) as exc:  # noqa: BLE001 - health endpoint should report diagnostics
            payload["ok"] = False
            payload["config_error"] = str(exc)
    else:
        payload["config_error"] = "配置文件不存在"
    return payload


@app.post("/api/v1/extract")
def create_extract_task(
    file: UploadFile = File(...),
    template_file: Optional[UploadFile] = File(None),
    use_vl: bool = Form(False),
) -> Dict[str, Any]:
    """Upload a tender document and start an async extraction task."""
    _ensure_dirs()
    task_id = store.new_id()
    filename = safe_filename(file.filename or f"{task_id}.pdf")
    upload_path = store.upload_path(task_id, filename, task_type="extract")
    _assert_suffix(upload_path, EXTRACT_SUFFIXES, "仅支持 .pdf 和 .docx 文件")
    _save_upload(file, upload_path)

    template_path = None
    if template_file is not None and template_file.filename:
        template_name = safe_filename(template_file.filename)
        template_path_obj = store.upload_path(
            task_id, f"template_{template_name}", task_type="extract"
        )
        _assert_suffix(template_path_obj, {".xlsx"}, "解析模板仅支持 .xlsx 文件")
        _save_upload(template_file, template_path_obj)
        template_path = str(template_path_obj)

    task = {
        "task_id": task_id,
        "task_type": "extract",
        "version": 2,
        "status": "queued",
        "progress": 0.0,
        "created_at": now_text(),
        "input_file": str(upload_path),
        "template_file": template_path,
        "original_filename": filename,
        "config_path": str(_config_path()),
        "options": {
            "use_vl": use_vl,
        },
        "status_url": f"/api/v1/tasks/{task_id}",
        "result_url": f"/api/v1/tasks/{task_id}/result",
    }
    store.write(task, task_type="extract")
    executor.submit(_run_extract, task_id)
    return task


@app.get("/api/v1/tasks/{task_id}")
def get_task(task_id: str) -> Dict[str, Any]:
    try:
        task = store.read(task_id, task_type="extract")
    except Exception as exc:
        raise _http_exception(exc) from exc
    return {k: v for k, v in task.items() if k not in {"result", "traceback"}}


@app.get("/api/v1/tasks/{task_id}/result")
def get_task_result(task_id: str) -> Dict[str, Any]:
    try:
        task = store.read(task_id, task_type="extract")
    except Exception as exc:
        raise _http_exception(exc) from exc
    if task["status"] != "succeeded":
        raise HTTPException(
            status_code=409, detail=f"任务尚未成功完成，当前状态: {task['status']}"
        )
    return {
        "task_id": task_id,
        "status": task["status"],
        "result": task.get("result", {}),
        "files": task.get("files", {}),
        "downloads": task.get("downloads", []),
    }


@app.get("/api/v1/tasks/{task_id}/files")
def list_task_files(task_id: str) -> Dict[str, Any]:
    try:
        task = store.read(task_id, task_type="extract")
    except Exception as exc:
        raise _http_exception(exc) from exc
    return {"task_id": task_id, "files": task.get("downloads", [])}


@app.get("/api/v1/tasks/{task_id}/files/{filename}")
def download_task_file(task_id: str, filename: str) -> FileResponse:
    try:
        task = store.read(task_id, task_type="extract")
        if task.get("status") != "succeeded":
            raise HTTPException(
                status_code=409,
                detail=f"任务尚未成功完成，当前状态: {task.get('status')}",
            )
        path = store.find_file(task, filename, task_type="extract")
        return FileResponse(path=str(path), filename=path.name)
    except HTTPException:
        raise
    except Exception as exc:
        raise _http_exception(exc) from exc


@app.post("/api/v1/audit")
def create_audit_task(
    file: UploadFile = File(...),
    requirements_file: Optional[UploadFile] = File(None),
    standard_template_file: Optional[UploadFile] = File(None),
    return_detail: bool = Form(True),
    generate_markdown: bool = Form(True),
    generate_docx_report: bool = Form(False),
    enable_statement_audit: bool = Form(True),
) -> Dict[str, Any]:
    """Upload a bid DOCX and start an async format audit task."""
    _ensure_dirs()
    audit_id = store.new_id()
    filename = safe_filename(file.filename or f"{audit_id}.docx")
    upload_path = store.upload_path(audit_id, filename, task_type="audit")
    _assert_suffix(upload_path, AUDIT_SUFFIXES, "审核投标文件仅支持 .docx")
    _save_upload(file, upload_path)

    requirements_path = None
    if requirements_file is not None and requirements_file.filename:
        req_name = safe_filename(requirements_file.filename)
        req_path_obj = store.upload_path(
            audit_id, f"requirements_{req_name}", task_type="audit"
        )
        _save_upload(requirements_file, req_path_obj)
        requirements_path = str(req_path_obj)

    standard_template_path = None
    if standard_template_file is not None and standard_template_file.filename:
        template_name = safe_filename(standard_template_file.filename)
        template_path_obj = store.upload_path(
            audit_id, f"standard_template_{template_name}", task_type="audit"
        )
        _assert_suffix(template_path_obj, {".xlsx"}, "标准审核模板仅支持 .xlsx")
        _save_upload(standard_template_file, template_path_obj)
        standard_template_path = str(template_path_obj)

    options = {
        "return_detail": return_detail,
        "generate_markdown": generate_markdown,
        "generate_docx_report": generate_docx_report,
        "enable_statement_audit": enable_statement_audit,
    }
    task = {
        "task_id": audit_id,
        "audit_id": audit_id,
        "task_type": "audit",
        "version": 2,
        "status": "queued",
        "progress": 0.0,
        "created_at": now_text(),
        "input_file": str(upload_path),
        "requirements_file": requirements_path,
        "standard_template_file": standard_template_path,
        "original_filename": filename,
        "options": options,
        "status_url": f"/api/v1/audits/{audit_id}",
        "result_url": f"/api/v1/audits/{audit_id}/result",
    }
    store.write(task, task_type="audit")
    executor.submit(_run_audit, audit_id)
    return {k: v for k, v in task.items() if k != "task_id"}


@app.get("/api/v1/audits/{audit_id}")
def get_audit_task(audit_id: str) -> Dict[str, Any]:
    try:
        task = store.read(audit_id, task_type="audit")
    except Exception as exc:
        raise _http_exception(exc) from exc
    public = {
        k: v for k, v in task.items() if k not in {"result", "traceback", "task_id"}
    }
    public["audit_id"] = audit_id
    return public


@app.get("/api/v1/audits/{audit_id}/result")
def get_audit_result(audit_id: str) -> Dict[str, Any]:
    try:
        task = store.read(audit_id, task_type="audit")
    except Exception as exc:
        raise _http_exception(exc) from exc
    if task["status"] != "succeeded":
        raise HTTPException(
            status_code=409, detail=f"审核任务尚未成功完成，当前状态: {task['status']}"
        )
    result = task.get("result", {})
    return {
        "audit_id": audit_id,
        "status": task["status"],
        "passed": result.get("passed", False),
        "summary": result.get("summary", {}),
        "sections": result.get("sections", []),
        "findings": result.get("findings", []),
        "issues": result.get("issues", []),
        "notes": result.get("notes", []),
        "files": task.get("files", {}),
        "downloads": task.get("downloads", []),
    }


@app.get("/api/v1/audits/{audit_id}/files")
def list_audit_files(audit_id: str) -> Dict[str, Any]:
    try:
        task = store.read(audit_id, task_type="audit")
    except Exception as exc:
        raise _http_exception(exc) from exc
    return {"audit_id": audit_id, "files": task.get("downloads", [])}


@app.get("/api/v1/audits/{audit_id}/files/{filename}")
def download_audit_file(audit_id: str, filename: str) -> FileResponse:
    try:
        task = store.read(audit_id, task_type="audit")
        if task.get("status") != "succeeded":
            raise HTTPException(
                status_code=409,
                detail=f"审核任务尚未成功完成，当前状态: {task.get('status')}",
            )
        path = store.find_file(task, filename, task_type="audit")
        return FileResponse(path=str(path), filename=path.name)
    except HTTPException:
        raise
    except Exception as exc:
        raise _http_exception(exc) from exc


def main() -> None:
    import uvicorn

    host = os.getenv("ZHBS_API_HOST", "0.0.0.0")
    port = int(os.getenv("ZHBS_API_PORT", "8000"))
    uvicorn.run("zhbs.api_server:app", host=host, port=port, reload=False)


if __name__ == "__main__":
    main()
