#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Audit domain models."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List


@dataclass
class AuditFinding:
    check_id: str
    category: str
    severity: str
    location: Dict[str, Any]
    expected: str = ""
    actual: str = ""
    suggestion: str = ""
    confidence: float = 1.0
    message: str = ""

    def to_issue(self) -> Dict[str, Any]:
        location_text = self.location.get("block_id") or self.location.get("page_or_section") or ""
        return {
            "severity": self.severity,
            "code": self.check_id,
            "location": str(location_text),
            "message": self.message or self.suggestion,
            "expected": self.expected,
            "actual": self.actual,
            "heading": self.location.get("heading", ""),
            "category": self.category,
            "suggestion": self.suggestion,
            "confidence": self.confidence,
            "evidence": self.location,
        }

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class AuditReport:
    docx_path: str
    passed: bool
    summary: Dict[str, Any]
    sections: List[Dict[str, Any]] = field(default_factory=list)
    findings: List[AuditFinding] = field(default_factory=list)
    issues: List[Dict[str, Any]] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)
    downloads: List[Dict[str, Any]] = field(default_factory=list)

    def to_dict(self, *, return_detail: bool = True) -> Dict[str, Any]:
        data = {
            "docx_path": self.docx_path,
            "passed": self.passed,
            "summary": self.summary,
            "sections": self.sections,
            "notes": self.notes,
            "downloads": self.downloads,
        }
        if return_detail:
            data["findings"] = [finding.to_dict() for finding in self.findings]
            data["issues"] = self.issues or [finding.to_issue() for finding in self.findings]
        else:
            data["findings"] = []
            data["issues"] = []
        return data
