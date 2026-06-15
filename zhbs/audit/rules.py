#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Audit rule profile loading."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional

import yaml


DEFAULT_RULE_PROFILE = Path(__file__).resolve().parents[2] / "config" / "audit_rules" / "default.yaml"


def load_rule_profile(path: Optional[str] = None) -> Dict[str, Any]:
    profile = Path(path).expanduser().resolve() if path else DEFAULT_RULE_PROFILE
    if not profile.exists():
        return {
            "profile_path": str(profile),
            "format": {},
            "content": {},
            "notes": ["未找到规则配置，使用内置格式审核规则。"],
        }
    with profile.open("r", encoding="utf-8") as f:
        data = yaml.safe_load(f) or {}
    data["profile_path"] = str(profile)
    return data
