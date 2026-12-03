"""Runtime feature profile for source, full, and signing-only distributions."""
from __future__ import annotations

import json
import sys
from pathlib import Path


def _root() -> Path:
    return Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent


def _load() -> dict:
    profile = _root() / "package-profile.json"
    if not profile.is_file():
        return {"profile": "development", "features": ["document_suite", "outlook"]}
    try:
        data = json.loads(profile.read_text(encoding="utf-8"))
    except (OSError, ValueError, TypeError):
        return {"profile": "safe", "features": []}
    return data if isinstance(data, dict) else {"profile": "safe", "features": []}


PROFILE = _load()
FEATURES = frozenset(str(value) for value in PROFILE.get("features", ()))


def has_feature(name: str) -> bool:
    return name in FEATURES
