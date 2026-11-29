"""Next steps for error codes, from the catalog shared with the Node service."""
from __future__ import annotations

import json
from pathlib import Path

_HERE = Path(__file__).resolve().parent
# Installed copies sit next to this file; a source checkout keeps the catalog in src/.
_PATHS = (_HERE / "error-hints.json", _HERE.parent / "src" / "error-hints.json")
_catalog = None


def _load():
    global _catalog
    if _catalog is None:
        path = next((candidate for candidate in _PATHS if candidate.is_file()), None)
        if path is None:
            raise FileNotFoundError("error-hints.json is missing; reinstall Outlook CLI")
        _catalog = json.loads(path.read_text(encoding="utf-8"))
    return _catalog


def next_step(code):
    catalog = _load()
    return catalog["codes"].get(code, catalog["default"])


def with_next_steps(result):
    """Add one next step per distinct per-item error code."""
    errors = result.get("errors") if isinstance(result, dict) else None
    if not isinstance(errors, list):
        return result
    codes = list(dict.fromkeys(item["code"] for item in errors if isinstance(item, dict) and isinstance(item.get("code"), str)))
    if not codes:
        return result
    return {**result, "next_steps": {code: next_step(code) for code in codes}}
