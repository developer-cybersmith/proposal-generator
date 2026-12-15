"""Editable converter settings (convert_map.json) and the label-hint check that catches a swapped row label."""
from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path
from typing import Any

MAP_FILE = Path(__file__).resolve().parent / "convert_map.json"


@lru_cache(maxsize=1)
def load_settings() -> dict[str, Any]:
    with open(MAP_FILE, encoding="utf-8-sig") as fh:
        return json.load(fh)


@lru_cache(maxsize=1)
def _compiled_hints() -> dict[str, list[re.Pattern]]:
    hints = load_settings()["row_hints"]
    return {row: [re.compile(p, re.I) for p in pats] for row, pats in hints.items() if not row.startswith("_")}


def rows_named_by(label: str | None) -> set[str]:
    """Our rows (D9, D10 ...) whose hint words appear in a client's label."""
    if not label:
        return set()
    return {row for row, pats in _compiled_hints().items() if any(p.search(label) for p in pats)}


def label_contradicts(label: str | None, target: str) -> bool:
    """True if the label clearly names another of our rows and not the row it was placed in."""
    named = rows_named_by(label)
    return bool(named) and target not in named
