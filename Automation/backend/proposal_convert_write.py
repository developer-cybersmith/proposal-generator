"""
Fill a copy of OUR blank scoping sheet from a Conversion, then prove it by reading it back with the existing reader
(docs/EXCEL_CONVERTER_PLAN.md, guardrail G19: what we write must be exactly what proposal_excel.py reads).

Only values a person has accepted are written: exact and confirm values, plus any value the person typed
(`quantity_overrides`). A needs_value cell stays blank. Client text is always stored as TEXT, so a cell such as
"=HYPERLINK(...)" can never become a formula in our sheet.
"""
from __future__ import annotations

import datetime as dt
import re
from pathlib import Path
from typing import Any

import openpyxl

import proposal_excel
from proposal_convert import Conversion

_ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def accepted_quantities(conv: Conversion, overrides: dict[str, int] | None = None) -> dict[str, int]:
    """target -> number that will be written: proposed (exact/confirm) values, then the person's own entries."""
    values = {t: q["value"] for t, q in conv.quantities.items()
              if q["status"] in ("exact", "confirm") and q.get("value") is not None}
    for target, number in (overrides or {}).items():
        if isinstance(number, bool) or not isinstance(number, int) or number < 0:
            raise ValueError(f"{target}: a quantity must be a whole number of 0 or more")
        values[target] = number
    return values


def _set_text(cell, text: str) -> None:
    cell.value = text
    cell.data_type = "s"                      # never let client text be read as a formula


def write_converted(conv: Conversion, template_path: str | Path, out_path: str | Path, *,
                    quantity_overrides: dict[str, int] | None = None,
                    client_overrides: dict[str, str] | None = None,
                    in_scope_overrides: set[str] | None = None) -> Path:
    cfg = proposal_excel.load_map()
    wb = openpyxl.load_workbook(template_path)
    cover, matrix = wb[cfg["sheets"]["cover"]], wb[cfg["sheets"]["matrix"]]

    client = dict(conv.client)
    client.update({k: v for k, v in (client_overrides or {}).items() if v})
    for name, coord in cfg["client_cells"].items():
        text = client.get(name)
        if not text:
            continue
        if name in cfg["date_fields"] and _ISO_DATE.match(text):
            cover[coord].value = dt.date.fromisoformat(text)
        else:
            _set_text(cover[coord], text)

    keys = set(conv.in_scope) | (in_scope_overrides or set())
    for t in cfg["types"] + cfg["types_without_matrix_rows"]:
        if t["key"] in keys:
            _set_text(cover[t["cover_cell"]], "Yes")

    for target, number in accepted_quantities(conv, quantity_overrides).items():
        matrix[target].value = number

    out = Path(out_path)
    wb.save(out)
    return out


def expected_totals(conv: Conversion, overrides: dict[str, int] | None = None,
                    in_scope_extra: set[str] | None = None) -> dict[str, dict[str, Any]]:
    """What the existing reader must report for the written sheet."""
    cfg = proposal_excel.load_map()
    values = accepted_quantities(conv, overrides)
    keys = set(conv.in_scope) | (in_scope_extra or set())
    totals: dict[str, dict[str, Any]] = {}
    for t in cfg["types"]:
        if t["key"] in keys:
            nums = [n for n in (values.get(f"D{r}", 0) for r in t["rows"]) if n > 0]
            totals[t["key"]] = {"count": len(nums), "quantity": sum(nums)}
    for t in cfg["types_without_matrix_rows"]:
        if t["key"] in keys:
            totals[t["key"]] = {"count": t["default_count"], "quantity": t["default_quantity"]}
    return totals


def round_trip(conv: Conversion, written: str | Path, *, quantity_overrides: dict[str, int] | None = None,
               client_overrides: dict[str, str] | None = None,
               in_scope_overrides: set[str] | None = None) -> list[str]:
    """Read the written sheet with the existing reader and list every difference (empty list = identical)."""
    parsed = proposal_excel.parse_scoping_workbook(written)
    diffs = [f"reader error: {e}" for e in parsed.errors]
    if parsed.errors:
        return diffs
    got = {e.type_key: {"count": e.count, "quantity": e.quantity} for e in parsed.included}
    want = expected_totals(conv, quantity_overrides, in_scope_overrides)
    if got != want:
        diffs.append(f"annexure totals: written sheet reads {got}, expected {want}")
    client = dict(conv.client)
    client.update({k: v for k, v in (client_overrides or {}).items() if v})
    for name, text in client.items():
        if name == "engagement_reference_no":
            if parsed.reference_no != text:
                diffs.append(f"reference number: {parsed.reference_no!r} != {text!r}")
        elif parsed.client.get(name) != text:
            diffs.append(f"client {name}: {parsed.client.get(name)!r} != {text!r}")
    return diffs
