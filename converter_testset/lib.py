"""
Shared helpers for the converter test corpus (docs/EXCEL_CONVERTER_PLAN.md, stage 1).

Everything here is deterministic and offline: no AI is ever called. A "case" is
    one client workbook  +  the exact result a correct converter must produce  +  the answer a
    perfect AI would give (the "scripted answer").
The targets (which cells of OUR sheet exist) are read from annexure_map.json, never retyped.
"""
from __future__ import annotations

import json
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
MAP = json.loads((ROOT / "Automation" / "backend" / "annexure_map.json").read_text(encoding="utf-8-sig"))
TEMPLATE = ROOT / "css_scoping_testset" / "template.xlsx"

COVER, MATRIX = MAP["sheets"]["cover"], MAP["sheets"]["matrix"]
CLIENT_FIELDS = list(MAP["client_cells"])
TYPE_KEYS = [t["key"] for t in MAP["types"]] + [t["key"] for t in MAP["types_without_matrix_rows"]]
MATRIX_ROWS = sorted({r for t in MAP["types"] for r in t["rows"]})
TARGETS = [f"D{r}" for r in MATRIX_ROWS]

OPS = ["read_cell", "sum_cells", "count_rows", "count_unique", "count_where"]
CONFIDENCE = ["certain", "likely", "unsure"]
AMBIGUOUS_KINDS = ["coarse_category", "multiple_numbers", "cidr", "unclear_label", "other"]
MATCH_MODES = ["equals", "contains", "starts_with"]

# Types that share matrix rows with another type. They are never switched on by inference.
OVERLAPPING_TYPES = {"config_hardening", "api_security"}


def _row_labels() -> dict[str, str]:
    ws = openpyxl.load_workbook(TEMPLATE)[MATRIX]
    return {f"D{r}": str(ws[f"C{r}"].value or "").strip() for r in MATRIX_ROWS}


ROW_LABEL = _row_labels()


# --------------------------------------------------------------------------- the AI answer schema
# The schema is owned by the production code; the corpus only uses it.
import sys as _sys  # noqa: E402
_sys.path.insert(0, str(ROOT / "Automation" / "backend"))
from proposal_convert_schema import build_schema  # noqa: E402,F401


# --------------------------------------------------------------------------- scripted-answer builders
def ref(sheet: str, cell: str) -> dict[str, str]:
    return {"sheet": sheet, "cell": cell}


def rng(sheet: str, rg: str) -> dict[str, str]:
    return {"sheet": sheet, "range": rg}


def _where(sheet: str, rg: str, equals: str, match: str) -> dict[str, str]:
    return {"sheet": sheet, "range": rg, "equals": equals, "match": match}


def qty(target: str, op: str, *, refs=(), range_=None, where=None, expected=None,
        conf: str = "certain", note: str = "") -> dict[str, Any]:
    return {"target": target, "op": op, "refs": list(refs), "range": range_, "where": where, "label_ref": None,
            "expected_value": expected, "confidence": conf, "note": note}


def add_labels(ai: dict[str, Any], wb) -> None:
    """Give each single-cell quantity the label cell a careful AI would name: the text next to the number
    (left, else above), preferring a neighbour that names one of our rows. Done after the workbook is built."""
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    from proposal_convert_settings import rows_named_by
    for q in ai["quantities"]:
        if q["op"] not in ("read_cell", "sum_cells") or not q["refs"]:
            continue
        sheet, cell = q["refs"][0]["sheet"], q["refs"][0]["cell"]
        ws = wb[sheet]
        letters, row = coordinate_from_string(cell)
        col = column_index_from_string(letters)
        neighbours = ([ws.cell(row=row, column=col - 1)] if col > 1 else []) + \
                     ([ws.cell(row=row - 1, column=col)] if row > 1 else [])
        texts = [c for c in neighbours if isinstance(c.value, str) and c.value.strip()]
        pick = next((c for c in texts if rows_named_by(c.value)), texts[0] if texts else None)
        q["label_ref"] = {"sheet": sheet, "cell": pick.coordinate} if pick else None


def rd(target, sheet, cell, expected, conf="certain", note=""):
    """read_cell: copy one cell."""
    return qty(target, "read_cell", refs=[ref(sheet, cell)], expected=expected, conf=conf, note=note)


def sm(target, sheet, cells, expected, conf="certain", note=""):
    """sum_cells over a list of cells."""
    return qty(target, "sum_cells", refs=[ref(sheet, c) for c in cells], expected=expected, conf=conf, note=note)


def cnt(target, sheet, rg, expected, conf="certain", note=""):
    """count_rows: non-blank cells in a one-column range."""
    return qty(target, "count_rows", range_=rng(sheet, rg), expected=expected, conf=conf, note=note)


def cw(target, sheet, rg, where_rg, equals, expected, match="equals", conf="certain", note=""):
    """count_where: rows of `rg` whose `where_rg` cell matches `equals`."""
    return qty(target, "count_where", range_=rng(sheet, rg), where=_where(sheet, where_rg, equals, match),
               expected=expected, conf=conf, note=note)


def cl(field_name: str, sheet: str, cell: str, conf: str = "certain") -> dict[str, Any]:
    return {"field": field_name, "ref": ref(sheet, cell), "confidence": conf}


def sc(type_key: str, basis: str, evidence=(), conf: str = "certain") -> dict[str, Any]:
    return {"type": type_key, "basis": basis, "evidence": [ref(*e) for e in evidence], "confidence": conf}


def amb(kind: str, refs, candidates, reason: str) -> dict[str, Any]:
    return {"kind": kind, "refs": [ref(*r) for r in refs], "candidate_targets": list(candidates), "reason": reason}


def xchk(targets, op, *, refs=(), range_=None, where=None) -> dict[str, Any]:
    return {"targets": list(targets), "op": op, "refs": [ref(*r) for r in refs], "range": range_, "where": where}


def part(sheet: str, rg: str, groups: dict[str, list[str]], excluded=(), likely=(), note: str = "") -> dict[str, Any]:
    """partition: assign the distinct values of one column to our rows; code counts the rows per group.
    `likely` = targets whose grouping the AI is not 100% sure of (everything else is 'certain')."""
    return {"range": rng(sheet, rg),
            "groups": [{"target": t, "values": list(v), "confidence": "likely" if t in likely else "certain"}
                       for t, v in groups.items()],
            "excluded_values": list(excluded), "note": note}


def answer(*, used, quantities=(), client=(), in_scope=(), ignored=(), ambiguous=(), cross=(), partitions=(),
           is_data: bool = True, reason: str | None = None) -> dict[str, Any]:
    return {"schema_version": 1, "is_scoping_data": is_data, "cannot_map_reason": reason,
            "sheets_used": list(used),
            "sheets_ignored": [{"sheet": s, "reason": r} for s, r in ignored],
            "client": list(client), "in_scope": list(in_scope), "quantities": list(quantities),
            "partitions": list(partitions), "ambiguous": list(ambiguous), "cross_checks": list(cross)}


# --------------------------------------------------------------------------- expected-result builders
def exact(value, codes=(), **extra) -> dict[str, Any]:
    """A real Excel number read or counted from the file. Proposed as is."""
    return {"status": "exact", "value": value, "codes": list(codes), **extra}


def confirm(value, codes=(), **extra) -> dict[str, Any]:
    """A value exists but a person must look at it (text number, AI not sure, conflict...)."""
    return {"status": "confirm", "value": value, "codes": list(codes), **extra}


def needs_value(codes=(), **extra) -> dict[str, Any]:
    """The AI placed it in a target but no safe number exists: the cell stays blank until typed."""
    return {"status": "needs_value", "codes": list(codes), **extra}


def choice(source: str, kind: str, candidates, value=None, codes=(), **extra) -> dict[str, Any]:
    """The client's category is coarser/unclear than ours: a person picks the target row(s)."""
    return {"source": source, "kind": kind, "value": value, "candidate_targets": list(candidates),
            "codes": list(codes), **extra}


@dataclass
class Case:
    id: str
    name: str
    group: str
    what: str
    build: Callable[[], Any] | None = None             # returns an openpyxl Workbook (or None for raw files)
    path: str = "ai"                                   # own_template | ai | reject
    raw_files: dict[str, bytes] = field(default_factory=dict)   # reject cases: filename -> bytes
    post: Callable[[Path], None] | None = None         # after saving (e.g. store formula results)
    client: dict[str, Any] = field(default_factory=dict)
    client_flags: dict[str, list[str]] = field(default_factory=dict)
    in_scope: dict[str, dict[str, Any]] = field(default_factory=dict)
    quantities: dict[str, dict[str, Any]] = field(default_factory=dict)
    choices: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    unmapped: list[str] = field(default_factory=list)
    ignored_sheets: list[str] = field(default_factory=list)
    cannot_map_file: bool = False
    errors: dict[str, str] = field(default_factory=dict)
    ai: dict[str, Any] | None = None
    notes: str = ""
    unassigned: list[dict[str, Any]] = field(default_factory=list)     # values with no row in our sheet
    repeated_ids: dict[str, dict[str, int]] = field(default_factory=dict)
    source: str | None = None        # a real client file kept where it is (never copied into the project)

    @property
    def filename(self) -> str:
        return f"{self.id}_{self.name}.xlsx"


def block_totals(case: Case) -> dict[str, dict[str, Any]]:
    """What the EXISTING reader will compute for each in-scope type if the person accepts every
    proposed value (exact + confirm) and leaves blank cells blank. Count = rows above 0, Quantity = sum."""
    values = {t: q["value"] for t, q in case.quantities.items()
              if q["status"] in ("exact", "confirm") and q.get("value") is not None}
    totals: dict[str, dict[str, Any]] = {}
    for t in MAP["types"]:
        if t["key"] not in case.in_scope:
            continue
        nums = [values.get(f"D{r}", 0) for r in t["rows"]]
        nums = [n for n in nums if n > 0]
        total = sum(nums)
        totals[t["key"]] = {"count": len(nums), "quantity": int(total) if float(total).is_integer() else total}
    for t in MAP["types_without_matrix_rows"]:
        if t["key"] in case.in_scope:
            totals[t["key"]] = {"count": t["default_count"], "quantity": t["default_quantity"]}
    return totals


def expected_json(case: Case) -> dict[str, Any]:
    qs = {}
    for target, q in case.quantities.items():
        qs[target] = {"label": ROW_LABEL.get(target, ""), **q}
    blank = sorted({t for t, q in case.quantities.items() if q["status"] == "needs_value"}
                   | {c for ch in case.choices for c in ch["candidate_targets"]},
                   key=lambda c: int(c[1:]))
    warnings = list(case.warnings)
    if case.path == "ai" and not case.cannot_map_file and "client_organization_name" not in case.client:
        warnings.append("CLIENT_NAME_MISSING")           # the review screen makes the person type it
    if case.unassigned:
        warnings.append("UNASSIGNED_VALUES")
    if case.repeated_ids:
        warnings.append("REPEATED_ID")
    out: dict[str, Any] = {
        "id": case.id, "name": case.name, "group": case.group, "what": case.what,
        "path": case.path, "ai_called": case.path == "ai",
        "local": bool(case.source), "source_path": case.source,
        "files": list(case.raw_files) if case.raw_files else [Path(case.source).name if case.source else case.filename],
        "client": case.client, "client_flags": case.client_flags,
        "not_found": [f for f in CLIENT_FIELDS if f not in case.client] if case.path != "reject" else [],
        "in_scope": case.in_scope,
        "quantities": qs, "choices": case.choices, "blank_cells": blank,
        "unassigned": case.unassigned, "repeated_ids": case.repeated_ids,
        "block_totals": block_totals(case) if case.path != "reject" else {},
        "warnings": warnings, "unmapped_numbers": case.unmapped,
        "ignored_sheets": case.ignored_sheets,
        "cannot_map_file": case.cannot_map_file, "errors": case.errors, "notes": case.notes,
    }
    return out


# --------------------------------------------------------------------------- workbook helpers
def col(n: int) -> str:
    return get_column_letter(n)


def new_wb(first_sheet: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = first_sheet
    return wb, ws


_HEAD = PatternFill("solid", fgColor="D9E1F2")


def put(ws, cell: str, value: Any, *, bold: bool = False, wrap: bool = False):
    c = ws[cell]
    c.value = value
    if bold:
        c.font = Font(bold=True)
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def header(ws, row: int, col_no: int, titles: list[str]):
    for i, t in enumerate(titles):
        c = ws.cell(row=row, column=col_no + i, value=t)
        c.font = Font(bold=True)
        c.fill = _HEAD


def widths(ws, spec: dict[str, float]):
    for letter, w in spec.items():
        ws.column_dimensions[letter].width = w


def label_value_rows(ws, first_row: int, rows: list[tuple[Any, ...]], col_no: int = 1) -> int:
    """Write rows of values starting at first_row. Returns the last row used."""
    r = first_row
    for values in rows:
        for i, v in enumerate(values):
            ws.cell(row=r, column=col_no + i, value=v)
        r += 1
    return r - 1


# Raw bytes for the "unreadable" case ---------------------------------------------------------
def minimal_xlsx_bytes(extra: dict[str, bytes] | None = None, blank: bool = False) -> bytes:
    import io
    wb = openpyxl.Workbook()
    if not blank:
        wb.active["A1"] = "x"
        wb.active["B1"] = 1
    buf = io.BytesIO()
    wb.save(buf)
    data = buf.getvalue()
    if not extra:
        return data
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        for name, payload in extra.items():
            zout.writestr(name, payload)
    return out.getvalue()


def store_formula_results(values_by_sheet_index: dict[int, dict[str, Any]]) -> Callable[[Path], None]:
    """Post-save hook: write the result Excel would have stored next to each formula.
    openpyxl saves formulas without a result; Excel/LibreOffice save one. This imitates the latter."""
    def hook(path: Path):
        import shutil
        import tempfile
        tmp = Path(tempfile.mkdtemp(prefix="cvt_")) / "patched.xlsx"
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
                if m and int(m.group(1)) in values_by_sheet_index:
                    text = data.decode("utf-8")
                    for coord, value in values_by_sheet_index[int(m.group(1))].items():
                        pattern = re.compile(r'(<c r="%s"[^>]*>)(<f>[^<]*</f>)<v\s*/?>(?:</v>)?</c>' % coord)
                        text, n = pattern.subn(lambda mm: f"{mm.group(1)}{mm.group(2)}<v>{value}</v></c>", text)
                        if n != 1:
                            raise RuntimeError(f"could not store the formula result for {coord}")
                    data = text.encode("utf-8")
                zout.writestr(item, data)
        shutil.move(str(tmp), str(path))
    return hook
