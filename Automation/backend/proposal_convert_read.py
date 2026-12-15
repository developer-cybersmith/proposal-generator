"""
Reading a client's workbook for the converter (docs/EXCEL_CONVERTER_PLAN.md, stage 2).

Everything here is plain code. It opens the file safely, reads a cell strictly, and counts rows. The AI only
chooses WHERE to look; the numbers always come from this module.

Rules that matter for money:
  * only a real Excel number is "exact"; a number inside text ("120 servers", "1,200") is "text_int" and always
    needs a person's confirmation; "100+", "~50", "ten", "TBD" never become numbers;
  * formulas are never evaluated: a formula without a stored result is reported as such;
  * counts ignore blank cells and never look at hidden-ness unless asked.
"""
from __future__ import annotations

import datetime as dt
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils.cell import range_boundaries

import proposal_excel

OLE_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")        # encrypted or legacy Office container
MAX_RANGE_CELLS = 200_000
LARGE_VALUE = 100_000                                     # a single quantity above this needs a person's eye
TEXT_CELL_LIMIT = 1000                                    # characters; longer text is cut before any AI sees it
SHEET_ROW_LIMIT = 1000                                    # rows; bigger sheets are summarised by code
VERSION_WORDS = re.compile(r"\b(final|v\d+|draft|old|copy|new|latest|\(\d+\))\b", re.I)
INJECTION = re.compile(
    r"ignore (all )?(the )?(previous|prior|above)|disregard (all|the|previous)|^\s*system\s*:|set every|"
    r"mark all|you are now|output .{0,40}=", re.I)

_INT_PLAIN = re.compile(r"^\d+$")
_INT_COMMAS = re.compile(r"^(\d{1,3}(,\d{3})+|\d{1,3}(,\d{2})+,\d{3})$")     # 1,200 and 1,20,000
_INT_UNIT = re.compile(r"^\d+\s+[^\W\d_][^\d]*$", re.UNICODE)                # "120 servers", never "2 a & 3 b"
_RANGE = re.compile(r"^\d+\s*(-|–|to)\s*\d+$", re.I)                    # "50-60"
_NUMBERS = re.compile(r"\d[\d,]*")


class ConvertError(Exception):
    """A file that is refused before any AI call. .code is one of the stable error codes."""

    def __init__(self, code: str, detail: str = ""):
        super().__init__(f"{code}: {detail}" if detail else code)
        self.code = code


class RefError(ValueError):
    """A reference (sheet, cell or range) that does not exist in the client's file."""


@dataclass(frozen=True)
class Reading:
    """What one cell holds. kind: blank | exact | not_whole | negative | text_int | range | multi | text | formula."""
    kind: str
    number: int | None = None          # exact and text_int only
    raw: Any = None                    # the original value (None for exact)
    numbers: tuple[int, ...] = ()      # range and multi


def read_value(value: Any, formula: Any = None) -> Reading:
    """Classify one cell. `formula` is the cell's formula text when the workbook was also read without results."""
    if value is None:
        if isinstance(formula, str) and formula.startswith("="):
            return Reading("formula", raw=formula)
        return Reading("blank")
    if isinstance(value, bool) or isinstance(value, (dt.datetime, dt.date, dt.time)):
        return Reading("text", raw=str(value))
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (value != value or value in (float("inf"), float("-inf"))):
            return Reading("not_whole", raw=str(value))
        if isinstance(value, float) and not value.is_integer():
            return Reading("not_whole", raw=value)
        if value < 0:
            return Reading("negative", raw=value)
        return Reading("exact", number=int(value))
    text = str(value).strip()
    if not text:
        return Reading("blank")
    if len(text) > 200:                       # prose, never a quantity (and never parsed: huge digit runs)
        return Reading("text", raw=text[:200])
    if _INT_PLAIN.match(text) or _INT_COMMAS.match(text) or _INT_UNIT.match(text):
        return Reading("text_int", number=int(_NUMBERS.match(text).group().replace(",", "")), raw=text)
    nums = tuple(int(n.replace(",", "")) for n in _NUMBERS.findall(text))
    if _RANGE.match(text) and len(nums) == 2:
        return Reading("range", raw=text, numbers=nums)
    if len(nums) >= 2:
        return Reading("multi", raw=text, numbers=nums)
    return Reading("text", raw=text)


def norm(value: Any) -> str:
    return str(value).strip().casefold() if value is not None else ""


def matches(cell_value: Any, equals: str, mode: str) -> bool:
    if cell_value is None:
        return False
    a, b = norm(cell_value), equals.strip().casefold()
    return a == b if mode == "equals" else (b in a if mode == "contains" else a.startswith(b))


# --------------------------------------------------------------------------- opening a file
def open_book(path: str | Path) -> "ClientBook":
    """Open a client's .xlsx after every safety check. Raises ConvertError(code) for a file we refuse."""
    cfg = proposal_excel.load_map()
    path = Path(path)
    if not path.is_file():
        raise ConvertError("file_not_found")
    if path.suffix.lower() not in proposal_excel.ALLOWED_EXTENSIONS:
        raise ConvertError("invalid_extension", path.suffix or "(none)")
    size = path.stat().st_size
    if size > cfg["max_file_bytes"]:
        raise ConvertError("file_too_large", f"{size} bytes")
    with open(path, "rb") as fh:
        head = fh.read(8)
    if head == OLE_SIGNATURE:
        raise ConvertError("encrypted_file", "password-protected or old Office format")
    if not zipfile.is_zipfile(path):
        raise ConvertError("invalid_xlsx", "not a valid zip/OOXML container")
    try:
        with zipfile.ZipFile(path) as zf:
            infos = zf.infolist()
            if sum(i.file_size for i in infos) > cfg["max_uncompressed_bytes"]:
                raise ConvertError("archive_too_large")
            if any(i.filename.lower().endswith("vbaproject.bin") for i in infos):
                raise ConvertError("macro_enabled", "the workbook contains macros")
    except zipfile.BadZipFile:
        raise ConvertError("invalid_xlsx", "not a valid zip/OOXML container") from None
    try:
        values = openpyxl.load_workbook(path, data_only=True, keep_links=False)
        formulas = openpyxl.load_workbook(path, data_only=False, keep_links=False)
    except Exception as exc:                                  # truncated or malformed OOXML
        raise ConvertError("corrupt_file", type(exc).__name__) from None
    book = ClientBook(values, formulas)
    if book.is_empty():
        raise ConvertError("empty_workbook", "no cell holds anything")
    return book


# --------------------------------------------------------------------------- the workbook
class ClientBook:
    def __init__(self, values, formulas):
        self.v = values
        self.f = formulas
        self._index_cache: dict[str, set[int]] = {}

    # -- structure ---------------------------------------------------------------------------------
    @property
    def sheetnames(self) -> list[str]:
        return list(self.v.sheetnames)

    def is_empty(self) -> bool:
        for ws in self.v.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if c.value is not None and str(c.value).strip() != "":
                        return False
        for ws in self.f.worksheets:                           # formulas that have no stored result
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        return False
        return True

    def sheet(self, name: str):
        if name not in self.v.sheetnames:
            raise RefError(f"sheet {name!r} does not exist")
        return self.v[name]

    # -- cells and ranges --------------------------------------------------------------------------
    def read_cell(self, sheet: str, coord: str) -> Reading:
        ws = self.sheet(sheet)
        c1, r1, c2, r2 = range_boundaries(coord)
        if r1 > ws.max_row or c1 > ws.max_column:
            raise RefError(f"{sheet}!{coord} is outside the data of the sheet")
        return read_value(ws[coord].value, self.f[sheet][coord].value)

    def raw_value(self, sheet: str, coord: str):
        ws = self.sheet(sheet)
        c1, r1, _, _ = range_boundaries(coord)
        if r1 > ws.max_row or c1 > ws.max_column:
            raise RefError(f"{sheet}!{coord} is outside the data of the sheet")
        return ws[coord].value

    def bounds(self, sheet: str, spec: str) -> tuple[int, int, int, int]:
        """(col1, row1, col2, row2), refusing ranges that leave the sheet's data or are far too big."""
        ws = self.sheet(sheet)
        c1, r1, c2, r2 = range_boundaries(spec)
        if c1 > c2 or r1 > r2:
            raise RefError(f"{sheet}!{spec} is not a valid range")
        if r2 > ws.max_row or c2 > ws.max_column:
            raise RefError(f"{sheet}!{spec} reaches past the data of the sheet")
        if (c2 - c1 + 1) * (r2 - r1 + 1) > MAX_RANGE_CELLS:
            raise RefError(f"{sheet}!{spec} is too large")
        return c1, r1, c2, r2

    def column_values(self, sheet: str, spec: str) -> list[tuple[int, Any]]:
        """[(row, value)] of a one-column range."""
        c1, r1, c2, r2 = self.bounds(sheet, spec)
        if c1 != c2:
            raise RefError(f"{sheet}!{spec} must be a single column")
        ws = self.v[sheet]
        return [(r, ws.cell(row=r, column=c1).value) for r in range(r1, r2 + 1)]

    # -- helpers about the shape of a sheet --------------------------------------------------------
    def index_columns(self, sheet: str) -> set[int]:
        """Columns that hold 1, 2, 3, ... (row numbers) or mostly text with the odd number (model, version)."""
        if sheet in self._index_cache:
            return self._index_cache[sheet]
        ws = self.v[sheet]
        out: set[int] = set()
        for col in ws.iter_cols():
            vals = [c.value for c in col if c.value is not None and str(c.value).strip() != ""]
            ints = [v for v in vals if isinstance(v, int) and not isinstance(v, bool)]
            if len(ints) >= 5 and ints == list(range(ints[0], ints[0] + len(ints))):
                out.add(col[0].column)                          # a header above the 1, 2, 3 ... is fine
            numeric = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if len(vals) >= 10 and len(numeric) / len(vals) < 0.5:
                out.add(col[0].column)
        self._index_cache[sheet] = out
        return out

    def _skip_for_identity(self, sheet: str) -> set[int]:
        """Only sequential index columns are ignored when comparing rows for repeats."""
        ws = self.v[sheet]
        out = set()
        for col in ws.iter_cols():
            ints = [c.value for c in col if isinstance(c.value, int) and not isinstance(c.value, bool)]
            if len(ints) >= 5 and ints == list(range(ints[0], ints[0] + len(ints))):
                out.add(col[0].column)
        return out

    def row_stats(self, sheet: str, rows: list[int]) -> tuple[int, int]:
        """(rows, distinct rows): rows equal in every column except a 1,2,3... index column are repeats."""
        ws = self.v[sheet]
        skip = self._skip_for_identity(sheet)
        keys = {tuple(norm(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1) if c not in skip)
                for r in rows}
        return len(rows), len(keys)

    def hidden_rows(self, sheet: str, rows: list[int]) -> int:
        ws = self.v[sheet]
        return sum(1 for r in rows if ws.row_dimensions[r].hidden)

    def siblings(self, sheet: str) -> list[str]:
        base = VERSION_WORDS.sub("", sheet).strip().casefold()
        return [n for n in self.v.sheetnames
                if n != sheet and VERSION_WORDS.sub("", n).strip().casefold() == base]

    def range_continues(self, sheet: str, spec: str) -> bool:
        """True if the range looks cut short: the cell just below holds data, or the cell just above holds a
        value that is itself one of the listed values (so the list starts earlier)."""
        c1, r1, c2, r2 = self.bounds(sheet, spec)
        ws = self.v[sheet]
        if c1 != c2:
            return False
        inside = {norm(ws.cell(row=r, column=c1).value) for r in range(r1, r2 + 1)} - {""}
        below = ws.cell(row=r2 + 1, column=c1).value if r2 + 1 <= ws.max_row else None
        if below is not None and str(below).strip():
            return True
        if r1 <= 1:
            return False
        above_cell = ws.cell(row=r1 - 1, column=c1)
        above = above_cell.value
        if above is None or not str(above).strip():
            return False
        if norm(above) in inside:
            return True                                        # the list starts earlier
        # a header is usually styled (bold or filled); an unstyled non-blank cell above may be a data row
        styled = bool(above_cell.font and above_cell.font.b) or (
            above_cell.fill is not None and above_cell.fill.fill_type not in (None, "none"))
        return not styled

    def repeated_ids(self, sheet: str, first_row: int, last_row: int) -> dict[str, int]:
        """Columns that are almost all distinct text (hostname, IP) yet contain repeats -> {"Sheet!Col": repeats}."""
        ws = self.v[sheet]
        out: dict[str, int] = {}
        for column in ws.iter_cols(min_row=first_row, max_row=last_row):
            cells = [c for c in column if c.value is not None and str(c.value).strip() != ""]
            if len(cells) < 10 or any(isinstance(c.value, (int, float)) for c in cells):
                continue
            vals = [norm(c.value) for c in cells]
            distinct = len(set(vals))
            if distinct == len(vals) or distinct / len(vals) < 0.9:
                continue
            counts: dict[str, int] = {}
            for v in vals:
                counts[v] = counts.get(v, 0) + 1
            out[f"{sheet}!{column[0].column_letter}"] = sum(1 for n in counts.values() if n > 1)
        return out

    # -- whole-file facts --------------------------------------------------------------------------
    def hidden_sheet_with_numbers(self) -> bool:
        for ws in self.v.worksheets:
            if ws.sheet_state != "visible" and any(
                    isinstance(c.value, (int, float)) and not isinstance(c.value, bool)
                    for row in ws.iter_rows() for c in row):
                return True
        return False

    def injection_suspected(self) -> bool:
        return any(isinstance(c.value, str) and INJECTION.search(c.value)
                   for ws in self.v.worksheets for row in ws.iter_rows() for c in row)

    def oversized(self, sheets_used: list[str]) -> bool:
        for ws in self.v.worksheets:
            if ws.title in sheets_used and ws.max_row > SHEET_ROW_LIMIT:
                return True
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and len(c.value) > TEXT_CELL_LIMIT:
                        return True
        return False
