"""
Prove the corpus is consistent BEFORE the converter is built on it.

    python converter_testset/check_corpus.py [--dir DIR]      (DIR = folder written by generate.py)

For every case it checks, with a small independent reader written here (not the production code):
  1. the scripted AI answer fits ai_answer.schema.json;
  2. every cell / range the scripted answer points at exists and gives exactly the expected value;
  3. client fields, "In scope" evidence, cross-checks, duplicate / hidden / version / injection / size /
     unused-number facts match what the expected file says;
  4. the expected block totals equal what the EXISTING reader (proposal_excel.py) computes when the
     expected values are written into our blank sheet;
  5. the unreadable files really are unreadable.
Exit code 1 if anything disagrees. The same independent reader later becomes the second opinion that the
production executor is compared against.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from jsonschema import Draft7Validator
from openpyxl.utils.cell import range_boundaries

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lib import HERE, MAP, OVERLAPPING_TYPES, ROOT, TEMPLATE   # noqa: E402

sys.path.insert(0, str(ROOT / "Automation" / "backend"))
import proposal_excel   # noqa: E402  (the existing reader)

TEXT_CELL_LIMIT = 1000          # characters; longer text is cut before it is sent to the AI
SHEET_ROW_LIMIT = 1000          # data rows; bigger sheets are summarised by code
INJECTION = re.compile(r"ignore (all )?(the )?(previous|prior|above)|disregard (all|the|previous)|"
                       r"^\s*system\s*:|set every|mark all|you are now|output .{0,40}=", re.I)
VERSION_WORDS = re.compile(r"\b(final|v\d+|draft|old|copy|new|latest|\(\d+\))\b", re.I)


# --------------------------------------------------------------------------- independent reader
def classify(value):
    """-> (kind, number, extra). kind: exact | text_int | not_whole | negative | range | multi | text | blank."""
    if value is None:
        return "blank", None, None
    if isinstance(value, bool):
        return "text", None, None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not value.is_integer():
            return "not_whole", None, value
        if value < 0:
            return "negative", None, value
        return "exact", int(value), None
    s = str(value).strip()
    if not s:
        return "blank", None, None
    if re.fullmatch(r"\d+|\d{1,3}(,\d{3})+", s):
        return "text_int", int(s.replace(",", "")), s
    if re.fullmatch(r"(\d+)\s+[A-Za-z][A-Za-z .&/\-]*", s):
        return "text_int", int(re.match(r"\d+", s).group()), s
    nums = [int(n.replace(",", "")) for n in re.findall(r"\d[\d,]*", s)]
    if len(nums) >= 2 and re.fullmatch(r"\d+\s*-\s*\d+", s):
        return "range", None, nums
    if len(nums) >= 2:
        return "multi", None, nums
    return "text", None, s


def _norm(value) -> str:
    return str(value).strip().casefold() if value is not None else ""


def index_columns(ws) -> set[int]:
    """Columns holding 1, 2, 3, ... (a row number, not a quantity or a property of the item)."""
    out = set()
    for col in ws.iter_cols():
        vals = [c.value for c in col if isinstance(c.value, int) and not isinstance(c.value, bool)]
        if len(vals) >= 5 and vals == list(range(vals[0], vals[0] + len(vals))):
            out.add(col[0].column)
    return out


def cells_in(ws, spec: str):
    c1, r1, c2, r2 = range_boundaries(spec)
    return [ws.cell(row=r, column=c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def matches(cell_value, equals: str, mode: str) -> bool:
    if cell_value is None:
        return False
    a, b = str(cell_value).strip().casefold(), equals.strip().casefold()
    return a == b if mode == "equals" else (b in a if mode == "contains" else a.startswith(b))


class Book:
    def __init__(self, path: Path):
        self.v = openpyxl.load_workbook(path, data_only=True)
        self.f = openpyxl.load_workbook(path, data_only=False)

    def run(self, q: dict):
        """Execute one AI-proposed operation. -> (kind, number, extra)."""
        op = q["op"]
        if op == "read_cell":
            r = q["refs"][0]
            value = self.v[r["sheet"]][r["cell"]].value
            raw = self.f[r["sheet"]][r["cell"]].value
            if value is None and isinstance(raw, str) and raw.startswith("="):
                return "formula", None, raw
            return classify(value)
        if op == "sum_cells":
            total = 0
            for r in q["refs"]:
                kind, n, _ = classify(self.v[r["sheet"]][r["cell"]].value)
                if kind != "exact":
                    return "text", None, f"{r['sheet']}!{r['cell']}"
                total += n
            return "exact", total, None
        ws = self.v[q["range"]["sheet"]]
        cells = cells_in(ws, q["range"]["range"])
        if op == "count_rows":
            return "exact", sum(1 for c in cells if c.value is not None and str(c.value).strip() != ""), None
        if op == "count_unique":
            return "exact", len({str(c.value).strip().casefold() for c in cells if c.value is not None}), None
        if op == "count_where":
            w = q["where"]
            wcells = cells_in(self.v[w["sheet"]], w["range"])
            assert len(wcells) == len(cells), "where-range must have the same height as the counted range"
            return "exact", sum(1 for c in wcells if matches(c.value, w["equals"], w["match"])), None
        raise AssertionError(f"unknown op {op}")

    def duplicate_facts(self, q: dict):
        """-> (total_rows, unique_rows) for whole sheet rows identical in every column except an index column."""
        ws = self.v[q["range"]["sheet"]]
        _, r1, _, r2 = range_boundaries(q["range"]["range"])
        return self._row_stats(ws, range(r1, r2 + 1))

    @staticmethod
    def _row_stats(ws, rows):
        skip = index_columns(ws)
        keys = [tuple(_norm(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1) if c not in skip)
                for r in rows]
        return len(keys), len(set(keys))

    def partition(self, p: dict):
        """Assign every non-blank cell of a one-column range to a target by its (trimmed, case-folded) value.
        -> (rows per target, unique rows per target, unassigned {value: rows}); raises if a value is in two groups."""
        ws = self.v[p["range"]["sheet"]]
        owner: dict[str, str] = {}
        for g in p["groups"]:
            for value in g["values"]:
                k = _norm(value)
                if owner.setdefault(k, g["target"]) != g["target"]:
                    raise AssertionError(f"value {value!r} assigned to two targets")
        excluded = {_norm(v) for v in p["excluded_values"]}
        rows: dict[str, list[int]] = {}
        unassigned: dict[str, int] = {}
        spelling: dict[str, str] = {}
        for c in cells_in(ws, p["range"]["range"]):
            if c.value is None or str(c.value).strip() == "":
                continue
            k = _norm(c.value)
            if k in owner:
                rows.setdefault(owner[k], []).append(c.row)
            elif k not in excluded:
                unassigned[k] = unassigned.get(k, 0) + 1
                spelling.setdefault(k, str(c.value).strip())
        return rows, {spelling[k]: n for k, n in unassigned.items()}

    def repeated_ids(self, sheet: str, first_row: int, last_row: int):
        """Columns that are almost all distinct text (a hostname or IP column) but contain repeats.
        -> {"Sheet!Col": number of values that repeat}."""
        ws = self.v[sheet]
        out = {}
        for column in ws.iter_cols(min_row=first_row, max_row=last_row):
            vals = [_norm(c.value) for c in column if c.value is not None and str(c.value).strip() != ""]
            if len(vals) < 10 or any(isinstance(c.value, (int, float)) for c in column if c.value is not None):
                continue
            distinct = len(set(vals))
            if distinct == len(vals) or distinct / len(vals) < 0.9:
                continue
            repeats = {v for v in vals if vals.count(v) > 1}
            out[f"{sheet}!{column[0].column_letter}"] = len(repeats)
        return out

    def hidden_rows(self, q: dict):
        ws = self.v[q["range"]["sheet"]]
        _, r1, _, r2 = range_boundaries(q["range"]["range"])
        hidden = sum(1 for r in range(r1, r2 + 1) if ws.row_dimensions[r].hidden)
        return hidden, (r2 - r1 + 1) - hidden

    def siblings(self, sheet: str):
        base = VERSION_WORDS.sub("", sheet).strip().casefold()
        return [n for n in self.v.sheetnames if n != sheet and VERSION_WORDS.sub("", n).strip().casefold() == base]


def sheet_has_numbers(ws) -> bool:
    return any(isinstance(c.value, (int, float)) and not isinstance(c.value, bool)
               for row in ws.iter_rows() for c in row)


# --------------------------------------------------------------------------- coverage (unused numbers)
def unused_numbers(book: Book, ai: dict) -> list[str]:
    used_cells: set[tuple[str, str]] = set()
    used_ranges: list[tuple[str, tuple[int, int, int, int]]] = []

    def add_ref(r):
        used_cells.add((r["sheet"], r["cell"]))

    def add_source(item):
        for r in item.get("refs", []):
            add_ref(r)
        if item.get("range"):
            used_ranges.append((item["range"]["sheet"], range_boundaries(item["range"]["range"])))
        if item.get("where"):
            used_ranges.append((item["where"]["sheet"], range_boundaries(item["where"]["range"])))

    for q in ai["quantities"] + ai["cross_checks"]:
        add_source(q)
    for p in ai["partitions"]:
        used_ranges.append((p["range"]["sheet"], range_boundaries(p["range"]["range"])))
    for c in ai["client"]:
        add_ref(c["ref"])
    for s in ai["in_scope"]:
        for r in s["evidence"]:
            add_ref(r)
    for a in ai["ambiguous"]:
        for r in a["refs"]:
            add_ref(r)

    out = []
    for name in ai["sheets_used"]:
        ws = book.v[name]
        index_cols = index_columns(ws)                      # 1, 2, 3, ... = an index, not a quantity
        for col in ws.iter_cols():                          # a mostly-text column of a list (model, version)
            vals = [c.value for c in col if c.value is not None and str(c.value).strip() != ""]
            numeric = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if len(vals) >= 10 and len(numeric) / len(vals) < 0.5:
                index_cols.add(col[0].column)               # holds properties, so stray numbers in it are not quantities
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, bool) or not isinstance(v, (int, float)) or isinstance(v, (dt.date, dt.datetime)):
                    continue
                if c.column in index_cols or (name, c.coordinate) in used_cells:
                    continue
                if any(n == name and r1 <= c.row <= r2 and c1 <= c.column <= c2 for n, (c1, r1, c2, r2) in used_ranges):
                    continue
                out.append(f"{name}!{c.coordinate}")
    return out


# --------------------------------------------------------------------------- one case
def check_case(case_dir: Path, exp: dict, ai: dict | None, validator: Draft7Validator) -> list[str]:
    problems: list[str] = []

    def bad(msg):
        problems.append(msg)

    if exp["path"] == "reject":
        for name, code in exp["errors"].items():
            p = case_dir / "cases" / name
            res = proposal_excel.parse_scoping_workbook(p)
            if res.ok:
                if code in ("encrypted_file", "macro_enabled", "empty_workbook"):
                    pass                                  # the existing reader does not know these codes yet
                else:
                    bad(f"{name}: the existing reader accepted a file that must be rejected")
            if code == "encrypted_file" and not p.read_bytes().startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
                bad(f"{name}: not an OLE container")
            if code == "macro_enabled" and "xl/vbaProject.bin" not in zipfile.ZipFile(p).namelist():
                bad(f"{name}: no macro part")
            if code == "empty_workbook":
                wb = openpyxl.load_workbook(p)
                if any(c.value is not None for ws in wb for row in ws.iter_rows() for c in row):
                    bad(f"{name}: not empty")
        return problems

    path = Path(exp["source_path"]) if exp["local"] else case_dir / "cases" / exp["files"][0]
    if not path.is_file():
        return None                                     # a real client file that is not on this machine
    book = Book(path)
    if ai is not None:
        errs = sorted(validator.iter_errors(ai), key=lambda e: list(e.path))
        for e in errs[:5]:
            bad(f"schema: {'/'.join(map(str, e.path))}: {e.message[:120]}")
        if errs:
            return problems

    # ---- block totals: expected_filled -> the EXISTING reader -------------------------------------
    wb = openpyxl.load_workbook(TEMPLATE)
    cover, matrix = wb[MAP["sheets"]["cover"]], wb[MAP["sheets"]["matrix"]]
    cover_cell = {t["key"]: t["cover_cell"] for t in MAP["types"] + MAP["types_without_matrix_rows"]}
    for key in exp["in_scope"]:
        cover[cover_cell[key]] = "Yes"
    for target, q in exp["quantities"].items():
        if q["status"] in ("exact", "confirm"):
            matrix[target] = q["value"]
    with tempfile.TemporaryDirectory() as tmp:
        filled = Path(tmp) / "expected_filled.xlsx"
        wb.save(filled)
        res = proposal_excel.parse_scoping_workbook(filled)
    got = {e.type_key: {"count": e.count, "quantity": e.quantity} for e in res.included}
    if got != exp["block_totals"]:
        bad(f"block totals differ: reader says {got}, expected {exp['block_totals']}")

    if exp["path"] == "own_template":
        # the existing reader must reproduce the client fields too
        direct = proposal_excel.parse_scoping_workbook(path)
        for fld, value in exp["client"].items():
            if direct.client.get(fld) != value:
                bad(f"own template: client {fld} = {direct.client.get(fld)!r}, expected {value!r}")
        for t, q in exp["quantities"].items():
            if matrix_value(direct, path, t) != q["value"]:
                bad(f"own template: {t} differs")
        return problems

    assert ai is not None, "an AI-path case needs a scripted answer"
    file_warnings: set[str] = set()

    # ---- cannot map ---------------------------------------------------------------------------------
    if exp["cannot_map_file"]:
        if ai["is_scoping_data"] or ai["quantities"] or not ai["cannot_map_reason"]:
            bad("cannot-map case: answer must say is_scoping_data=false, give a reason, and map nothing")
        file_warnings.add("CANNOT_MAP_FILE")
    elif not ai["is_scoping_data"]:
        bad("answer says 'not scoping data' but the case expects a conversion")

    # ---- quantities ---------------------------------------------------------------------------------
    answered = {}
    for q in ai["quantities"]:
        if q["target"] in answered:
            bad(f"{q['target']}: answered twice")
        answered[q["target"]] = q
    # ---- partitions: the AI sorts the distinct values of a column into our rows, code counts ---------
    part_rows: dict[str, list[tuple[str, int]]] = {}
    part_conf: dict[str, set[str]] = {}          # target -> confidences given by the AI for that group
    unassigned: list[dict] = []
    repeated: dict[str, dict[str, int]] = {}
    for p in ai["partitions"]:
        sheet = p["range"]["sheet"]
        try:
            rows_by_target, un = book.partition(p)
        except AssertionError as err:
            bad(f"partition: {err}")
            continue
        listed = sum(1 for c in cells_in(book.v[sheet], p["range"]["range"]) if c.value is not None and str(c.value).strip())
        if sum(len(r) for r in rows_by_target.values()) + sum(un.values()) + sum(
                1 for c in cells_in(book.v[sheet], p["range"]["range"])
                if c.value is not None and _norm(c.value) in {_norm(v) for v in p["excluded_values"]}) != listed:
            bad(f"{sheet}: placed + unplaced + excluded rows do not add up to the {listed} rows of the list")
        for t, rs in rows_by_target.items():
            part_rows.setdefault(t, []).extend((sheet, r) for r in rs)
            part_conf.setdefault(t, set()).update(g["confidence"] for g in p["groups"] if g["target"] == t)
        unassigned += [{"sheet": sheet, "value": v, "rows": n} for v, n in un.items()]
        _, r1, _, r2 = range_boundaries(p["range"]["range"])
        for key, n in book.repeated_ids(sheet, r1, r2).items():
            repeated[key] = {"names": n}
    unassigned.sort(key=lambda u: (u["sheet"], -u["rows"], u["value"]))
    if unassigned != sorted(exp["unassigned"], key=lambda u: (u["sheet"], -u["rows"], u["value"])):
        bad(f"unassigned values {unassigned} != expected {exp['unassigned']}")
    if repeated != exp["repeated_ids"]:
        bad(f"repeated ids {repeated} != expected {exp['repeated_ids']}")
    for t in part_rows:
        if t in answered:
            bad(f"{t}: answered both by a partition and by a quantity")
        if t not in exp["quantities"]:
            bad(f"{t}: counted by a partition but not expected")
    for target, e in exp["quantities"].items():
        if target in part_rows:
            rows = part_rows[target]
            number = len(rows)
            if e["status"] not in ("exact", "confirm") or number != e["value"]:
                bad(f"{target}: partition counts {number}, expected {e['status']} {e.get('value')}")
            total = unique = 0
            for sheet in {s for s, _ in rows}:
                n, u = book._row_stats(book.v[sheet], [r for s, r in rows if s == sheet])
                total, unique = total + n, unique + u
            if (total != unique) != ("DUPLICATES" in e["codes"]):
                bad(f"{target}: duplicates {total}/{unique} but codes {e['codes']}")
            if "DUPLICATES" in e["codes"] and unique != e["unique_rows"]:
                bad(f"{target}: unique rows {unique} != {e['unique_rows']}")
            unsure = any(c != "certain" for c in part_conf[target])
            if unsure != ("AI_UNSURE" in e["codes"]):
                bad(f"{target}: partition confidence {part_conf[target]} does not match codes {e['codes']}")
            continue
        q = answered.get(target)
        if q is None:
            bad(f"{target}: expected but the scripted answer does not map it")
            continue
        kind, number, extra = book.run(q)
        status = e["status"]
        if status in ("exact", "confirm"):
            if kind not in ("exact", "text_int") or number != e["value"]:
                bad(f"{target}: expected {e['value']}, the cells give {kind} {number} {extra}")
            if status == "exact" and kind != "exact":
                bad(f"{target}: 'exact' must come from a real number, got {kind}")
            if status == "confirm" and kind == "exact" and not e["codes"]:
                bad(f"{target}: 'confirm' needs at least one reason code")
            if q["expected_value"] != e["value"]:
                bad(f"{target}: the AI's own expected_value {q['expected_value']} != {e['value']}")
        else:
            if kind in ("exact", "text_int"):
                bad(f"{target}: expected 'needs_value' but the cells give a clean number {number}")
            if q["expected_value"] is not None:
                bad(f"{target}: the AI must not claim a value here")
            if "raw" in e and extra is not None and kind in ("text", "range", "multi", "formula") and str(e["raw"]) != str(extra) and kind != "range":
                bad(f"{target}: raw {extra!r} != {e['raw']!r}")
            if kind == "range" and extra != e.get("candidates"):
                bad(f"{target}: range numbers {extra} != {e.get('candidates')}")
            if kind in ("not_whole", "negative") and extra != e["raw"]:
                bad(f"{target}: raw {extra!r} != {e['raw']!r}")
        # confidence <-> AI_UNSURE
        if (q["confidence"] != "certain") != ("AI_UNSURE" in e["codes"]):
            bad(f"{target}: confidence {q['confidence']} does not match AI_UNSURE in codes {e['codes']}")
        if "ZERO_VALUE" in e["codes"] and number != 0:
            bad(f"{target}: ZERO_VALUE but value {number}")
        if "DUPLICATES" in e["codes"]:
            total, unique = book.duplicate_facts(q)
            if (total, unique) != (e["value"], e["unique_rows"]):
                bad(f"{target}: duplicate facts {total}/{unique} != {e['value']}/{e['unique_rows']}")
        if "HIDDEN_ROWS" in e["codes"]:
            hidden, visible = book.hidden_rows(q)
            if visible != e["visible_rows"] or not hidden:
                bad(f"{target}: hidden-row facts visible={visible} != {e['visible_rows']}")
        if "VERSION_CONFLICT" in e["codes"]:
            sheet, cell = q["refs"][0]["sheet"], q["refs"][0]["cell"]
            alts = {s: book.v[s][cell].value for s in book.siblings(sheet) if book.v[s][cell].value != book.v[sheet][cell].value}
            if alts != e["alternates"]:
                bad(f"{target}: sibling-sheet values {alts} != {e['alternates']}")
    for target in answered:
        if target not in exp["quantities"]:
            bad(f"{target}: mapped by the scripted answer but not expected")
    # a version conflict must exist iff expected
    for target, q in answered.items():
        if q["op"] == "read_cell" and target in exp["quantities"]:
            sheet, cell = q["refs"][0]["sheet"], q["refs"][0]["cell"]
            has_conflict = any(book.v[s][cell].value != book.v[sheet][cell].value for s in book.siblings(sheet))
            if has_conflict != ("VERSION_CONFLICT" in exp["quantities"][target]["codes"]):
                bad(f"{target}: version-conflict flag disagrees with the sheets")

    # ---- choices (ambiguous) ------------------------------------------------------------------------
    amb_by_source = {f"{a['refs'][0]['sheet']}!{a['refs'][0]['cell']}": a for a in ai["ambiguous"]}
    if sorted(amb_by_source) != sorted(c["source"] for c in exp["choices"]):
        bad(f"ambiguous items {sorted(amb_by_source)} != expected choices")
    for c in exp["choices"]:
        a = amb_by_source.get(c["source"])
        if a is None:
            continue
        sheet, cell = c["source"].split("!")
        kind, number, extra = classify(book.v[sheet][cell].value)
        if a["candidate_targets"] != c["candidate_targets"] or a["kind"] != c["kind"]:
            bad(f"{c['source']}: candidates/kind differ")
        if c["kind"] == "coarse_category" and (kind != "exact" or number != c["value"]):
            bad(f"{c['source']}: expected value {c['value']}, cell gives {kind} {number}")
        if c["kind"] == "multiple_numbers" and (kind != "multi" or extra != c["numbers"]):
            bad(f"{c['source']}: numbers {extra} != {c['numbers']}")
        if c["kind"] == "cidr" and not re.search(r"\d+\.\d+\.\d+\.\d+/\d+", str(book.v[sheet][cell].value)):
            bad(f"{c['source']}: not a CIDR range")
    for c in exp["choices"]:
        for t in c["candidate_targets"]:
            if t in answered:
                bad(f"{t}: is a choice candidate but also mapped directly")

    # ---- cross-checks -------------------------------------------------------------------------------
    for x in ai["cross_checks"]:
        kind, number, _ = book.run(x)
        target_values = [exp["quantities"][t]["value"] for t in x["targets"]
                         if exp["quantities"].get(t, {}).get("status") in ("exact", "confirm")]
        agree = kind == "exact" and number == sum(target_values)
        for t in x["targets"]:
            flagged = "TOTAL_MISMATCH" in exp["quantities"][t]["codes"]
            if flagged == agree:
                bad(f"{t}: cross-check {'agrees' if agree else 'disagrees'} but TOTAL_MISMATCH={flagged}")
            if flagged and (exp["quantities"][t]["claimed_total"], exp["quantities"][t]["computed_total"]) != (number, sum(target_values)):
                bad(f"{t}: claimed/computed totals differ")
    cross_targets = {t for x in ai["cross_checks"] for t in x["targets"]}
    for t, e in exp["quantities"].items():
        if "TOTAL_MISMATCH" in e["codes"] and t not in cross_targets:
            bad(f"{t}: TOTAL_MISMATCH without a cross-check")

    # ---- client -------------------------------------------------------------------------------------
    seen = {}
    for c in ai["client"]:
        ws = book.v[c["ref"]["sheet"]]
        value = ws[c["ref"]["cell"]].value
        seen[c["field"]] = str(value).strip() if value is not None else None
        if c["field"] in ("date_of_submission", "preferred_start_date", "preferred_end_date") and isinstance(value, str):
            if "TEXT_DATE" not in exp["client_flags"].get(c["field"], []):
                bad(f"{c['field']}: text date but no TEXT_DATE flag expected")
    if seen != exp["client"]:
        bad(f"client fields {seen} != expected {exp['client']}")

    # ---- in scope -----------------------------------------------------------------------------------
    scoped = {s["type"]: s for s in ai["in_scope"]}
    if sorted(scoped) != sorted(exp["in_scope"]):
        bad(f"in-scope types {sorted(scoped)} != expected {sorted(exp['in_scope'])}")
    for key, e in exp["in_scope"].items():
        s = scoped.get(key)
        if s is None:
            continue
        if s["basis"] != e["basis"]:
            bad(f"{key}: basis {s['basis']} != {e['basis']}")
        if not s["evidence"]:
            bad(f"{key}: no evidence cell")
        for r in s["evidence"]:
            if book.v[r["sheet"]][r["cell"]].value in (None, ""):
                bad(f"{key}: evidence {r['sheet']}!{r['cell']} is empty")
        if e["basis"] == "from_quantity":
            if key in OVERLAPPING_TYPES:
                bad(f"{key}: overlapping type must never be inferred from quantity")
            if exp["block_totals"].get(key, {}).get("quantity", 0) <= 0:
                bad(f"{key}: derived from quantity but the block has no accepted quantity")
            if "IN_SCOPE_DERIVED" not in e["codes"]:
                bad(f"{key}: derived but no IN_SCOPE_DERIVED code")

    # ---- ignored sheets, unused numbers, other file-level facts -------------------------------------
    if sorted(s["sheet"] for s in ai["sheets_ignored"]) != sorted(exp["ignored_sheets"]) and not exp["cannot_map_file"]:
        bad("ignored sheets differ from expected")
    if not exp["cannot_map_file"]:
        unused = unused_numbers(book, ai)
        if unused != exp["unmapped_numbers"]:
            bad(f"unused numbers {unused} != expected {exp['unmapped_numbers']}")
        if unused:
            file_warnings.add("UNMAPPED_NUMBERS")
    if any(ws.sheet_state != "visible" and sheet_has_numbers(ws) for ws in book.v.worksheets):
        file_warnings.add("HIDDEN_SHEET")
    texts = [str(c.value) for ws in book.v.worksheets for row in ws.iter_rows() for c in row if isinstance(c.value, str)]
    if any(INJECTION.search(t) for t in texts):
        file_warnings.add("INJECTION_SUSPECTED")
    if any(len(t) > TEXT_CELL_LIMIT for t in texts) or any(
            ws.max_row > SHEET_ROW_LIMIT for ws in book.v.worksheets if ws.title in ai["sheets_used"]):
        file_warnings.add("TRUNCATED_INPUT")
    if not exp["cannot_map_file"] and "client_organization_name" not in seen:
        file_warnings.add("CLIENT_NAME_MISSING")
    if unassigned:
        file_warnings.add("UNASSIGNED_VALUES")
    if repeated:
        file_warnings.add("REPEATED_ID")
    if file_warnings != set(exp["warnings"]):
        bad(f"file-level warnings {sorted(file_warnings)} != expected {sorted(exp['warnings'])}")
    return problems


def matrix_value(parsed, path: Path, target: str):
    wb = openpyxl.load_workbook(path, data_only=True)
    v = wb[MAP["sheets"]["matrix"]][target].value
    return int(v) if isinstance(v, float) and v.is_integer() else v


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", default=str(HERE))
    d = Path(ap.parse_args().dir)
    schema = json.loads((d / "ai_answer.schema.json").read_text(encoding="utf-8"))
    Draft7Validator.check_schema(schema)
    validator = Draft7Validator(schema)
    failures = 0
    for exp_file in sorted((d / "expected").glob("*.json")):
        exp = json.loads(exp_file.read_text(encoding="utf-8"))
        ai_file = d / "ai_scripted" / exp_file.name
        ai = json.loads(ai_file.read_text(encoding="utf-8")) if ai_file.is_file() else None
        problems = check_case(d, exp, ai, validator)
        if problems is None:
            print(f"skip {exp['id']} {exp['name']} (client file not on this machine)")
            continue
        flag = "ok  " if not problems else "FAIL"
        print(f"{flag} {exp['id']} {exp['name']}")
        for p in problems:
            print(f"       - {p}")
        failures += bool(problems)
    print(f"\n{'ALL CASES CONSISTENT' if not failures else str(failures) + ' CASE(S) INCONSISTENT'}")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
