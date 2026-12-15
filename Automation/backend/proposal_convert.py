"""
Convert a client's own Excel into the values of OUR scoping sheet (docs/EXCEL_CONVERTER_PLAN.md, stage 2).

    The AI decides where to look.  Code reads, counts and adds.  Checks prove it.  A person signs off.

`convert(book, answer)` takes the AI mapper's answer (proposal_convert_schema.py), runs every operation it names with
the strict reader of proposal_convert_read.py and returns a Conversion: each of our quantity cells gets a status

    exact        a real Excel number, or a count made by code from real cells
    confirm      a value exists but a person must look at it (the reason codes say why)
    needs_value  no safe number exists; the cell stays blank until a person types it

plus choices a person must make, warnings, and what blocks building the proposal. No AI is called in this module.
`convert_file(path, mapper)` adds the safety checks, the own-template shortcut and fail-closed handling.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

import proposal_excel
from proposal_convert_read import (LARGE_VALUE, ClientBook, ConvertError, RefError, Reading, matches, norm,
                                   open_book)
from proposal_convert_schema import AnswerError, validate_answer
from proposal_convert_settings import label_contradicts

OVERLAPPING_TYPES = {"config_hardening", "api_security"}      # share matrix rows with other types: never inferred

# A value that needs a person's eye (status confirm) rather than being proposed as plain exact.
CONFIRM_CODES = {"AI_UNSURE", "TEXT_NUMBER", "DUPLICATES", "HIDDEN_ROWS", "VERSION_CONFLICT", "TOTAL_MISMATCH",
                 "AI_DISAGREES", "RANGE_MAY_BE_SHORT", "LARGE_VALUE", "LABEL_MISMATCH"}
# Things that stop the proposal from being built until a person resolves them.
BLOCKING_QUANTITY_CODES = {"TOTAL_MISMATCH", "VERSION_CONFLICT", "AI_DISAGREES", "RANGE_MAY_BE_SHORT", "LARGE_VALUE",
                           "DOUBLE_USE", "TARGET_TWICE", "BAD_REFERENCE", "BAD_PARTITION", "LABEL_MISMATCH"}
BLOCKING_FILE_WARNINGS = {"CANNOT_MAP_FILE", "CLIENT_NAME_MISSING", "UNASSIGNED_VALUES"}
CHOICE_CODES = {"coarse_category": "COARSE_CATEGORY", "multiple_numbers": "MULTI_NUMBER_CELL",
                "cidr": "CIDR_NOT_COUNTED", "unclear_label": "UNCLEAR_LABEL", "other": "UNCLEAR_LABEL"}

Mapper = Callable[[ClientBook], dict[str, Any]]


@dataclass
class Conversion:
    path: str = "ai"                                   # own_template | ai | reject
    quantities: dict[str, dict[str, Any]] = field(default_factory=dict)
    choices: list[dict[str, Any]] = field(default_factory=list)
    in_scope: dict[str, dict[str, Any]] = field(default_factory=dict)
    client: dict[str, str] = field(default_factory=dict)
    client_flags: dict[str, list[str]] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    unmapped_numbers: list[str] = field(default_factory=list)
    unassigned: list[dict[str, Any]] = field(default_factory=list)
    excluded: list[dict[str, Any]] = field(default_factory=list)
    repeated_ids: dict[str, dict[str, int]] = field(default_factory=dict)
    ignored_sheets: list[str] = field(default_factory=list)
    cannot_map_file: bool = False
    cannot_map_reason: str | None = None
    errors: dict[str, str] = field(default_factory=dict)
    problems: list[dict[str, str]] = field(default_factory=list)      # AI items that were refused, and why
    block_totals: dict[str, dict[str, Any]] = field(default_factory=dict)
    blocking: list[dict[str, str]] = field(default_factory=list)
    to_check: list[str] = field(default_factory=list)                 # targets needing "please check this quantity"

    @property
    def can_build(self) -> bool:
        return not self.blocking and not self.cannot_map_file

    def to_dict(self) -> dict[str, Any]:
        return {
            "path": self.path, "quantities": self.quantities, "choices": self.choices, "in_scope": self.in_scope,
            "client": self.client, "client_flags": self.client_flags, "warnings": self.warnings,
            "unmapped_numbers": self.unmapped_numbers, "unassigned": self.unassigned, "excluded": self.excluded,
            "repeated_ids": self.repeated_ids, "ignored_sheets": self.ignored_sheets,
            "cannot_map_file": self.cannot_map_file, "cannot_map_reason": self.cannot_map_reason,
            "errors": self.errors, "problems": self.problems, "block_totals": self.block_totals,
            "blocking": self.blocking, "to_check": self.to_check, "can_build": self.can_build,
        }


# --------------------------------------------------------------------------- small helpers
def _target_rows() -> dict[str, list[str]]:
    """target cell -> the types whose block contains it."""
    out: dict[str, list[str]] = {}
    for t in proposal_excel.load_map()["types"]:
        for r in t["rows"]:
            out.setdefault(f"D{r}", []).append(t["key"])
    return out


def _clean(n: Any) -> Any:
    return int(n) if isinstance(n, float) and n.is_integer() else n


def _result(status: str, value: int | None = None, codes=(), **extra) -> dict[str, Any]:
    q: dict[str, Any] = {"status": status, "codes": sorted(set(codes))}
    if value is not None:
        q["value"] = value
    for k, v in extra.items():
        if v is not None:
            q[k] = v
    return q


def _from_reading(r: Reading) -> dict[str, Any]:
    k = r.kind
    if k == "exact":
        codes = (["ZERO_VALUE"] if r.number == 0 else []) + (["LARGE_VALUE"] if r.number > LARGE_VALUE else [])
        return _result("exact", r.number, codes)
    if k == "text_int":
        return _result("confirm", r.number, ["TEXT_NUMBER"], raw=r.raw)
    if k == "not_whole":
        return _result("needs_value", None, ["NOT_WHOLE_NUMBER"], raw=r.raw)
    if k == "negative":
        return _result("needs_value", None, ["NEGATIVE_NUMBER"], raw=r.raw)
    if k == "range":
        return _result("needs_value", None, ["TEXT_NUMBER", "RANGE_VALUE"], raw=r.raw, candidates=list(r.numbers))
    if k == "multi":
        return _result("needs_value", None, ["MULTI_NUMBER_CELL"], raw=r.raw, numbers=list(r.numbers))
    if k == "formula":
        return _result("needs_value", None, ["FORMULA_NO_VALUE"], raw=r.raw)
    if k == "blank":
        return _result("needs_value", None, ["BLANK_SOURCE"])
    return _result("needs_value", None, ["TEXT_NUMBER"], raw=r.raw)


def _span(spec: str) -> tuple[int, int]:
    from openpyxl.utils.cell import range_boundaries
    _, r1, _, r2 = range_boundaries(spec)
    return r1, r2


# --------------------------------------------------------------------------- one operation
def _run_op(book: ClientBook, op: dict[str, Any], *, want_rows: bool = True) -> dict[str, Any]:
    """Run read_cell / sum_cells / count_rows / count_unique / count_where. Raises RefError for a bad reference."""
    kind = op["op"]
    if kind == "read_cell":
        ref = op["refs"][0]
        res = _from_reading(book.read_cell(ref["sheet"], ref["cell"]))
        sheet, cell = ref["sheet"], ref["cell"]
        here = book.raw_value(sheet, cell)
        alts = {s: book.raw_value(s, cell) if _inside(book, s, cell) else None for s in book.siblings(sheet)}
        alts = {s: _clean(v) for s, v in alts.items() if v != here}
        if alts:
            res["codes"] = sorted(set(res["codes"]) | {"VERSION_CONFLICT"})
            res["alternates"] = alts
        return res
    if kind == "sum_cells":
        readings = [book.read_cell(r["sheet"], r["cell"]) for r in op["refs"]]
        bad = next((r for r in readings if r.kind not in ("exact", "text_int")), None)
        if bad is not None:
            return _from_reading(bad)
        total = sum(r.number for r in readings)
        codes = (["TEXT_NUMBER"] if any(r.kind == "text_int" for r in readings) else []) \
            + (["ZERO_VALUE"] if total == 0 else []) + (["LARGE_VALUE"] if total > LARGE_VALUE else [])
        return _result("confirm" if "TEXT_NUMBER" in codes else "exact", total, codes)
    rg = op["range"]
    sheet, spec = rg["sheet"], rg["range"]
    cells = book.column_values(sheet, spec)
    if kind == "count_where":
        w = op["where"]
        wcells = book.column_values(w["sheet"], w["range"])
        if len(wcells) != len(cells):
            raise RefError("the 'where' range must be as tall as the counted range")
        rows = [r for (r, _), (_, wv) in zip(cells, wcells) if matches(wv, w["equals"], w["match"])]
    elif kind == "count_unique":
        distinct = {norm(v) for _, v in cells if v is not None and str(v).strip() != ""}
        return _result("exact", len(distinct), ["ZERO_VALUE"] if not distinct else [])
    else:                                                       # count_rows
        rows = [r for r, v in cells if v is not None and str(v).strip() != ""]
    n = len(rows)
    codes: list[str] = []
    extra: dict[str, Any] = {}
    if n == 0:
        codes.append("ZERO_VALUE")
    if n > LARGE_VALUE:
        codes.append("LARGE_VALUE")
    if want_rows and n >= 2:
        total, unique = book.row_stats(sheet, rows)
        if unique < total:
            codes.append("DUPLICATES")
            extra["unique_rows"] = unique
    hidden = book.hidden_rows(sheet, rows) if want_rows else 0
    if hidden:
        codes.append("HIDDEN_ROWS")
        extra["visible_rows"] = n - hidden
    if book.range_continues(sheet, spec):
        codes.append("RANGE_MAY_BE_SHORT")
    return _result("exact", n, codes, **extra)


def _client_label(book: ClientBook, item: dict[str, Any]) -> str | None:
    """The client's own words for this quantity, read by code: the label cell the AI named, or the text a
    count_where matched. Shown beside our row on the review screen so a swapped label is visible."""
    if item["op"] == "count_where" and item["where"]:
        return item["where"]["equals"][:120]
    ref = item.get("label_ref")
    if not ref:
        return None
    try:
        value = book.raw_value(ref["sheet"], ref["cell"])
    except RefError:
        return None
    text = proposal_excel_text(value)
    return text[:120] if text else None


def _inside(book: ClientBook, sheet: str, cell: str) -> bool:
    try:
        book.raw_value(sheet, cell)
        return True
    except RefError:
        return False


# --------------------------------------------------------------------------- partitions
def _run_partition(book: ClientBook, p: dict[str, Any]):
    """-> (rows per target, {value: rows} unassigned, {value: rows} excluded). Raises RefError / ValueError."""
    sheet, spec = p["range"]["sheet"], p["range"]["range"]
    cells = book.column_values(sheet, spec)
    owner: dict[str, str] = {}
    conf: dict[str, str] = {}
    for g in p["groups"]:
        for value in g["values"]:
            k = norm(value)
            if owner.setdefault(k, g["target"]) != g["target"]:
                raise ValueError(f"the value {value!r} is placed in two different rows")
        conf[g["target"]] = g["confidence"]
    excluded_keys = {norm(v) for v in p["excluded_values"]}
    rows: dict[str, list[int]] = {}
    kinds: dict[str, dict[str, list[Any]]] = {}
    unassigned: dict[str, list[Any]] = {}
    excluded: dict[str, list[Any]] = {}
    for r, v in cells:
        if v is None or str(v).strip() == "":
            continue
        k = norm(v)
        if k in owner:
            rows.setdefault(owner[k], []).append(r)
            kinds.setdefault(owner[k], {}).setdefault(k, [str(v).strip(), 0])[1] += 1
        elif k in excluded_keys:
            excluded.setdefault(k, [str(v).strip(), 0])[1] += 1
        else:
            unassigned.setdefault(k, [str(v).strip(), 0])[1] += 1
    kinds_by_target = {t: {a: n for a, n in d.values()} for t, d in kinds.items()}
    return (rows, {a: n for a, n in unassigned.values()}, {a: n for a, n in excluded.values()}, conf,
            kinds_by_target)


# --------------------------------------------------------------------------- the conversion
def convert(book: ClientBook, answer: dict[str, Any]) -> Conversion:
    """Apply the AI mapper's answer to the client's workbook. Raises AnswerError if the answer is malformed."""
    ans = validate_answer(answer)
    cfg = proposal_excel.load_map()
    conv = Conversion(path="ai")
    rows_of = _target_rows()

    if not ans["is_scoping_data"]:
        conv.cannot_map_file = True
        conv.cannot_map_reason = ans["cannot_map_reason"] or "The file has no scoping information."
        conv.warnings = ["CANNOT_MAP_FILE"]
        conv.blocking = [{"kind": "file", "code": "CANNOT_MAP_FILE", "text": conv.cannot_map_reason}]
        return conv
    if not (ans["quantities"] or ans["partitions"] or ans["ambiguous"] or ans["in_scope"] or ans["client"]):
        conv.cannot_map_file = True
        conv.cannot_map_reason = "The mapper found nothing in this file that fits our scoping sheet."
        conv.warnings = ["CANNOT_MAP_FILE"]
        conv.blocking = [{"kind": "file", "code": "CANNOT_MAP_FILE", "text": conv.cannot_map_reason}]
        return conv

    def refuse(item: str, why: str):
        conv.problems.append({"item": item, "why": why})

    # ---- quantities from single operations ------------------------------------------------------
    results: dict[str, dict[str, Any]] = {}
    sources: dict[str, list[tuple[str, str]]] = {}          # target -> single cells it reads
    seen_targets: dict[str, int] = {}
    for item in ans["quantities"]:
        seen_targets[item["target"]] = seen_targets.get(item["target"], 0) + 1
    for item in ans["quantities"]:
        t = item["target"]
        try:
            res = _run_op(book, item)
        except (RefError, ValueError) as err:
            refuse(t, str(err))
            res = _result("needs_value", None, ["BAD_REFERENCE"])
        sources[t] = [(r["sheet"], r["cell"]) for r in item["refs"]]
        label = _client_label(book, item)
        if label:
            res["client_label"] = label
            if label_contradicts(label, t):
                res["codes"] = sorted(set(res["codes"]) | {"LABEL_MISMATCH"})
        claim = item["expected_value"]
        has_value = res.get("value") is not None
        if claim is not None and (not has_value or _clean(claim) != res["value"]):
            res["codes"] = sorted(set(res["codes"]) | {"AI_DISAGREES"})
        if item["confidence"] != "certain":
            res["codes"] = sorted(set(res["codes"]) | {"AI_UNSURE"})
        results[t] = res

    # ---- partitions: the AI sorts distinct values of a column into our rows; code counts -----------
    part_rows: dict[str, list[tuple[str, int]]] = {}
    part_conf: dict[str, set[str]] = {}
    part_short: set[str] = set()
    part_kinds: dict[str, dict[str, int]] = {}
    bad_part_targets: set[str] = set()
    for p in ans["partitions"]:
        sheet, spec = p["range"]["sheet"], p["range"]["range"]
        try:
            rows, unassigned, excluded, conf, kinds = _run_partition(book, p)
            if book.range_continues(sheet, spec):
                part_short.update(g["target"] for g in p["groups"])
        except (RefError, ValueError) as err:
            refuse(f"partition {sheet}!{spec}", str(err))
            bad_part_targets.update(g["target"] for g in p["groups"])
            continue
        for t, rs in rows.items():
            part_rows.setdefault(t, []).extend((sheet, r) for r in rs)
        for t, d in kinds.items():
            for spelling, n in d.items():
                merged = part_kinds.setdefault(t, {})
                merged[spelling] = merged.get(spelling, 0) + n
        for t, c in conf.items():
            part_conf.setdefault(t, set()).add(c)
        conv.unassigned += [{"sheet": sheet, "value": v, "rows": n} for v, n in unassigned.items()]
        conv.excluded += [{"sheet": sheet, "value": v, "rows": n} for v, n in excluded.items()]
        r1, r2 = _span(spec)
        for key, n in book.repeated_ids(sheet, r1, r2).items():
            conv.repeated_ids[key] = {"names": n}
    conv.unassigned.sort(key=lambda u: (u["sheet"], -u["rows"], u["value"]))
    conv.excluded.sort(key=lambda u: (u["sheet"], -u["rows"], u["value"]))
    for t, rows in part_rows.items():
        codes: list[str] = []
        extra: dict[str, Any] = {}
        total = unique = hidden = 0
        for sheet in sorted({s for s, _ in rows}):
            rs = [r for s, r in rows if s == sheet]
            n, u = book.row_stats(sheet, rs)
            total, unique = total + n, unique + u
            hidden += book.hidden_rows(sheet, rs)
        if unique < total:
            codes.append("DUPLICATES")
            extra["unique_rows"] = unique
        if hidden:
            codes.append("HIDDEN_ROWS")
            extra["visible_rows"] = len(rows) - hidden
        if any(c != "certain" for c in part_conf[t]):
            codes.append("AI_UNSURE")
        if t in part_short:
            codes.append("RANGE_MAY_BE_SHORT")
        if len(rows) > LARGE_VALUE:
            codes.append("LARGE_VALUE")
        res = _result("exact", len(rows), codes, **extra)
        # the client's own kinds behind this row, counted by code: "Router 8, LLB 1, ..." (review screen)
        res["kinds"] = dict(sorted(part_kinds.get(t, {}).items(), key=lambda kv: (-kv[1], kv[0])))
        if t in results or t in bad_part_targets:
            results[t] = _result("needs_value", None, ["TARGET_TWICE"])
            refuse(t, "answered by both a quantity and a partition")
        else:
            results[t] = res
    for t in bad_part_targets:
        results.setdefault(t, _result("needs_value", None, ["BAD_PARTITION"]))
    for t, n in seen_targets.items():
        if n > 1:
            results[t] = _result("needs_value", None, ["TARGET_TWICE"])
            refuse(t, "the same target was answered more than once")

    # ---- one source cell may feed only one target -------------------------------------------------
    uses: dict[tuple[str, str], list[str]] = {}
    for t, cells in sources.items():
        for c in cells:
            uses.setdefault(c, []).append(t)
    amb_cells = {(r["sheet"], r["cell"]): i for i, a in enumerate(ans["ambiguous"]) for r in a["refs"]}
    for c, ts in uses.items():
        if len(ts) > 1 or c in amb_cells:
            for t in ts:
                results[t] = _result("needs_value", None, ["DOUBLE_USE"])
                refuse(t, f"the cell {c[0]}!{c[1]} feeds more than one place")

    # ---- cross-checks (summary vs detail, Total row vs parts) ------------------------------------
    for x in ans["cross_checks"]:
        try:
            xr = _run_op(book, x, want_rows=False)
        except (RefError, ValueError) as err:
            refuse("cross-check " + ",".join(x["targets"]), str(err))
            continue
        if xr.get("value") is None:
            refuse("cross-check " + ",".join(x["targets"]), "the checking cell holds no usable number")
            continue
        computed = sum(results[t]["value"] for t in x["targets"]
                       if t in results and results[t]["status"] in ("exact", "confirm"))
        if xr["value"] != computed:
            for t in x["targets"]:
                if t in results:
                    results[t]["codes"] = sorted(set(results[t]["codes"]) | {"TOTAL_MISMATCH"})
                    results[t]["claimed_total"] = xr["value"]
                    results[t]["computed_total"] = computed

    # ---- final status -----------------------------------------------------------------------------
    for t, res in results.items():
        if res["status"] == "exact" and set(res["codes"]) & CONFIRM_CODES:
            res["status"] = "confirm"
        if res["status"] in ("exact", "confirm") and res.get("value") is None:
            res["status"] = "needs_value"
    conv.quantities = dict(sorted(results.items(), key=lambda kv: int(kv[0][1:])))

    # ---- choices ------------------------------------------------------------------------------------
    for a in ans["ambiguous"]:
        first = a["refs"][0]
        source = f"{first['sheet']}!{first['cell']}"
        try:
            reading = book.read_cell(first["sheet"], first["cell"])
        except RefError as err:
            refuse(source, str(err))
            continue
        candidates = [t for t in a["candidate_targets"] if t not in conv.quantities]
        if not candidates:
            refuse(source, "every candidate row is already filled directly")
            continue
        ch: dict[str, Any] = {"source": source, "kind": a["kind"], "candidate_targets": candidates,
                              "value": reading.number if a["kind"] == "coarse_category"
                              and reading.kind in ("exact", "text_int") else None,
                              "codes": [CHOICE_CODES[a["kind"]]]}
        if a["kind"] == "multiple_numbers":
            ch["numbers"] = list(reading.numbers)
        conv.choices.append(ch)

    # ---- in scope -----------------------------------------------------------------------------------
    accepted = {t: q["value"] for t, q in conv.quantities.items() if q["status"] in ("exact", "confirm")}
    types = {t["key"]: t for t in cfg["types"]}
    free_types = {t["key"] for t in cfg["types_without_matrix_rows"]}
    for s in ans["in_scope"]:
        key = s["type"]
        try:
            evidence_ok = any(norm(book.raw_value(r["sheet"], r["cell"])) for r in s["evidence"])
        except RefError as err:
            refuse(f"in scope {key}", str(err))
            continue
        if not evidence_ok:
            refuse(f"in scope {key}", "no evidence cell holds anything")
            continue
        codes: list[str] = []
        if s["basis"] == "from_quantity":
            if key in OVERLAPPING_TYPES or key in free_types:
                refuse(f"in scope {key}", "this assessment is switched on only when the client states it")
                continue
            if not any(accepted.get(f"D{r}", 0) > 0 for r in types[key]["rows"]):
                refuse(f"in scope {key}", "no accepted quantity in its rows")
                continue
            codes.append("IN_SCOPE_DERIVED")
        if s["confidence"] != "certain":
            codes.append("AI_UNSURE")
        conv.in_scope[key] = {"basis": s["basis"], "codes": codes}

    # ---- client -------------------------------------------------------------------------------------
    for c in ans["client"]:
        name = c["field"]
        if name in conv.client:
            continue
        try:
            raw = book.raw_value(c["ref"]["sheet"], c["ref"]["cell"])
        except RefError as err:
            refuse(f"client {name}", str(err))
            continue
        text = proposal_excel_text(raw)
        if text is None or text in cfg["placeholders"]:
            continue
        conv.client[name] = text[:300]
        if name in cfg["date_fields"] and isinstance(raw, str):
            conv.client_flags[name] = ["TEXT_DATE"]

    # ---- sheets, unused numbers, file-level warnings ------------------------------------------------
    used = [s for s in ans["sheets_used"] if s in book.sheetnames]
    for s in ans["sheets_used"]:
        if s not in book.sheetnames:
            refuse(f"sheet {s}", "does not exist")
    conv.ignored_sheets = [s["sheet"] for s in ans["sheets_ignored"]]
    conv.unmapped_numbers = _unused_numbers(book, ans, used)
    w = conv.warnings
    if conv.unmapped_numbers:
        w.append("UNMAPPED_NUMBERS")
    if book.hidden_sheet_with_numbers():
        w.append("HIDDEN_SHEET")
    if book.injection_suspected():
        w.append("INJECTION_SUSPECTED")
    if book.oversized(used):
        w.append("TRUNCATED_INPUT")
    if "client_organization_name" not in conv.client:
        w.append("CLIENT_NAME_MISSING")
    if conv.unassigned:
        w.append("UNASSIGNED_VALUES")
    if conv.excluded:
        w.append("EXCLUDED_VALUES")
    if conv.repeated_ids:
        w.append("REPEATED_ID")
    conv.warnings = sorted(set(w))
    _finish(conv, cfg, rows_of)
    return conv


def proposal_excel_text(raw: Any) -> str | None:
    """A client cell as plain text for our Cover Page (dates as ISO). None if empty."""
    import datetime as dt
    if raw is None:
        return None
    if isinstance(raw, dt.datetime):
        return raw.date().isoformat()
    if isinstance(raw, dt.date):
        return raw.isoformat()
    if isinstance(raw, float) and raw.is_integer():
        raw = int(raw)
    text = str(raw).strip()
    return text or None


def _unused_numbers(book: ClientBook, ans: dict[str, Any], used: list[str]) -> list[str]:
    from openpyxl.utils.cell import range_boundaries
    cells: set[tuple[str, str]] = set()
    ranges: list[tuple[str, tuple[int, int, int, int]]] = []

    def add_ref(r):
        cells.add((r["sheet"], r["cell"]))

    for q in ans["quantities"] + ans["cross_checks"]:
        for r in q["refs"]:
            add_ref(r)
        for part in (q["range"], q["where"]):
            if part:
                ranges.append((part["sheet"], range_boundaries(part["range"])))
    for p in ans["partitions"]:
        ranges.append((p["range"]["sheet"], range_boundaries(p["range"]["range"])))
    for c in ans["client"]:
        add_ref(c["ref"])
    for s in ans["in_scope"]:
        for r in s["evidence"]:
            add_ref(r)
    for a in ans["ambiguous"]:
        for r in a["refs"]:
            add_ref(r)
    out: list[str] = []
    for name in used:
        ws = book.v[name]
        skip = book.index_columns(name)
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, bool) or not isinstance(v, (int, float)):
                    continue
                if c.column in skip or (name, c.coordinate) in cells:
                    continue
                if any(n == name and r1 <= c.row <= r2 and c1 <= c.column <= c2 for n, (c1, r1, c2, r2) in ranges):
                    continue
                out.append(f"{name}!{c.coordinate}")
    return out


def _finish(conv: Conversion, cfg: dict[str, Any], rows_of: dict[str, list[str]]) -> None:
    """Block totals (what the existing reader will compute), what blocks building, what needs a check."""
    values = {t: q["value"] for t, q in conv.quantities.items()
              if q["status"] in ("exact", "confirm") and q.get("value") is not None}
    for t in cfg["types"]:
        if t["key"] in conv.in_scope:
            nums = [n for n in (values.get(f"D{r}", 0) for r in t["rows"]) if n > 0]
            conv.block_totals[t["key"]] = {"count": len(nums), "quantity": _clean(sum(nums))}
    for t in cfg["types_without_matrix_rows"]:
        if t["key"] in conv.in_scope:
            conv.block_totals[t["key"]] = {"count": t["default_count"], "quantity": t["default_quantity"]}

    live_rows = {f"D{r}" for t in cfg["types"] if t["key"] in conv.in_scope for r in t["rows"]}
    for target, q in conv.quantities.items():
        codes = set(q["codes"])
        if q["status"] == "confirm":
            conv.to_check.append(target)
        in_play = target in live_rows
        if in_play and q["status"] == "needs_value":
            conv.blocking.append({"kind": "quantity", "target": target, "code": (q["codes"] or ["NO_VALUE"])[0],
                                  "text": "The client's figure cannot be turned into a safe number: type it."})
        for code in sorted(codes & BLOCKING_QUANTITY_CODES):
            if in_play or q["status"] != "needs_value":
                conv.blocking.append({"kind": "quantity", "target": target, "code": code,
                                      "text": "Resolve this before the proposal is built."})
    for ch in conv.choices:
        conv.blocking.append({"kind": "choice", "target": ch["source"], "code": ch["codes"][0],
                              "text": "Choose which of our rows this belongs to."})
    for code in conv.warnings:
        if code in BLOCKING_FILE_WARNINGS:
            conv.blocking.append({"kind": "file", "code": code, "text": code})
    # de-duplicate while keeping order
    seen, unique = set(), []
    for b in conv.blocking:
        k = (b["kind"], b.get("target"), b["code"])
        if k not in seen:
            seen.add(k)
            unique.append(b)
    conv.blocking = unique


# --------------------------------------------------------------------------- our own sheet
def is_own_template(path: Path) -> bool:
    return proposal_excel.parse_scoping_workbook(path).ok


def convert_own_template(book: ClientBook, path: Path) -> Conversion:
    """The client sent OUR sheet filled in: read it with the existing reader. The AI is never called."""
    cfg = proposal_excel.load_map()
    parsed = proposal_excel.parse_scoping_workbook(path)
    conv = Conversion(path="own_template")
    conv.client = {k: v for k, v in parsed.client.items() if v}
    if parsed.reference_no:
        conv.client["engagement_reference_no"] = parsed.reference_no
    for warning in parsed.warnings:
        if warning.startswith("date_not_real_date"):
            coord = warning.split("!")[1].split("=")[0]
            for name, cell in cfg["client_cells"].items():
                if cell == coord:
                    conv.client_flags[name] = ["TEXT_DATE"]
    matrix = cfg["sheets"]["matrix"]
    for t in cfg["types"]:
        for r in t["rows"]:
            try:
                reading = book.read_cell(matrix, f"D{r}")
            except RefError:
                continue
            if reading.kind == "blank":
                continue
            conv.quantities[f"D{r}"] = _from_reading(reading)
    conv.quantities = dict(sorted(conv.quantities.items(), key=lambda kv: int(kv[0][1:])))
    cover = book.v[cfg["sheets"]["cover"]]
    yes = set(cfg["yes_tokens"])
    for t in cfg["types"] + cfg["types_without_matrix_rows"]:
        v = cover[t["cover_cell"]].value
        if v is not None and not isinstance(v, bool) and str(v).strip().lower() in yes:
            conv.in_scope[t["key"]] = {"basis": "stated", "codes": []}
    if "client_organization_name" not in conv.client:
        conv.warnings.append("CLIENT_NAME_MISSING")
    _finish(conv, cfg, _target_rows())
    return conv


# --------------------------------------------------------------------------- the front door
def convert_file(path: str | Path, mapper: Mapper | None = None) -> Conversion:
    """Safety checks -> own sheet? -> the AI mapper -> strict conversion. Fails closed: never a partial guess."""
    path = Path(path)
    try:
        book = open_book(path)
    except ConvertError as err:
        conv = Conversion(path="reject", cannot_map_file=True, warnings=["CANNOT_MAP_FILE"],
                          cannot_map_reason=str(err), errors={path.name: err.code})
        conv.blocking = [{"kind": "file", "code": err.code, "text": str(err)}]
        return conv
    if is_own_template(path):
        return convert_own_template(book, path)
    if mapper is None:
        return _fail_closed(path, "ai_unavailable", "No mapper is configured.")
    try:
        answer = mapper(book)
    except Exception as exc:                                    # network, timeout, refusal ...
        return _fail_closed(path, "ai_unavailable", type(exc).__name__)
    try:
        return convert(book, answer)
    except AnswerError as err:
        return _fail_closed(path, "ai_answer_invalid", str(err)[:200])


def _fail_closed(path: Path, code: str, detail: str) -> Conversion:
    conv = Conversion(path="ai", cannot_map_file=True, warnings=["CANNOT_MAP_FILE"],
                      cannot_map_reason=f"{code}: {detail}")
    conv.errors = {path.name: code}
    conv.blocking = [{"kind": "file", "code": code, "text": detail}]
    return conv
