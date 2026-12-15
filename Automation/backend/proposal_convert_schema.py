"""
The ONE thing the AI mapper may return, and a strict validator for it (docs/EXCEL_CONVERTER_PLAN.md).

The answer never carries a number the program trusts. It names cells, ranges and one of a few fixed operations;
proposal_convert.py reads and counts them. Anything that does not fit this shape is refused as a whole
(AnswerError) and the conversion fails closed.

`build_schema()` is the JSON Schema handed to OpenAI structured outputs and used by the tests;
`validate_answer()` enforces the same rules without needing the jsonschema package.
"""
from __future__ import annotations

import re
from typing import Any

import proposal_excel

OPS = ["read_cell", "sum_cells", "count_rows", "count_unique", "count_where"]
CONFIDENCE = ["certain", "likely", "unsure"]
AMBIGUOUS_KINDS = ["coarse_category", "multiple_numbers", "cidr", "unclear_label", "other"]
MATCH_MODES = ["equals", "contains", "starts_with"]
BASES = ["stated", "from_quantity"]
CELL_PATTERN = r"^[A-Z]{1,3}[1-9][0-9]{0,6}$"
RANGE_PATTERN = r"^[A-Z]{1,3}[1-9][0-9]{0,6}:[A-Z]{1,3}[1-9][0-9]{0,6}$"
_CELL, _RANGE = re.compile(CELL_PATTERN), re.compile(RANGE_PATTERN)


class AnswerError(ValueError):
    """The AI's answer does not have the required shape."""


def _cfg() -> dict[str, Any]:
    cfg = proposal_excel.load_map()
    rows = sorted({r for t in cfg["types"] for r in t["rows"]})
    return {
        "client_fields": list(cfg["client_cells"]),
        "type_keys": [t["key"] for t in cfg["types"]] + [t["key"] for t in cfg["types_without_matrix_rows"]],
        "targets": [f"D{r}" for r in rows],
    }


# --------------------------------------------------------------------------- JSON Schema
def build_schema() -> dict[str, Any]:
    c = _cfg()
    ref = {"type": "object", "additionalProperties": False, "required": ["sheet", "cell"],
           "properties": {"sheet": {"type": "string", "maxLength": 120},
                          "cell": {"type": "string", "pattern": CELL_PATTERN}}}
    rng = {"type": ["object", "null"], "additionalProperties": False, "required": ["sheet", "range"],
           "properties": {"sheet": {"type": "string", "maxLength": 120},
                          "range": {"type": "string", "pattern": RANGE_PATTERN}}}
    where = {"type": ["object", "null"], "additionalProperties": False,
             "required": ["sheet", "range", "equals", "match"],
             "properties": {"sheet": {"type": "string", "maxLength": 120},
                            "range": {"type": "string", "pattern": RANGE_PATTERN},
                            "equals": {"type": "string", "maxLength": 120},
                            "match": {"enum": MATCH_MODES}}}
    target = {"enum": c["targets"]}
    conf = {"enum": CONFIDENCE}
    source = {"op": {"enum": OPS}, "refs": {"type": "array", "items": ref, "maxItems": 40},
              "range": rng, "where": where}
    partition = {
        "type": "object", "additionalProperties": False,
        "required": ["range", "groups", "excluded_values", "note"],
        "properties": {
            "range": {"type": "object", "additionalProperties": False, "required": ["sheet", "range"],
                      "properties": {"sheet": {"type": "string", "maxLength": 120},
                                     "range": {"type": "string", "pattern": RANGE_PATTERN}}},
            "groups": {"type": "array", "minItems": 1, "maxItems": 12, "items": {
                "type": "object", "additionalProperties": False, "required": ["target", "values", "confidence"],
                "properties": {"target": target,
                               "values": {"type": "array", "minItems": 1, "maxItems": 60,
                                          "items": {"type": "string", "maxLength": 120}},
                               "confidence": conf}}},
            "excluded_values": {"type": "array", "maxItems": 60, "items": {"type": "string", "maxLength": 120}},
            "note": {"type": "string", "maxLength": 200}}}
    return {
        "$schema": "http://json-schema.org/draft-07/schema#",
        "title": "Mapper answer v1",
        "type": "object", "additionalProperties": False,
        "required": ["schema_version", "is_scoping_data", "cannot_map_reason", "sheets_used",
                     "sheets_ignored", "client", "in_scope", "quantities", "partitions", "ambiguous",
                     "cross_checks"],
        "properties": {
            "schema_version": {"const": 1},
            "is_scoping_data": {"type": "boolean"},
            "cannot_map_reason": {"type": ["string", "null"], "maxLength": 400},
            "sheets_used": {"type": "array", "items": {"type": "string", "maxLength": 120}, "maxItems": 60},
            "sheets_ignored": {"type": "array", "maxItems": 200, "items": {
                "type": "object", "additionalProperties": False, "required": ["sheet", "reason"],
                "properties": {"sheet": {"type": "string", "maxLength": 120},
                               "reason": {"type": "string", "maxLength": 200}}}},
            "client": {"type": "array", "maxItems": len(c["client_fields"]), "items": {
                "type": "object", "additionalProperties": False, "required": ["field", "ref", "confidence"],
                "properties": {"field": {"enum": c["client_fields"]}, "ref": ref, "confidence": conf}}},
            "in_scope": {"type": "array", "maxItems": len(c["type_keys"]), "items": {
                "type": "object", "additionalProperties": False,
                "required": ["type", "basis", "evidence", "confidence"],
                "properties": {"type": {"enum": c["type_keys"]}, "basis": {"enum": BASES},
                               "evidence": {"type": "array", "items": ref, "maxItems": 5},
                               "confidence": conf}}},
            "quantities": {"type": "array", "maxItems": len(c["targets"]), "items": {
                "type": "object", "additionalProperties": False,
                "required": ["target", "op", "refs", "range", "where", "label_ref", "expected_value", "confidence",
                             "note"],
                "properties": {"target": target, **source,
                               "label_ref": {"type": ["object", "null"], "additionalProperties": False,
                                             "required": ["sheet", "cell"], "properties": ref["properties"]},
                               "expected_value": {"type": ["number", "null"]},
                               "confidence": conf, "note": {"type": "string", "maxLength": 200}}}},
            "partitions": {"type": "array", "maxItems": 20, "items": partition},
            "ambiguous": {"type": "array", "maxItems": 40, "items": {
                "type": "object", "additionalProperties": False,
                "required": ["kind", "refs", "candidate_targets", "reason"],
                "properties": {"kind": {"enum": AMBIGUOUS_KINDS},
                               "refs": {"type": "array", "items": ref, "maxItems": 10},
                               "candidate_targets": {"type": "array", "items": target, "maxItems": 12},
                               "reason": {"type": "string", "maxLength": 200}}}},
            "cross_checks": {"type": "array", "maxItems": 40, "items": {
                "type": "object", "additionalProperties": False,
                "required": ["targets", "op", "refs", "range", "where"],
                "properties": {"targets": {"type": "array", "items": target, "minItems": 1, "maxItems": 12},
                               **source}}},
        },
    }


# --------------------------------------------------------------------------- strict validator
def _fail(path: str, why: str):
    raise AnswerError(f"{path}: {why}")


def _dict(v, path: str, required: list[str]) -> dict:
    if not isinstance(v, dict):
        _fail(path, "must be an object")
    missing = [k for k in required if k not in v]
    extra = [k for k in v if k not in required]
    if missing or extra:
        _fail(path, f"missing {missing} / unexpected {extra}")
    return v


def _list(v, path: str, limit: int, minimum: int = 0) -> list:
    if not isinstance(v, list) or len(v) > limit or len(v) < minimum:
        _fail(path, f"must be a list of {minimum} to {limit} items")
    return v


def _str(v, path: str, limit: int) -> str:
    if not isinstance(v, str) or len(v) > limit:
        _fail(path, f"must be text of at most {limit} characters")
    return v


def _enum(v, path: str, allowed: list[str]) -> str:
    if not isinstance(v, str) or v not in allowed:
        _fail(path, f"must be one of {allowed[:6]}{'...' if len(allowed) > 6 else ''}")
    return v


def _ref(v, path: str) -> dict:
    d = _dict(v, path, ["sheet", "cell"])
    _str(d["sheet"], path + ".sheet", 120)
    if not isinstance(d["cell"], str) or not _CELL.match(d["cell"]):
        _fail(path + ".cell", "not a cell address")
    return d


def _range(v, path: str, nullable: bool) -> dict | None:
    if v is None and nullable:
        return None
    d = _dict(v, path, ["sheet", "range"])
    _str(d["sheet"], path + ".sheet", 120)
    if not isinstance(d["range"], str) or not _RANGE.match(d["range"]):
        _fail(path + ".range", "not a range address")
    return d


def _where(v, path: str) -> dict | None:
    if v is None:
        return None
    d = _dict(v, path, ["sheet", "range", "equals", "match"])
    _range({"sheet": d["sheet"], "range": d["range"]}, path, False)
    _str(d["equals"], path + ".equals", 120)
    _enum(d["match"], path + ".match", MATCH_MODES)
    return d


def _source(d: dict, path: str) -> None:
    _enum(d["op"], path + ".op", OPS)
    for i, r in enumerate(_list(d["refs"], path + ".refs", 40)):
        _ref(r, f"{path}.refs[{i}]")
    _range(d["range"], path + ".range", True)
    _where(d["where"], path + ".where")
    op = d["op"]
    if op in ("read_cell", "sum_cells"):
        if not d["refs"] or d["range"] is not None or d["where"] is not None:
            _fail(path, f"{op} needs cells and no range")
        if op == "read_cell" and len(d["refs"]) != 1:
            _fail(path, "read_cell reads exactly one cell")
    else:
        if d["refs"] or d["range"] is None:
            _fail(path, f"{op} needs a range and no single cells")
        if (op == "count_where") != (d["where"] is not None):
            _fail(path, "only count_where has a 'where'")


def validate_answer(obj: Any) -> dict[str, Any]:
    """Return the answer unchanged if it has exactly the required shape, else raise AnswerError."""
    c = _cfg()
    a = _dict(obj, "answer", ["schema_version", "is_scoping_data", "cannot_map_reason", "sheets_used",
                               "sheets_ignored", "client", "in_scope", "quantities", "partitions",
                               "ambiguous", "cross_checks"])
    if a["schema_version"] != 1 or isinstance(a["schema_version"], bool):
        _fail("schema_version", "must be 1")
    if not isinstance(a["is_scoping_data"], bool):
        _fail("is_scoping_data", "must be true or false")
    if a["cannot_map_reason"] is not None:
        _str(a["cannot_map_reason"], "cannot_map_reason", 400)
    for i, s in enumerate(_list(a["sheets_used"], "sheets_used", 60)):
        _str(s, f"sheets_used[{i}]", 120)
    for i, s in enumerate(_list(a["sheets_ignored"], "sheets_ignored", 200)):
        d = _dict(s, f"sheets_ignored[{i}]", ["sheet", "reason"])
        _str(d["sheet"], f"sheets_ignored[{i}].sheet", 120)
        _str(d["reason"], f"sheets_ignored[{i}].reason", 200)
    for i, s in enumerate(_list(a["client"], "client", len(c["client_fields"]))):
        p = f"client[{i}]"
        d = _dict(s, p, ["field", "ref", "confidence"])
        _enum(d["field"], p + ".field", c["client_fields"])
        _ref(d["ref"], p + ".ref")
        _enum(d["confidence"], p + ".confidence", CONFIDENCE)
    for i, s in enumerate(_list(a["in_scope"], "in_scope", len(c["type_keys"]))):
        p = f"in_scope[{i}]"
        d = _dict(s, p, ["type", "basis", "evidence", "confidence"])
        _enum(d["type"], p + ".type", c["type_keys"])
        _enum(d["basis"], p + ".basis", BASES)
        for j, r in enumerate(_list(d["evidence"], p + ".evidence", 5)):
            _ref(r, f"{p}.evidence[{j}]")
        _enum(d["confidence"], p + ".confidence", CONFIDENCE)
    for i, s in enumerate(_list(a["quantities"], "quantities", len(c["targets"]))):
        p = f"quantities[{i}]"
        d = _dict(s, p, ["target", "op", "refs", "range", "where", "label_ref", "expected_value", "confidence",
                         "note"])
        _enum(d["target"], p + ".target", c["targets"])
        _source(d, p)
        if d["label_ref"] is not None:
            _ref(d["label_ref"], p + ".label_ref")
        ev = d["expected_value"]
        if ev is not None and (isinstance(ev, bool) or not isinstance(ev, (int, float))):
            _fail(p + ".expected_value", "must be a number or null")
        _enum(d["confidence"], p + ".confidence", CONFIDENCE)
        _str(d["note"], p + ".note", 200)
    for i, s in enumerate(_list(a["partitions"], "partitions", 20)):
        p = f"partitions[{i}]"
        d = _dict(s, p, ["range", "groups", "excluded_values", "note"])
        _range(d["range"], p + ".range", False)
        for j, g in enumerate(_list(d["groups"], p + ".groups", 12, 1)):
            q = f"{p}.groups[{j}]"
            gd = _dict(g, q, ["target", "values", "confidence"])
            _enum(gd["target"], q + ".target", c["targets"])
            for k, v in enumerate(_list(gd["values"], q + ".values", 60, 1)):
                _str(v, f"{q}.values[{k}]", 120)
            _enum(gd["confidence"], q + ".confidence", CONFIDENCE)
        for k, v in enumerate(_list(d["excluded_values"], p + ".excluded_values", 60)):
            _str(v, f"{p}.excluded_values[{k}]", 120)
        _str(d["note"], p + ".note", 200)
    for i, s in enumerate(_list(a["ambiguous"], "ambiguous", 40)):
        p = f"ambiguous[{i}]"
        d = _dict(s, p, ["kind", "refs", "candidate_targets", "reason"])
        _enum(d["kind"], p + ".kind", AMBIGUOUS_KINDS)
        for j, r in enumerate(_list(d["refs"], p + ".refs", 10, 1)):
            _ref(r, f"{p}.refs[{j}]")
        for j, t in enumerate(_list(d["candidate_targets"], p + ".candidate_targets", 12)):
            _enum(t, f"{p}.candidate_targets[{j}]", c["targets"])
        _str(d["reason"], p + ".reason", 200)
    for i, s in enumerate(_list(a["cross_checks"], "cross_checks", 40)):
        p = f"cross_checks[{i}]"
        d = _dict(s, p, ["targets", "op", "refs", "range", "where"])
        for j, t in enumerate(_list(d["targets"], p + ".targets", 12, 1)):
            _enum(t, f"{p}.targets[{j}]", c["targets"])
        _source(d, p)
    return a
