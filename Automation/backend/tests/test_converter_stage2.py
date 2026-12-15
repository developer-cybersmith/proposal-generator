"""
Stage 2 of the Excel converter (docs/EXCEL_CONVERTER_PLAN.md): reader, executor, validators, writer, round trip.

No AI is involved. Every corpus case is converted with its SCRIPTED answer (what a perfect AI would say) and the result
must equal the expected file exactly: same statuses, numbers, reason codes, choices and warnings. The mapper handed to
the converter is a plain function, so a test that reaches for the network or an AI client could not even run.
"""
from __future__ import annotations

import copy
import json
from pathlib import Path

import openpyxl
import pytest

import proposal_convert as pc
import proposal_convert_read as pr
import proposal_convert_schema as ps
import proposal_convert_write as pw
from proposal_convert_read import ConvertError

TEMPLATE = Path(__file__).resolve().parents[3] / "css_scoping_testset" / "template.xlsx"
EXTRAS = ("raw", "candidates", "numbers", "unique_rows", "visible_rows", "alternates", "claimed_total",
          "computed_total")


def _load(corpus: Path):
    cases = []
    for f in sorted((corpus / "expected").glob("*.json")):
        exp = json.loads(f.read_text(encoding="utf-8"))
        ai_file = corpus / "ai_scripted" / f.name
        ai = json.loads(ai_file.read_text(encoding="utf-8")) if ai_file.is_file() else None
        path = Path(exp["source_path"]) if exp["local"] else corpus / "cases" / exp["files"][0]
        if exp["path"] != "reject" and not path.is_file():
            continue                                         # a real client file not on this machine
        cases.append((exp, ai, path))
    return cases


@pytest.fixture(scope="module")
def cases(converter_corpus):
    return _load(converter_corpus)


def _norm_q(q: dict) -> dict:
    out = {"status": q["status"], "codes": sorted(q["codes"])}
    if "value" in q:
        out["value"] = q["value"]
    for k in EXTRAS:
        if k in q:
            out[k] = q[k]
    return out


def _never_called(book):                                      # the own sheet must not reach the AI
    raise AssertionError("the AI mapper was called")


def _convert(exp, ai, path):
    mapper = _never_called if ai is None else (lambda book: copy.deepcopy(ai))
    return pc.convert_file(path, mapper)


def test_every_corpus_case_converts_exactly(cases):
    problems = []
    for exp, ai, path in cases:
        if exp["path"] == "reject":
            continue
        conv = _convert(exp, ai, path)
        label = f"{exp['id']} {exp['name']}"
        assert conv.path == exp["path"], label
        got_q = {t: _norm_q(q) for t, q in conv.quantities.items()}
        want_q = {t: _norm_q(q) for t, q in exp["quantities"].items()}
        checks = {
            "quantities": (got_q, want_q),
            "choices": (sorted(({**c, "codes": sorted(c["codes"])} for c in conv.choices), key=lambda c: c["source"]),
                        sorted(({**c, "codes": sorted(c["codes"])} for c in exp["choices"]), key=lambda c: c["source"])),
            "in_scope": ({k: {**v, "codes": sorted(v["codes"])} for k, v in conv.in_scope.items()},
                         {k: {**v, "codes": sorted(v["codes"])} for k, v in exp["in_scope"].items()}),
            "client": (conv.client, exp["client"]),
            "client_flags": (conv.client_flags, exp["client_flags"]),
            "warnings": (sorted(conv.warnings), sorted(exp["warnings"])),
            "unmapped_numbers": (conv.unmapped_numbers, exp["unmapped_numbers"]),
            "unassigned": (conv.unassigned, sorted(exp["unassigned"], key=lambda u: (u["sheet"], -u["rows"], u["value"]))),
            "repeated_ids": (conv.repeated_ids, exp["repeated_ids"]),
            "ignored_sheets": (sorted(conv.ignored_sheets), sorted(exp["ignored_sheets"])),
            "cannot_map_file": (conv.cannot_map_file, exp["cannot_map_file"]),
            "block_totals": (conv.block_totals, exp["block_totals"]),
        }
        for name, (got, want) in checks.items():
            if got != want:
                problems.append(f"{label} / {name}:\n   got  {got}\n   want {want}")
    assert not problems, "\n".join(problems)


def test_unreadable_files_are_refused_with_the_right_code_and_no_ai(cases):
    seen = 0
    for exp, ai, path in cases:
        if exp["path"] != "reject":
            continue
        for name, code in exp["errors"].items():
            conv = pc.convert_file(path.parent / name, _never_called)
            assert conv.path == "reject" and conv.cannot_map_file and not conv.can_build
            assert conv.errors == {name: code}
            assert "CANNOT_MAP_FILE" in conv.warnings
            seen += 1
    assert seen == 5


def test_every_converted_sheet_reads_back_identically(cases, tmp_path):
    """Write each proposed result into a copy of our blank sheet; the existing reader must report the same."""
    done = 0
    for exp, ai, path in cases:
        if exp["path"] == "reject" or exp["cannot_map_file"] or not exp["in_scope"]:
            continue
        conv = _convert(exp, ai, path)
        out = pw.write_converted(conv, TEMPLATE, tmp_path / f"{exp['id']}.xlsx")
        assert pw.round_trip(conv, out) == [], exp["name"]
        done += 1
    assert done >= 25


def test_the_own_sheet_skips_the_ai_and_a_shifted_copy_does_not(cases):
    by_id = {exp["id"]: (exp, ai, path) for exp, ai, path in cases}
    own = pc.convert_file(by_id["01"][2], _never_called)
    assert own.path == "own_template"
    shifted = pc.convert_file(by_id["02"][2], lambda book: copy.deepcopy(by_id["02"][1]))
    assert shifted.path == "ai"
    assert {t: q["value"] for t, q in shifted.quantities.items()} == {"D55": 8, "D57": 5, "D62": 1, "D63": 1}


def test_a_real_client_sheet_total_is_every_row_of_the_list(cases):
    """Cases 31 and 32 (local only): the counts add up to the rows of the client's list."""
    totals = {exp["id"]: sum(q["value"] for q in pc.convert_file(path, lambda b, ai=ai: copy.deepcopy(ai))
                             .quantities.values()) for exp, ai, path in cases if exp["id"] in ("31", "32")}
    for case_id, rows in (("31", 68), ("32", 137)):
        if case_id in totals:
            assert totals[case_id] == rows


# --------------------------------------------------------------------------- reading one cell strictly
@pytest.mark.parametrize("value, kind, number", [
    (12, "exact", 12), (7.0, "exact", 7), (0, "exact", 0), ("1,200", "text_int", 1200), ("1,20,000", "text_int", 120000),
    ("120 servers", "text_int", 120), ("45", "text_int", 45), ("100+", "text", None), ("~50", "text", None),
    ("approx 120", "text", None), ("ten", "text", None), ("TBD", "text", None), ("50-60", "range", None),
    ("2 firewalls & 3 switches", "multi", None), (2.5, "not_whole", None), (-3, "negative", None),
    (True, "text", None), (None, "blank", None), ("   ", "blank", None), ("10.10.0.0/24", "multi", None),
    ("x" * 5000, "text", None), ("9" * 6000, "text", None), (float("nan"), "not_whole", None),
])
def test_reading_a_cell_never_guesses(value, kind, number):
    r = pr.read_value(value)
    assert r.kind == kind and r.number == number


def test_a_formula_with_no_stored_result_is_reported_not_calculated():
    r = pr.read_value(None, "=20+14")
    assert r.kind == "formula" and r.raw == "=20+14" and r.number is None


# --------------------------------------------------------------------------- safety of the answer
def _workbook(tmp_path, rows, name="client.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Scope"
    for r in rows:
        ws.append(r)
    path = tmp_path / name
    wb.save(path)
    return path


def _answer(**kw):
    base = {"schema_version": 1, "is_scoping_data": True, "cannot_map_reason": None, "sheets_used": ["Scope"],
            "sheets_ignored": [], "client": [], "in_scope": [], "quantities": [], "partitions": [], "ambiguous": [],
            "cross_checks": []}
    base.update(kw)
    return base


def _rd(target, cell, expected=None, conf="certain"):
    return {"target": target, "op": "read_cell", "refs": [{"sheet": "Scope", "cell": cell}], "range": None,
            "where": None, "label_ref": None, "expected_value": expected, "confidence": conf, "note": ""}


def _run(tmp_path, rows, answer):
    return pc.convert_file(_workbook(tmp_path, rows), lambda book: answer)


def test_a_wrong_claim_by_the_ai_is_caught_and_the_code_value_wins(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", 40]], _answer(quantities=[_rd("D9", "B2", expected=41)]))
    q = conv.quantities["D9"]
    assert q["value"] == 40 and q["status"] == "confirm" and "AI_DISAGREES" in q["codes"]


def test_an_invented_value_for_text_stays_blank(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", "100+"]], _answer(quantities=[_rd("D9", "B2", expected=100)]))
    q = conv.quantities["D9"]
    assert q["status"] == "needs_value" and "value" not in q and "AI_DISAGREES" in q["codes"]


def test_a_cell_that_does_not_exist_cannot_produce_a_number(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", 40]],
                _answer(quantities=[_rd("D9", "Z99", expected=40),
                                    {**_rd("D10", "B2"), "refs": [{"sheet": "Nope", "cell": "B2"}]}]))
    for t in ("D9", "D10"):
        assert conv.quantities[t]["status"] == "needs_value" and "BAD_REFERENCE" in conv.quantities[t]["codes"]
    assert len(conv.problems) == 2


def test_one_cell_feeding_two_rows_blanks_both(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Servers", 40]],
                _answer(quantities=[_rd("D9", "B2"), _rd("D10", "B2")]))
    assert all(conv.quantities[t]["status"] == "needs_value" and "DOUBLE_USE" in conv.quantities[t]["codes"]
               for t in ("D9", "D10"))


def test_the_same_row_answered_twice_is_blanked(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["A", 1], ["B", 2]],
                _answer(quantities=[_rd("D9", "B2"), _rd("D9", "B3")]))
    assert conv.quantities["D9"]["status"] == "needs_value" and "TARGET_TWICE" in conv.quantities["D9"]["codes"]


def test_a_cell_used_as_a_quantity_and_as_a_choice_is_blanked(tmp_path):
    amb = {"kind": "coarse_category", "refs": [{"sheet": "Scope", "cell": "B2"}], "candidate_targets": ["D9", "D10"],
           "reason": "not split"}
    conv = _run(tmp_path, [["Item", "Count"], ["Servers", 120]], _answer(quantities=[_rd("D9", "B2")], ambiguous=[amb]))
    assert conv.quantities["D9"]["status"] == "needs_value" and "DOUBLE_USE" in conv.quantities["D9"]["codes"]


def test_a_range_that_stops_short_is_flagged(tmp_path):
    rows = [["Host", "Type"]] + [[f"h{i}", "Windows"] for i in range(1, 11)]
    count = {"target": "D9", "op": "count_where", "refs": [],
             "range": {"sheet": "Scope", "range": "B2:B9"},
             "where": {"sheet": "Scope", "range": "B2:B9", "equals": "Windows", "match": "equals"},
             "label_ref": None, "expected_value": 8, "confidence": "certain", "note": ""}
    conv = _run(tmp_path, rows, _answer(quantities=[count]))
    q = conv.quantities["D9"]
    assert q["value"] == 8 and q["status"] == "confirm" and "RANGE_MAY_BE_SHORT" in q["codes"]
    assert not conv.can_build


def test_a_range_that_starts_late_is_flagged(tmp_path):
    rows = [["Host", "Type"]] + [[f"h{i}", "Windows"] for i in range(1, 11)]
    count = {"target": "D9", "op": "count_rows", "refs": [], "range": {"sheet": "Scope", "range": "B4:B11"},
             "where": None, "label_ref": None, "expected_value": 8, "confidence": "certain", "note": ""}
    conv = _run(tmp_path, rows, _answer(quantities=[count]))
    assert "RANGE_MAY_BE_SHORT" in conv.quantities["D9"]["codes"]


def test_a_value_placed_in_two_rows_rejects_the_whole_partition(tmp_path):
    rows = [["Host", "Type"]] + [[f"h{i}", "Router"] for i in range(1, 6)]
    part = {"range": {"sheet": "Scope", "range": "B2:B6"},
            "groups": [{"target": "D4", "values": ["Router"], "confidence": "certain"},
                       {"target": "D5", "values": ["router"], "confidence": "certain"}],
            "excluded_values": [], "note": ""}
    conv = _run(tmp_path, rows, _answer(partitions=[part]))
    assert all(conv.quantities[t]["status"] == "needs_value" for t in ("D4", "D5"))


def test_values_the_ai_leaves_out_are_listed_never_dropped(tmp_path):
    rows = [["Host", "Type"]] + [[f"h{i}", "Router"] for i in range(1, 6)] + [["x", "WAF"], ["y", "WAF"]]
    part = {"range": {"sheet": "Scope", "range": "B2:B8"},
            "groups": [{"target": "D4", "values": ["Router"], "confidence": "certain"}],
            "excluded_values": [], "note": ""}
    conv = _run(tmp_path, rows, _answer(partitions=[part], in_scope=[
        {"type": "internal_network_pt", "basis": "from_quantity", "evidence": [{"sheet": "Scope", "cell": "B2"}],
         "confidence": "certain"}]))
    assert conv.quantities["D4"]["value"] == 5
    assert conv.unassigned == [{"sheet": "Scope", "value": "WAF", "rows": 2}]
    assert any(b["code"] == "UNASSIGNED_VALUES" for b in conv.blocking) and not conv.can_build


def test_inferred_scope_needs_a_quantity_and_never_switches_on_overlapping_types(tmp_path):
    ev = [{"sheet": "Scope", "cell": "A2"}]
    sc = [{"type": "config_hardening", "basis": "from_quantity", "evidence": ev, "confidence": "certain"},
          {"type": "api_security", "basis": "from_quantity", "evidence": ev, "confidence": "certain"},
          {"type": "web_app_vapt", "basis": "from_quantity", "evidence": ev, "confidence": "certain"},
          {"type": "config_hardening", "basis": "stated", "evidence": ev, "confidence": "certain"}]
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", 40]], _answer(quantities=[_rd("D9", "B2")], in_scope=sc))
    assert set(conv.in_scope) == {"config_hardening"} and conv.in_scope["config_hardening"]["basis"] == "stated"
    assert len(conv.problems) == 3


def test_a_garbled_or_hostile_answer_fails_closed(tmp_path):
    path = _workbook(tmp_path, [["Item", "Count"], ["Windows", 40]])
    bad = [None, "text", {}, _answer(surprise=1), _answer(schema_version=2),
           _answer(quantities=[{**_rd("D9", "B2"), "target": "D99"}]),
           _answer(quantities=[{**_rd("D9", "B2"), "op": "run_macro"}]),
           _answer(quantities=[{**_rd("D9", "B2"), "expected_value": "forty"}]),
           _answer(quantities=[{**_rd("D9", "B2"), "refs": [{"sheet": "Scope", "cell": "B2; DROP"}]}]),
           _answer(sheets_used=["x" * 500])]
    for answer in bad:
        conv = pc.convert_file(path, lambda book, a=answer: a)
        assert conv.cannot_map_file and not conv.can_build and conv.errors == {path.name: "ai_answer_invalid"}


def test_a_mapper_that_fails_closes_the_conversion(tmp_path):
    path = _workbook(tmp_path, [["Item", "Count"], ["Windows", 40]])

    def boom(book):
        raise TimeoutError("slow")
    conv = pc.convert_file(path, boom)
    assert conv.cannot_map_file and conv.errors == {path.name: "ai_unavailable"}
    assert pc.convert_file(path, None).errors == {path.name: "ai_unavailable"}


def test_nothing_mapped_means_cannot_map(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", 40]], _answer())
    assert conv.cannot_map_file and "CANNOT_MAP_FILE" in conv.warnings


def test_cannot_map_ignores_numbers_a_contradicting_answer_slips_in(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", 40]],
                _answer(is_scoping_data=False, cannot_map_reason="a plan", quantities=[_rd("D9", "B2")]))
    assert conv.cannot_map_file and conv.quantities == {}


def test_the_answers_own_validator_matches_the_published_schema(converter_corpus):
    jsonschema = pytest.importorskip("jsonschema")
    schema = json.loads((converter_corpus / "ai_answer.schema.json").read_text(encoding="utf-8"))
    assert schema == ps.build_schema()
    validator = jsonschema.Draft7Validator(schema)
    for f in (converter_corpus / "ai_scripted").glob("*.json"):
        answer = json.loads(f.read_text(encoding="utf-8"))
        assert not list(validator.iter_errors(answer)), f.name
        assert ps.validate_answer(answer) == answer


# --------------------------------------------------------------------------- safe files and safe output
def test_a_text_cell_in_the_client_file_can_never_become_a_formula_in_our_sheet(tmp_path):
    path = _workbook(tmp_path, [["Client", "x"], ["Item", "Count"], ["Windows", 40]])
    wb = openpyxl.load_workbook(path)
    cell = wb["Scope"]["B1"]
    cell.value = '=HYPERLINK("http://evil","x")'
    cell.data_type = "s"                                       # text in the client's file that merely looks like a formula
    wb.save(path)
    answer = _answer(client=[{"field": "client_organization_name", "ref": {"sheet": "Scope", "cell": "B1"},
                              "confidence": "certain"}], quantities=[_rd("D9", "B3")])
    conv = pc.convert_file(path, lambda book: answer)
    assert conv.client["client_organization_name"].startswith("=HYPERLINK")
    out = pw.write_converted(conv, TEMPLATE, tmp_path / "out.xlsx")
    cell = openpyxl.load_workbook(out)["Cover Page"]["C16"]
    assert cell.data_type == "s" and str(cell.value).startswith("=HYPERLINK")


def test_a_person_can_type_a_quantity_and_it_round_trips(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", "100+"]],
                _answer(quantities=[_rd("D9", "B2")], in_scope=[
                    {"type": "internal_network_pt", "basis": "stated", "evidence": [{"sheet": "Scope", "cell": "A2"}],
                     "confidence": "certain"}]))
    assert conv.quantities["D9"]["status"] == "needs_value"
    out = pw.write_converted(conv, TEMPLATE, tmp_path / "o.xlsx", quantity_overrides={"D9": 120})
    assert pw.round_trip(conv, out, quantity_overrides={"D9": 120}) == []
    assert openpyxl.load_workbook(out)["Overall Scoping Matrix"]["D9"].value == 120
    for bad in (-1, 2.5, "12", True):
        with pytest.raises(ValueError):
            pw.write_converted(conv, TEMPLATE, tmp_path / "x.xlsx", quantity_overrides={"D9": bad})


def test_a_proposed_zero_and_an_unconfirmed_blank_stay_out_of_the_count(tmp_path):
    conv = _run(tmp_path, [["Item", "Count"], ["Windows", 0], ["Linux", 25]],
                _answer(quantities=[_rd("D9", "B2"), _rd("D10", "B3")], in_scope=[
                    {"type": "internal_network_pt", "basis": "stated", "evidence": [{"sheet": "Scope", "cell": "A2"}],
                     "confidence": "certain"}]))
    assert conv.block_totals["internal_network_pt"] == {"count": 1, "quantity": 25}
    out = pw.write_converted(conv, TEMPLATE, tmp_path / "z.xlsx")
    assert pw.round_trip(conv, out) == []


def test_files_are_refused_before_anything_is_read(tmp_path):
    big = tmp_path / "big.xlsx"
    big.write_bytes(b"PK" + b"0" * (6 * 1024 * 1024))
    with pytest.raises(ConvertError) as e:
        pr.open_book(big)
    assert e.value.code == "file_too_large"
    txt = tmp_path / "a.csv"
    txt.write_text("a,b")
    with pytest.raises(ConvertError) as e:
        pr.open_book(txt)
    assert e.value.code == "invalid_extension"
    with pytest.raises(ConvertError) as e:
        pr.open_book(tmp_path / "missing.xlsx")
    assert e.value.code == "file_not_found"
