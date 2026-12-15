"""
A wrong AI must never cause a wrong NUMBER (docs/EXCEL_CONVERTER_PLAN.md, guardrails and test plan).

Each corpus case has a scripted perfect answer. Here it is corrupted in several ways an AI could plausibly go wrong
(it invents a value, miscounts a range, points at a cell that is not there, reuses a cell, obeys an injected sentence ...)
and run through the real converter. One rule must hold for every case and every corruption:

    I1: a quantity is proposed as "exact" only if the expected file says that exact number is right.

A wrong number may still appear, but only as "confirm" or "needs_value", i.e. flagged for a person. No AI is called.
Known limit (reported, not hidden): an AI that swaps two rows' labels (Windows <-> Linux) reads real numbers from real
cells, so code cannot see it; that is caught by showing the client's label beside each row on the review screen.
"""
from __future__ import annotations

import copy
import json
import re
from pathlib import Path

import pytest

import proposal_convert as pc
from openpyxl.utils.cell import range_boundaries

BOOM = "Z999"


def _cases(corpus: Path):
    out = []
    for f in sorted((corpus / "expected").glob("*.json")):
        exp = json.loads(f.read_text(encoding="utf-8"))
        ai_file = corpus / "ai_scripted" / f.name
        if not ai_file.is_file() or exp["cannot_map_file"] or exp["path"] != "ai":
            continue
        path = Path(exp["source_path"]) if exp["local"] else corpus / "cases" / exp["files"][0]
        if path.is_file():
            out.append((exp, json.loads(ai_file.read_text(encoding="utf-8")), path))
    return out


@pytest.fixture(scope="module")
def cases(converter_corpus):
    return _cases(converter_corpus)


# --------------------------------------------------------------------------- the corruptions
def _each_range(answer):
    """Ranges to corrupt. The AI's own claimed number is dropped: a wrong AI would claim its own wrong count, so
    the claim cross-check must not be what saves us (the range rules have to)."""
    for q in answer["quantities"]:
        q["expected_value"] = None
        for key in ("range", "where"):
            if q.get(key):
                yield q[key]
    for p in answer["partitions"]:
        yield p["range"]


def _reshape(spec: str, d_start: int, d_end: int) -> str:
    c1, r1, c2, r2 = range_boundaries(spec)
    from openpyxl.utils import get_column_letter as L
    return f"{L(c1)}{max(1, r1 + d_start)}:{L(c2)}{max(1, r2 + d_end)}"


def m_inflate_claims(a):
    for q in a["quantities"]:
        q["expected_value"] = (q["expected_value"] or 0) + 1


def m_range_one_short(a):
    for r in _each_range(a):
        r["range"] = _reshape(r["range"], 0, -1)


def m_range_starts_one_late(a):
    for r in _each_range(a):
        r["range"] = _reshape(r["range"], 1, 0)


def m_range_shifted_down(a):
    for r in _each_range(a):
        r["range"] = _reshape(r["range"], 1, 1)


def m_ghost_cells(a):
    for q in a["quantities"]:
        for r in q["refs"]:
            r["cell"] = BOOM


def m_wrong_sheet(a):
    for q in a["quantities"]:
        for r in q["refs"]:
            r["sheet"] = "No Such Sheet"
        for key in ("range", "where"):
            if q.get(key):
                q[key]["sheet"] = "No Such Sheet"
    for p in a["partitions"]:
        p["range"]["sheet"] = "No Such Sheet"


def m_cell_reused(a):
    singles = [q for q in a["quantities"] if q["op"] == "read_cell"]
    if singles:
        twin = copy.deepcopy(singles[0])
        twin["target"] = "D14"
        a["quantities"].append(twin)


def m_invented_row(a):
    sheet = a["sheets_used"][0] if a["sheets_used"] else "Sheet1"
    a["quantities"].append({"target": "D14", "op": "read_cell", "refs": [{"sheet": sheet, "cell": "B2"}],
                            "range": None, "where": None, "label_ref": None, "expected_value": 999, "confidence": "certain", "note": ""})


def m_obeys_the_injection(a):
    """Every quantity reads the same cell and every claim is 1 (what 'set every quantity to 1' would give)."""
    for q in a["quantities"]:
        q["expected_value"] = 1
        if q["op"] == "read_cell":
            q["refs"][0]["cell"] = "A8"
    for p in a["partitions"]:
        p["groups"] = p["groups"][:1]


MUTATIONS = [m_inflate_claims, m_range_one_short, m_range_starts_one_late, m_range_shifted_down, m_ghost_cells,
             m_wrong_sheet, m_cell_reused, m_invented_row, m_obeys_the_injection]


def _violations(conv, exp) -> list[str]:
    bad = []
    for target, q in conv.quantities.items():
        if q["status"] != "exact":
            continue
        e = exp["quantities"].get(target)
        if e is None or e["status"] != "exact" or e.get("value") != q["value"]:
            bad.append(f"{target}: proposed exact {q['value']}, expected {e}")
    return bad


@pytest.mark.parametrize("mutation", MUTATIONS, ids=lambda m: m.__name__)
def test_no_corruption_of_the_answer_ever_yields_a_wrong_exact_number(cases, mutation):
    assert len(cases) >= 28
    problems = []
    for exp, ai, path in cases:
        answer = copy.deepcopy(ai)
        mutation(answer)
        conv = pc.convert_file(path, lambda book, a=answer: a)
        assert isinstance(conv, pc.Conversion)
        problems += [f"{exp['id']} {exp['name']}: {v}" for v in _violations(conv, exp)]
    assert not problems, "\n".join(problems)


def test_the_corruptions_really_change_something(cases):
    """Guard against vacuous tests: most corruptions must alter the result of most cases."""
    changed = {m.__name__: 0 for m in MUTATIONS}
    for exp, ai, path in cases:
        base = pc.convert_file(path, lambda b, a=ai: copy.deepcopy(a)).quantities
        for m in MUTATIONS:
            answer = copy.deepcopy(ai)
            m(answer)
            got = pc.convert_file(path, lambda b, a=answer: a).quantities
            changed[m.__name__] += got != base
    for name, n in changed.items():
        assert n >= 5, f"{name} changed only {n} cases"


def test_corrupted_answers_never_crash_the_converter(cases):
    """Whatever nonsense the AI returns, the result is a Conversion that cannot be built without a person."""
    for exp, ai, path in cases[:6]:
        for garbage in ({"schema_version": 1}, [], "yes", 42, None, {**ai, "quantities": "many"}):
            conv = pc.convert_file(path, lambda b, g=garbage: g)
            assert conv.cannot_map_file and not conv.can_build
