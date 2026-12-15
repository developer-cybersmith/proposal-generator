"""
Stage 4 of the Excel converter: the Studio flow, tested with a scripted fake model (no network, no money).

Upload any Excel -> our own sheet goes straight on (the model is never asked) -> any other file is converted ->
the person reviews and signs off -> only then does a draft exist -> the numbers in the draft are exactly the
confirmed ones. The server, not the page, decides what is resolved.
"""
from __future__ import annotations

import copy
import io
import json
import re
import sys
from pathlib import Path

import pytest
from docx import Document
from fastapi.testclient import TestClient

BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

import css_proposal_generator as gen  # noqa: E402
import proposal_convert as pc  # noqa: E402
import proposal_convert_web as cweb  # noqa: E402
import proposal_fields  # noqa: E402
import proposal_workflow as wf  # noqa: E402
from proposal_convert_write import accepted_quantities  # noqa: E402
from proposal_ratelimit import limiter  # noqa: E402


class Scripted:
    """A mapper that plays the model: returns a fixed answer and counts the calls."""

    def __init__(self, answer=None, error=None):
        self.answer, self.error, self.calls = answer, error, 0

    def __call__(self, book):
        self.calls += 1
        if self.error:
            raise self.error
        return copy.deepcopy(self.answer)


def _cases(corpus: Path) -> dict[str, tuple[dict, dict | None, Path]]:
    out = {}
    for f in sorted((corpus / "expected").glob("*.json")):
        exp = json.loads(f.read_text(encoding="utf-8"))
        script_file = corpus / "ai_scripted" / f.name
        script = json.loads(script_file.read_text(encoding="utf-8")) if script_file.is_file() else None
        path = Path(exp["source_path"]) if exp["local"] else corpus / "cases" / exp["files"][0]
        if path.is_file():
            out[exp["id"]] = (exp, script, path)
    return out


@pytest.fixture(scope="module")
def cases(converter_corpus):
    return _cases(converter_corpus)


@pytest.fixture()
def client(monkeypatch, tmp_path):
    monkeypatch.setenv("RATE_LIMIT_DISABLED", "1")
    limiter.reset()
    router = gen.proposal_router
    monkeypatch.setattr(router.draft_store, "dir", tmp_path / "drafts")
    monkeypatch.setattr(router.conversion_store, "dir", tmp_path / "conversions")
    (tmp_path / "drafts").mkdir()
    (tmp_path / "conversions").mkdir()
    router.set_convert_mapper(None)
    yield TestClient(gen.app)
    router.set_convert_mapper(None)


def _upload(client, path: Path, name: str | None = None):
    return client.post("/upload-excel/", files={"file": (name or path.name, path.read_bytes(),
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})


def _start(client, cases, case_id: str, mapper: Scripted | None = None):
    exp, script, path = cases[case_id]
    mapper = mapper or Scripted(script)
    gen.proposal_router.set_convert_mapper(mapper)
    return _upload(client, path), mapper


def _confirm(http, cid, **payload):
    return http.post(f"/convert/{cid}/confirm", json=payload)


def _sign_everything(review: dict, name: str = "Test Client") -> dict:
    """The most a careful person can do: tick what has a number, type 1 where nothing safe exists, acknowledge."""
    payload = {"quantities": {}, "confirmed": [], "resolved": [], "client": {}}
    rows = {r["target"]: r for s in review["sections"] for r in s["rows"]}
    for b in review["blocking"]:
        if b["kind"] == "quantity":
            if rows[b["target"]]["status"] == "needs_value":
                payload["quantities"][b["target"]] = 1
            else:
                payload["confirmed"].append(b["target"])
        elif b["kind"] == "choice":
            payload["resolved"].append(b["key"])
        elif b["kind"] == "file" and b["code"] != "CLIENT_NAME_MISSING":
            payload["resolved"].append(b["key"])
    if any(b["code"] == "CLIENT_NAME_MISSING" for b in review["blocking"]):
        payload["client"]["client_organization_name"] = name
    return payload


# --------------------------------------------------------------------------- the front door
def test_our_own_sheet_goes_straight_on_and_the_model_is_never_asked(client, cases):
    mapper = Scripted(error=AssertionError("the model must not be called for our own sheet"))
    gen.proposal_router.set_convert_mapper(mapper)
    r = _upload(client, cases["01"][2])
    assert r.status_code == 200 and "draft_id" in r.json() and "needs_review" not in r.json()
    assert mapper.calls == 0


def test_with_the_converter_off_another_format_is_refused_as_before(client, cases):
    r = _upload(client, cases["03"][2])
    assert r.status_code == 400 and "scoping sheet" in r.json()["detail"]
    assert list(gen.proposal_router.conversion_store.dir.glob("*.json")) == []


def test_another_format_is_converted_once_and_waits_for_the_person(client, cases):
    r, mapper = _start(client, cases, "03")
    body = r.json()
    assert r.status_code == 200 and body["needs_review"] is True and mapper.calls == 1
    assert "draft_id" not in body                                   # no draft until a person confirms
    assert re.match(r"^[A-Za-z0-9_-]{24,64}$", body["conversion_id"])
    assert [s["key"] for s in body["sections"]] and body["client"] and body["in_scope"]
    stored = gen.proposal_router.conversion_store.dir.glob("*.json")
    text = "".join(p.read_text(encoding="utf-8") for p in stored)
    assert "xlsx" not in text.lower().replace(cases["03"][0]["files"][0].lower(), "")   # no file content kept


def test_files_that_are_not_scoping_data_say_we_could_not_map_them(client, cases):
    r, _ = _start(client, cases, "29")
    assert r.status_code == 400 and r.json()["detail"].startswith(cweb.CANNOT_MAP)
    assert r.json()["detail"].startswith("We could not map this file to our proposal Excel format.")


@pytest.mark.parametrize("error, fragment", [(TimeoutError("slow"), "did not answer"),
                                             (ConnectionError("x"), "did not answer")])
def test_a_model_that_fails_closes_the_upload_with_the_same_warning(client, cases, error, fragment):
    r, _ = _start(client, cases, "03", Scripted(error=error))
    assert r.status_code == 400 and r.json()["detail"].startswith(cweb.CANNOT_MAP) and fragment in r.json()["detail"]


def test_a_garbled_answer_closes_the_upload(client, cases):
    r, _ = _start(client, cases, "03", Scripted(answer="not an answer"))
    assert r.status_code == 400 and "could not be trusted" in r.json()["detail"]


def test_unreadable_files_never_reach_the_model(client, converter_corpus):
    mapper = Scripted(error=AssertionError("never"))
    gen.proposal_router.set_convert_mapper(mapper)
    r = client.post("/upload-excel/", files={"file": ("x.xlsx", b"not a zip", "application/octet-stream")})
    assert r.status_code == 400 and mapper.calls == 0


# --------------------------------------------------------------------------- sign-off rules (server side)
def test_a_clean_file_confirms_into_a_draft_with_the_ai_warnings_visible(client, cases):
    r, _ = _start(client, cases, "03")
    review = r.json()
    assert review["blocking"] == []
    done = _confirm(client, review["conversion_id"], client={"client_organization_name": "Acme"})
    assert done.status_code == 200, done.text
    draft = done.json()["draft"]
    assert draft["client"]["name"] and draft["converted"]["from_client_file"]
    assert draft["warnings"][0].startswith("ai_converted:")
    assert client.get(f"/convert/{review['conversion_id']}").status_code == 404      # used up


def test_a_total_that_disagrees_blocks_until_the_person_signs_it_off(client, cases):
    review = _start(client, cases, "18")[0].json()
    blocked = {b["target"] for b in review["blocking"] if b["code"] == "TOTAL_MISMATCH"}
    assert blocked
    refused = _confirm(client, review["conversion_id"])
    assert refused.status_code == 400 and "Still to resolve" in refused.json()["detail"]
    ok = _confirm(client, review["conversion_id"], confirmed=sorted(blocked))
    assert ok.status_code == 200, ok.text


def test_retyping_the_proposed_number_is_not_a_sign_off(client, cases):
    review = _start(client, cases, "18")[0].json()
    rows = {r["target"]: r for s in review["sections"] for r in s["rows"]}
    blocked = sorted({b["target"] for b in review["blocking"]})
    same = {t: rows[t]["value"] for t in blocked}
    assert _confirm(client, review["conversion_id"], quantities=same).status_code == 400
    changed = {t: rows[t]["value"] + 1 for t in blocked}
    done = _confirm(client, review["conversion_id"], quantities=changed)
    assert done.status_code == 200, done.text


def test_a_typed_number_always_wins_over_the_proposed_one(client, cases):
    review = _start(client, cases, "03")[0].json()
    rows = {r["target"]: r for s in review["sections"] for r in s["rows"]}
    target = next(t for t, r in rows.items() if r["value"] is not None)
    done = _confirm(client, review["conversion_id"], quantities={target: 77},
                    client={"client_organization_name": "Acme"})
    assert done.status_code == 200, done.text
    draft = done.json()["draft"]
    assert any(e["quantity"] and f"{rows[target]['label']} = 77" in w for e in draft["entries"] for w in draft["warnings"]
               if w.startswith("ai_check:")) or any("= 77" in w for w in draft["warnings"])
    owner = next(e for e in draft["entries"] if e["origin"] == "excel"
                 and any(r["row"] == int(target[1:]) for r in e["rows"]))
    assert next(r for r in owner["rows"] if r["row"] == int(target[1:]))["value"] == 77


def test_a_figure_with_no_safe_number_needs_a_typed_value(client, cases):
    review = _start(client, cases, "14")[0].json()
    needs = [b["target"] for b in review["blocking"] if b["kind"] == "quantity"]
    assert needs
    assert _confirm(client, review["conversion_id"], confirmed=needs).status_code == 400   # a tick cannot invent a number
    done = _confirm(client, review["conversion_id"], quantities={t: 4 for t in needs})
    assert done.status_code == 200, done.text
    draft = done.json()["draft"]
    rows = {r["row"]: r["value"] for e in draft["entries"] for r in e["rows"]}
    assert all(rows[int(t[1:])] == 4 for t in needs)                      # exactly what the person typed


def test_a_missing_client_name_blocks_until_it_is_typed(client, cases):
    script = copy.deepcopy(cases["03"][1])
    script["client"] = [c for c in script["client"] if c["field"] != "client_organization_name"]
    review = _start(client, cases, "03", Scripted(script))[0].json()
    assert any(b["code"] == "CLIENT_NAME_MISSING" for b in review["blocking"])
    assert [c for c in review["client"] if c["name"] == "client_organization_name"][0]["found"] is False
    assert _confirm(client, review["conversion_id"]).status_code == 400
    done = _confirm(client, review["conversion_id"], client={"client_organization_name": "Typed Name Ltd"})
    assert done.status_code == 200 and done.json()["draft"]["client"]["name"] == "Typed Name Ltd"


def test_the_choices_a_file_leaves_open_must_be_answered(client, cases):
    review = _start(client, cases, "15")[0].json()
    assert review["choices"]
    assert _confirm(client, review["conversion_id"]).status_code == 400
    choice = review["choices"][0]
    answered = {k["target"]: 5 for k in choice["candidates"]}
    done = _confirm(client, review["conversion_id"], quantities=answered)
    assert done.status_code == 400 and "Still to resolve" in done.json()["detail"]        # the 2nd choice is still open
    both = {k["target"]: 5 for c in review["choices"] for k in c["candidates"][:1]}
    done = _confirm(client, review["conversion_id"], quantities=both)
    assert done.status_code == 200, done.text
    rows = {r["row"]: r["value"] for e in done.json()["draft"]["entries"] for r in e["rows"]}
    assert all(rows[int(t[1:])] == 5 for t in both)


@pytest.mark.parametrize("payload", [
    {"quantities": {"D99": 3}}, {"quantities": {"D9": True}}, {"quantities": {"D9": -1}},
    {"quantities": {"D9": 10 ** 9}}, {"quantities": {"D9": 1.5}}, {"quantities": {"D9": "abc"}},
    {"confirmed": "D9"}, {"resolved": [1]}, ["not", "a", "dict"]])
def test_malformed_sign_offs_are_refused(client, cases, payload):
    review = _start(client, cases, "03")[0].json()
    r = client.post(f"/convert/{review['conversion_id']}/confirm", json=payload)
    assert r.status_code in (400, 422), r.text
    assert client.get(f"/convert/{review['conversion_id']}").status_code == 200       # nothing was used up


def test_unknown_expired_and_deleted_conversions_are_404(client, cases):
    assert client.get("/convert/" + "A" * 30).status_code == 404
    assert client.post("/convert/" + "A" * 30 + "/confirm", json={}).status_code == 404
    assert client.get("/convert/..%2F..%2Fetc").status_code in (404, 422)
    review = _start(client, cases, "03")[0].json()
    assert client.delete(f"/convert/{review['conversion_id']}").status_code == 200
    assert client.get(f"/convert/{review['conversion_id']}").status_code == 404


def test_a_cannot_map_conversion_can_never_be_resolved():
    conv = pc.Conversion(cannot_map_file=True, warnings=["CANNOT_MAP_FILE"])
    conv.blocking = [{"kind": "file", "code": "CANNOT_MAP_FILE", "text": "x"}]
    so = cweb.SignOff(resolved={"file::CANNOT_MAP_FILE"}, client={"client_organization_name": "A"})
    assert cweb.remaining_blocking(conv, so) == conv.blocking


# --------------------------------------------------------------------------- the money invariant
def test_what_the_person_confirmed_is_exactly_what_reaches_the_draft(client, cases):
    """For every convertible corpus case, sign off in the most permissive allowed way. The draft's count and
    quantity per annexure must equal what an independent sum of the confirmed rows gives."""
    checked = 0
    for case_id, (exp, script, path) in cases.items():
        if exp["path"] != "ai" or exp["cannot_map_file"]:
            continue
        r, _ = _start(client, cases, case_id)
        assert r.status_code == 200, (exp["name"], r.text)
        review = r.json()
        payload = _sign_everything(review)
        done = _confirm(client, review["conversion_id"], **payload)
        if done.status_code != 200:                                  # a case with no annexure in scope, etc.
            assert "scoping" in done.text or "annexure" in done.text.lower() or "No assessment" in done.text, (exp["name"], done.text)
            continue
        draft = done.json()["draft"]
        values = {}
        for sec in review["sections"]:
            for row in sec["rows"]:
                typed = payload["quantities"].get(row["target"])
                values[row["target"]] = typed if typed is not None else (
                    row["value"] if row["status"] in ("exact", "confirm") else None)
        for choice in review["choices"]:
            for c in choice["candidates"]:
                if c["target"] in payload["quantities"]:
                    values[c["target"]] = payload["quantities"][c["target"]]
        cfg = wf.proposal_excel.load_map()
        types = {t["key"]: t for t in cfg["types"]}
        for entry in draft["entries"]:
            if entry["origin"] != "excel" or entry["type_key"] not in types:
                continue
            nums = [n for n in (values.get(f"D{r}") for r in types[entry["type_key"]]["rows"]) if n and n > 0]
            assert (entry["count"], entry["quantity"]) == (len(nums), sum(nums)), (exp["name"], entry["type_key"])
        checked += 1
    assert checked >= 18


# --------------------------------------------------------------------------- the Word line
ROWS = [{"row": 4, "category": "Core Routers", "value": 17, "status": "counted"},
        {"row": 5, "category": "Managed Switches (L2/L3)", "value": 25, "status": "counted"},
        {"row": 6, "category": "Firewalls (NGFW / UTM)", "value": 26, "status": "counted"},
        {"row": 7, "category": "Internal Web Applications", "value": 0, "status": "zero"},
        {"row": 8, "category": "Internal IP Range (CIDR)", "value": None, "status": "blank"},
        {"row": 9, "category": "Windows Servers", "value": "text", "status": "text"},
        {"row": 10, "category": "Linux / Unix Servers", "value": -3, "status": "negative"}]


def test_the_in_scope_text_lists_only_counted_numbers_above_zero():
    assert proposal_fields.in_scope_line_text(ROWS) == \
        "17 Core Routers, 25 Managed Switches (L2/L3), 26 Firewalls (NGFW / UTM)"
    assert proposal_fields.in_scope_line_text([]) == ""


def test_only_the_network_annexure_gets_the_line_and_it_is_the_network_rows():
    draft = {"entries": [
        {"id": "internal_network_pt", "include": True, "catalog_key": "network_pt", "count": 3, "count_label": "Internal Infrastructure categories",
         "frequency": "One Time", "rows": ROWS},
        {"id": "web_app_vapt", "include": True, "catalog_key": "web_app_pt", "count": 2, "count_label": "Web Application categories",
         "frequency": "One Time", "rows": ROWS}],
        "pricing": [], "client": {"name": "A", "reference_no": "R-1", "proposal_date": "01-01-2026"}}
    plan = wf.resolve_plan(draft)
    assert plan["annexure_details"]["network_pt"]["in_scope_text"].startswith("17 Core Routers, 25 Managed Switches")
    assert "in_scope_text" not in plan["annexure_details"]["web_app_pt"]


def test_the_line_reaches_the_word_file_under_the_count_line(client, fixtures):
    r = _upload(client, fixtures / "samples" / "05_external_and_internal_both.xlsx")
    draft_id = r.json()["draft_id"]
    doc = Document(io.BytesIO(client.post(f"/draft/{draft_id}/generate/").content))
    texts = [p.text.strip() for p in doc.paragraphs]
    i = next(k for k, t in enumerate(texts) if t.startswith("Count:"))
    assert texts[i + 1].startswith("In scope: ") and re.search(r"\d+ [A-Z]", texts[i + 1])
    line = texts[i + 1][len("In scope: "):]
    parsed = r.json()["draft"]
    expected = ", ".join(proposal_fields.in_scope_line_text(e["rows"]) for e in parsed["entries"]
                         if e["catalog_key"] == "network_pt" and e["include"])
    assert line == expected
    assert [t for t in texts if t.startswith("In scope:")] == [texts[i + 1]]      # once


def test_no_in_scope_line_when_nothing_is_counted():
    p = proposal_fields.in_scope_line_text([{"row": 4, "category": "Core Routers", "value": 0, "status": "zero"}])
    assert p == ""
    elements = []
    assert proposal_fields.apply_count_and_frequency(elements, count_text="1 x", frequency=None,
                                                     in_scope_text=p)["count"] == "inserted"
    assert not any("In scope" in "".join(t.text or "" for t in el.iter() if t.tag.endswith("}t")) for el in elements)
