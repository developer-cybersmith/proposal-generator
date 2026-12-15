"""
Studio side of the Excel converter (docs/EXCEL_CONVERTER_PLAN.md, stage 4).

    default_mapper()      the AI mapper, or None when the converter is not switched on (call cap 0 / no key)
    ConversionStore       where a converted-but-not-yet-confirmed file waits (what was read; never the client's file)
    review_view()         what the review screen shows: rows with the client's words, kinds, warnings, form fields
    check_sign_off()      the SERVER decides what is still unresolved: a person's typed number or tick, nothing else
    write_confirmed()     our scoping sheet with the confirmed numbers, re-read with the existing reader as a proof

The page can only ask; it never decides that something is resolved.
"""
from __future__ import annotations

import os
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import proposal_excel
from proposal_convert import BLOCKING_QUANTITY_CODES, Conversion, OVERLAPPING_TYPES
from proposal_convert_settings import load_settings
from proposal_convert_write import accepted_quantities, round_trip, write_converted
from proposal_drafts import DraftStore

TEMPLATE_PATH = Path(__file__).resolve().parent / "convert_template.xlsx"
CONVERSION_TTL_SECONDS = 30 * 60
MAX_TYPED_QUANTITY = 1_000_000
CONVERTIBLE_ERRORS = {"missing_sheet", "quantity_header_changed"}      # "this is not our sheet": try the converter

NOT_ENABLED = ("The converter for other Excel formats is not switched on on this server. "
               "Please use the CyberSmithSECURE scoping sheet.")
CANNOT_MAP = "We could not map this file to our proposal Excel format."

CODE_TEXT = {
    "AI_UNSURE": "The AI was not fully sure where this belongs.",
    "TEXT_NUMBER": "The client typed this as text (for example '1,200' or '120 servers').",
    "RANGE_VALUE": "The client gave a range, not one number.",
    "MULTI_NUMBER_CELL": "The cell holds more than one number.",
    "NOT_WHOLE_NUMBER": "The figure is not a whole number.",
    "NEGATIVE_NUMBER": "The figure is negative.",
    "ZERO_VALUE": "The client's figure is 0.",
    "FORMULA_NO_VALUE": "The client's cell is a formula with no saved result (open and re-save their file).",
    "BLANK_SOURCE": "The client's cell is empty.",
    "COARSE_CATEGORY": "The client gave one figure that covers several of our rows.",
    "CIDR_NOT_COUNTED": "An IP range is not turned into a host count.",
    "UNCLEAR_LABEL": "It is not clear which of our rows this is.",
    "TOTAL_MISMATCH": "The client's own total does not equal the parts.",
    "DUPLICATES": "Some rows appear twice with identical details; they are counted as listed.",
    "HIDDEN_ROWS": "Some rows in the client's list are hidden; they are counted.",
    "VERSION_CONFLICT": "Two sheets of the file give different figures for the same thing.",
    "IN_SCOPE_DERIVED": "Switched on because a quantity was found for it.",
    "TEXT_DATE": "The date was typed as text.",
    "AI_DISAGREES": "The number the AI saw is different from the number counted from the file.",
    "RANGE_MAY_BE_SHORT": "The counted list may not include every row (cells continue just outside it).",
    "LARGE_VALUE": "This is a very large number; please check it.",
    "DOUBLE_USE": "The same client cell feeds two of our rows.",
    "TARGET_TWICE": "Two answers were given for the same row.",
    "BAD_REFERENCE": "The AI pointed at a cell that does not exist or is empty.",
    "BAD_PARTITION": "The AI's grouping of the client's list was not valid.",
    "LABEL_MISMATCH": "The client's label for this figure names a different row.",
    "NO_VALUE": "No safe number could be taken from the client's file: type it.",
}
WARNING_TEXT = {
    "CANNOT_MAP_FILE": CANNOT_MAP,
    "UNMAPPED_NUMBERS": "Some numbers in the file were not used; check nothing is missing.",
    "HIDDEN_SHEET": "The file has a hidden sheet that contains numbers.",
    "INJECTION_SUSPECTED": "The file contains text that looks like instructions. It was ignored.",
    "TRUNCATED_INPUT": "The file is large; only the first part was shown to the AI.",
    "CLIENT_NAME_MISSING": "The client's name was not found in the file: please enter it.",
    "UNASSIGNED_VALUES": "Some kinds of items in the client's list were not placed in any row.",
    "EXCLUDED_VALUES": "Some entries were left out on purpose because they are not countable items.",
    "REPEATED_ID": "Some host names / IP addresses repeat in the client's list.",
}
FIELD_LABEL = {
    "client_organization_name": "Client / organisation name", "primary_contact_name": "Primary contact",
    "designation": "Designation", "email": "Email", "phone": "Phone", "alternate_contact_name": "Alternate contact",
    "alternate_contact_email": "Alternate contact email", "engagement_reference_no": "Engagement reference no.",
    "date_of_submission": "Date of submission", "preferred_start_date": "Preferred start date",
    "preferred_end_date": "Preferred end date", "project_classification": "Project classification",
    "regulatory_driver": "Regulatory driver", "nda_signed": "NDA signed",
}


# --------------------------------------------------------------------------- switching the AI on
def default_mapper():
    """The real AI mapper, or None. Off unless PROPOSAL_CONVERT_AI_CALL_CAP is above 0 and a key exists."""
    import proposal_convert_ai as ai
    budget = ai.AiBudget()
    if budget.max_calls <= 0:
        return None
    if not (os.getenv("PROPOSAL_OPENAI_API_KEY") or os.getenv("OPENAI_API_KEY") or "").strip():
        return None
    return ai.make_mapper(ai.OpenAIClient(budget=budget))


# --------------------------------------------------------------------------- waiting for confirmation
class ConversionStore:
    """Same rules as drafts (random ids, expiry, only server-side): holds what was READ from the client's file."""

    def __init__(self, directory: Path | None = None) -> None:
        self._store = DraftStore(directory or Path(tempfile.gettempdir()) / "css_proposal_conversions",
                                 ttl=CONVERSION_TTL_SECONDS)

    @property
    def dir(self):
        return self._store.dir

    @dir.setter
    def dir(self, value) -> None:
        self._store.dir = Path(value)

    def create(self, conv: Conversion, filename: str) -> str:
        return self._store.create({"conversion": conv.to_dict(), "filename": filename})

    def get(self, cid: str) -> tuple[Conversion, str] | None:
        data = self._store.get(cid)
        if data is None:
            return None
        raw = {k: v for k, v in data["conversion"].items() if k != "can_build"}
        return Conversion(**raw), data["filename"]

    def delete(self, cid: str) -> None:
        self._store.delete(cid)


# --------------------------------------------------------------------------- what the person sees
def _labels() -> dict[str, str]:
    return {k: v for k, v in load_settings()["row_labels"].items() if not k.startswith("_")}


def _sections(cfg: dict[str, Any]) -> list[dict[str, Any]]:
    """Our matrix blocks, each target listed once (overlapping types borrow rows and never own them)."""
    seen: set[str] = set()
    out = []
    for t in cfg["types"]:
        if t["key"] in OVERLAPPING_TYPES:
            continue
        rows = [f"D{r}" for r in t["rows"] if f"D{r}" not in seen]
        seen.update(rows)
        out.append({"key": t["key"], "label": t["label"], "targets": rows})
    return out


def blocking_key(b: dict[str, Any]) -> str:
    return f"{b['kind']}:{b.get('target') or ''}:{b['code']}"


def review_view(conv: Conversion, filename: str, cid: str) -> dict[str, Any]:
    cfg = proposal_excel.load_map()
    labels = _labels()
    blocked = {(b["kind"], b.get("target"), b["code"]) for b in conv.blocking}
    sections = []
    for sec in _sections(cfg):
        rows = []
        for target in sec["targets"]:
            q = conv.quantities.get(target)
            if q is None:
                continue
            rows.append({
                "target": target, "label": labels.get(target, target), "status": q["status"], "value": q.get("value"),
                "raw": q.get("raw"), "client_label": q.get("client_label"),
                "kinds": [{"name": k, "count": n} for k, n in (q.get("kinds") or {}).items()],
                "unique_rows": q.get("unique_rows"),
                "codes": [{"code": c, "text": CODE_TEXT.get(c, c), "blocking": ("quantity", target, c) in blocked}
                          for c in q["codes"]],
            })
        if rows:
            sections.append({"key": sec["key"], "label": sec["label"], "rows": rows,
                             "total": conv.block_totals.get(sec["key"])})
    choices = [{"key": blocking_key({"kind": "choice", "target": c["source"], "code": c["codes"][0]}),
                "source": c["source"], "kind": c["kind"], "value": c.get("value"), "numbers": c.get("numbers"),
                "text": CODE_TEXT.get(c["codes"][0], c["codes"][0]),
                "candidates": [{"target": t, "label": labels.get(t, t)} for t in c["candidate_targets"]]}
               for c in conv.choices]
    in_scope = [{"key": t["key"], "label": t["label"], "on": t["key"] in conv.in_scope}
                for t in cfg["types"] + cfg["types_without_matrix_rows"]]
    client = [{"name": name, "label": FIELD_LABEL.get(name, name), "value": conv.client.get(name, ""),
               "flag": (conv.client_flags.get(name) or [None])[0], "found": name in conv.client}
              for name in cfg["client_cells"]]
    return {
        "conversion_id": cid, "filename": filename, "path": conv.path,
        "sections": sections, "choices": choices, "in_scope": in_scope, "client": client,
        "unassigned": conv.unassigned, "excluded": conv.excluded, "repeated_ids": conv.repeated_ids,
        "ignored_sheets": conv.ignored_sheets,
        "warnings": [{"code": c, "text": WARNING_TEXT.get(c, c), "blocking": ("file", None, c) in blocked}
                     for c in conv.warnings],
        "blocking": [{"key": blocking_key(b), **b} for b in conv.blocking],
        "to_check": conv.to_check, "ttl_seconds": CONVERSION_TTL_SECONDS,
    }


# --------------------------------------------------------------------------- what the person signed off
class SignOffError(ValueError):
    """The request is malformed or something still blocks the build."""


@dataclass
class SignOff:
    typed: dict[str, int] = field(default_factory=dict)         # row -> a number the person typed
    confirmed: set[str] = field(default_factory=set)            # rows the person ticked "this is right"
    resolved: set[str] = field(default_factory=set)             # other blocking items the person acknowledged
    client: dict[str, str] = field(default_factory=dict)
    in_scope: set[str] = field(default_factory=set)             # annexure types the person switched on


_TARGET = re.compile(r"^D\d{1,3}$")
_CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def parse_sign_off(conv: Conversion, payload: dict[str, Any]) -> SignOff:
    cfg = proposal_excel.load_map()
    all_rows = {f"D{r}" for t in cfg["types"] for r in t["rows"]}
    types = {t["key"] for t in cfg["types"] + cfg["types_without_matrix_rows"]}
    if not isinstance(payload, dict):
        raise SignOffError("The request is not valid.")
    out = SignOff()
    for target, number in (payload.get("quantities") or {}).items():
        if not _TARGET.match(str(target)) or target not in all_rows:
            raise SignOffError(f"{target}: not one of our rows.")
        if number is None or (isinstance(number, str) and not number.strip()):
            continue                                              # an empty box is not an answer
        if isinstance(number, str) and re.fullmatch(r"\d{1,7}", number.strip()):
            number = int(number.strip())
        if isinstance(number, bool) or not isinstance(number, int) or not 0 <= number <= MAX_TYPED_QUANTITY:
            raise SignOffError(f"{target}: type a whole number from 0 to {MAX_TYPED_QUANTITY:,}.")
        out.typed[target] = number
    for name in ("confirmed", "resolved", "in_scope"):
        value = payload.get(name) or []
        if not isinstance(value, list) or not all(isinstance(x, str) for x in value):
            raise SignOffError(f"{name}: not valid.")
    out.confirmed = {t for t in payload.get("confirmed") or [] if t in all_rows}
    out.resolved = set(payload.get("resolved") or [])
    out.in_scope = {k for k in payload.get("in_scope") or [] if k in types}
    # A number the person typed must not vanish because its annexure is off: switch that annexure on
    # (never the overlapping ones, which are only ever on when the client says so).
    for t in cfg["types"]:
        if t["key"] in OVERLAPPING_TYPES or t["key"] in conv.in_scope:
            continue
        if any(out.typed.get(f"D{r}", 0) > 0 for r in t["rows"]):
            out.in_scope.add(t["key"])
    for name, text in (payload.get("client") or {}).items():
        if name not in cfg["client_cells"] or not isinstance(text, str):
            continue
        text = _CTRL.sub("", text).strip()[:200]
        if text:
            out.client[name] = text
    return out


def remaining_blocking(conv: Conversion, so: SignOff) -> list[dict[str, str]]:
    """What still stops the build. A typed number resolves its row (unless it just repeats the proposed one);
    a tick resolves a row that has a proposed number; acknowledgements resolve the rest. A file that could not be
    mapped can never be resolved."""
    left = []
    choices = {c["source"]: c for c in conv.choices}
    has_name = bool(conv.client.get("client_organization_name") or so.client.get("client_organization_name"))
    for b in conv.blocking:
        key = blocking_key(b)
        kind, target, code = b["kind"], b.get("target"), b["code"]
        if code == "CANNOT_MAP_FILE" or conv.cannot_map_file:
            left.append(b)
        elif kind == "quantity":
            q = conv.quantities.get(target, {})
            proposed = q.get("value") if q.get("status") in ("exact", "confirm") else None
            typed = so.typed.get(target)
            if typed is not None and typed != proposed:
                continue
            if q.get("status") != "needs_value" and (target in so.confirmed or key in so.resolved):
                continue
            left.append(b)
        elif kind == "choice":
            ch = choices.get(target, {})
            if any(so.typed.get(t) is not None for t in ch.get("candidate_targets", [])) or key in so.resolved:
                continue
            left.append(b)
        elif kind == "file":
            if code == "CLIENT_NAME_MISSING":
                if not has_name:
                    left.append(b)
            elif key not in so.resolved:
                left.append(b)
        else:
            left.append(b)
    return left


def blocking_message(left: list[dict[str, str]], conv: Conversion) -> str:
    labels = _labels()
    parts = []
    for b in left:
        name = labels.get(b.get("target") or "", b.get("target") or "")
        what = CODE_TEXT.get(b["code"]) or WARNING_TEXT.get(b["code"]) or b["code"]
        parts.append(f"{name + ': ' if name else ''}{what}")
    return "Still to resolve: " + " ".join(dict.fromkeys(parts))


# --------------------------------------------------------------------------- the confirmed sheet
class ConfirmedSheetError(RuntimeError):
    pass


def write_confirmed(conv: Conversion, so: SignOff, out_path: Path) -> Path:
    """Our scoping sheet with the confirmed numbers. It is re-read with the existing reader; any difference
    from what the person confirmed stops the build (never a silent wrong number)."""
    write_converted(conv, TEMPLATE_PATH, out_path, quantity_overrides=so.typed, client_overrides=so.client,
                    in_scope_overrides=so.in_scope)
    diffs = round_trip(conv, out_path, quantity_overrides=so.typed, client_overrides=so.client,
                       in_scope_overrides=so.in_scope)
    if diffs:
        raise ConfirmedSheetError("The converted sheet did not match what was confirmed: " + "; ".join(diffs[:3]))
    return Path(out_path)


def draft_notes(conv: Conversion, so: SignOff) -> list[str]:
    """Warnings carried into Preview 1, so the AI origin and every checked quantity stay visible."""
    labels = _labels()
    values = accepted_quantities(conv, so.typed)
    notes = ["ai_converted: This sheet was converted by AI from the client's own Excel. "
             "Quantities below were checked by you on the review screen."]
    for target in sorted(set(conv.to_check) | set(so.typed), key=lambda t: int(t[1:])):
        if target not in values:
            continue
        why = "typed by you" if target in so.typed and so.typed[target] != (conv.quantities.get(target) or {}).get("value") \
            else "; ".join(CODE_TEXT.get(c, c) for c in (conv.quantities.get(target) or {}).get("codes", []))
        notes.append(f"ai_check: {labels.get(target, target)} = {values[target]} ({why or 'confirmed by you'})")
    return notes
