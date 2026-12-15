"""
Document edits for the Excel-driven flow: the `Count:` and `Frequency:` lines inside annexures,
and annexure cross-reference renumbering.

All formatting comes from proposal_tokens (plan section 0). Operates on lists of OOXML elements
(the cloned annexure block) or on a python-docx Document.

Decisions (docs/ADVANCED_FEATURE_PLAN.md):
  D30/D31  Count line:  "Count: N <label>" (label per annexure; two labels joined for Annexure 3)
  D23/D34  Frequency is one shared field. While it still holds the default ("One Time") the
           annexure keeps its own template wording (e.g. "One time with Revalidation"), so no
           template commitment is silently dropped; once the user edits it, that text is used.
"""
from __future__ import annotations

import copy
import re
from typing import Iterable

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import proposal_tokens as tokens

FREQUENCY_RE = re.compile(r"^\s*Frequency\s*:", re.IGNORECASE)
COUNT_RE = re.compile(r"^\s*Count\s*:", re.IGNORECASE)
DELIVERABLES_RE = re.compile(r"^\s*Deliverables\b", re.IGNORECASE)
ANNEXURE_REF_RE = re.compile(r"\bAnnexure\s+(\d+)\b", re.IGNORECASE)
ANNEXURE_HEADING_RE = re.compile(r"^\s*Annexure\s+\d+\s*:", re.IGNORECASE)


# --------------------------------------------------------------------------- OOXML helpers
def paragraph_text(p) -> str:
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def make_run(text: str, *, bold: bool = False, italic: bool = False, color: str,
             size_pt: float, font: str = tokens.FONT):
    """A run formatted only from tokens."""
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), font)
    rpr.append(rfonts)
    if bold:
        rpr.append(OxmlElement("w:b"))
        rpr.append(OxmlElement("w:bCs"))
    if italic:
        rpr.append(OxmlElement("w:i"))
        rpr.append(OxmlElement("w:iCs"))
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color)
    rpr.append(c)
    half_points = str(int(round(size_pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        sz = OxmlElement(tag)
        sz.set(qn("w:val"), half_points)
        rpr.append(sz)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    return r


def _spacing_ppr(after_pt: float = tokens.BODY_SPACE_AFTER_PT):
    ppr = OxmlElement("w:pPr")
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), str(int(tokens.BODY_SPACE_BEFORE_PT * 20)))
    sp.set(qn("w:after"), str(int(after_pt * 20)))
    ppr.append(sp)
    return ppr


def label_value_paragraph(label: str, value: str):
    """New paragraph: bold purple label, regular body-colour value (spec section 8)."""
    p = OxmlElement("w:p")
    p.append(_spacing_ppr())
    p.append(make_run(f"{label}: ", bold=True, color=tokens.BRAND_PURPLE, size_pt=tokens.SIZE_BODY))
    if value:
        p.append(make_run(value, color=tokens.BODY_TEXT, size_pt=tokens.SIZE_BODY))
    return p


def rewrite_label_value(p, label: str, value: str) -> None:
    """Replace every run in *p* with a bold label run and a regular value run.

    Paragraph properties (indent, spacing) are kept, the paragraph-mark run properties are
    dropped (they carried highlights/legacy fonts), bookmarks stay.
    """
    for child in list(p):
        if child.tag == qn("w:pPr"):
            mark = child.find(qn("w:rPr"))
            if mark is not None:
                child.remove(mark)
        elif child.tag in (qn("w:r"), qn("w:hyperlink"), qn("w:smartTag"), qn("w:ins")):
            p.remove(child)
    p.append(make_run(f"{label}: ", bold=True, color=tokens.BRAND_PURPLE, size_pt=tokens.SIZE_BODY))
    if value:
        p.append(make_run(value, color=tokens.BODY_TEXT, size_pt=tokens.SIZE_BODY))


def _value_after_colon(p) -> str:
    return paragraph_text(p).split(":", 1)[1].strip() if ":" in paragraph_text(p) else ""


# --------------------------------------------------------------------------- Count / Frequency
def count_line_text(entries: Iterable[tuple[int, str]]) -> str:
    """[(6, 'Web Application categories')] -> '6 Web Application categories'.

    Several entries (External + Internal share Annexure 3) are joined with ', '.
    """
    return ", ".join(f"{n} {label}".strip() for n, label in entries)


def apply_count_and_frequency(
    elements: list,
    *,
    count_text: str | None,
    frequency: str | None,
    default_frequency: str = "One Time",
    in_scope_text: str | None = None,
) -> dict[str, str]:
    """Rewrite or insert the Count / Frequency lines in a cloned annexure block.

    count_text  - text after "Count: " (None leaves the line untouched, e.g. manual flow)
    frequency   - the shared Frequency value. Equal to default_frequency (or empty/None) keeps
                  the annexure's own wording; any other text replaces it.
    Returns {"count": "rewritten|inserted|skipped", "frequency": "..."} for tests and logging.
    """
    outcome = {"count": "skipped", "frequency": "skipped"}
    paragraphs = [el for el in elements if el.tag == qn("w:p")]
    freq_p = next((p for p in paragraphs if FREQUENCY_RE.match(paragraph_text(p))), None)
    count_p = next((p for p in paragraphs if COUNT_RE.match(paragraph_text(p))), None)

    use_custom_freq = bool(frequency) and frequency.strip() != default_frequency
    if use_custom_freq:
        if freq_p is not None:
            rewrite_label_value(freq_p, "Frequency", frequency.strip())
            outcome["frequency"] = "rewritten"
        else:
            freq_p = label_value_paragraph("Frequency", frequency.strip())
            _insert_field_paragraph(elements, freq_p, anchor=count_p)
            outcome["frequency"] = "inserted"
    elif freq_p is not None:
        # keep the annexure's own wording, but give the line the specification formatting
        rewrite_label_value(freq_p, "Frequency", _value_after_colon(freq_p))
        outcome["frequency"] = "kept"
    elif count_text is not None:
        # Excel flow, annexure has no Frequency line: add the default so every annexure has one
        freq_p = label_value_paragraph("Frequency", default_frequency)
        _insert_field_paragraph(elements, freq_p, anchor=count_p)
        outcome["frequency"] = "inserted"

    if count_text is not None:
        if count_p is not None:
            rewrite_label_value(count_p, "Count", count_text)
            outcome["count"] = "rewritten"
        else:
            count_p = label_value_paragraph("Count", count_text)
            if freq_p is not None and freq_p in elements:
                elements.insert(elements.index(freq_p) + 1, count_p)
            else:
                _insert_field_paragraph(elements, count_p, anchor=None)
            outcome["count"] = "inserted"
    if in_scope_text and count_p is not None and count_p in elements:
        # "In scope: 17 Core Routers, 25 Managed Switches ..." directly under the Count line
        elements.insert(elements.index(count_p) + 1, label_value_paragraph("In scope", in_scope_text))
        outcome["in_scope"] = "inserted"
    return outcome


WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
TEXT_WIDTH_EMU = int(15.9 * 360000)        # A4 with 2.54 cm margins
BIG_PICTURE_MIN_HEIGHT_EMU = 4 * 360000    # smaller floating pictures are icons placed beside text: left alone
MAX_SPACER_PARAGRAPHS = 3


def _wp(tag: str) -> str:
    return f"{{{WP_NS}}}{tag}"


def _is_blank_paragraph(p) -> bool:
    if p.tag != qn("w:p"):
        return False
    if "".join(t.text or "" for t in p.iter(qn("w:t"))).strip():
        return False
    return not any(True for _ in p.iter(qn("w:drawing"), qn("w:pict"), qn("w:br"), qn("w:sectPr"),
                                          qn("w:bookmarkStart"), qn("w:fldChar"), qn("w:instrText")))


def _floating_picture(p):
    """The one big floating picture of a text-free paragraph, else None."""
    if p.tag != qn("w:p") or "".join(t.text or "" for t in p.iter(qn("w:t"))).strip():
        return None
    anchors = list(p.iter(_wp("anchor")))
    if len(anchors) != 1 or any(True for _ in p.iter(qn("w:pict"))):
        return None
    a = anchors[0]
    extent = a.find(_wp("extent"))
    if a.find(_wp("wrapNone")) is None or extent is None or int(extent.get("cy")) < BIG_PICTURE_MIN_HEIGHT_EMU:
        return None
    return a


def make_pictures_inline(elements: list) -> int:
    """Turn the big floating methodology pictures of an annexure into inline pictures (own centred paragraph).

    The template floats them over blank paragraphs that only reserve room. When the text above grows (a longer
    Count line, an "In scope" line, edited wording) a floating picture slides off the page and is cut. An inline
    picture is never cut: Word moves it to the next page when it does not fit. A picture wider than the text
    column is scaled down in proportion. Returns how many pictures were converted."""
    done, i = 0, 0
    while i < len(elements):
        a = _floating_picture(elements[i])
        if a is None:
            i += 1
            continue
        p = elements[i]
        extent = a.find(_wp("extent"))
        cx, cy = int(extent.get("cx")), int(extent.get("cy"))
        if cx > TEXT_WIDTH_EMU:
            cy, cx = round(cy * TEXT_WIDTH_EMU / cx), TEXT_WIDTH_EMU
        inline = OxmlElement("wp:inline")
        for k in ("distT", "distB", "distL", "distR"):
            inline.set(k, "0")
        ext = OxmlElement("wp:extent")
        ext.set("cx", str(cx))
        ext.set("cy", str(cy))
        inline.append(ext)
        eff = OxmlElement("wp:effectExtent")
        for k in ("l", "t", "r", "b"):
            eff.set(k, "0")
        inline.append(eff)
        for tag in ("docPr", "cNvGraphicFramePr"):
            node = a.find(_wp(tag))
            if node is not None:
                inline.append(node)
        graphic = a.find(f"{{{A_NS}}}graphic")
        inline.append(graphic)
        for xfrm_ext in graphic.iter(f"{{{A_NS}}}ext"):            # the picture's own size inside the frame
            if xfrm_ext.get("cx") is not None:
                xfrm_ext.set("cx", str(cx))
                xfrm_ext.set("cy", str(cy))
        a.getparent().replace(a, inline)
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            p.insert(0, ppr)
        for old in ppr.findall(qn("w:tabs")) + ppr.findall(qn("w:jc")) + ppr.findall(qn("w:spacing")):
            ppr.remove(old)
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:before"), "120")
        sp.set(qn("w:after"), "240")
        ppr.append(sp)
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "center")
        ppr.append(jc)
        removed = 0
        while i + 1 < len(elements) and removed < MAX_SPACER_PARAGRAPHS and _is_blank_paragraph(elements[i + 1]):
            elements.pop(i + 1)                                   # the blank lines that reserved room
            removed += 1
        done += 1
        i += 1
    return done


def in_scope_line_text(rows: Iterable[dict]) -> str:
    """Rows of the scoping matrix with a number above 0 -> '17 Core Routers, 25 Managed Switches (L2/L3)'.

    Only whole numbers above 0 that were counted are listed; the text is the matrix's own row name."""
    parts = []
    for r in rows:
        value = r.get("value")
        if r.get("status") == "counted" and isinstance(value, (int, float)) and not isinstance(value, bool) and value > 0:
            name = " ".join(str(r.get("category") or "").split())
            if name:
                parts.append(f"{int(value)} {name}")
    return ", ".join(parts)


def _insert_field_paragraph(elements: list, new_p, *, anchor) -> None:
    """Insert before the Deliverables heading when present, otherwise at the end."""
    if anchor is not None and anchor in elements:
        elements.insert(elements.index(anchor), new_p)
        return
    for i, el in enumerate(elements):
        if el.tag == qn("w:p") and DELIVERABLES_RE.match(paragraph_text(el)):
            elements.insert(i, new_p)
            return
    elements.append(new_p)


# --------------------------------------------------------------------------- cross references
def renumber_cross_references(elements_or_doc, mapping: dict[int, int]) -> int:
    """Rewrite 'Annexure N' mentions in body text (not headings) using old->new numbers.

    Only references contained in a single text node are rewritten; returns how many were.
    Headings ("Annexure N: Title") are managed elsewhere and left alone.
    """
    if hasattr(elements_or_doc, "element"):
        roots = [elements_or_doc.element.body]
    else:
        roots = list(elements_or_doc)
    changed = 0
    for root in roots:
        for p in root.iter(qn("w:p")):
            if ANNEXURE_HEADING_RE.match(paragraph_text(p)) or "\t" in paragraph_text(p):
                continue  # headings and Contents lines
            for t in p.iter(qn("w:t")):
                if not t.text:
                    continue

                def repl(m: re.Match) -> str:
                    nonlocal changed
                    old = int(m.group(1))
                    new = mapping.get(old)
                    if new is None or new == old:
                        return m.group(0)
                    changed += 1
                    return m.group(0).replace(str(old), str(new))

                t.text = ANNEXURE_REF_RE.sub(repl, t.text)
    return changed
