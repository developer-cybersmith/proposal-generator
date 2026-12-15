"""Methodology pictures must never be cut by a page edge: big floating pictures become inline pictures."""
from __future__ import annotations

import copy
import io
import sys
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

import proposal_fields as pf  # noqa: E402

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def picture_paragraph(cx: int, cy: int, text: str = "", wrap: str = "wrapNone"):
    return parse_xml(f"""<w:p {NS}><w:pPr><w:tabs><w:tab w:val="left" w:pos="1944"/></w:tabs></w:pPr>
      <w:r>{f'<w:t>{text}</w:t>' if text else ''}<w:drawing>
      <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0"
                 locked="0" layoutInCell="1" allowOverlap="1">
        <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>242455</wp:posOffset></wp:positionH>
        <wp:positionV relativeFrom="paragraph"><wp:posOffset>45951</wp:posOffset></wp:positionV>
        <wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="1905" b="7620"/><wp:{wrap}/>
        <wp:docPr id="5" name="Picture 5"/><wp:cNvGraphicFramePr/>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>
          <pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr>
          <pic:blipFill><a:blip r:embed="rId14"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
          <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic>
      </wp:anchor></w:drawing></w:r></w:p>""")


def blank():
    return parse_xml(f"<w:p {NS}/>")


def text_paragraph(text):
    return parse_xml(f'<w:p {NS}><w:r><w:t>{text}</w:t></w:r></w:p>')


def test_a_big_floating_picture_becomes_an_inline_centred_picture_and_the_spacers_go():
    els = [text_paragraph("Comments"), picture_paragraph(5237018, 2945751), blank(), blank(), blank(), blank(),
           text_paragraph("Next")]
    assert pf.make_pictures_inline(els) == 1
    assert [e.tag for e in els].count(qn("w:p")) == 4                      # three spacers gone, one kept
    p = els[1]
    assert not list(p.iter("{%s}anchor" % pf.WP_NS)) and len(list(p.iter("{%s}inline" % pf.WP_NS))) == 1
    assert p.find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val")) == "center"
    assert p.find(qn("w:pPr")).find(qn("w:tabs")) is None
    ext = next(p.iter("{%s}extent" % pf.WP_NS))
    assert (ext.get("cx"), ext.get("cy")) == ("5237018", "2945751")        # fits: size unchanged
    assert next(p.iter(qn("a:blip"))).get(qn("r:embed")) == "rId14"           # same image


def test_a_picture_wider_than_the_text_column_is_scaled_down_in_proportion():
    els = [picture_paragraph(7080759, 4010025)]
    pf.make_pictures_inline(els)
    ext = next(els[0].iter("{%s}extent" % pf.WP_NS))
    cx, cy = int(ext.get("cx")), int(ext.get("cy"))
    assert cx == pf.TEXT_WIDTH_EMU and abs(cy / cx - 4010025 / 7080759) < 0.001
    inner = next(els[0].iter("{%s}ext" % pf.A_NS))
    assert (int(inner.get("cx")), int(inner.get("cy"))) == (cx, cy)


def test_icons_text_paragraphs_and_wrapped_pictures_are_left_alone():
    icon = picture_paragraph(792000, 288000)                              # 2.2 x 0.8 cm, sits beside text
    with_text = picture_paragraph(5237018, 2945751, text="Frequency: One Time")
    wrapped = picture_paragraph(5237018, 2945751, wrap="wrapSquare")
    els = [icon, with_text, wrapped, blank()]
    before = [copy.deepcopy(e) for e in els]
    assert pf.make_pictures_inline(els) == 0
    assert len(els) == 4 and all(a.xml == b.xml for a, b in zip(els, before))


def test_spacers_with_content_are_never_removed():
    page_break = parse_xml(f'<w:p {NS}><w:r><w:br w:type="page"/></w:r></w:p>')
    els = [picture_paragraph(5237018, 2945751), page_break, blank()]
    pf.make_pictures_inline(els)
    assert len(els) == 3 and els[1] is page_break          # a page break stops the clean-up; nothing was removed


def test_the_generated_annexures_have_no_big_floating_pictures(tmp_path):
    """End to end on the real template: every annexure's methodology picture is inline in the built proposal."""
    import os
    from fastapi.testclient import TestClient
    os.environ["RATE_LIMIT_DISABLED"] = "1"
    import css_proposal_generator as gen
    sample = BACKEND.parents[1] / "css_scoping_testset" / "samples" / "02_known_only.xlsx"
    c = TestClient(gen.app)
    r = c.post("/upload-excel/", files={"file": (sample.name, sample.read_bytes())})
    draft = r.json()["draft_id"]
    got = c.post(f"/draft/{draft}/generate/")
    assert got.status_code == 200, got.text[:300]
    doc = Document(io.BytesIO(got.content))
    body = list(doc.element.body)
    import re
    heads = [i for i, el in enumerate(body) if el.tag == qn("w:p") and re.match(
        r"^Annexure 1:[^\t]*$", "".join(t.text or "" for t in el.iter(qn("w:t"))).strip())]
    first_annexure = heads[-1]          # the fixed front pages (methodology overview etc.) come before it and stay as they are
    floating, inline = 0, 0
    for el in body[first_annexure:]:
        for a in el.iter("{%s}anchor" % pf.WP_NS):
            cy = int(a.find("{%s}extent" % pf.WP_NS).get("cy"))
            floating += cy >= pf.BIG_PICTURE_MIN_HEIGHT_EMU and a.find("{%s}wrapNone" % pf.WP_NS) is not None
        inline += len(list(el.iter("{%s}inline" % pf.WP_NS)))
    assert floating == 0 and inline >= 2
