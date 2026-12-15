"""The PDF preview and download must not depend on the page analysis: if only PyMuPDF fails, the PDF is still offered."""
from __future__ import annotations

import sys
from pathlib import Path

BACKEND = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BACKEND))

import proposal_pdf  # noqa: E402


def test_a_broken_analysis_still_leaves_a_previewable_pdf(monkeypatch, tmp_path):
    pdf = tmp_path / "x.pdf"
    pdf.write_bytes(b"%PDF-1.4 fake")
    monkeypatch.setattr(proposal_pdf, "available_engine", lambda: "libreoffice")
    monkeypatch.setattr(proposal_pdf, "render_pdf", lambda *a, **k: pdf)

    def broken(*a, **k):
        raise ImportError("DLL load failed while importing _extra")
    monkeypatch.setattr(proposal_pdf, "analyze_pdf", broken)
    check = proposal_pdf.check_document(tmp_path / "x.docx", 3)
    assert check.preview_ready and check.pdf_path == pdf and check.engine == "libreoffice"
    assert not check.verified and not check.analyzed and "page analysis unavailable" in check.note
    assert "not verified" in check.header_value()


def test_a_failed_render_still_means_no_preview(monkeypatch, tmp_path):
    monkeypatch.setattr(proposal_pdf, "available_engine", lambda: "libreoffice")

    def fail(*a, **k):
        raise proposal_pdf.RenderError("soffice crashed")
    monkeypatch.setattr(proposal_pdf, "render_pdf", fail)
    check = proposal_pdf.check_document(tmp_path / "x.docx", 3)
    assert not check.preview_ready and not check.verified and "render failed" in check.note


def test_a_fully_analysed_pdf_is_verified(monkeypatch, tmp_path):
    pdf = tmp_path / "x.pdf"
    pdf.write_bytes(b"%PDF-1.4 fake")
    analysis = proposal_pdf.PdfAnalysis if hasattr(proposal_pdf, "PdfAnalysis") else None
    assert analysis is not None
    monkeypatch.setattr(proposal_pdf, "available_engine", lambda: "word")
    monkeypatch.setattr(proposal_pdf, "render_pdf", lambda *a, **k: pdf)
    monkeypatch.setattr(proposal_pdf, "analyze_pdf", lambda p: type("A", (), {"page_count": 9, "blank_pages": []})())
    monkeypatch.setattr(proposal_pdf, "measure_heading_pages", lambda a, n: {})
    check = proposal_pdf.check_document(tmp_path / "x.docx", 3)
    assert check.verified and check.preview_ready and check.page_count == 9
