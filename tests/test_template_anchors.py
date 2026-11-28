"""Template preflight validation tests."""

from __future__ import annotations

from docx import Document

from report.template_anchors import ANCHORS, validate_template


def test_real_template_satisfies_every_anchor():
    assert validate_template() == []
    assert len(ANCHORS) > 30


def test_missing_template_is_reported(tmp_path):
    missing = validate_template(tmp_path / "nope.docx")
    assert missing and "not found" in missing[0]


def test_broken_template_reports_all_missing_anchors(tmp_path):
    path = tmp_path / "broken.docx"
    doc = Document()
    doc.add_paragraph("A totally different document")
    doc.save(str(path))
    missing = validate_template(path)
    assert len(missing) > 10
    assert any("SUBJECT NAME:" in item for item in missing)
