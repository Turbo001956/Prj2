"""Tests for syllabus text extraction and CO parsing."""

from __future__ import annotations

import json

import pytest

from report.syllabus_parser import extract_syllabus_text, parse_syllabus

from conftest import chat_returning


def test_extract_syllabus_text_reads_docx_paragraphs_and_tables(tmp_path):
    from docx import Document

    path = tmp_path / "syllabus.docx"
    doc = Document()
    doc.add_paragraph("Data Analytics - Course Outcomes")
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "CO1: Analyse datasets."
    doc.save(str(path))

    text = extract_syllabus_text(path)
    assert "Data Analytics" in text
    assert "CO1: Analyse datasets." in text


def test_extract_syllabus_text_rejects_unknown_extension(tmp_path):
    with pytest.raises(ValueError):
        extract_syllabus_text(tmp_path / "syllabus.txt")


def test_parse_syllabus_prefixes_and_cleans_outcomes():
    raw = json.dumps({
        "subject_name": "Data Analytics",
        "subject_code": "DA501",
        "course_outcomes": ["Analyse datasets.", "", "CO2: Visualize results."],
    })
    parsed = parse_syllabus(chat_returning(raw), "syllabus text here")
    assert parsed["subject_name"] == "Data Analytics"
    assert parsed["subject_code"] == "DA501"
    assert parsed["course_outcomes"] == [
        "CO1: Analyse datasets.",
        "CO2: Visualize results.",
    ]


def test_parse_syllabus_handles_malformed_ai_output():
    parsed = parse_syllabus(chat_returning("no json here"), "syllabus text")
    assert parsed == {"subject_name": "", "subject_code": "", "course_outcomes": []}


def test_parse_syllabus_rejects_empty_text():
    with pytest.raises(ValueError):
        parse_syllabus(chat_returning("{}"), "   ")
