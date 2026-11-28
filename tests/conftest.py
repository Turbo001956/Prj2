"""Shared fixtures for the prj2 test suite."""

from __future__ import annotations

import io
import json
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


@pytest.fixture()
def app_module(tmp_path, monkeypatch):
    """Import app.py with all runtime state redirected to a temp directory."""
    import app as module

    monkeypatch.setattr(module, "WORK_DIR", tmp_path / "workspace")
    module.app.config["TESTING"] = True
    module.app_state.clear()
    yield module
    module.app_state.clear()


@pytest.fixture()
def client(app_module):
    return app_module.app.test_client()


@pytest.fixture()
def sample_docx_bytes():
    from docx import Document

    doc = Document()
    doc.add_heading("Sample Document", level=1)
    doc.add_paragraph("Hello world paragraph.")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


@pytest.fixture()
def content_json():
    return {
        "rationale": "Rationale first paragraph.\n\nRationale second paragraph.",
        "aims": ["To design the solution.", "To test the solution."],
        "course_outcomes_achieved": ["CO1: Study concepts.", "CO2: Build solution."],
        "literature_review": ["Book A by Author - contributes to the project."],
        "proposed_methodology": ["Study requirements.", "Design the solution."],
        "actual_methodology": ["Finalised the topic.", "Implemented the solution."],
        "resources": [
            {"name": "Laptop", "specification": "8 GB RAM", "remarks": "1 per member"}
        ],
        "action_plan": [
            {"activity": "Topic finalization", "date_range": "01/01/25 to 07/01/25", "members": "Alpha"}
        ],
        "skills": ["Designed and debugged the solution."],
        "applications": ["Useful in restaurants."],
    }


def chat_returning(payload):
    """Build a stub chat_fn that always returns *payload*."""

    def _chat(prompt, **kwargs):
        return payload

    return _chat


@pytest.fixture()
def code_json():
    return {
        "language": "Python",
        "algorithm": [
            "Start the program and define the sample input data",
            "Initialise an empty result structure",
            "Process each item in the input data",
            "Store the computed result for the item",
            "Print the final result",
            "Stop the program",
        ],
        "code": (
            "scores = [85, 72, 96, 61, 88]\n"
            "top = max(scores)\n"
            'print("Scores:", scores)\n'
            'print("Highest score:", top)\n'
            'print("Average:", sum(scores) / len(scores))\n'
        ),
        "stdin": "",
    }


@pytest.fixture()
def translated_json():
    return {
        "language": "Python",
        "algorithm": ["Start", "Compute", "Print", "Stop"],
        "code": 'print("Translated program output")\n',
        "stdin": "",
    }


@pytest.fixture()
def variants_json():
    return {
        "variants": [
            {"label": "sample A", "stdin": "", "code": 'print("Sample A: 10 items")\n'},
            {"label": "sample B", "stdin": "", "code": 'print("Sample B: 99 items")\n'},
        ]
    }


@pytest.fixture()
def report_chat(content_json, code_json, translated_json, variants_json):
    def _chat(prompt, **kwargs):
        system = str(kwargs.get("system_prompt") or "")
        if "MICROPROJECT CODE GENERATOR" in system:
            return json.dumps(code_json)
        if "MICROPROJECT CODE TRANSLATOR" in system:
            return json.dumps(translated_json)
        if "MICROPROJECT RUN VARIANT GENERATOR" in system:
            return json.dumps(variants_json)
        return json.dumps(content_json)

    return _chat
