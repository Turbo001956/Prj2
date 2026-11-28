"""Tests for AI content generation and normalization."""

from __future__ import annotations

import json
from datetime import date

import pytest

from report.ai import AIError
from report.generator import (
    _strip_manual_numbering,
    generate_report_content,
    normalize_content,
)

from conftest import chat_returning


def test_normalize_content_fills_every_section():
    content = normalize_content(
        {}, members=["Alpha", "Beta"], topic="Review Analysis",
        subject_name="Data Analytics", start_date=date(2025, 1, 1),
    )
    for key in (
        "rationale", "aims", "course_outcomes_achieved", "literature_review",
        "proposed_methodology", "actual_methodology", "resources",
        "action_plan", "skills", "applications",
    ):
        assert content[key], f"missing fallback for {key}"
    assert "Review Analysis" in content["rationale"]
    assert "01/01/25" in content["action_plan"][0]["date_range"]
    assert content["action_plan"][0]["members"] == "Alpha, Beta"


def test_fallback_skills_are_topic_specific():
    content = normalize_content({}, members=["Alpha"], topic="LRU page replacement", subject_name="Operating System")
    joined = " ".join(content["skills"]).lower()
    assert "lru page replacement" in joined
    assert "hit ratio" in joined
    assert "cost estimation" not in joined
    assert "user manuals" not in joined


def test_action_plan_lists_every_team_member():
    content = normalize_content(
        {"action_plan": [{"activity": "Topic", "date_range": "01/01/25 to 07/01/25",
                          "members": "Alpha"}]},
        members=["Alpha", "Beta", "Charlie"], topic="T", subject_name="S",
    )
    assert content["action_plan"][0]["members"] == "Alpha, Beta, Charlie"


def test_normalize_content_keeps_generated_values():
    content = normalize_content(
        {"aims": ["1. First aim", "2) Second aim"], "rationale": "Given rationale."},
        members=[], topic="T", subject_name="S",
    )
    assert content["rationale"] == "Given rationale."
    assert content["aims"] == ["First aim", "Second aim"]


@pytest.mark.parametrize(
    ("raw", "expected"),
    [("1. Do it", "Do it"), ("2) Next", "Next"), ("10: Last", "Last"), ("Plain", "Plain")],
)
def test_strip_manual_numbering(raw, expected):
    assert _strip_manual_numbering(raw) == expected


def test_generate_report_content_accepts_json(content_json):
    content = generate_report_content(
        chat_returning(json.dumps(content_json)),
        topic="Review Analysis", description="A long enough description for the Aim paragraph.",
        subject_name="Data Analytics", course_outcomes=["CO1: Study."],
        members=[{"name": "Alpha"}],
    )
    assert content["rationale"] == content_json["rationale"]
    assert content["aims"] == content_json["aims"]


def test_generate_report_content_accepts_fenced_json(content_json):
    raw = "```json\n" + json.dumps(content_json) + "\n```"
    content = generate_report_content(
        chat_returning(raw), topic="T", description="A long enough description for the Aim paragraph.",
        subject_name="S", course_outcomes=[], members=[],
    )
    assert content["rationale"] == content_json["rationale"]


@pytest.mark.parametrize(
    "raw",
    [
        "",
        "Error: AI request failed (rate limit)",
        "not json at all",
        json.dumps({"rationale": "", "aims": [], "actual_methodology": []}),
        "{}",
    ],
)
def test_generate_report_content_rejects_unusable_output(raw):
    with pytest.raises(AIError):
        generate_report_content(
            chat_returning(raw), topic="T", description="A long enough description for the Aim paragraph.",
            subject_name="S", course_outcomes=[], members=[],
        )
