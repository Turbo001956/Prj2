"""Tests for the shared AI JSON layer."""

from __future__ import annotations

import pytest

from report.ai import AIError, chat_json, extract_json


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ('{"a": 1}', {"a": 1}),
        ("```json\n{\"a\": 1}\n```", {"a": 1}),
        ("Here you go: {\"a\": 1} done", {"a": 1}),
        ("", {}),
        ("Error: AI request failed (429)", {}),
        ("not json", {}),
    ],
)
def test_extract_json(raw, expected):
    assert extract_json(raw) == expected


def test_chat_json_repairs_on_second_attempt():
    calls = []

    def chat(prompt, **kwargs):
        calls.append(prompt)
        return '```json\n{"topic": "ok"}\n```' if len(calls) == 2 else "not json"

    result = chat_json(chat, prompt="give JSON", system="sys", retries=2)
    assert result == {"topic": "ok"}
    assert len(calls) == 2
    assert "REMINDER" in calls[1]


def test_chat_json_validates_and_raises():
    def chat(prompt, **kwargs):
        return '{"wrong": "keys"}'

    with pytest.raises(AIError):
        chat_json(
            chat, prompt="p", system="s", retries=1,
            validate=lambda data: "right" in data, required=("right",),
        )


def test_chat_json_passes_json_mode_to_groq_shim():
    def chat(prompt, **kwargs):
        assert kwargs.get("json_mode") is True
        return '{"ok": true}'

    chat.is_groq = True
    assert chat_json(chat, prompt="p", system="s") == {"ok": True}
