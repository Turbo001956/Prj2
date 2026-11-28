"""Tests for code generation, execution and result images."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from report.codegen import (
    build_output_images,
    generate_code,
    detect_requested_language,
    generate_flowchart_image,
    generate_output_variants,
    make_output_images,
    normalize_language,
    render_output_image,
    run_code,
    run_with_repair,
    translate_code,
)

from conftest import chat_returning


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("c", "C"), ("C++", "C++"), ("cpp", "C++"), ("py", "Python"),
        ("javascript", "JavaScript"), ("js", "JavaScript"), ("java", "Java"),
        ("something else", "C"),
    ],
)
def test_normalize_language(raw, expected):
    assert normalize_language(raw) == expected


def test_generate_code_parses_ai_output():
    payload = {
        "language": "Python",
        "algorithm": ["1. Read input", "2. Process it"],
        "code": 'print("hello")',
        "stdin": "",
    }
    result = generate_code(
        chat_returning(json.dumps(payload)),
        topic="Demo", subject_name="Data Analytics", description="A description",
    )
    assert result["language"] == "Python"
    assert result["algorithm"] == ["Read input", "Process it"]
    assert result["code"] == 'print("hello")'


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("Implementation of LRU page replacement in C", "C"),
        ("C++ implementation of a scheduler", "C++"),
        ("Data analysis using Python", "Python"),
        ("Java program", "Java"),
        ("Web app in JavaScript", "JavaScript"),
        ("Operating System project", None),
    ],
)
def test_detect_requested_language(text, expected):
    assert detect_requested_language(text) == expected


def test_generate_code_forces_language_from_topic():
    calls = []

    def chat(prompt, **kwargs):
        calls.append(prompt)
        if "MUST be C" in prompt and len(calls) == 1:
            return json.dumps({"language": "Python", "code": "print('wrong')"})
        return json.dumps({"language": "C", "code": "#include <stdio.h>\nint main(void){return 0;}"})

    result = generate_code(
        chat, topic="LRU in C", subject_name="Operating System", description="A C program."
    )
    assert result["language"] == "C"
    assert "#include" in result["code"]
    assert len(calls) == 2


def test_generate_code_returns_none_without_code():
    assert generate_code(
        chat_returning("Error: AI request failed"),
        topic="Demo", subject_name="OSY", description="A description",
    ) is None


def test_run_code_executes_python_and_captures_output():
    result = run_code({"language": "Python", "code": 'print("LRU hit")\n', "stdin": ""})
    assert result["ok"] is True
    assert "LRU hit" in result["output"]


def test_run_code_transcript_shows_command():
    result = run_code({"language": "Python", "code": 'print("hello")\n'})
    assert result["output"].startswith("$ ")
    assert "hello" in result["output"]
    assert result["exit_code"] == 0


def test_run_code_echoes_interactive_input():
    code = 'value = input("Enter value: ")\nprint("Got", value)\n'
    result = run_code({"language": "Python", "code": code, "stdin": "42\n"})
    assert "Enter value" in result["output"]
    assert "42" in result["output"]
    assert result["ok"] is True


def test_run_with_repair_retries_once():
    def chat(prompt, **kwargs):
        if "MICROPROJECT CODE FIXER" in str(kwargs.get("system_prompt") or ""):
            return json.dumps({"code": 'print("fixed")\n', "algorithm": [], "stdin": ""})
        return "{}"

    spec = {"language": "Python", "code": "raise ValueError('boom')\n", "stdin": ""}
    fixed, result, repaired = run_with_repair(chat, spec, "Demo")
    assert repaired is True
    assert result["ok"] is True
    assert "fixed" in result["output"]


def test_run_code_reports_runtime_error():
    result = run_code({"language": "Python", "code": "raise ValueError('boom')\n"})
    assert result["ok"] is False
    assert "boom" in result["output"]


@pytest.mark.skipif(not __import__("shutil").which("gcc"), reason="gcc not installed")
def test_run_code_compiles_and_runs_c():
    code = '#include <stdio.h>\nint main(){printf("C output %d\\n", 42);return 0;}\n'
    result = run_code({"language": "C", "code": code})
    assert result["ok"] is True
    assert "C output 42" in result["output"]


def test_render_output_image(tmp_path):
    path = render_output_image("Highest score: 96\nAverage: 80.4", tmp_path / "out.png", "Python")
    assert path.exists() and path.stat().st_size > 1000
    from PIL import Image
    with Image.open(path) as image:
        assert image.width > 500 and image.height > 100


def test_generate_output_variants_are_parsed():
    payload = {"variants": [
        {"label": "first case", "stdin": "1\n", "code": ""},
        {"label": "second case", "stdin": "2\n", "code": ""},
    ]}
    variants = generate_output_variants(
        chat_returning(json.dumps(payload)),
        spec={"code": "x = input()", "stdin": "0", "language": "Python"},
        topic="LRU", count=2,
    )
    assert [v["label"] for v in variants] == ["first case", "second case"]
    assert [v["stdin"] for v in variants] == ["1\n", "2\n"]


def test_build_output_images_uses_distinct_runs(tmp_path, variants_json):
    images = build_output_images(
        chat_returning(json.dumps(variants_json)),
        {"language": "Python", "code": 'print("original")\n', "stdin": "", "output": "$ python program.py\noriginal"},
        topic="LRU", stem="LRU", folder=tmp_path, count=2,
    )
    assert len(images) == 2
    assert "sample A" in images[0]["name"]
    assert "sample B" in images[1]["name"]
    assert Path(images[0]["path"]).exists() and Path(images[1]["path"]).exists()


def test_generate_flowchart_image(tmp_path):
    path = generate_flowchart_image(["Start", "Read data", "Print result"], tmp_path / "flow.png")
    assert path is not None and path.exists()
    assert generate_flowchart_image([], tmp_path / "empty.png") is None


def test_output_image_is_large_and_named(tmp_path):
    from PIL import Image

    path = render_output_image("Line one\nLine two", tmp_path / "named.png", "C", name="My output")
    with Image.open(path) as image:
        assert image.width == 780
        assert image.height >= 200
    assert path.exists()


def test_make_output_images_are_distinct_and_named(tmp_path):
    images = make_output_images("Result: 42", "LRU", "C", tmp_path, count=2)
    assert len(images) == 2
    assert images[0]["path"] != images[1]["path"]
    assert images[0]["name"] != images[1]["name"]
    assert "_output_1.png" in images[0]["path"]
    assert "_output_2.png" in images[1]["path"]
    from PIL import Image
    with Image.open(images[0]["path"]) as first, Image.open(images[1]["path"]) as second:
        assert first.tobytes() != second.tobytes()


def test_translate_code_parses_ai_output():
    payload = {"language": "Python", "algorithm": ["Start", "Stop"], "code": 'print("ok")'}
    result = translate_code(
        chat_returning(json.dumps(payload)),
        code="#include <stdio.h>", source_language="C",
        target_language="Python", topic="LRU",
    )
    assert result["language"] == "Python"
    assert result["code"] == 'print("ok")'
