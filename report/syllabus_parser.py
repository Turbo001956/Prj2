"""Extract course outcomes and subject metadata from an uploaded syllabus file.

Supports .docx natively via python-docx and .pdf via pypdf. The extracted text
is sent to the AI provider, which returns a structured JSON payload describing
the subject and its course outcomes (COs).
"""

from __future__ import annotations

from pathlib import Path

from .ai import extract_json


def extract_syllabus_text(path: str | Path) -> str:
    """Return plain text from a syllabus DOCX or PDF file."""
    path = Path(path)
    suffix = path.suffix.lower()

    if suffix == ".docx":
        import docx

        document = docx.Document(str(path))
        parts = [p.text for p in document.paragraphs if p.text and p.text.strip()]
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    text = cell.text.strip()
                    if text:
                        parts.append(text)
        return "\n".join(parts)

    if suffix == ".pdf":
        try:
            from pypdf import PdfReader
        except ImportError as exc:  # pragma: no cover - optional dependency
            raise RuntimeError(
                "pypdf is required to read PDF syllabus files. "
                "Install it with: pip install pypdf"
            ) from exc

        reader = PdfReader(str(path))
        return "\n".join((page.extract_text() or "") for page in reader.pages)

    raise ValueError(f"Unsupported syllabus file type: {suffix}")


_SYLLABUS_SYSTEM_PROMPT = """\
You are an academic assistant for a polytechnic (MSBTE-style) micro-project tool.
Read the syllabus text the user provides and return ONLY a JSON object, no prose, with this shape:

{
  "subject_name": "full subject name in title case",
  "subject_code": "code if present, else empty string",
  "course_outcomes": [
    "CO1: full outcome text",
    "CO2: full outcome text"
  ]
}

Rules:
- course_outcomes must contain every explicit Course Outcome / CO listed in the syllabus, in order.
- Keep each outcome concise but complete (one sentence each). Prefix each with "CO1:", "CO2:", ... when the syllabus does not already number them.
- If no explicit COs exist, derive 4 to 6 outcome statements that clearly map to the syllabus coverage, still prefixed CO1..COn.
- If the syllabus names a subject, use it exactly. Subject code only when explicitly present.
- Return valid JSON only. No markdown fences, no commentary.
"""


def parse_syllabus(chat_fn, syllabus_text: str, max_chars: int = 30000) -> dict:
    """Parse a syllabus into {subject_name, subject_code, course_outcomes}.

    ``chat_fn`` is the AI chat function (``core.chat_with_openrouter`` after the
    Groq monkeypatch in app.py).
    """
    text = (syllabus_text or "").strip()
    if not text:
        raise ValueError("Syllabus file appears to be empty or could not be read.")

    prompt = (
        "Extract the subject metadata and course outcomes from this syllabus:\n\n"
        + text[:max_chars]
    )
    raw = chat_fn(
        prompt,
        system_prompt=_SYLLABUS_SYSTEM_PROMPT,
        max_tokens=2000,
        stream_to_screen=False,
    )

    data = _json_from_response(raw)
    outcomes = data.get("course_outcomes") or []
    cleaned = []
    for i, outcome in enumerate(outcomes, start=1):
        item = str(outcome).strip()
        if not item:
            continue
        if not item.upper().startswith("CO"):
            item = f"CO{i}: {item}"
        cleaned.append(item)

    return {
        "subject_name": str(data.get("subject_name") or "").strip(),
        "subject_code": str(data.get("subject_code") or "").strip(),
        "course_outcomes": cleaned,
    }


def _json_from_response(raw) -> dict:
    """Back-compatible alias for the shared JSON extractor."""
    return extract_json(raw)
