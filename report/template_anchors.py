"""Declared template anchors used by ``template_builder``.

Keeping them in one place makes the college template swappable: a missing
anchor is reported *before* any paid AI work starts, listing every problem
at once instead of failing halfway through the build.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

DEFAULT_TEMPLATE = Path(__file__).resolve().parent.parent / "OSY_MP.docx"


@dataclass(frozen=True)
class Anchor:
    name: str
    text: str
    mode: str = "eq"


ANCHORS: tuple[Anchor, ...] = (
    Anchor("cover subject", "SUBJECT NAME:", "startswith"),
    Anchor("cover department", "DEPARTMENT:", "startswith"),
    Anchor("cover semester", "SEMESTER:", "startswith"),
    Anchor("cover title", "MICRO PROJECT TITLE:", "startswith"),
    Anchor("cover year", "YEAR:", "startswith"),
    Anchor("cover guide", "UNDER THE GUIDANCE OF:", "startswith"),
    Anchor("cover team", "PREPARED BY:", "startswith"),
    Anchor("certificate block", "Maharashtra State Board of Technical Education"),
    Anchor("certificate text", "This is to certify", "startswith"),
    Anchor("acknowledgement", "ACKNOWLEDGMENT", "startswith"),
    Anchor("team list", "Names of Team Members with Roll Nos."),
    Anchor("faculty signature", "Signature of Responsible Faculty"),
    Anchor("aim", "Aim of the microproject:", "startswith"),
    Anchor("proposal cos", "Course Outcomes Addressed"),
    Anchor("co intro", "This project aligns with", "startswith"),
    Anchor("proposed methodology", "Proposed Methodology"),
    Anchor("action plan", "Action Plan"),
    Anchor("proposal resources", "Resources Required"),
    Anchor("responsible members", "Name of responsible team members"),
    Anchor("approval", "Approved by the responsible faculty"),
    Anchor("report title", "Title:", "startswith"),
    Anchor("rationale", "Rationale"),
    Anchor("aims", "Aims/Benefits of the Micro-Project"),
    Anchor("achieved cos", "Course Outcomes Achieved"),
    Anchor("literature review", "Literature Review"),
    Anchor("actual methodology", "Actual Methodology Followed"),
    Anchor("actual resources", "Actual Resources Used"),
    Anchor("outputs", "Outputs of the Microproject"),
    Anchor("skills", "Skills Developed", "startswith"),
    Anchor("algorithm", "Algorithm:"),
    Anchor("flowchart", "Flowchart:"),
    Anchor("code", "Code:"),
    Anchor("python code", "Python Code"),
    Anchor("c code", "C Code"),
    Anchor("output", "Output:"),
    Anchor("skills list", "Skills Developed / Learning outcome of this Micro-Project"),
    Anchor("applications", "9.0 Applications of this Micro-Project"),
    Anchor("evaluation sheet", "Micro Project Evaluation Sheet"),
)


def validate_template(path: str | Path | None = None) -> list[str]:
    """Return a list of missing/malformed anchors (empty means template is OK)."""
    template = Path(path) if path is not None else DEFAULT_TEMPLATE
    if not template.exists():
        return [f"Template file not found: {template}"]

    from docx import Document

    try:
        doc = Document(str(template))
    except Exception as exc:
        return [f"Template could not be opened: {exc}"]

    texts = [p.text.strip() for p in doc.paragraphs]
    missing = []
    for anchor in ANCHORS:
        if anchor.mode == "startswith":
            found = any(text.startswith(anchor.text) for text in texts)
        else:
            found = anchor.text in texts
        if not found:
            missing.append(f"{anchor.name}: {anchor.text!r} ({anchor.mode})")
    return missing
