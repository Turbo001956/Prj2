"""AI generation of micro-project report content sections.

One structured JSON call produces every narrative section (rationale, aims,
literature review, methodology, resources, action plan, skills, applications).
The assembled dict is consumed by ``report.template_builder``.
"""

from __future__ import annotations

import re
from datetime import date, timedelta

from .ai import chat_json, extract_json

_GENERATION_SYSTEM_PROMPT = """\
You are an expert academic writer for MSBTE (Maharashtra State Board of
Technical Education) diploma micro-project reports. Given a micro-project
topic, a short student description, the subject name, and its course outcomes,
return ONLY a single JSON object (no markdown fences, no commentary) with
exactly these keys:

{
  "rationale": "2 to 3 substantial paragraphs (separated by \\n\\n, each 4-6 sentences) explaining why this project matters for the subject and industry",
  "aims": ["4 to 6 aim statements, each starting with an infinitive ('To design...', 'To implement...', 'To analyse...') and specific to this topic"],
  "course_outcomes_achieved": ["CO1: ...", "CO2: ..."],
  "literature_review": [
    "One paragraph per reviewed source (each 1-2 sentences). Cover 5 to 8 items. Write each item in the form 'Title by Authors - what it contributes to THIS project'. Every reference MUST belong to the SUBJECT named in the request: pick 2-3 real, well-known textbooks standard for that subject plus concept pages from GeeksforGeeks, W3Schools, Tutorialspoint or equivalent. Never cite a textbook or topic from a different discipline (for example, never cite an Operating Systems, DBMS or Web Technology book for a Data Analytics project)."
  ],
  "proposed_methodology": ["6 to 9 numbered-style steps describing the PLAN of work, each starting with an action verb"],
  "actual_methodology": ["10 to 13 steps describing work actually carried out, written in the past tense, including topic finalization, study, design, coding, testing, debugging, and report preparation"],
  "resources": [
    {"name": "Laptop", "specification": "Intel Core i5 or above, 8 GB RAM", "remarks": "1 per team member"},
    {"name": "<IDE or tool matching the project language>", "specification": "<compiler/interpreter version>", "remarks": "Latest stable"},
    {"name": "Educational websites", "specification": "GeeksforGeeks, W3Schools, Tutorialspoint", "remarks": "Internet"}
  ],
  "action_plan": [
    {"activity": "Finalization of Topic", "date_range": "<start> to <end>", "members": "comma separated team member names"},
    ... 6 to 9 rows covering topic finalization, proposal, literature study, design, implementation, testing, report preparation, submission
  ],
  "skills": ["8 to 10 concrete learning-outcome bullets, each starting with an action verb ('Designed...', 'Implemented...', 'Measured...', 'Debugged...')"],
  "applications": ["7 to 9 real-world application bullets for this project"]
}

STRICT RULES:
- course_outcomes_achieved MUST reuse the exact CO list the user supplies (all of them, verbatim).
- EVERY section must be specific to the given topic AND subject - terminology, examples,
  tools, libraries, datasets and references must all fit that subject. Never import
  concepts, books or tools from an unrelated discipline.
- Tone: formal academic English, MSBTE diploma level, no first-person plural beyond 'the team'.
- action_plan date_range must use the format DD/MM/YY and span a plausible 4 to 6 week project window.
- members field: cycle through the provided team member names across rows.
- skills MUST describe abilities gained by doing THIS topic in THIS subject:
  name the actual algorithm, data structure, tool or metric involved (for example
  page frames, hit ratio, queues, pointers, arrays). Never use generic filler about
  cost estimation, UML, project planning, purchase decisions or user manuals.
- Return valid JSON only.
"""


_DESCRIPTION_SYSTEM_PROMPT = """\
You write the short project description that goes into the Aim section of an
MSBTE micro-project report. Given the topic, subject and team members, write
4 to 6 plain sentences as ONE paragraph describing: the problem the project
solves, what the system or product will do, and its main features. Formal
academic English, MSBTE diploma level. NEVER return just the subject name,
the topic, or a short phrase - always a full multi-sentence paragraph.
Return ONLY the description text - no JSON, no headings, no preamble.
"""


def generate_description(
    chat_fn,
    *,
    topic: str,
    subject_name: str = "",
    members: list[dict] | None = None,
    syllabus_text: str = "",
) -> str:
    """Draft a short (4-6 sentence) project description with the AI.

    Used when the student leaves the wizard's description box empty or writes
    only a line or two.
    """
    names = [str(m.get("name") or "").strip() for m in (members or []) if str(m.get("name") or "").strip()]
    members_line = ", ".join(names) if names else "the team"
    user_prompt = (
        f"Micro-project topic: {topic}\n"
        f"Subject: {subject_name or 'not specified'}\n"
        f"Team members: {members_line}\n"
    )
    if str(syllabus_text or "").strip():
        user_prompt += f"Subject syllabus excerpt:\n{syllabus_text[:1500]}\n"
    user_prompt += "Write the short project description now."
    raw = chat_fn(
        user_prompt,
        system_prompt=_DESCRIPTION_SYSTEM_PROMPT,
        max_tokens=700,
        stream_to_screen=False,
    )
    text = str(raw or "").strip()
    if text.startswith("```"):
        lines = [ln for ln in text.splitlines() if not ln.strip().startswith("```")]
        text = "\n".join(lines).strip()
    return text


def generate_report_content(
    chat_fn,
    *,
    topic: str,
    description: str,
    subject_name: str,
    course_outcomes: list[str],
    members: list[dict],
    start_date: date | None = None,
) -> dict:
    """Generate all narrative sections for the micro-project report.

    Returns the normalized content dict consumed by the template builder.
    """
    member_names = [m.get("name", "").strip() for m in members if m.get("name", "").strip()]
    members_line = ", ".join(member_names) if member_names else "Team Member"

    user_prompt = (
        f"Micro-project topic: {topic}\n"
        f"Subject: {subject_name}\n"
        f"Team members: {members_line}\n"
        f"Course outcomes:\n- " + "\n- ".join(course_outcomes) + "\n\n"
        f"Short project description provided by the student:\n{description}\n\n"
        "Generate the full report content JSON now. Every textbook, website, tool, "
        "library and example you mention must be relevant to the subject above."
    )

    data = chat_json(
        chat_fn,
        prompt=user_prompt,
        system=_GENERATION_SYSTEM_PROMPT,
        max_tokens=5000,
        validate=_has_report_content,
        required=_CORE_SECTIONS,
    )
    return normalize_content(
        data,
        members=member_names,
        start_date=start_date,
        topic=topic,
        subject_name=subject_name,
    )


# The narrative sections the report cannot exist without. Used to tell a real
# (possibly partial) answer from an empty/errored one before we build a DOCX
# full of normalize_content() fallback filler.
_CORE_SECTIONS = (
    "rationale",
    "aims",
    "proposed_methodology",
    "actual_methodology",
    "literature_review",
)


def _has_report_content(data) -> bool:
    if not isinstance(data, dict) or not data:
        return False
    for key in _CORE_SECTIONS:
        value = data.get(key)
        if isinstance(value, list):
            if any(str(item).strip() for item in value):
                return True
        elif isinstance(value, str) and value.strip():
            return True
    return False


_MANUAL_NUMBER_RX = re.compile(r"^\s*(?:\d{1,2}\s*[\.\):]\s+|\d{1,2}\s+)")


def _strip_manual_numbering(text: str) -> str:
    """Remove leading '1. ' / '1) ' style prefixes the AI adds to list items.

    The template paragraphs carry automatic numbering (w:numPr), so a manual
    prefix would render as '1. 1. Topic finalization'.
    """
    prev = None
    while prev != text:
        prev = text
        text = _MANUAL_NUMBER_RX.sub("", text)
    return text


def normalize_content(
    data: dict,
    *,
    members: list[str],
    start_date: date | None = None,
    topic: str = "",
    subject_name: str = "",
) -> dict:
    """Fill defaults so the template builder always receives well-formed data."""
    data = data or {}
    topic = str(topic or "").strip()
    subject_name = str(subject_name or "").strip()
    topic_q = topic or "the chosen topic"
    subj = subject_name or "the subject"

    def _str_list(key: str, fallback: list[str]) -> list[str]:
        value = data.get(key)
        if isinstance(value, list):
            items = [_strip_manual_numbering(str(v)).strip() for v in value if str(v).strip()]
            return [i for i in items if i] or fallback
        if isinstance(value, str) and value.strip():
            items = [_strip_manual_numbering(line).strip() for line in value.split("\n") if line.strip()]
            return items or fallback
        return fallback

    def _table_rows(key: str, keys: tuple[str, ...], fallback: list[dict]) -> list[dict]:
        value = data.get(key)
        rows = []
        if isinstance(value, list):
            for entry in value:
                if isinstance(entry, dict):
                    row = {k: str(entry.get(k) or "").strip() for k in keys}
                    if any(row.values()):
                        rows.append(row)
                elif isinstance(entry, str) and entry.strip():
                    row = {k: "" for k in keys}
                    row[keys[0]] = entry.strip()
                    rows.append(row)
        return rows or fallback

    def _with_all_members(rows, team):
        everyone = ", ".join(name for name in team if name)
        for row in rows:
            row["members"] = everyone or row.get("members", "")
        return rows

    default_resources = [
        {"name": "Laptop", "specification": "Intel Core i5 or above, 8 GB RAM", "remarks": "1 per team member"},
        {"name": "Editor / IDE", "specification": "Latest stable version", "remarks": "As per project language"},
        {"name": "Educational websites", "specification": "GeeksforGeeks, W3Schools, Tutorialspoint", "remarks": "Internet"},
    ]

    start = start_date or date.today()
    default_activities = [
        "Finalization of Topic",
        "Abstract and roadmap for the project",
        "Literature review and study of resources",
        "Design of the solution",
        "Implementation of the project",
        "Testing and debugging",
        "Preparation of the project report",
        "Submission and evaluation",
    ]
    default_plan = []
    days_per_step = max(2, 28 // max(1, len(default_activities)))
    for i, activity in enumerate(default_activities):
        step_start = start + timedelta(days=days_per_step * i)
        step_end = step_start + timedelta(days=days_per_step - 1)
        default_plan.append(
            {
                "activity": activity,
                "date_range": f"{step_start.strftime('%d/%m/%y')} to {step_end.strftime('%d/%m/%y')}",
                "members": ", ".join(members) if members else "",
            }
        )

    outcome_fallback = [
        f"Study the core {subj} concepts related to {topic_q}.",
        f"Design and implement a working solution for {topic_q}.",
        "Test, debug, and validate the implemented solution.",
        "Document the work in the prescribed MSBTE micro-project report format.",
    ]

    rationale_fallback = (
        f'This micro-project, entitled "{topic_q}", gives the team practical '
        f"exposure to the core concepts of {subj} by applying them to a real, "
        "working solution. The project was planned and executed by the team "
        "members under the guidance of the subject teacher, covering study of "
        "the problem, design of the solution, implementation, testing and "
        "documentation. The work demonstrates how the theory taught in the "
        "classroom is applied to solve a concrete problem in this field."
    )

    return {
        "rationale": str(data.get("rationale") or "").strip() or rationale_fallback,
        "aims": _str_list(
            "aims",
            [
                f"To understand the core {subj} concepts involved in {topic_q}.",
                f"To design and implement a working solution for {topic_q}.",
                "To test, validate and document the solution in the prescribed MSBTE format.",
                "To develop teamwork, planning and technical documentation skills.",
            ],
        ),
        "course_outcomes_achieved": _str_list("course_outcomes_achieved", outcome_fallback),
        "literature_review": _str_list(
            "literature_review",
            [
                f"Standard {subj} textbooks were studied to build a strong conceptual base for {topic_q}.",
                "Reference websites such as GeeksforGeeks, W3Schools and Tutorialspoint were used to understand implementation patterns and best practices.",
                "Sample projects and tutorials in the same domain were reviewed to finalise the design approach.",
            ],
        ),
        "proposed_methodology": _str_list(
            "proposed_methodology",
            [
                f"Study the requirements of {topic_q} and finalise the topic.",
                "Collect the relevant data, tools and reference material.",
                "Study the relevant concepts and design the solution.",
                f"Implement the solution for {topic_q} using an appropriate programming language.",
                "Test the implementation with sample inputs and record the results.",
                "Analyse the results and refine the solution.",
                "Prepare the project report with algorithm, flowchart, code and output.",
                "Submit the final report for evaluation.",
            ],
        ),
        "actual_methodology": _str_list(
            "actual_methodology",
            [
                f"Finalised the topic {topic_q} and gathered the requirements.",
                "Collected the required datasets, tools and references.",
                "Studied the required concepts and finalized the design.",
                f"Implemented the solution for {topic_q}.",
                "Executed and tested the program with sample inputs.",
                "Analysed the results and compared them with the expected behaviour.",
                "Debugged and corrected the errors found during testing.",
                "Recorded the outputs and prepared screenshots.",
                "Prepared the final project report with code and output.",
                "Submitted the final report for evaluation.",
            ],
        ),
        "resources": _table_rows(
            "resources", ("name", "specification", "remarks"), default_resources
        ),
        "action_plan": _with_all_members(
            _table_rows("action_plan", ("activity", "date_range", "members"), default_plan),
            members,
        ),
        "skills": _str_list(
            "skills",
            [
                f"Designed and implemented {topic_q} using core "
                f"{subject_name or 'subject'} concepts.",
                f"Applied suitable data structures to represent and track the state of {topic_q}.",
                f"Analysed the step-by-step behaviour of {topic_q} with sample inputs.",
                "Measured and interpreted performance metrics such as hit ratio and execution time.",
                "Debugged and corrected implementation errors through systematic testing.",
                "Compared the implemented approach with alternative approaches for the same problem.",
                "Documented the algorithm, flowchart, source code and observed output.",
                "Verified results against expected behaviour using multiple test cases.",
                "Explained the working of the solution using subject-specific terminology.",
            ],
        ),
        "applications": _str_list(
            "applications",
            [
                f"Provides a foundation for advanced projects in {subj}.",
                "Demonstrates practical application of classroom theory.",
                "Can be extended into a larger semester or capstone project.",
                "Useful as a learning aid for other students studying the subject.",
                "Applicable to similar problems faced in industry and other departments.",
            ],
        ),
    }


def _json_from_response(raw) -> dict:
    """Back-compatible alias; the single implementation lives in report.ai."""
    return extract_json(raw)
