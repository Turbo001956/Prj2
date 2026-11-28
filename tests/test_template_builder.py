"""Regression tests: build_report must fill the real college template."""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

import pytest
from docx import Document

from report.generator import normalize_content
from report.template_builder import build_report

TEMPLATE = Path(__file__).resolve().parents[1] / "OSY_MP.docx"

pytestmark = pytest.mark.skipif(
    not TEMPLATE.exists(), reason="OSY_MP.docx template is required"
)


def make_spec(members):
    return {
        "college_name": "Test Polytechnic",
        "department": "Computer Engineering (Aided)",
        "semester": "5",
        "academic_year": "2025-26",
        "guide_name": "Prof. Test Guide",
        "topic": "Sentiment Analysis of Customer Reviews",
        "subject_name": "Data Analytics",
        "subject_code": "DA501",
        "description": (
            "This micro project builds a sentiment analysis pipeline that reads "
            "customer reviews and classifies them as positive or negative."
        ),
        "course_outcomes": [
            "CO1: Study data analytics concepts.",
            "CO2: Implement a classification solution.",
        ],
        "members": members,
        "content": normalize_content(
            {}, members=[m["name"] for m in members],
            topic="Sentiment Analysis of Customer Reviews", subject_name="Data Analytics",
        ),
    }


def build_and_read(tmp_path, count):
    members = [
        {"name": f"Student {i}", "roll_no": f"R{i}", "enrolment_no": f"E{i}", "seat_no": f"S{i}"}
        for i in range(1, count + 1)
    ]
    out = tmp_path / "built.docx"
    build_report(make_spec(members), out)
    assert out.exists() and out.stat().st_size > 0
    doc = Document(str(out))
    text = "\n".join(p.text for p in doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            text += "\n" + " | ".join(cell.text for cell in row.cells)
    return text, out


@pytest.mark.parametrize("count", [1, 3])
def test_build_report_fills_template(tmp_path, count):
    text, _ = build_and_read(tmp_path, count)
    assert "Sentiment Analysis of Customer Reviews" in text
    assert "Prof. Test Guide" in text
    assert "Mrs. Kousar Akumalla" not in text
    for i in range(1, count + 1):
        assert f"Student {i}" in text


def test_build_report_blanks_code_and_output_annexure(tmp_path):
    text, _ = build_and_read(tmp_path, 2)
    assert "import random" not in text
    assert "#include <stdio.h>" not in text


@pytest.mark.skipif(not shutil.which("soffice"), reason="LibreOffice not installed")
@pytest.mark.parametrize("count", [1, 3])
def test_certificate_section_has_no_blank_page(tmp_path, count):
    from pypdf import PdfReader

    members = [
        {"name": f"Student {i}", "roll_no": str(i)} for i in range(1, count + 1)
    ]
    out = tmp_path / "report.docx"
    build_report(make_spec(members), out)
    subprocess.run(
        ["soffice", f"-env:UserInstallation=file://{tmp_path / 'lo'}", "--headless",
         "--convert-to", "pdf", "--outdir", str(tmp_path), str(out)],
        capture_output=True, timeout=120, check=True,
    )
    pages = PdfReader(str(tmp_path / "report.pdf")).pages
    texts = [(page.extract_text() or "").strip() for page in pages]
    assert all(texts), "report contains an empty page"
    assert sum("Maharashtra State Board" in text for text in texts) == count


def test_skills_are_bulleted(tmp_path):
    from docx.oxml.ns import qn

    out = tmp_path / "skills.docx"
    build_report(make_spec([{"name": "Sahil", "roll_no": "38"}]), out)
    doc = Document(str(out))
    paragraphs = doc.paragraphs
    start = next(
        i for i, p in enumerate(paragraphs)
        if p.text.strip().startswith("Skills Developed")
    )
    end = next(
        i for i in range(start + 1, len(paragraphs))
        if paragraphs[i].text.strip().startswith("9.0 Applications")
    )
    items = [p for p in paragraphs[start + 1:end] if p.text.strip()]
    assert len(items) >= 5
    for item in items:
        p_pr = item._p.pPr
        assert p_pr is not None and p_pr.find(qn("w:numPr")) is not None, \
            f"skill is not bulleted: {item.text!r}"


def test_page_borders_apply_to_all_pages(tmp_path):
    from docx.oxml.ns import qn

    out = tmp_path / "borders.docx"
    build_report(make_spec([{"name": "Sahil", "roll_no": "38"}]), out)
    doc = Document(str(out))
    assert doc.sections
    for section in doc.sections:
        borders = section._sectPr.find(qn("w:pgBorders"))
        assert borders is not None
        assert borders.get(qn("w:display")) == "allPages"


def test_flowchart_can_be_omitted(tmp_path):
    spec = make_spec([{"name": "Sahil", "roll_no": "38"}])
    spec["outputs"] = {
        "language": "C",
        "algorithm": ["Start", "Stop"],
        "code": "int main(void){return 0;}\n",
        "output": "$ ./program\nDone",
        "include_flowchart": False,
        "output_images": [],
    }
    out = tmp_path / "no-flow.docx"
    build_report(spec, out)
    text = "\n".join(p.text for p in Document(str(out)).paragraphs)
    assert "Flowchart:" not in text
    assert "Paste the flowchart image" not in text
    assert "Output:" in text


def test_member_names_are_at_least_12pt(tmp_path):
    out = tmp_path / "names.docx"
    build_report(make_spec([{"name": "Sahil", "roll_no": "38"}]), out)
    doc = Document(str(out))
    seen = 0
    for paragraph in [*doc.paragraphs, *(p for t in doc.tables for r in t.rows
                                          for c in r.cells for p in c.paragraphs)]:
        if "Sahil" not in paragraph.text:
            continue
        for run in paragraph.runs:
            if run.font.size is not None:
                assert run.font.size.pt >= 12
                seen += 1
    assert seen > 0


@pytest.mark.parametrize("count", [1, 3, 5])
def test_every_certificate_page_has_a_logo(tmp_path, count):
    from docx.oxml.ns import qn

    members = [
        {"name": f"Student {i}", "roll_no": str(i)} for i in range(1, count + 1)
    ]
    out = tmp_path / "report.docx"
    build_report(make_spec(members), out)
    children = list(Document(str(out)).element.body)
    starts = [
        i for i, el in enumerate(children)
        if el.tag == qn("w:p")
        and "Maharashtra State Board of Technical Education" in "".join(el.itertext())
    ]
    assert len(starts) == count
    for start in starts:
        end = next(
            (i for i in range(start + 1, len(children)) if 'type="page"' in children[i].xml),
            len(children),
        )
        assert any(
            "a:blip" in children[i].xml for i in range(max(0, start - 1), end)
        ), "certificate block is missing its logo image"


def test_certificate_and_evaluation_tables_keep_original_format(tmp_path):
    from docx.oxml.ns import qn

    out = tmp_path / "report.docx"
    build_report(make_spec([{"name": "Student 1", "roll_no": "1"}]), out)
    doc = Document(str(out))
    source = Document(str(TEMPLATE))

    def tables_by_kind(document):
        result = {"cert": [], "eval": []}
        for table in document.tables:
            text = " ".join(cell.text for row in table.rows for cell in row.cells)
            if "Enrollment No" in text:
                result["cert"].append(table)
            elif "Characteristics to be assessed" in text:
                result["eval"].append(table)
        return result

    built = tables_by_kind(doc)
    untouched = tables_by_kind(source)
    for kind in ("cert", "eval"):
        assert built[kind] and untouched[kind]
        reference = untouched[kind][0]
        reference_borders = reference._tbl.find(qn("w:tblPr")).find(qn("w:tblBorders"))
        for table in built[kind]:
            assert len(table._tbl.xpath(".//w:shd")) == len(
                reference._tbl.xpath(".//w:shd")
            )
            from lxml import etree

            borders = table._tbl.find(qn("w:tblPr")).find(qn("w:tblBorders"))
            assert borders is not None
            assert etree.tostring(borders) == etree.tostring(reference_borders)


def test_build_report_embeds_code_and_output_images(tmp_path):
    from report.codegen import generate_flowchart_image, render_output_image

    chart = generate_flowchart_image(["Start", "Process data", "Stop"], tmp_path / "flow.png")
    images = [
        {"path": str(render_output_image("Program finished", tmp_path / f"out{i}.png", "C", name=f"Output figure {i}")), "name": f"Output figure {i}"}
        for i in (1, 2)
    ]
    spec = make_spec([{"name": "Student 1", "roll_no": "R1"}])
    spec["outputs"] = {
        "language": "C",
        "algorithm": ["Start", "Process data", "Stop"],
        "code": '#include <stdio.h>\nint main(void){return 0;}\n',
        "output": "Program finished",
        "output_images": images,
        "flowchart_image": str(chart),
        "flowchart_name": "Algorithm flowchart — LRU",
    }
    out = tmp_path / "built_outputs.docx"
    build_report(spec, out)
    doc = Document(str(out))
    text = "\n".join(p.text for p in doc.paragraphs)
    table_text = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    assert len(doc.inline_shapes) >= 3
    assert "1. Start" in text
    assert "C Code" in text
    assert "int main(void)" in table_text
    assert "Algorithm flowchart — LRU" in text
    assert "Output figure 1" in text and "Output figure 2" in text
    assert "Program finished" not in text

    code_tables = [t for t in doc.tables if any("Consolas" in c._tc.xml for c in t.rows[0].cells)]
    assert code_tables, "program code should be rendered in a monospace table"
    assert len(code_tables[0].rows[0].cells) == 2

    captions = [
        p for p in doc.paragraphs
        if p.text.strip() in {"Output figure 1", "Output figure 2", "Algorithm flowchart — LRU"}
    ]
    assert len(captions) == 3
    assert all(p._p.pPr is None or p._p.pPr.numPr is None for p in captions)

    headings = [i for i, p in enumerate(doc.paragraphs)
                if p.text.strip() == "Outputs of the Microproject"]
    assert headings
    image_paras = [
        p for p in doc.paragraphs[headings[0]:]
        if p._p.xpath(".//w:drawing")
    ]
    assert len(image_paras) >= 3
    assert all(p.paragraph_format.keep_with_next for p in image_paras[:-1])

    skills = [p for p in doc.paragraphs if p.text.strip().startswith("Skills Developed")]
    assert skills and skills[0].paragraph_format.page_break_before is True
    from docx.text.paragraph import Paragraph

    body = list(doc.element.body)
    action_plan = [
        el for el in body
        if el.tag.endswith("}p") and "Action Plan" in "".join(el.itertext())
    ]
    assert action_plan
    # Section spacing follows the template: no forced break is added here.
    assert Paragraph(action_plan[0], doc).paragraph_format.page_break_before is not True
