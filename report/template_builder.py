"""Build the MSBTE micro-project report by filling the college's own template.

The template is ``OSY_MP.docx`` in the project root — a real, completed
micro-project report in the exact format the college expects (cover page,
per-member MSBTE certificates, Acknowledgement, Annexure I Proposal,
Annexure II Report, Annexure III Outputs, Annexure IV Evaluation Sheets).

Instead of synthesising a document from scratch (which loses the college's
layout), we copy the template and rewrite its variable fields:

  * simple single-line fields   -> run-preserving text swap
  * variable-length lists       -> replace the paragraph range between two
                                   heading anchors, cloning a sample paragraph
  * variable-row tables         -> keep the header, clone the first data row
  * per-member blocks           -> resize (delete/duplicate) the repeated
                                   certificate / evaluation-sheet blocks

Structural paragraphs that carry section properties (``w:sectPr``) are never
deleted unless their whole section is being merged deliberately; every
replacement range is located by heading text anchors, not by fixed indices.
"""

from __future__ import annotations

import copy
import re
import shutil
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

BASE_DIR = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = BASE_DIR / "OSY_MP.docx"

# The guide name written in the shipped template; substituted when the form
# supplies a different guide.
_TEMPLATE_GUIDE = "Mrs. Kousar Akumalla"

_CENTURY_WORDS = {
    1: "First", 2: "Second", 3: "Third", 4: "Fourth", 5: "Fifth",
    6: "Sixth", 7: "Seventh", 8: "Eighth", 9: "Ninth", 10: "Tenth",
}


class TemplateError(RuntimeError):
    """Raised when the shipped template is missing or structurally changed."""


# --------------------------------------------------------------------------- #
# low-level helpers
# --------------------------------------------------------------------------- #
def _is_p(el) -> bool:
    return el.tag == qn("w:p")


def _is_tbl(el) -> bool:
    return el.tag == qn("w:tbl")


def _p_text(el) -> str:
    return Paragraph(el, None).text if _is_p(el) else ""


def _find_p(children, needle, *, start=0, stop=None, mode="eq"):
    """Index of the first paragraph matching *needle*.

    mode: ``eq`` (full text equals), ``startswith`` or ``contains``.
    """
    stop = len(children) if stop is None else stop
    for i in range(start, stop):
        el = children[i]
        if not _is_p(el):
            continue
        text = _p_text(el)
        if mode == "eq" and text.strip() == needle:
            return i
        if mode == "startswith" and text.lstrip().startswith(needle):
            return i
        if mode == "contains" and needle in text:
            return i
    raise TemplateError(f"template structure changed: '{needle}' not found")


def _find_tbl(children, anchor_idx, *, lookahead=6):
    for j in range(anchor_idx + 1, min(len(children), anchor_idx + 1 + lookahead)):
        if _is_tbl(children[j]):
            return Table(children[j], None)
    return None


def _append_t(run, text):
    t = OxmlElement("w:t")
    t.text = text
    if text[:1].isspace() or text[-1:].isspace():
        t.set(qn("xml:space"), "preserve")
    run._r.append(t)


def _set_para_text(p, text):
    """Replace paragraph text, keeping the first run's formatting.

    Multi-line text becomes line breaks (``w:br``) inside the same run so the
    original character formatting is preserved on every line.
    """
    lines = str(text).split("\n")
    runs = p.runs
    if runs:
        first = runs[0]
        first.text = lines[0]
        for extra in runs[1:]:
            extra._element.getparent().remove(extra._element)
    else:
        first = p.add_run(lines[0])
    for line in lines[1:]:
        first.add_break()
        _append_t(first, line)


def _italicise(el):
    """Make every run of the paragraph italic (used for fill-in placeholders)."""
    if not _is_p(el):
        return
    for run in Paragraph(el, None).runs:
        run.italic = True


def _space_after(el, twips=120):
    """Ensure at least *twips* (default 6 pt) of space after the paragraph."""
    p = Paragraph(el, None)
    current = p.paragraph_format.space_after
    if current is None or current.twips < twips:
        p.paragraph_format.space_after = Pt(twips / 20)


def _keep_with_next(el):
    if not _is_p(el):
        return
    Paragraph(el, None).paragraph_format.keep_with_next = True


def _remove_numbering(el):
    """Drop inherited automatic numbering from a cloned donor paragraph."""
    if not _is_p(el):
        return
    p_pr = el.find(qn("w:pPr"))
    if p_pr is None:
        return
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is not None:
        p_pr.remove(num_pr)


def _page_break_before(el):
    if not _is_p(el):
        return
    Paragraph(el, None).paragraph_format.page_break_before = True


def _shade_cell(cell, fill="F4F6F8"):
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)


def _cell_borders(cell, color="C8CDD3", size="4"):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        item = OxmlElement(f"w:{edge}")
        item.set(qn("w:val"), "single")
        item.set(qn("w:sz"), size)
        item.set(qn("w:color"), color)
        borders.append(item)
    tc_pr.append(borders)


def _monospace(paragraph, size=9):
    for run in paragraph.runs:
        run.font.name = "Consolas"
        run.font.size = Pt(size)
        r_pr = run._r.get_or_add_rPr()
        fonts = r_pr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = OxmlElement("w:rFonts")
            r_pr.append(fonts)
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            fonts.set(qn(f"w:{attr}"), "Consolas")


def _code_table(doc, code: str):
    """Render the program as a balanced two-column, shaded code table."""
    lines = [line.rstrip() for line in str(code or "").splitlines()][:120] or ["(no code)"]
    middle = (len(lines) + 1) // 2
    for index in range(max(0, middle - 5), min(len(lines), middle + 5)):
        if not lines[index].strip():
            middle = index + 1
            break

    table = doc.add_table(rows=1, cols=2)
    table.autofit = False
    row = table.rows[0]
    for column, chunk in enumerate((lines[:middle], lines[middle:])):
        cell = row.cells[column]
        cell.width = Inches(3.15)
        table.columns[column].width = Inches(3.15)
        _shade_cell(cell)
        _cell_borders(cell)
        if not chunk:
            chunk = [""]
        if cell.paragraphs:
            _set_para_text(cell.paragraphs[0], chunk[0])
        else:
            cell.add_paragraph(chunk[0])
        for line in chunk[1:]:
            cell.add_paragraph(line)
        for paragraph in cell.paragraphs:
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0
            _monospace(paragraph)
        cell.paragraphs[-1].paragraph_format.keep_with_next = True
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))
    return table


def _set_cell_text(cell, text):
    paras = cell.paragraphs
    if not paras:
        cell.add_paragraph(text)
        return
    _set_para_text(paras[0], text)
    for extra in list(paras[1:]):
        extra._element.getparent().remove(extra._element)


def _has_page_break(el) -> bool:
    return _is_p(el) and 'w:br' in el.xml and 'type="page"' in el.xml


def _ordinal(n: int) -> str:
    if 10 <= n % 100 <= 20:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


def _semester_disp(value: str) -> str:
    """'5' -> 'Fifth (5th)'; free-form text passes through unchanged."""
    v = str(value or "").strip()
    if not v:
        return ""
    m = re.fullmatch(r"(\d{1,2})(?:st|nd|rd|th)?", v, re.IGNORECASE)
    if m:
        n = int(m.group(1))
        word = _CENTURY_WORDS.get(n)
        if word:
            return f"{word} ({_ordinal(n)})"
    return v


def _year_short(year: str) -> str:
    y = str(year or "").strip()
    m = re.match(r"(\d{4})\s*[-\u2013\u2014]\s*(\d{4})", y)
    if m:
        return f"{m.group(1)}-{m.group(2)[2:]}"
    return y


# --------------------------------------------------------------------------- #
# range / list replacement
# --------------------------------------------------------------------------- #
def _replace_paragraph_range(doc, *, anchor_idx_text, end_text, items, sample_idx_text=None,
                             anchor_mode="eq", end_mode="eq", keep_last=False):
    """Replace the paragraphs between two heading anchors with *items*.

    * ``anchor_idx_text`` / ``end_text`` locate the range on a fresh body
      snapshot (the anchor paragraph itself and the end paragraph are kept).
    * Paragraphs holding page breaks inside the range are kept in place; all
      other paragraphs (including stale blanks) are removed and re-created as
      clones of a sample paragraph, so original formatting is preserved.
    * ``keep_last=True``: the paragraph immediately before the end anchor is a
      fixed boundary (it may carry section properties) — it stays where it is
      and receives the final item; extra items are inserted before it.
    """
    body = doc.element.body
    children = list(body)
    a = _find_p(children, anchor_idx_text, mode=anchor_mode)
    e = _find_p(children, end_text, start=a + 1, mode=end_mode)
    between = children[a + 1:e]

    regular, kept = [], []
    for el in between:
        if not _is_p(el):
            continue
        if _has_page_break(el):
            kept.append(el)
        else:
            regular.append(el)

    boundary = None
    if keep_last and regular:
        boundary = regular[-1]
        regular = regular[:-1]

    # Pick the sample paragraph for cloning.
    sample = None
    if sample_idx_text is not None:
        s = _find_p(children, sample_idx_text, start=a + 1, stop=e)
        sample_el = children[s]
        if sample_el in regular or sample_el is boundary:
            sample = sample_el
    if sample is None and regular:
        sample = regular[0]
    if sample is None and boundary is not None:
        sample = boundary

    items = [str(i) for i in items if str(i).strip()]

    if keep_last:
        if boundary is None:
            # Nothing in range to anchor to; fall through to plain insert.
            keep_last = False
        else:
            if items:
                _set_para_text(Paragraph(boundary, doc), items[-1])
                _space_after(boundary)
                pending = [copy.deepcopy(sample) for _ in items[:-1]]
                for el, item in zip(pending, items[:-1]):
                    _set_para_text(Paragraph(el, doc), item)
                    _space_after(el)
                for el in pending:
                    # Each element lands immediately before the boundary, so
                    # forward iteration preserves order.
                    boundary.addprevious(el)
            else:
                _set_para_text(Paragraph(boundary, doc), "")
            for el in regular:
                body.remove(el)
            return

    # Plain replacement: remove regular paragraphs, keep page breaks.
    insert_ref = kept[0] if kept else children[e]
    for el in regular:
        body.remove(el)
    if not items:
        return
    clones = []
    for item in items:
        clone = copy.deepcopy(sample)
        _set_para_text(Paragraph(clone, doc), item)
        _space_after(clone)
        clones.append(clone)
    ref = insert_ref
    for clone in clones:
        ref.addprevious(clone)


def _fill_list(doc, *, anchor, end, items, sample=None, anchor_mode="eq",
               end_mode="eq", keep_last=False):
    _replace_paragraph_range(
        doc,
        anchor_idx_text=anchor,
        end_text=end,
        items=items,
        sample_idx_text=sample,
        anchor_mode=anchor_mode,
        end_mode=end_mode,
        keep_last=keep_last,
    )


# --------------------------------------------------------------------------- #
# table helpers
# --------------------------------------------------------------------------- #
def _table_after(children, anchor_idx, lookahead=6):
    for j in range(anchor_idx + 1, min(len(children), anchor_idx + 1 + lookahead)):
        if _is_tbl(children[j]):
            return children[j]
    return None


def _fill_table_rows(doc, tbl_el, rows):
    """Replace all data rows of a table with *rows* (list of str lists).

    The header row and the first data row's formatting are preserved: every
    new row is a clone of the original first data row.
    """
    table = Table(tbl_el, doc)
    trs = [child for child in tbl_el if child.tag == qn("w:tr")]
    if not trs:
        return
    template_tr = None
    if len(trs) > 1:
        template_tr = copy.deepcopy(trs[1])
    for tr in trs[1:]:
        tbl_el.remove(tr)
    if template_tr is None:
        return
    for row in rows:
        new_tr = copy.deepcopy(template_tr)
        tbl_el.append(new_tr)
    # Re-read and set texts (python-docx resolves rows lazily).
    table = Table(tbl_el, doc)
    data_rows = table.rows[1:]
    for row_el, values in zip(data_rows, rows):
        cells = row_el.cells
        for cell, value in zip(cells, values):
            _set_cell_text(cell, value)


def _fill_table_cells(doc, tbl_el, overrides):
    """Set specific cells of a fixed-size table: {row_index: {col: text}}."""
    table = Table(tbl_el, doc)
    for r, cols in overrides.items():
        if r >= len(table.rows):
            continue
        cells = table.rows[r].cells
        for c, text in cols.items():
            if c < len(cells):
                _set_cell_text(cells[c], text)


# --------------------------------------------------------------------------- #
# per-member block resizing (certificates / evaluation sheets)
# --------------------------------------------------------------------------- #
def _block_starts(children, start_text):
    return [
        i for i, el in enumerate(children)
        if _is_p(el) and _p_text(el).strip() == start_text
    ]


def _page_break_after(children, idx):
    for i in range(idx + 1, len(children)):
        if _has_page_break(children[i]):
            return i
    return None


def _final_sectpr_idx(children, idx):
    for i in range(idx + 1, len(children)):
        if children[i].tag == qn("w:sectPr"):
            return i
    return len(children)


def _resize_blocks(doc, *, start_text, count, end_fn):
    """Ensure the document contains exactly *count* copies of a block.

    A block starts at every paragraph whose text equals *start_text* and ends
    where the next block starts (the last block ends at *end_fn*). Extra
    blocks are removed; missing blocks are appended as deep copies of the
    last one. Returns the list of start indices (fresh snapshot).
    """
    body = doc.element.body
    children = list(body)
    starts = _block_starts(children, start_text)
    if not starts:
        raise TemplateError(f"template structure changed: no '{start_text}' blocks")
    if count < 1:
        count = 1

    last_end = end_fn(children, starts[-1])
    if count < len(starts):
        lo = starts[count - 1 + 1]  # first element of the block to remove
        for el in children[lo:last_end]:
            body.remove(el)
    elif count > len(starts):
        extra = count - len(starts)
        block_els = children[starts[-1]:last_end]
        end_el = children[last_end] if last_end < len(children) else None
        if end_el is None:
            raise TemplateError("template structure changed: block runs past end of document")
        for _ in range(extra):
            for el in block_els:
                end_el.addprevious(copy.deepcopy(el))

    children = list(body)
    starts = _block_starts(children, start_text)
    if len(starts) != count:
        raise TemplateError(
            f"template structure changed: expected {count} '{start_text}' blocks, got {len(starts)}"
        )
    ranges = []
    for k, s in enumerate(starts):
        if k + 1 < len(starts):
            ranges.append((s, starts[k + 1]))
        else:
            ranges.append((s, end_fn(children, s)))
    return children, ranges


def _collapse_spacers_before_break(doc, children, break_idx, lo):
    """Drop leftover blank/spacer paragraphs just before a section page break.

    The template puts a spacer and a page break after each certificate block.
    When blocks are removed, the spacer belonging to a deleted block survives
    in front of the retained break, which produces an empty page. Only that
    narrow run of throwaway paragraphs is removed.
    """
    body = doc.element.body
    i = break_idx - 1
    removed = 0
    while i > lo and removed < 10:
        el = children[i]
        if not _is_p(el):
            break
        text = _p_text(el).strip()
        if text and not re.fullmatch(r"center\w*", text, re.IGNORECASE):
            break
        body.remove(el)
        removed += 1
        i -= 1


def _elements_between(children, lo, hi):
    return children[lo:hi]


def _first_tbl_in(children, lo, hi):
    for i in range(lo, hi):
        if _is_tbl(children[i]):
            return children[i]
    return None


# --------------------------------------------------------------------------- #
# field builders
# --------------------------------------------------------------------------- #
def _member_line(member: dict) -> str:
    name = str(member.get("name") or "").strip()
    roll = str(member.get("roll_no") or "").strip()
    return f"{name} \u2013 {roll}" if roll else name


def _cert_text(member: dict, spec: dict) -> str:
    name = str(member.get("name") or "").strip()
    roll = str(member.get("roll_no") or "").strip()
    semester = _semester_disp(spec.get("semester") or "") or "Fifth (5th)"
    department = str(spec.get("department") or "").strip() or "Computer Engineering"
    institute = str(spec.get("college_name") or "").strip() or "M. H. Saboo Siddik Polytechnic"
    subject = str(spec.get("subject_name") or "").strip()
    year = _year_short(spec.get("academic_year") or "")

    text = "This is to certify that"
    text += f" {name}" if name else " the student"
    if roll:
        text += f", Roll number {roll}"
    text += f" of Semester {semester} of  Third (3rd) Year, Diploma in {department}"
    text += f" of Institute {institute} has successfully completed Micro-project"
    if subject:
        text += f" work in subject {subject}"
    else:
        text += " work"
    if year:
        text += f" for the academic year {year}"
    text += " as prescribed in the K-Scheme Curriculum."
    return text


def _course_title(spec: dict) -> str:
    subject = str(spec.get("subject_name") or "").strip()
    code = str(spec.get("subject_code") or "").strip()
    if subject and code:
        return f"{subject} ({code})"
    return subject or code


def _split_paragraphs(text: str) -> list[str]:
    parts = [p.strip() for p in re.split(r"\n\s*\n|\n", str(text or "")) if p.strip()]
    return parts or [str(text or "").strip()]


# --------------------------------------------------------------------------- #
# section fillers
# --------------------------------------------------------------------------- #
def _substitute_guide(doc, guide: str):
    guide = str(guide or "").strip()
    if not guide or guide == _TEMPLATE_GUIDE:
        return
    for p in doc.paragraphs:
        if _TEMPLATE_GUIDE in p.text:
            _set_para_text(p, p.text.replace(_TEMPLATE_GUIDE, guide))


def _strip_cover_overlay(doc):
    """Remove the stray MSBTE-emblem drawing anchored at the very top of the cover.

    The template carries a second floating image (the circular MSBTE logo,
    2.08") anchored 12700 EMU below the top margin with square text wrap and
    a z-order above the college logo. LibreOffice renders it inconsistently —
    when it appears it covers the college name (text splits around it) and
    hides the college logo. The template's intended look (both in Word and in
    our PDF preview) is the college name + college diamond logo only, so the
    overlay drawing is removed on every build. Drawings anchored below
    ~0.25" from the top margin are left untouched.
    """
    body = doc.element.body
    for el in list(body)[:40]:
        if not _is_p(el):
            continue
        for drawing in el.findall(".//" + qn("w:drawing")):
            anchor = drawing.find(qn("wp:anchor"))
            if anchor is None:
                continue
            pos_v = anchor.find(qn("wp:positionV"))
            if pos_v is None:
                continue
            offset = pos_v.find(qn("wp:posOffset"))
            try:
                v = int(offset.text) if offset is not None else None
            except (TypeError, ValueError):
                v = None
            if v is not None and v < 250000:
                drawing.getparent().remove(drawing)


def _fill_cover(doc, spec, members):
    _strip_cover_overlay(doc)
    body = doc.element.body
    children = list(body)

    # College name on the cover: the template splits it into two lines at the
    # "'s" (Anjuman-I-Islam's / M.H. Saboo Siddik Polytechnic).
    college = str(spec.get("college_name") or "").strip()
    if college and len(children) > 1 and _is_p(children[0]) and _is_p(children[1]):
        m = re.match(r"^(.+?[\u2019']s)\s+(.+)$", college)
        if m:
            _set_para_text(Paragraph(children[0], doc), m.group(1).strip())
            _set_para_text(Paragraph(children[1], doc), m.group(2).strip())
        else:
            _set_para_text(Paragraph(children[0], doc), "")
            _set_para_text(Paragraph(children[1], doc), college)

    def set_prefixed(prefix, value):
        value = str(value or "").strip()
        if not value:
            return
        children_now = list(body)
        idx = _find_p(children_now, prefix, mode="startswith")
        _set_para_text(Paragraph(children_now[idx], doc), f"{prefix} {value}")

    set_prefixed("SUBJECT NAME:", spec.get("subject_name"))
    set_prefixed("DEPARTMENT:", spec.get("department"))
    semester = _semester_disp(spec.get("semester") or "")
    set_prefixed("SEMESTER:", semester)
    set_prefixed("MICRO PROJECT TITLE:", spec.get("topic"))
    set_prefixed("YEAR:", spec.get("academic_year"))
    set_prefixed("UNDER THE GUIDANCE OF:", spec.get("guide_name"))

    _fill_list(
        doc,
        anchor="PREPARED BY:",
        end="UNDER THE GUIDANCE OF:",
        anchor_mode="startswith",
        end_mode="startswith",
        items=[_member_line(m) for m in members],
    )


def _fill_certificates(doc, spec, members):
    def end_fn(children, last_start):
        pb = _page_break_after(children, last_start)
        if pb is not None:
            return pb
        return _find_p(children, "ACKNOWLEDGMENT", start=last_start, mode="startswith")

    children, ranges = _resize_blocks(
        doc,
        start_text="Maharashtra State Board of Technical Education",
        count=len(members),
        end_fn=end_fn,
    )
    # Capture a logo donor before spacer cleanup removes the last separators.
    first_cert = next(
        (
            i for i, el in enumerate(children)
            if _is_p(el) and "Maharashtra State Board" in _p_text(el)
        ),
        None,
    )
    donor = None
    if first_cert is not None:
        donor = next(
            (
                el for el in children[first_cert:]
                if _is_p(el) and "a:blip" in el.xml
                and _p_text(el).strip() != "center12065"
            ),
            None,
        )

    last_lo, last_hi = ranges[-1]
    if last_hi < len(children) and _has_page_break(children[last_hi]):
        _collapse_spacers_before_break(doc, children, last_hi, last_lo)

    children = list(doc.element.body)
    starts = _block_starts(children, "Maharashtra State Board of Technical Education")
    ranges = []
    for k, start in enumerate(starts):
        end = starts[k + 1] if k + 1 < len(starts) else end_fn(children, start)
        ranges.append((start, end))

    # Every certificate page must show the institute logo. The template only
    # supplies it inside the blocks before the last one, so clone a donor into
    # any block that is missing it (including when blocks are duplicated).
    def logo_in(lo, hi):
        return next(
            (el for el in children[lo:hi] if _is_p(el) and "a:blip" in el.xml),
            None,
        )

    if donor is not None:
        for lo, hi in ranges:
            if logo_in(lo, hi) is not None:
                continue
            clone = copy.deepcopy(donor)
            # Drawing ids must be unique; reusing the donor's id makes Word and
            # LibreOffice misplace the floating image (and add a blank page).
            used = [
                int(item.get("id"))
                for item in doc.element.body.iter(qn("wp:docPr"))
                if str(item.get("id") or "").isdigit()
            ]
            next_id = max(used, default=0) + 1
            for item in clone.iter(qn("wp:docPr")):
                item.set("id", str(next_id))
                next_id += 1
            # Place the logo at the top of the certificate page, before its
            # heading, matching the template's other certificate blocks.
            children[lo].addprevious(clone)
        children = list(doc.element.body)
        starts = _block_starts(children, "Maharashtra State Board of Technical Education")
        ranges = []
        for k, start in enumerate(starts):
            end = starts[k + 1] if k + 1 < len(starts) else end_fn(children, start)
            ranges.append((start, end))

    for member, (lo, hi) in zip(members, ranges):
        # Certificate text.
        for i in range(lo, hi):
            if _is_p(children[i]) and _p_text(children[i]).startswith("This is to certify"):
                _set_para_text(Paragraph(children[i], doc), _cert_text(member, spec))
                break
        # Enrollment / seat table.
        tbl_el = _first_tbl_in(children, lo, hi)
        if tbl_el is not None:
            table = Table(tbl_el, doc)
            enrol = str(member.get("enrolment_no") or "").strip()
            seat = str(member.get("seat_no") or "").strip()
            if len(table.rows) > 0 and len(table.rows[0].cells) > 1:
                _set_cell_text(
                    table.rows[0].cells[1],
                    f"Enrollment No: {enrol}" if enrol else "Enrollment No:",
                )
            if len(table.rows) > 1 and len(table.rows[1].cells) > 1:
                _set_cell_text(
                    table.rows[1].cells[1],
                    f"Exam Seat No: {seat}" if seat else "Exam Seat No:",
                )


def _fill_acknowledgement(doc, spec, members):
    _fill_list(
        doc,
        anchor="Names of Team Members with Roll Nos.",
        end="Signature of Responsible Faculty",
        items=[_member_line(m) for m in members],
    )


def _fill_proposal(doc, spec, content, members):
    body = doc.element.body

    # Aim = the short description supplied in the form. Never leave the
    # template's stale aim text, and never allow a bare word/short phrase.
    description = str(spec.get("description") or "").strip()
    topic = str(spec.get("topic") or "").strip()
    subject = str(spec.get("subject_name") or "").strip()
    if len(description.split()) < 12:
        topic_q = topic or "the chosen topic"
        subj = subject or "the subject"
        description = (
            f'This micro-project, entitled "{topic_q}", gives the team '
            f"practical, hands-on experience of {subj} by applying its core "
            "concepts to a real, working solution. The project covers study of "
            "the problem, design of the solution, implementation, testing and "
            "documentation in the prescribed MSBTE micro-project report format."
        )
    children = list(body)
    a = _find_p(children, "Aim of the microproject:", mode="startswith")
    _set_para_text(Paragraph(children[a + 1], doc), description)

    # Course-outcomes intro line.
    subject = str(spec.get("subject_name") or "").strip()
    code = str(spec.get("subject_code") or "").strip()
    if subject:
        intro = f"This project aligns with the {subject}"
        if code:
            intro += f" ({code})"
        intro += " course outcomes (COs):"
        children = list(body)
        a = _find_p(children, "Course Outcomes Addressed")
        _set_para_text(Paragraph(children[a + 1], doc), intro)

    _fill_list(
        doc,
        anchor="This project aligns with",
        end="Proposed Methodology",
        anchor_mode="startswith",
        items=spec.get("course_outcomes") or [],
    )
    _fill_list(
        doc,
        anchor="Proposed Methodology",
        end="Action Plan",
        items=content.get("proposed_methodology") or [],
    )

    # Action plan table.
    children = list(body)
    a = _find_p(children, "Action Plan")
    tbl_el = _table_after(children, a)
    if tbl_el is not None:
        all_members = ", ".join(
            name for name in (str(m.get("name") or "").strip() for m in members) if name
        )
        rows = []
        for i, row in enumerate(content.get("action_plan") or [], start=1):
            activity = str(row.get("activity") or "").strip()
            date_range = str(row.get("date_range") or "").strip()
            members_txt = all_members or str(row.get("members") or "").strip()
            if " to " in date_range:
                start_date, finish_date = [d.strip() for d in date_range.split(" to ", 1)]
            else:
                start_date, finish_date = date_range, ""
            rows.append([str(i), str(i), activity, start_date, finish_date, members_txt])
        if rows:
            _fill_table_rows(doc, tbl_el, rows)

    # Resources table (proposal).
    children = list(body)
    a = _find_p(children, "Resources Required")
    tbl_el = _table_after(children, a)
    if tbl_el is not None:
        rows = _resource_rows(content)
        if rows:
            _fill_table_rows(doc, tbl_el, rows)

    # Responsible team members list.
    _fill_list(
        doc,
        anchor="Name of responsible team members",
        end="Approved by the responsible faculty",
        items=[_member_line(m) for m in members],
    )


def _resource_rows(content):
    rows = []
    for i, row in enumerate(content.get("resources") or [], start=1):
        name = str(row.get("name") or "").strip()
        spec_txt = str(row.get("specification") or "").strip()
        remarks = str(row.get("remarks") or "").strip()
        if not name:
            continue
        rows.append([f"{i}.", name, spec_txt, "1", remarks])
    return rows


def _fill_report(doc, spec, content, cos):
    body = doc.element.body

    # Title line.
    topic = str(spec.get("topic") or "").strip()
    if topic:
        title = f"Title: {topic}"
        if not title.endswith((".", "!", "?")):
            title += "."
        children = list(body)
        i = _find_p(children, "Title:", mode="startswith")
        _set_para_text(Paragraph(children[i], doc), title)

    # Rationale (string possibly spanning several paragraphs).
    rationale = str(content.get("rationale") or "").strip()
    if rationale:
        _fill_list(
            doc,
            anchor="Rationale",
            end="Aims/Benefits of the Micro-Project",
            items=_split_paragraphs(rationale),
        )

    _fill_list(
        doc,
        anchor="Aims/Benefits of the Micro-Project",
        end="Course Outcomes Achieved",
        items=content.get("aims") or [],
    )
    _fill_list(
        doc,
        anchor="Course Outcomes Achieved",
        end="Literature Review",
        items=cos,
    )
    _fill_list(
        doc,
        anchor="Literature Review",
        end="Actual Methodology Followed",
        items=content.get("literature_review") or [],
    )

    # Actual methodology: keep the template's intro paragraph, replace the
    # bold step items between it and the resources heading.
    children = list(body)
    a = _find_p(children, "Actual Methodology Followed")
    intro_idx = a + 1
    while intro_idx + 1 < len(children) and not _p_text(children[intro_idx]).strip():
        intro_idx += 1
    intro_el = children[intro_idx]
    _replace_paragraph_range(
        doc,
        anchor_idx_text=_p_text(intro_el) or "Actual Methodology Followed",
        anchor_mode="startswith" if _p_text(intro_el) else "eq",
        end_text="Actual Resources Used",
        items=content.get("actual_methodology") or [],
    )

    # Resources actually used (second copy of the table).
    children = list(body)
    a = _find_p(children, "Actual Resources Used")
    tbl_el = _table_after(children, a)
    if tbl_el is not None:
        rows = _resource_rows(content)
        if rows:
            _fill_table_rows(doc, tbl_el, rows)


def _fill_outputs(doc, outputs=None):
    """Fill Annexure-III with generated algorithm, code and a real output image.

    Sections without generated data keep an italic placeholder. Image
    paragraphs carry a screenshot of the program's actual output (rendered by
    ``report.codegen``); text output is only a fallback when no image exists.
    """
    outputs = outputs or {}
    body = doc.element.body
    children = list(body)
    a = _find_p(children, "Outputs of the Microproject")
    e = _find_p(children, "Skills Developed", start=a + 1, mode="startswith")

    def sample(needle):
        try:
            i = _find_p(children, needle, start=a + 1, stop=e)
        except TemplateError:
            return None
        return children[i]

    # The template's sample *content* varies from college to college. Any
    # paragraph in the range is a suitable formatting donor.
    fallback_pool = [
        el for el in children[a + 1:e] if _is_p(el) and _p_text(el).strip()
    ]

    def pick(*needles):
        for needle in needles:
            found = sample(needle)
            if found is not None:
                return found
        return fallback_pool[0] if fallback_pool else children[a]

    src_head = pick("Algorithm:")
    src_flow = pick("Flowchart:")
    src_code = pick("Code:")
    src_py = pick("Python Code")
    src_pyl = pick("import random", "def ", "#include", "print(")
    src_c = pick("C Code")
    src_out = pick("Output:")
    src_body = pick("Start and display the project title.")

    algorithm = [
        str(step).strip() for step in (outputs.get("algorithm") or [])
        if str(step).strip()
    ]
    code = str(outputs.get("code") or "").strip()
    language = str(outputs.get("language") or "Code").strip()
    output_images = outputs.get("output_images")
    if not output_images:
        single = outputs.get("output_image")
        output_images = (
            [{"path": single, "name": outputs.get("output_image_name") or "Program output"}]
            if single else []
        )
    output_images = [item for item in output_images if isinstance(item, dict)]
    image_width = Inches(4.2) if len(output_images) > 1 else Inches(6.3)
    flowchart_image = outputs.get("flowchart_image")
    flowchart_name = outputs.get("flowchart_name") or "Algorithm flowchart"
    include_flowchart = bool(outputs.get("include_flowchart", True))

    plan = []

    def add(src, text, placeholder=False, image=None, caption=False):
        plan.append((src, text, placeholder, image, caption))

    add(src_head, "Algorithm:")
    if algorithm:
        for i, step in enumerate(algorithm[:10], start=1):
            add(src_body, f"{i}. {step}")
    else:
        add(src_body, "Write the step-by-step algorithm of the program here.", True)

    if include_flowchart:
        add(src_flow, "Flowchart:")
        if flowchart_image and Path(flowchart_image).is_file():
            add(src_body, flowchart_name, caption=True)
            add(src_body, "", image=flowchart_image)
        else:
            add(src_body, "Paste the flowchart image for the program here.", True)

    add(src_code, "Code:")
    if code:
        mono = language not in {"Python", "JavaScript"}
        add(src_c if mono else src_py, f"{language} Code", caption=True)
        add(None, ("CODE_TABLE", code))
        if len(code.splitlines()) > 120:
            add(src_body, "... (code truncated)", True)
    else:
        add(src_py, "Python Code", True)
        add(src_pyl, "[Paste the code here.]", True)

    add(src_out, "Output:")
    for index, item in enumerate(output_images, start=1):
        image_path = item.get("path")
        if not image_path or not Path(image_path).is_file():
            continue
        caption = str(item.get("name") or f"Program output {index}").strip()
        add(src_body, caption, caption=True)
        add(src_body, "", image=image_path)
    if not output_images:
        text_output = str(outputs.get("output") or "").strip()
        if text_output:
            for line in text_output.splitlines()[:60]:
                add(src_body, line or " ")
        else:
            add(src_body, "[Paste the program output / sample run here.]", True)

    last_image_index = max(
        (i for i, entry in enumerate(plan) if entry[3]), default=-1
    )
    clones = []
    for index, (src, text, placeholder, image, caption) in enumerate(plan):
        if isinstance(text, tuple) and text and text[0] == "CODE_TABLE":
            clones.append(_code_table(doc, text[1])._tbl)
            continue
        clone = copy.deepcopy(src)
        _remove_numbering(clone)
        para = Paragraph(clone, doc)
        if image:
            _set_para_text(para, "")
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.add_run().add_picture(str(image), width=image_width)
            para.paragraph_format.keep_together = True
            para.paragraph_format.space_after = Pt(12)
            if index != last_image_index:
                _keep_with_next(clone)
        else:
            _set_para_text(para, text)
            if placeholder:
                _italicise(clone)
            if caption:
                _keep_with_next(clone)
            _space_after(clone, 120)
            if index < len(plan) - 1:
                _keep_with_next(clone)
        clones.append(clone)

    # Remove the old project-specific range (including its section breaks).
    for el in children[a + 1:e]:
        body.remove(el)
    ref = children[a]
    for clone in clones:
        ref.addnext(clone)
        ref = clone

    # Annexure-IV must start on a clean page after the output images.
    if e < len(children):
        _page_break_before(children[e])


def _bullet_donor(doc, heading):
    """Find a bullet ``numPr`` already used later in the template."""
    children = list(doc.element.body)
    start = next(
        (
            i for i, el in enumerate(children)
            if _is_p(el) and _p_text(el).strip().startswith(heading)
        ),
        None,
    )
    if start is None:
        return None
    for el in children[start + 1:]:
        if not _is_p(el):
            continue
        p_pr = el.find(qn("w:pPr"))
        if p_pr is None:
            continue
        num_pr = p_pr.find(qn("w:numPr"))
        if num_pr is not None:
            return copy.deepcopy(num_pr)
    return None


def _apply_bullets(doc, start_heading, end_heading, donor):
    """Give every paragraph in a range the same bullet numbering."""
    children = list(doc.element.body)
    start = next(
        (
            i for i, el in enumerate(children)
            if _is_p(el) and _p_text(el).strip().startswith(start_heading)
        ),
        None,
    )
    if start is None:
        return
    end = next(
        (
            i for i in range(start + 1, len(children))
            if _is_p(children[i]) and _p_text(children[i]).strip().startswith(end_heading)
        ),
        len(children),
    )
    for el in children[start + 1:end]:
        if not _is_p(el):
            continue
        p_pr = el.find(qn("w:pPr"))
        if p_pr is None:
            p_pr = OxmlElement("w:pPr")
            el.insert(0, p_pr)
        existing = p_pr.find(qn("w:numPr"))
        if existing is not None:
            p_pr.remove(existing)
        if donor is not None:
            p_pr.append(copy.deepcopy(donor))
        else:
            _set_para_text(Paragraph(el, doc), "• " + _p_text(el))


def _fill_skills_and_applications(doc, content):
    skills = content.get("skills") or []
    donor = _bullet_donor(doc, "9.0 Applications of this Micro-Project")
    if skills:
        _fill_list(
            doc,
            anchor="Skills Developed / Learning outcome of this Micro-Project",
            end="9.0 Applications of this Micro-Project",
            items=skills,
        )
        _apply_bullets(
            doc, "Skills Developed", "9.0 Applications of this Micro-Project", donor
        )
    applications = content.get("applications") or []
    if applications:
        # keep_last: the final paragraph of this range carries the section
        # properties for Annexure III and must stay in place.
        _fill_list(
            doc,
            anchor="9.0 Applications of this Micro-Project",
            end="Micro Project Evaluation Sheet",
            items=applications,
            keep_last=True,
        )


def _eval_cos_line(cos) -> str:
    """Compact CO reference for the eval sheet.

    The template lists exactly one full CO line in the info table; dumping
    every full CO text pushes the sheet onto a second page. When the COs
    carry parseable codes (``CO1: ...`` / ``CO1 - ...``) we list just the
    codes on one line, which matches the template's row height; otherwise we
    fall back to the full list.
    """
    if not cos:
        return ""
    tokens = []
    for c in cos:
        m = re.match(r"\s*(CO\s*\d+)", str(c), re.IGNORECASE)
        if not m:
            return "Course Outcomes:\n" + "\n".join(str(c) for c in cos)
        tokens.append(re.sub(r"\s+", "", m.group(1)).upper())
    return "Course Outcomes: " + ", ".join(tokens)


def _fill_eval_sheets(doc, spec, members, cos):
    def end_fn(children, last_start):
        return _final_sectpr_idx(children, last_start)

    children, ranges = _resize_blocks(
        doc,
        start_text="Micro Project Evaluation Sheet",
        count=len(members),
        end_fn=end_fn,
    )
    topic = str(spec.get("topic") or "").strip()
    department = str(spec.get("department") or "").strip()
    semester = _semester_disp(spec.get("semester") or "")
    course_title = _course_title(spec)
    enrolments_text = _eval_cos_line(cos)

    for member, (lo, hi) in zip(members, ranges):
        tbl_el = _first_tbl_in(children, lo, hi)
        if tbl_el is None:
            continue
        table = Table(tbl_el, doc)

        def cell(r, c, value, current_fallback=None):
            if len(table.rows) > r and len(table.rows[r].cells) > c:
                cell_obj = table.rows[r].cells[c]
                new_value = str(value or "").strip()
                if new_value:
                    _set_cell_text(cell_obj, new_value)
                elif current_fallback is not None:
                    _set_cell_text(cell_obj, current_fallback)

        name = str(member.get("name") or "").strip()
        roll = str(member.get("roll_no") or "").strip()
        enrol = str(member.get("enrolment_no") or "").strip()

        cell(0, 0, f"Name of Student: {name}" if name else "")
        cell(0, 1, f"Roll No: {roll}" if roll else "Roll No:")
        cell(1, 0, f"Name of Programme: {department}" if department else "")
        cell(1, 1, f"Semester: {semester}" if semester else "")
        cell(2, 0, f"Course Title (with code): {course_title}" if course_title else "")
        cell(2, 1, f"Course Title (with code): {course_title}" if course_title else "")
        cell(3, 0, f"Enrolment No.: {enrol}" if enrol else "Enrolment No.:")
        cell(3, 1, f"Enrolment No.: {enrol}" if enrol else "Enrolment No.:")
        cell(4, 0, f"Title of the Micro-Project: {topic}" if topic else "")
        cell(4, 1, f"Title of the Micro-Project: {topic}" if topic else "")
        cell(5, 0, enrolments_text or "Course Outcomes:")
        cell(5, 1, enrolments_text or "Course Outcomes:")


# --------------------------------------------------------------------------- #
# document polish
# --------------------------------------------------------------------------- #
# Section headings that must never be the last line on a page (keepNext pulls
# the following paragraph/table onto the same page).
_HEADING_TEXTS = {
    "Micro-Project Proposal",
    "Aim of the microproject:",
    "Course Outcomes Addressed",
    "Proposed Methodology",
    "Action Plan",
    "Resources Required",
    "Name of responsible team members",
    "Microproject Report",
    "Rationale",
    "Aims/Benefits of the Micro-Project",
    "Course Outcomes Achieved",
    "Literature Review",
    "Actual Methodology Followed",
    "Actual Resources Used",
    "Outputs of the Microproject",
    "Algorithm:",
    "Flowchart:",
    "Code:",
    "Python Code",
    "C Code",
    "Output:",
    "Skills Developed / Learning outcome of this Micro-Project",
    "9.0 Applications of this Micro-Project",
    "Micro Project Evaluation Sheet",
    "ACKNOWLEDGMENT",
    "Names of Team Members with Roll Nos.",
    "PREPARED BY:",
    "Maharashtra State Board of Technical Education",
    "Certificate",
}

# Headings whose trailing text varies (e.g. the substituted guide name).
_HEADING_PREFIXES = ("UNDER THE GUIDANCE OF:",)


def _protected_table_elements(doc):
    """Every table inside a certificate or evaluation block keeps its XML."""
    children = list(doc.element.body)
    protected = []
    for anchor in (
        "Maharashtra State Board of Technical Education",
        "Micro Project Evaluation Sheet",
    ):
        for start in _block_starts(children, anchor):
            if anchor.startswith("Micro Project"):
                end = _final_sectpr_idx(children, start)
            else:
                end = next(
                    (i for i in range(start + 1, len(children))
                     if _has_page_break(children[i])),
                    len(children),
                )
            protected.extend(el for el in children[start:end] if _is_tbl(el))
    return protected


def _polish_tables(doc):
    """Consistent borders and headers, leaving certificate/eval sheets intact."""
    body = doc.element.body
    protected = _protected_table_elements(doc)
    for tbl in body.iter(qn("w:tbl")):
        rows = tbl.findall(qn("w:tr"))
        if not rows:
            continue
        is_code_table = bool(tbl.xpath(".//w:rFonts[@w:ascii='Consolas']"))
        original_format = any(tbl is item for item in protected)

        if not is_code_table and not original_format:
            tbl_pr = tbl.find(qn("w:tblPr"))
            if tbl_pr is None:
                tbl_pr = OxmlElement("w:tblPr")
                tbl.insert(0, tbl_pr)
            borders = tbl_pr.find(qn("w:tblBorders"))
            if borders is None:
                borders = OxmlElement("w:tblBorders")
                tbl_pr.append(borders)
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                edge = borders.find(qn(f"w:{side}"))
                if edge is None:
                    edge = OxmlElement(f"w:{side}")
                    borders.append(edge)
                edge.set(qn("w:val"), "single")
                edge.set(qn("w:sz"), "4")
                edge.set(qn("w:color"), "B8C0CC")
            header = Table(tbl, doc).rows[0]
            for cell in header.cells:
                _shade_cell(cell, "E9EDF2")
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True

        for i, tr in enumerate(rows):
            trPr = tr.find(qn("w:trPr"))
            if trPr is None:
                trPr = OxmlElement("w:trPr")
                tr.insert(0, trPr)
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))
            if i == 0 and trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))


def _polish_headings(doc):
    """Attach each section heading to whatever follows it."""
    for p in doc.paragraphs:
        text = p.text.strip()
        if text in _HEADING_TEXTS or text.startswith(_HEADING_PREFIXES):
            p.paragraph_format.keep_with_next = True


def _iter_sectpr(doc):
    body = doc.element.body
    for el in body:
        if el.tag == qn("w:sectPr"):
            yield el
        elif el.tag == qn("w:p"):
            pPr = el.find(qn("w:pPr"))
            if pPr is not None:
                sect = pPr.find(qn("w:sectPr"))
                if sect is not None:
                    yield sect


def _ensure_page_borders(doc):
    """Guarantee a visible single-line border on every page of every section."""
    for sect in _iter_sectpr(doc):
        pg = sect.find(qn("w:pgBorders"))
        if pg is None:
            pg = OxmlElement("w:pgBorders")
            # CT_SectPr order: pgSz, pgMar, [paperSrc], pgBorders, ...
            pg_mar = sect.find(qn("w:pgMar"))
            if pg_mar is not None:
                pg_mar.addnext(pg)
            else:
                sect.insert(0, pg)
        pg.set(qn("w:offsetFrom"), "page")
        pg.set(qn("w:display"), "allPages")
        for side in ("top", "left", "bottom", "right"):
            edge = pg.find(qn(f"w:{side}"))
            if edge is None:
                edge = OxmlElement(f"w:{side}")
                pg.append(edge)
            edge.set(qn("w:val"), "single")
            edge.set(qn("w:sz"), "8")
            edge.set(qn("w:space"), "24")
            edge.set(qn("w:color"), "000000")


def _enlarge_member_names(doc, members):
    """Give team names a normal, readable size wherever they are written."""
    names = [str(m.get("name") or "").strip() for m in members]
    names = [name for name in names if name]
    if not names:
        return
    paragraphs = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                paragraphs.extend(cell.paragraphs)
    for paragraph in paragraphs:
        if not any(name in paragraph.text for name in names):
            continue
        for run in paragraph.runs:
            if run.font.size is not None and run.font.size.pt < 12:
                run.font.size = Pt(12)


def _polish_document(doc):
    _polish_tables(doc)
    _polish_headings(doc)
    _ensure_page_borders(doc)


# --------------------------------------------------------------------------- #
# entry point
# --------------------------------------------------------------------------- #
def build_report(spec: dict, output_path: str | Path) -> Path:
    """Copy the college template and fill it with *spec*; return the path."""
    if not TEMPLATE_PATH.exists():
        raise TemplateError(
            f"Report template not found: {TEMPLATE_PATH}. "
            "Keep OSY_MP.docx next to app.py."
        )

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(TEMPLATE_PATH, output_path)

    spec = dict(spec or {})
    members = [m for m in (spec.get("members") or []) if isinstance(m, dict)] or [{}]
    content = spec.get("content") or {}
    if not content:
        from report.generator import normalize_content
        content = normalize_content(
            {},
            members=[str(m.get("name") or "") for m in members],
        )
    cos = [str(c) for c in (spec.get("course_outcomes") or []) if str(c).strip()]

    doc = Document(str(output_path))
    _substitute_guide(doc, spec.get("guide_name") or "")
    _fill_cover(doc, spec, members)
    _fill_certificates(doc, spec, members)
    _fill_acknowledgement(doc, spec, members)
    _fill_proposal(doc, spec, content, members)
    _fill_report(doc, spec, content, cos)
    _fill_outputs(doc, spec.get("outputs"))
    _fill_skills_and_applications(doc, content)
    _fill_eval_sheets(doc, spec, members, cos)
    _enlarge_member_names(doc, members)
    _polish_document(doc)
    doc.save(str(output_path))
    return output_path
