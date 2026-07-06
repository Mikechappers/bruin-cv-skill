"""
Bruin CV formatter
==================

Takes a structured JSON payload describing a candidate and writes a Bruin-branded
A4 Word document that matches the Steven Tsoi v3 calibration:

- Arial 10pt, line spacing 1.0
- Bruin header banner (top-right) and Bruin services footer banner
- Aligned labels (NAME / RIGHT TO WORK / RESIDES IN / QUALIFICATIONS / EDUCATION)
  on a 113.4pt (~4 cm / 1.575 in) tab stop
- Career rows with date + COMPANY, Location bolded, Position: bold label, then
  bullet list shifted slightly right (left indent 42.5pt = approx 1.5 cm)
- Spacing rules above each role and around the subsections (System Experience,
  Interests, Languages)
- Consistent 6pt space_before on every label row (NAME, RIGHT TO WORK, RESIDES IN,
  QUALIFICATIONS, EDUCATION) for visual breathing room between each row
- keep_with_next on all section headings and role header lines so they never
  strand at the bottom of a page away from their content
- No phone / email / LinkedIn / personal contact details
- No big candidate name header at the top, no horizontal rule under sections
- No university underline
- Normal hyphens only (no em / en dashes)

Usage
-----
    python format_cv.py --payload candidate.json \
                        --header assets/bruin_header.png \
                        --footer assets/bruin_footer.png \
                        --out "Steven Tsoi - Senior Finance Manager.docx"

The payload schema is documented in references/payload_schema.md and is also
described at the bottom of this file in the if __name__ == "__main__" block.

The script never invents content. The calling agent (Claude, applying the
SKILL.md instructions) is responsible for constructing the JSON payload from
the source CV and the role context.
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.text import WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Emu, Pt


# --- Style constants. These mirror what we measured in the Steven v3 sample. ---

BODY_FONT = "Arial"
BODY_PT = Pt(10)
TAB_STOP_PT = Pt(113.4)            # label / value alignment column
BULLET_INDENT_PT = Pt(42.5)        # bullet left indent (Steven v3 = "shifted right")
CONTINUATION_INDENT_PT = Pt(113.4) # for CPA-under-ACA and degree-under-university

HEADER_IMG_WIDTH = Emu(1938020)    # 5.38 cm
HEADER_IMG_HEIGHT = Emu(855980)    # 2.38 cm
HEADER_OFFSET_H_EMU = 4356735      # 12.10 cm from left margin (top-right of page)
HEADER_OFFSET_V_EMU = -1170305     # -3.25 cm above body (sits in the header band)

FOOTER_IMG_WIDTH = Emu(6779895)    # 18.83 cm (full page width minus a sliver)
FOOTER_IMG_HEIGHT = Emu(718820)    # 2.00 cm
FOOTER_OFFSET_H_EMU = -332740      # -0.92 cm (bleeds slightly left of column)
FOOTER_OFFSET_V_EMU = -608330      # -1.69 cm above the footer paragraph


# ---------- low-level helpers ----------

def _apply_run_font(run, *, bold=False):
    """Force Arial 10pt on every run. Setting font.name on the run object alone
    is not enough for East-Asian / complex-script glyphs in Word, so we also
    set the rFonts attributes explicitly.
    """
    run.font.name = BODY_FONT
    run.font.size = BODY_PT
    run.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), BODY_FONT)


def _set_paragraph_format(p, *, line_spacing=1.0, space_before=None, space_after=None,
                          left_indent=None, hanging=None, tab_at=None, keep_with_next=False):
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE if line_spacing == 1.0 else WD_LINE_SPACING.MULTIPLE
    pf.space_before = Pt(space_before) if space_before is not None else Pt(0)
    pf.space_after = Pt(space_after) if space_after is not None else Pt(0)
    if left_indent is not None:
        pf.left_indent = left_indent
    if hanging is not None:
        pf.first_line_indent = -hanging
    if tab_at is not None:
        pf.tab_stops.add_tab_stop(tab_at, WD_TAB_ALIGNMENT.LEFT)
    if keep_with_next:
        pf.keep_with_next = True
    return pf


def _add_paragraph(doc, *, line_spacing=1.0, space_before=None, space_after=None,
                   left_indent=None, hanging=None, tab_at=None, keep_with_next=False):
    p = doc.add_paragraph()
    p.style = doc.styles["Normal"]
    _set_paragraph_format(
        p, line_spacing=line_spacing, space_before=space_before, space_after=space_after,
        left_indent=left_indent, hanging=hanging, tab_at=tab_at, keep_with_next=keep_with_next,
    )
    return p


def _add_run(p, text, *, bold=False):
    run = p.add_run(text)
    _apply_run_font(run, bold=bold)
    return run


def _clean_dashes(s):
    """Replace em / en dashes with a spaced hyphen (` - `), but leave normal
    hyphens alone. We do NOT touch existing hyphens because compound words
    like "first-time", "well-known" or "auditor-in-charge" need their tight
    hyphenation preserved.
    """
    if s is None:
        return s
    # em dash and en dash get the spaced-hyphen treatment used elsewhere in the
    # template.
    s = re.sub(r"\s*[—–]\s*", " - ", s)
    return s


# ---------- page / header / footer setup ----------

def _setup_page(doc):
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(4.25)     # leave room for header banner
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.header_distance = Cm(1.0)
    section.footer_distance = Cm(0.3)
    # different first page = False so the header/footer applies everywhere
    section.different_first_page_header_footer = False


def _add_floating_image(paragraph, image_path: Path, *, width, height,
                        offset_h_emu: int, offset_v_emu: int,
                        rel_v: str = "margin", rel_h: str = "margin"):
    """Add an absolute-positioned (floating) image so it sits in the header /
    footer band rather than inline with the text. python-docx only supports
    inline images out of the box; we drop a raw <wp:anchor> element in.
    """
    run = paragraph.add_run()
    # First add inline so the relationship is created, then convert to anchor.
    inline_drawing_run = run.add_picture(str(image_path), width=width, height=height)
    # The picture we just added is the last drawing inside the run.
    drawings = run._r.findall(qn("w:drawing"))
    drawing = drawings[-1]
    inline = drawing.find(qn("wp:inline"))

    # Build an anchor element wrapping the same graphic.
    anchor_xml = (
        f'<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        f'distT="0" distB="0" distL="114935" distR="114935" simplePos="0" relativeHeight="4" '
        f'behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="{rel_h}"><wp:posOffset>{offset_h_emu}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="{rel_v}"><wp:posOffset>{offset_v_emu}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{width}" cy="{height}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="1" name="BruinBrand"/>'
        f'<wp:cNvGraphicFramePr/>'
        f'</wp:anchor>'
    )
    anchor = OxmlElement("wp:anchor")
    # Easier to rebuild by parsing the inline's <a:graphic> and reusing it.
    from lxml import etree
    new_anchor = etree.fromstring(anchor_xml.encode("utf-8"))
    # Copy the <a:graphic> child from the inline element into the new anchor
    graphic = inline.find(qn("a:graphic"))
    if graphic is not None:
        new_anchor.append(graphic)
    drawing.remove(inline)
    drawing.append(new_anchor)


def _setup_brand(doc, header_png: Path | None, footer_png: Path | None):
    section = doc.sections[0]

    # Header
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    if header_png and Path(header_png).exists():
        _add_floating_image(
            hp, Path(header_png),
            width=HEADER_IMG_WIDTH, height=HEADER_IMG_HEIGHT,
            offset_h_emu=HEADER_OFFSET_H_EMU, offset_v_emu=HEADER_OFFSET_V_EMU,
            rel_h="margin", rel_v="margin",
        )
    else:
        run = hp.add_run("BRUIN")
        _apply_run_font(run, bold=True)

    # Footer
    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    if footer_png and Path(footer_png).exists():
        _add_floating_image(
            fp, Path(footer_png),
            width=FOOTER_IMG_WIDTH, height=FOOTER_IMG_HEIGHT,
            offset_h_emu=FOOTER_OFFSET_H_EMU, offset_v_emu=FOOTER_OFFSET_V_EMU,
            rel_h="column", rel_v="paragraph",
        )
    else:
        run = fp.add_run("BRUINFINANCIAL.COM")
        _apply_run_font(run, bold=False)


# ---------- content section builders ----------

def _blurb(doc, paragraphs: Iterable[str]):
    """Three concise paragraphs at the top of the document. Each is Arial 10pt,
    line spacing 1.0, with 6pt of space after so they breathe a little but
    stay tight.
    """
    for text in paragraphs:
        if not text:
            continue
        p = _add_paragraph(doc, line_spacing=1.0, space_after=6)
        _add_run(p, _clean_dashes(text))


def _label_value(doc, label: str, value: str, *, space_before=6):
    """A 'LABEL:\tvalue' row aligned on the 113.4pt tab stop. Label is bold,
    value is normal. All label rows use space_before=6 by default for consistent
    visual breathing room between each row in the label block.
    """
    p = _add_paragraph(doc, line_spacing=1.0, space_before=space_before, tab_at=TAB_STOP_PT)
    _add_run(p, f"{label}:", bold=True)
    _add_run(p, "\t")
    _add_run(p, _clean_dashes(value or ""))
    return p


def _continuation(doc, text: str):
    """A line that sits underneath a labelled value (e.g. CPA under ACA, or the
    BBA degree under the university name) - indented to the same tab column,
    no bullet, no label.
    """
    p = _add_paragraph(doc, line_spacing=1.0, left_indent=CONTINUATION_INDENT_PT)
    _add_run(p, _clean_dashes(text))
    return p


def _section_heading(doc, text: str, *, space_before=12):
    """Bold all-caps section heading like CAREER:, INTERESTS:, SYSTEM EXPERIENCE:,
    LANGUAGES:. Space-before defaults to 12pt to give a clear visual gap.
    keep_with_next ensures the heading never strands at the bottom of a page.
    """
    p = _add_paragraph(doc, line_spacing=1.0, space_before=space_before, keep_with_next=True)
    _add_run(p, text, bold=True)
    return p


def _bullet(doc, text: str):
    """A bullet shifted slightly right (left_indent 42.5pt) using the built-in
    "List Bullet" style so Word recognises it as a proper bulleted list.
    """
    p = doc.add_paragraph(style="List Bullet")
    _set_paragraph_format(p, line_spacing=1.0, left_indent=BULLET_INDENT_PT)
    for run in p.runs:
        _apply_run_font(run)
    _add_run(p, _clean_dashes(text))
    return p


def _career_role(doc, role: dict):
    """Render one career row: dates + COMPANY, Location on one line, Position
    line, blank line, then bullets. Spacing above the role provides the
    breathing room the user calls out in the brief.

    Both the date+company line and the Position: line use keep_with_next so
    they never orphan at the bottom of a page away from their bullets.
    """
    dates = _clean_dashes(role.get("dates", "")).strip()
    company = role.get("company", "").strip().upper()  # rule 19 - caps
    location = role.get("location", "").strip()
    title = role.get("title", "").strip()
    bullets = [b for b in role.get("bullets", []) if b and b.strip()]

    # Date + company line - bold, with the tab stop alignment
    # keep_with_next ensures this line stays with the Position: line below it
    p = _add_paragraph(doc, line_spacing=1.0, space_before=8, tab_at=TAB_STOP_PT, keep_with_next=True)
    _add_run(p, dates, bold=True)
    _add_run(p, "\t")
    co_line = company + (f", {location}" if location else "")
    _add_run(p, co_line, bold=True)

    # Position line - bold label, bold title
    # keep_with_next keeps this pinned to the blank line and first bullet
    p = _add_paragraph(doc, line_spacing=1.0, tab_at=TAB_STOP_PT, keep_with_next=True)
    _add_run(p, "Position:", bold=True)
    _add_run(p, "\t")
    _add_run(p, title, bold=True)

    # Blank line between Position: and first bullet (rule 14)
    _add_paragraph(doc, line_spacing=1.0)

    for b in bullets:
        _bullet(doc, b)


def _simple_bulleted_list(doc, heading: str, items: list[str]):
    """SYSTEM EXPERIENCE / INTERESTS / LANGUAGES blocks. Skipped silently if the
    list is empty (rule 10: omit missing sections rather than write 'not
    provided').
    """
    items = [i for i in items if i and i.strip()]
    if not items:
        return
    _section_heading(doc, heading, space_before=12)
    for item in items:
        _bullet(doc, item)


# ---------- main entry point ----------

def build_cv(payload: dict, header_png: Path | None, footer_png: Path | None, out_path: Path):
    doc = Document()

    _setup_page(doc)
    _setup_brand(doc, header_png, footer_png)

    # 1. Blurb (always first, never the candidate name header)
    blurb = payload.get("blurb") or []
    if isinstance(blurb, str):
        blurb = [blurb]
    _blurb(doc, blurb)

    # 2. Aligned label block
    # All label rows use space_before=6 (the default) for consistent visual
    # breathing room between each row.
    _label_value(doc, "NAME", payload.get("name", ""))
    _label_value(doc, "RIGHT TO WORK", payload.get("right_to_work", ""))
    if payload.get("resides_in"):
        _label_value(doc, "RESIDES IN", payload["resides_in"])

    quals = payload.get("qualifications") or []
    if isinstance(quals, str):
        quals = [quals]
    if quals:
        _label_value(doc, "QUALIFICATIONS", quals[0])
        for q in quals[1:]:
            _continuation(doc, q)

    education = payload.get("education") or []
    if isinstance(education, dict):
        education = [education]
    if education:
        first = education[0]
        # university name (no underline - rule 17)
        _label_value(doc, "EDUCATION", first.get("institution", ""))
        if first.get("detail"):
            _continuation(doc, first["detail"])
        for ed in education[1:]:
            if ed.get("institution"):
                p = _add_paragraph(doc, line_spacing=1.0, space_before=6, tab_at=TAB_STOP_PT)
                _add_run(p, "\t")
                _add_run(p, _clean_dashes(ed["institution"]))
            if ed.get("detail"):
                _continuation(doc, ed["detail"])

    # 3. Career
    roles = payload.get("career") or []
    if roles:
        _section_heading(doc, "CAREER:", space_before=12)
        for role in roles:
            _career_role(doc, role)

    # 4. Trailing sub-sections (omit if empty)
    _simple_bulleted_list(doc, "SYSTEM EXPERIENCE:", payload.get("system_experience", []))
    _simple_bulleted_list(doc, "INTERESTS:", payload.get("interests", []))
    _simple_bulleted_list(doc, "LANGUAGES:", payload.get("languages", []))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def _slugify_filename(name: str, role: str) -> str:
    # The user wants literal "First Last - Role.docx", no aggressive slugging.
    name = name.strip() or "Candidate"
    role = role.strip() or "Role"
    # strip characters Windows refuses in filenames
    bad = '<>:"/\\|?*'
    for c in bad:
        name = name.replace(c, "")
        role = role.replace(c, "")
    return f"{name} - {role}.docx"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--payload", required=True, help="path to JSON payload")
    ap.add_argument("--header", required=False, help="path to bruin_header.png")
    ap.add_argument("--footer", required=False, help="path to bruin_footer.png")
    ap.add_argument("--out", required=True, help="output .docx path")
    args = ap.parse_args()

    payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
    header = Path(args.header) if args.header else None
    footer = Path(args.footer) if args.footer else None
    out = Path(args.out)
    if out.is_dir() or not str(out).lower().endswith(".docx"):
        # treat as directory and build filename automatically
        role = payload.get("role", "Role")
        name = payload.get("name", "Candidate")
        out = (out if out.is_dir() else Path(args.out).parent) / _slugify_filename(name, role)

    built = build_cv(payload, header, footer, out)
    print(str(built))


# -----------------------------------------------------------------------------
# Reference payload schema. The skill instructs Claude to produce a JSON file
# matching this shape from the source CV and the role brief.
#
# {
#   "name": "Steven Tsoi",
#   "role": "Senior Finance Manager",            # used for output filename
#   "right_to_work": "",                          # leave blank if unsure
#   "resides_in": "London",                       # omit if unknown
#   "qualifications": [                            # list of strings, first sits
#       "ACA - Institute of Chartered Accountants in England and Wales (first-time passes)",
#       "CPA - Hong Kong Institute of Certified Public Accountants"
#   ],
#   "education": [
#       {"institution": "The Hong Kong University of Science and Technology",
#        "detail": "Bachelor of Business Administration in Accounting and Management of Organisations"}
#   ],
#   "blurb": [
#       "<paragraph 1 - personality / opener>",
#       "<paragraph 2 - main capability summary, the most important paragraph>",
#       "<paragraph 3 - concise motivation / what move they want next>"
#   ],
#   "career": [
#       {
#         "dates": "Apr 2022 - Present",
#         "company": "Jupiter Asset Management",
#         "location": "London",
#         "title": "Financial and Regulatory Reporting Accountant",
#         "bullets": ["...", "..."]
#       }
#   ],
#   "system_experience": ["Workday", "Power BI", "Excel"],
#   "interests": [],
#   "languages": []
# }
# -----------------------------------------------------------------------------

if __name__ == "__main__":
    main()
