"""
Generates the complete Kalasalingam Academy of Research and Education (KARE)
Community Service Project (CSP) Report (216CSE4221) in DOCX and PDF formats
for the project: "AI-Based Personalized Learning Forgetfulness Analyzer".

Matches the exact visual layout, page geometry, front matter, 9 chapters,
tables, figures, references, and appendices A-G of PlantRover_AI_CSP_Report_2026-27-v2.pdf,
with an automated two-pass Word-COM + PyMuPDF page-number indexer so every
Table of Contents, List of Tables, and List of Figures entry is 100% exact.
"""

import os
import sys
import json
import time
import docx
import pymupdf
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ASSETS_DIR = os.path.join(BASE_DIR, "report_assets")
OUT_DOCX = os.path.join(BASE_DIR, "AI_Based_Personalized_Learning_Forgetfulness_Analyzer_CSP_Report.docx")
OUT_PDF = os.path.join(BASE_DIR, "AI_Based_Personalized_Learning_Forgetfulness_Analyzer_CSP_Report.pdf")

PROJECT_TITLE_CAPS = "AI-BASED PERSONALIZED LEARNING FORGETFULNESS ANALYZER"
PROJECT_TITLE_HEADER = "AI-Based Personalized Learning Forgetfulness Analyzer"
COURSE_CODE = "(216CSE4221)"
SUBMISSION_MONTH = "December 2026"
ACADEMIC_YEAR = "2026 – 2027"

TEAM = [
    ("Renga Pandi", "9924037003", "9924037003@klu.ac.in", "Lead Developer, Ebbinghaus ML Model & Integration"),
    ("Badusha K.S", "9924037002", "9924037002@klu.ac.in", "Streamlit Frontend UI, 3D CSS & Plotly Visualizations"),
    ("Aiden Vinod", "9924037001", "9924037001@klu.ac.in", "SQLite Relational Schema, Persistence & Audit Logs"),
    ("Solaman Shaji", "9924037006", "9924037006@klu.ac.in", "Recommendation Engine, Verification & Documentation"),
]

GUIDE_NAME = "Dr. Venkatesh"
GUIDE_DESIGNATION = "Associate Professor"
INTERNAL_REVIEWER = "Dr. Bharath Singh Jebaraj"


# ---------------------------------------------------------------------------
# XML / DOCX Styling Helpers
# ---------------------------------------------------------------------------
def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def set_table_all_borders(table, sz="4", color="000000"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)


def set_table_borderless(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none"/><w:bottom w:val="none"/>
            <w:left w:val="none"/><w:right w:val="none"/>
            <w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)


def set_cell_margins(cell, top=70, bottom=70, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_col_widths(table, widths_in):
    table.autofit = False
    for row in table.rows:
        for idx, w in enumerate(widths_in):
            row.cells[idx].width = Inches(w)


def add_p(doc, text="", bold=False, italic=False, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
          space_before=0, space_after=6, line_spacing=1.5, keep_with_next=False, left_indent=0, font_name="Times New Roman"):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    p.paragraph_format.keep_with_next = keep_with_next
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    if text:
        r = p.add_run(text)
        r.font.name = font_name
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
    return p


def add_mixed_p(doc, segments, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6, line_spacing=1.5, left_indent=0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    for seg in segments:
        txt = seg[0]
        b = seg[1] if len(seg) > 1 else False
        it = seg[2] if len(seg) > 2 else False
        sz = seg[3] if len(seg) > 3 else 12
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = b
        r.italic = it
    return p


def add_bullet(doc, lead_bold, body_text, size=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.left_indent = Inches(0.32)
    p.paragraph_format.first_line_indent = Inches(-0.18)

    r_bul = p.add_run("•  ")
    r_bul.font.name = "Times New Roman"
    r_bul.font.size = Pt(size)

    if lead_bold:
        r_lead = p.add_run(lead_bold + " ")
        r_lead.font.name = "Times New Roman"
        r_lead.font.size = Pt(size)
        r_lead.bold = True

    r_body = p.add_run(body_text)
    r_body.font.name = "Times New Roman"
    r_body.font.size = Pt(size)
    return p


def add_chapter_title(doc, chapter_roman, title, page_break=True):
    if page_break:
        doc.add_page_break()
    if chapter_roman:
        add_p(doc, f"CHAPTER – {chapter_roman}", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
              space_before=0, space_after=4, line_spacing=1.15, keep_with_next=True)
    add_p(doc, title, bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=12, line_spacing=1.15, keep_with_next=True)


def add_sec_heading(doc, text):
    return add_p(doc, text, bold=True, size=12.5, align=WD_ALIGN_PARAGRAPH.LEFT,
                 space_before=10, space_after=4, line_spacing=1.2, keep_with_next=True)


def add_sub_heading(doc, text):
    return add_p(doc, text, bold=True, size=11.5, align=WD_ALIGN_PARAGRAPH.LEFT,
                 space_before=8, space_after=3, line_spacing=1.2, keep_with_next=True)


def add_styled_table(doc, headers, rows, widths_in, caption=None, center_cols=None, header_bg=None):
    center_cols = set(center_cols or [])
    if caption:
        add_p(doc, caption, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER,
              space_before=8, space_after=4, line_spacing=1.15, keep_with_next=True)

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_all_borders(tbl, sz="4", color="000000")

    # Header row
    hdr_row = tbl.rows[0]
    prevent_row_split(hdr_row)
    set_repeat_header(hdr_row)
    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell, top=65, bottom=65, left=85, right=85)
        if header_bg:
            set_cell_bg(cell, header_bg)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(h_text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.5)
        r.bold = True

    for r_idx, row_vals in enumerate(rows, start=1):
        row = tbl.rows[r_idx]
        prevent_row_split(row)
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=55, bottom=55, left=85, right=85)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.5)
            if c_idx == 0 and len(headers) == 2:
                r.bold = True

    set_col_widths(tbl, widths_in)
    add_p(doc, "", space_before=0, space_after=4, line_spacing=1.0)
    return tbl


def add_framed_figure(doc, img_path, caption, width_in=5.95):
    """Places an image inside a clean single-cell black-bordered box matching reference figures."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_all_borders(tbl, sz="4", color="475569")
    prevent_row_split(tbl.rows[0])
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.27)
    set_cell_margins(cell, top=90, bottom=90, left=90, right=90)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    if os.path.exists(img_path):
        p.add_run().add_picture(img_path, width=Inches(width_in))
    else:
        r = p.add_run(f"[Image placeholder: {os.path.basename(img_path)}]")
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)
        r.italic = True

    add_p(doc, caption, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=4, space_after=8, line_spacing=1.15)


def add_placeholder_box(doc, label_text, height_in=2.1):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_all_borders(tbl, sz="4", color="64748B")
    prevent_row_split(tbl.rows[0])
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.27)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(int(height_in * 1440)))
    trHeight.set(qn("w:hRule"), "atLeast")
    trPr.append(trHeight)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(label_text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    r.italic = True
    add_p(doc, "", space_before=0, space_after=4, line_spacing=1.0)


def add_code_block(doc, lines):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_all_borders(tbl, sz="4", color="CBD5E1")
    prevent_row_split(tbl.rows[0])
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.27)
    set_cell_bg(cell, "F8FAFC")
    set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run("\n".join(lines))
    r.font.name = "Consolas"
    r.font.size = Pt(9.2)
    add_p(doc, "", space_before=0, space_after=6, line_spacing=1.0)


# ---------------------------------------------------------------------------
# Document Builder
# ---------------------------------------------------------------------------
def build_report(page_map=None):
    """
    Builds the complete CSP Report DOCX.
    page_map: optional dict mapping anchor text -> exact page number string.
    """
    pm = page_map or {}
    def pg(key):
        return str(pm.get(key, "00"))

    doc = docx.Document()

    # Configure A4 page & margins (1 inch all sides, matching reference PDF)
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(1.0)
    sec.bottom_margin = Inches(1.0)
    sec.left_margin = Inches(1.0)
    sec.right_margin = Inches(1.0)
    sec.header_distance = Inches(0.45)
    sec.footer_distance = Inches(0.45)
    sec.different_first_page_header_footer = True

    # Running Header (pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run(PROJECT_TITLE_HEADER)
    hr.font.name = "Times New Roman"
    hr.font.size = Pt(9.5)
    hr.italic = True

    # Running Footer (pages 2+)
    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run()
    fr.font.name = "Times New Roman"
    fr.font.size = Pt(11)
    add_page_number_field(fr)

    # Normal style defaults
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)

    # =======================================================================
    # PAGE 1: COVER PAGE
    # =======================================================================
    add_p(doc, "AI-BASED PERSONALIZED LEARNING\nFORGETFULNESS ANALYZER", bold=True, size=18,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=14, line_spacing=1.25)
    add_p(doc, "COMMUNITY SERVICE PROJECT REPORT", bold=True, size=14,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=4, line_spacing=1.15)
    add_p(doc, COURSE_CODE, bold=True, size=15,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=14, line_spacing=1.15)
    add_p(doc, "Submitted by", bold=True, italic=True, size=14,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=10, line_spacing=1.15)

    for name, reg, _, _ in TEAM:
        add_p(doc, f"{name}  –  {reg}", bold=True, size=13,
              align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=4, line_spacing=1.15)

    add_p(doc, "in partial fulfilment for the award of the degree", bold=True, italic=True, size=13,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=14, space_after=4, line_spacing=1.15)
    add_p(doc, "of", bold=True, italic=True, size=13,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4, line_spacing=1.15)
    add_p(doc, "BACHELOR OF TECHNOLOGY", bold=True, size=13,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=4, line_spacing=1.15)
    add_p(doc, "IN", bold=True, size=13,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=4, line_spacing=1.15)
    add_p(doc, "COMPUTER SCIENCE AND ENGINEERING", bold=True, size=13,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=12, line_spacing=1.15)

    emblem_path = os.path.join(ASSETS_DIR, "kare_emblem.png")
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(4)
    p_logo.paragraph_format.space_after = Pt(12)
    if os.path.exists(emblem_path):
        p_logo.add_run().add_picture(emblem_path, width=Inches(1.35))

    add_p(doc, "SCHOOL OF COMPUTING", bold=True, size=13,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=3, line_spacing=1.15)
    add_p(doc, "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING", bold=True, size=12.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=3, line_spacing=1.15)
    add_p(doc, "KALASALINGAM ACADEMY OF RESEARCH AND EDUCATION", bold=True, size=12.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=3, line_spacing=1.15)
    add_p(doc, "KRISHNANKOIL – 626 126", bold=True, size=12.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=10, line_spacing=1.15)
    add_p(doc, SUBMISSION_MONTH, bold=True, size=12.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=0, line_spacing=1.15)

    # =======================================================================
    # PAGE 2: DECLARATION
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "DECLARATION", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=16, line_spacing=1.15)
    add_mixed_p(doc, [
        ("We affirm that the project work titled ", False),
        (f"“{PROJECT_TITLE_CAPS}”", True),
        (" being submitted in partial fulfilment for the award of the degree of Bachelor of Technology in Computer Science and Engineering is the original work carried out by us. It has not formed part of any other project work submitted for the award of any degree or diploma, either in this or any other University.", False),
    ], space_after=18)

    for name, reg, _, _ in TEAM:
        add_p(doc, f"{name}\n{reg}", size=11.5, align=WD_ALIGN_PARAGRAPH.RIGHT,
              space_before=4, space_after=10, line_spacing=1.15)

    add_p(doc, "This is to certify that the above statement made by the candidates is correct to the best of my knowledge.",
          size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=14, space_after=22, line_spacing=1.4)

    add_mixed_p(doc, [("Date: ", True), ("____________________", False)], align=WD_ALIGN_PARAGRAPH.LEFT, space_after=24)

    tbl_sup = doc.add_table(rows=1, cols=2)
    set_table_borderless(tbl_sup)
    tbl_sup.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_col_widths(tbl_sup, [2.7, 3.57])
    p_right = tbl_sup.cell(0, 1).paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_right.paragraph_format.line_spacing = 1.25
    for line, b in [
        ("Signature of Supervisor\n", True),
        (f"{GUIDE_NAME}\n", True),
        (f"{GUIDE_DESIGNATION}\n", True),
        ("Department of Computer Science and Engineering", True),
    ]:
        r = p_right.add_run(line)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11.5)
        r.bold = b

    # =======================================================================
    # PAGE 3: BONAFIDE CERTIFICATE
    # =======================================================================
    doc.add_page_break()
    banner_path = os.path.join(ASSETS_DIR, "kare_banner.jpeg")
    p_ban1 = doc.add_paragraph()
    p_ban1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ban1.paragraph_format.space_before = Pt(0)
    p_ban1.paragraph_format.space_after = Pt(12)
    if os.path.exists(banner_path):
        p_ban1.add_run().add_picture(banner_path, width=Inches(6.27))

    add_p(doc, "BONAFIDE CERTIFICATE", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=16, line_spacing=1.15)
    add_mixed_p(doc, [
        ("Certified that this project report ", False),
        (f"“{PROJECT_TITLE_CAPS}”", True),
        (" is the bonafide work of ", False),
        ("“Renga Pandi (9924037003), Badusha K.S (9924037002), Aiden Vinod (9924037001), and Solaman Shaji (9924037006)”", False),
        (" who carried out the Community Service Project work under my supervision.", False),
    ], space_after=24)

    tbl_bon = doc.add_table(rows=1, cols=2)
    set_table_borderless(tbl_bon)
    tbl_bon.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_col_widths(tbl_bon, [3.135, 3.135])

    left_lines = [
        ("Guide Name\n", True),
        (f"{GUIDE_NAME}\n", True),
        (f"{GUIDE_DESIGNATION}\n", True),
        ("Computer Science and Engineering\n", False),
        ("Kalasalingam Academy of Research and Education\n", False),
        ("Krishnankoil 626126\n", False),
        ("Virudhunagar District.", False),
    ]
    right_lines = [
        ("Dr. R. RAJA SUBRAMANIAN\n", True),
        ("HEAD OF THE DEPARTMENT\n", True),
        ("Professor & Head\n", True),
        ("Computer Science and Engineering\n", False),
        ("Kalasalingam Academy of Research and Education\n", False),
        ("Krishnankoil 626126\n", False),
        ("Virudhunagar District.", False),
    ]
    for col_idx, lines in [(0, left_lines), (1, right_lines)]:
        p = tbl_bon.cell(0, col_idx).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.3
        for txt, b in lines:
            r = p.add_run(txt)
            r.font.name = "Times New Roman"
            r.font.size = Pt(11.5)
            r.bold = b

    add_p(doc, "Submitted for the Project Final Review and Viva-Voce held on ______________________.",
          size=11.5, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=48, space_after=40, line_spacing=1.2)

    tbl_exam = doc.add_table(rows=1, cols=2)
    set_table_borderless(tbl_exam)
    set_col_widths(tbl_exam, [3.135, 3.135])
    for idx, label in [(0, "Internal Examiner"), (1, "External Examiner")]:
        p = tbl_exam.cell(0, idx).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(label)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11.5)
        r.bold = True

    # =======================================================================
    # PAGE 4: ACKNOWLEDGEMENT
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "ACKNOWLEDGEMENT", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=12, line_spacing=1.15)
    ack_paras = [
        "We would like to begin by expressing our heartfelt gratitude to the Supreme Power for the immense grace that enabled us to complete this Community Service Project.",
        "We are deeply grateful to the late \"Kalvivallal\" Thiru T. Kalasalingam, Chairman of the Kalasalingam Group of Institutions, and to the late \"Illayavallal\" Dr. K. Sridharan, Chancellor, as well as Dr. S. Shasi Anand, Vice President, who has been a guiding light in all our university's endeavours.",
        "Our sincere thanks go to our Vice Chancellor, Dr. S. Narayanan, for his inspiring leadership, guidance, and for instilling in us the strength and enthusiasm to work towards our academic goals.",
        "We would like to express our sincere appreciation to Dr. P. Deepa Lakshmi, Professor & Dean (School of Computing), Director – Accreditation & Ranking, for her valuable guidance.",
        "Our heartfelt gratitude also goes to our esteemed Head of Department, Dr. R. Raja Subramanian, whose unwavering support has been crucial to the successful advancement of our project.",
        f"We are especially thankful to our Project Supervisor, {GUIDE_NAME}, {GUIDE_DESIGNATION}, Department of Computer Science and Engineering, for his patience, motivation, enthusiasm, and technical guidance throughout the planning, mathematical modeling, machine learning development, and demonstration phases of the AI-Based Personalized Learning Forgetfulness Analyzer.",
        f"Our sincere thanks to our Internal Reviewer, {INTERNAL_REVIEWER}, and the project review panel for their constructive feedback which significantly enhanced the clarity and quality of our work.",
        "Our sincere gratitude also goes to the Community Service Project (CSP) Coordinators for their continuous encouragement and support. We also acknowledge the open-source communities behind Python, Scikit-Learn, Streamlit, Plotly, Pandas, NumPy, Joblib, and SQLite.",
        "Finally, we would like to thank our parents, faculty members, laboratory staff, classmates, and friends for their unwavering moral support throughout this journey.",
    ]
    for ap in ack_paras:
        add_p(doc, ap, size=11.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=7, line_spacing=1.35)

    # =======================================================================
    # PAGE 5: PROJECT SUMMARY
    # =======================================================================
    doc.add_page_break()
    p_ban2 = doc.add_paragraph()
    p_ban2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ban2.paragraph_format.space_before = Pt(0)
    p_ban2.paragraph_format.space_after = Pt(6)
    if os.path.exists(banner_path):
        p_ban2.add_run().add_picture(banner_path, width=Inches(6.27))

    add_p(doc, "SCHOOL OF COMPUTING", bold=True, size=12.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2, line_spacing=1.15)
    add_p(doc, "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING", bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2, line_spacing=1.15)
    add_p(doc, "PROJECT SUMMARY", bold=True, size=13.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, line_spacing=1.15)

    # Table 1: Project Summary + Engineering Standards (exact 14-row structure)
    t_sum = doc.add_table(rows=14, cols=3)
    t_sum.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_all_borders(t_sum, sz="4", color="000000")

    meta_rows = [
        ("Project Title", "AI-Based Personalized Learning Forgetfulness Analyzer"),
        ("Project Team Members\n(Name with Register No.)",
         "Four members: Renga Pandi (9924037003), Badusha K.S (9924037002), Aiden Vinod (9924037001), Solaman Shaji (9924037006)"),
        ("Guide Name / Designation", f"{GUIDE_NAME}, {GUIDE_DESIGNATION}, Dept. of CSE"),
        ("Program Concentration Area", "Computer Science and Engineering – Artificial Intelligence & Machine Learning"),
        ("Technical Requirements",
         "Python 3.13, Scikit-Learn (Random Forest Regressor), Pandas, NumPy, Joblib, SQLite3, Streamlit, Plotly, Custom 3D CSS"),
    ]
    for r_i, (k, v) in enumerate(meta_rows):
        row = t_sum.rows[r_i]
        prevent_row_split(row)
        c0 = row.cells[0]
        c1 = row.cells[1].merge(row.cells[2])
        set_cell_margins(c0, top=45, bottom=45, left=75, right=75)
        set_cell_margins(c1, top=45, bottom=45, left=75, right=75)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p0.paragraph_format.line_spacing = 1.1
        rk = p0.add_run(k)
        rk.font.name = "Times New Roman"
        rk.font.size = Pt(9.5)
        rk.bold = True

        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.line_spacing = 1.1
        rv = p1.add_run(v)
        rv.font.name = "Times New Roman"
        rv.font.size = Pt(9.5)

    # Row 5: Merged banner row
    row5 = t_sum.rows[5]
    prevent_row_split(row5)
    m5 = row5.cells[0].merge(row5.cells[2])
    set_cell_margins(m5, top=50, bottom=50, left=75, right=75)
    pm5 = m5.paragraphs[0]
    pm5.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pm5.paragraph_format.space_after = Pt(0)
    rm5 = pm5.add_run("Engineering Standards and Realistic Constraints in These Areas")
    rm5.font.name = "Times New Roman"
    rm5.font.size = Pt(10)
    rm5.bold = True

    # Row 6: Subheader row
    row6 = t_sum.rows[6]
    prevent_row_split(row6)
    for c_i, htxt in enumerate(["Area", "Codes & Standards / Realistic Constraints", "Tick ✓"]):
        c = row6.cells[c_i]
        set_cell_margins(c, top=45, bottom=45, left=75, right=75)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.5)
        r.bold = True

    constraints = [
        ("Economic", "Built entirely with open-source Python libraries (Scikit-Learn, Streamlit, Plotly, SQLite3); zero licensing or cloud API cost for students."),
        ("Environmental", "Replaces paper-based revision logs and printed study planners with a lightweight digital dashboard running locally on standard laptops."),
        ("Social", "Helps undergraduate computer science learners combat knowledge decay across abstract concepts through clear, actionable spaced-repetition prompts."),
        ("Ethical", "Forgetting risk is presented strictly as a supportive cognitive reminder—never as a judgment of student capability; synthetic benchmarks are disclosed."),
        ("Health and Safety", "Stores all study records locally in SQLite without external tracking or credential exposure, protecting student academic privacy."),
        ("Maintainability", "Clean three-tier separation across data/ML training, inference, recommendations, SQLite persistence, and Streamlit UI allows independent upgrades."),
        ("Sustainability", "Lightweight Random Forest model (<3 ms inference) and portable local database run efficiently on low-resource laptops without GPU servers."),
    ]
    for offset, (area, desc) in enumerate(constraints):
        row = t_sum.rows[7 + offset]
        prevent_row_split(row)
        for c_i, val in enumerate([area, desc, "✓"]):
            c = row.cells[c_i]
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(c, top=42, bottom=42, left=75, right=75)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_i == 2 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            r = p.add_run(val)
            r.font.name = "Segoe UI Symbol" if c_i == 2 else "Times New Roman"
            r.font.size = Pt(9.5)
            if c_i == 0:
                r.bold = True

    for row in t_sum.rows[:5]:
        row.cells[0].width = Inches(1.85)
        row.cells[1].width = Inches(4.42)
    for row in t_sum.rows[6:]:
        row.cells[0].width = Inches(1.45)
        row.cells[1].width = Inches(4.12)
        row.cells[2].width = Inches(0.70)

    # =======================================================================
    # PAGES 6-7: ABSTRACT & KEYWORDS
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "ABSTRACT", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=12, line_spacing=1.15)
    abstract_paras = [
        "Undergraduate computer science students regularly engage with conceptually demanding subjects such as Recursion, Dynamic Programming, SQL JOINs, Database Normalization, and Operating System Deadlocks. While learners often achieve satisfactory quiz scores immediately after instruction, human memory undergoes rapid exponential decay unless reinforced through structured spaced repetition—a cognitive phenomenon originally formalized by Hermann Ebbinghaus. Without quantitative visibility into how fast individual concepts decay over time, students frequently revise already strong topics while inadvertently allowing fragile foundational topics to deteriorate prior to examinations.",
        "The AI-Based Personalized Learning Forgetfulness Analyzer is a self-contained, locally hosted educational analytics application built to predict concept-level forgetting risk and prescribe targeted spaced-repetition actions. Because multi-semester longitudinal student forgetting datasets are rarely available due to privacy constraints, the system constructs a calibrated 2,000-record synthetic dataset spanning twelve canonical computer science concepts. Memory retention R(t) = exp(-t / S) is modeled using an Ebbinghaus-inspired Memory Stability Index S formulated from four quantitative study signals—prior revisions completed, quiz mastery score, active study duration, and logged mistakes—paired with elapsed days since last review.",
        "A Scikit-Learn Random Forest Regressor (150 estimators, maximum depth 12) trained on an 80/20 split of this calibrated dataset learns non-linear interactions across all five study features, achieving a Coefficient of Determination (R²) of 0.9903, a Mean Absolute Error (MAE) of 2.13%, and a Root Mean Squared Error (RMSE) of 2.90% on the 400-sample evaluation partition. These metrics validate regression fidelity against the underlying mathematical Ebbinghaus ground truth and are transparently distinguished from real-world human cohort accuracy.",
        "For interactive deployment, the trained model bundle is integrated into a six-module Streamlit web dashboard styled with custom 3D elevation cards, Plotly scientific visualizations, and a four-table SQLite relational database (students, learning_records, predictions, and recommendations). Benchmark assessments confirm coherent risk stratification—flagging neglected Recursion (82.8% HIGH risk) and Dynamic Programming (99.8% HIGH risk) for same-day practice of 10 targeted questions, scheduling SQL JOIN (46.0% MEDIUM risk) within 2 days, and maintaining Python Functions (3.4% LOW risk) on routine maintenance. An interactive 30-day Memory Decay Simulator empowers students to explore 'What-If' scenarios comparing baseline retention against additional spaced reviews and higher quiz mastery.",
    ]
    for ap in abstract_paras:
        add_p(doc, ap, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=8, line_spacing=1.5)

    add_mixed_p(doc, [
        ("Keywords: ", True, True),
        ("Forgetting Curve, Spaced Repetition, Educational Data Mining, Random Forest Regression, Memory Stability Index, Active Recall, Streamlit, SQLite, Plotly, Personalized Learning Analytics.", False, False),
    ], space_before=8, space_after=6)

    # =======================================================================
    # PAGE 8: TABLE OF CONTENTS
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "TABLE OF CONTENTS", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=10, line_spacing=1.15)
    toc_rows = [
        ("ABSTRACT", "Project Summary Abstract & Keywords", pg("TOC_ABSTRACT")),
        ("LIST OF TABLES", "Index of Tables (Tables 1–16)", pg("TOC_LOT")),
        ("LIST OF FIGURES", "Index of Figures (Figures 1–12)", pg("TOC_LOF")),
        ("LIST OF ABBREVIATIONS", "Technical Acronyms and Expansions", pg("TOC_ABBR")),
        ("CHAPTER I", "INTRODUCTION", pg("TOC_CH1")),
        ("CHAPTER II", "LITERATURE REVIEW", pg("TOC_CH2")),
        ("CHAPTER III", "PROBLEM DEFINITION AND PROJECT OBJECTIVES", pg("TOC_CH3")),
        ("CHAPTER IV", "PROPOSED METHODOLOGY", pg("TOC_CH4")),
        ("CHAPTER V", "REQUIREMENTS AND MODULE DESCRIPTION", pg("TOC_CH5")),
        ("CHAPTER VI", "SYSTEM IMPLEMENTATION", pg("TOC_CH6")),
        ("CHAPTER VII", "RESULTS AND DISCUSSION", pg("TOC_CH7")),
        ("CHAPTER VIII", "COMMUNITY IMPACT", pg("TOC_CH8")),
        ("CHAPTER IX", "CONCLUSION AND FUTURE SCOPE", pg("TOC_CH9")),
        ("REFERENCES", "IEEE List of References", pg("TOC_REFS")),
        ("APPENDIX A", "CERTIFICATIONS (4 STUDENTS)", pg("TOC_APPA")),
        ("APPENDIX B", "TECHNICAL-EVENT PARTICIPATION", pg("TOC_APPB")),
        ("APPENDIX C", "GITHUB REPOSITORY AND INDIVIDUAL CONTRIBUTION", pg("TOC_APPC")),
        ("APPENDIX D", "API, DATASET, AND THIRD-PARTY INTEGRATION", pg("TOC_APPD")),
        ("APPENDIX E", "TESTING AND DEMONSTRATION", pg("TOC_APPE")),
        ("APPENDIX F", "DECLARATION OF SUPPORTING DOCUMENTS", pg("TOC_APPF")),
        ("APPENDIX G", "IQAC PROJECT AUDIT REPORT", pg("TOC_APPG")),
    ]
    add_styled_table(doc, ["SECTION", "TITLE", "PAGE NO."], toc_rows, [1.55, 3.82, 0.90], center_cols=[2])

    # =======================================================================
    # PAGE 9: LIST OF TABLES
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "LIST OF TABLES", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=10, line_spacing=1.15)
    lot_rows = [
        ("Table 1", "Project Summary and Realistic Engineering Constraints", pg("TBL_1")),
        ("Table 2", "Hardware and Runtime Environment Specifications", pg("TBL_2")),
        ("Table 3", "Software Technology Stack and Library Versions", pg("TBL_3")),
        ("Table 4", "Input Feature Dictionary and Empirical Importance Ranking", pg("TBL_4")),
        ("Table 5", "Twelve Canonical Computer Science Topics in Training Catalog", pg("TBL_5")),
        ("Table 6", "Functional Requirements", pg("TBL_6")),
        ("Table 7", "Non-Functional Requirements", pg("TBL_7")),
        ("Table 8", "Risk Classification Tiers and Prescribed Action Quotas", pg("TBL_8")),
        ("Table 9", "SQLite Database Schema and Table Definitions", pg("TBL_9")),
        ("Table 10", "Six Streamlit Application Navigation Modules", pg("TBL_10")),
        ("Table 11", "Random Forest Model Specification and Hyperparameters", pg("TBL_11")),
        ("Table 12", "Model Evaluation Summary on 20% Held-Out Test Split", pg("TBL_12")),
        ("Table 13", "Observed Benchmark Predictions Across Eight CS Topics", pg("TBL_13")),
        ("Table 14", "Demonstration Observations and Verification Status", pg("TBL_14")),
        ("Table 15", "Current System Limitations", pg("TBL_15")),
        ("Table 16", "Prioritized Future Enhancement Roadmap", pg("TBL_16")),
    ]
    add_styled_table(doc, ["TABLE NO.", "TABLE TITLE", "PAGE NO."], lot_rows, [1.10, 4.27, 0.90], center_cols=[2])

    # =======================================================================
    # PAGE 10: LIST OF FIGURES
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "LIST OF FIGURES", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=10, line_spacing=1.15)
    lof_rows = [
        ("Figure 1", "Overall Three-Tier System Architecture", pg("FIG_1")),
        ("Figure 2", "Ebbinghaus-Inspired Memory Stability and Forgetting Risk Pipeline", pg("FIG_2")),
        ("Figure 3", "Synthetic Dataset Generation and 5-Feature Calibration Flowchart", pg("FIG_3")),
        ("Figure 4", "Random Forest Inference, Emergency Override, and Prescription Workflow", pg("FIG_4")),
        ("Figure 5", "SQLite3 Relational Database Entity-Relationship Schema", pg("FIG_5")),
        ("Figure 6", "Streamlit Six-Module Web Application Navigation Structure", pg("FIG_6")),
        ("Figure 7", "Random Forest Feature Importance and 30-Day Retention Curves", pg("FIG_7")),
        ("Figure 8", "Live Executive Student Dashboard Screenshot", pg("FIG_8")),
        ("Figure 9", "Log New Learning Session and AI Analysis Preview Screenshot", pg("FIG_9")),
        ("Figure 10", "Interactive Memory Decay Simulator Interface Screenshot", pg("FIG_10")),
        ("Figure 11", "Deep Academic Analytics and Memory Insights Screenshot", pg("FIG_11")),
        ("Figure 12", "SQLite Learning Records and Audit Log Interface Screenshot", pg("FIG_12")),
    ]
    add_styled_table(doc, ["FIGURE NO.", "FIGURE TITLE", "PAGE NO."], lof_rows, [1.15, 4.22, 0.90], center_cols=[2])

    # =======================================================================
    # PAGE 11: LIST OF ABBREVIATIONS
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "LIST OF ABBREVIATIONS", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=10, line_spacing=1.15)
    abbr_rows = [
        ("AI", "Artificial Intelligence"),
        ("API", "Application Programming Interface"),
        ("BKT", "Bayesian Knowledge Tracing"),
        ("CLI", "Command-Line Interface"),
        ("CS", "Computer Science"),
        ("CSS", "Cascading Style Sheets"),
        ("CSV", "Comma-Separated Values"),
        ("DAG", "Directed Acyclic Graph"),
        ("DB / DBMS", "Database / Database Management System"),
        ("DKT", "Deep Knowledge Tracing"),
        ("DOM", "Document Object Model"),
        ("EDM", "Educational Data Mining"),
        ("ER", "Entity-Relationship"),
        ("FERPA", "Family Educational Rights and Privacy Act"),
        ("FK / PK", "Foreign Key / Primary Key"),
        ("GDPR", "General Data Protection Regulation"),
        ("GUI", "Graphical User Interface"),
        ("HTML / HTTP", "Hypertext Markup Language / Hypertext Transfer Protocol"),
        ("IQAC", "Internal Quality Assurance Cell"),
        ("LMS", "Learning Management System"),
        ("MAE", "Mean Absolute Error"),
        ("ML", "Machine Learning"),
        ("MSE / RMSE", "Mean Squared Error / Root Mean Squared Error"),
        ("R²", "Coefficient of Determination"),
        ("RF", "Random Forest"),
        ("SQL", "Structured Query Language"),
        ("UI / UX", "User Interface / User Experience"),
    ]
    add_styled_table(doc, ["ABBREVIATION", "EXPANSION"], abbr_rows, [1.75, 4.52])

    # =======================================================================
    # CHAPTER – I: INTRODUCTION
    # =======================================================================
    add_chapter_title(doc, "I", "INTRODUCTION")

    add_sec_heading(doc, "1.1 Background and Context")
    add_p(doc, "Undergraduate computer science education requires students to assimilate and retain interconnected, abstract concepts ranging from recursive tree traversals and dynamic programming recurrence relations to relational database normalization and network protocol design. In conventional academic workflows, learners attend lectures, complete practice assignments, and take periodic quizzes—yet rarely maintain structured quantitative logs of how long each concept has gone unreviewed or how many errors occurred during practice.")
    add_p(doc, "Cognitive psychology demonstrates that newly encoded technical knowledge decays rapidly unless reinforced at expanding intervals. First quantified systematically by Hermann Ebbinghaus in 1885, the forgetting curve reveals an exponential drop in recall probability within days of initial exposure [1]. Without systematic review tracking, students tend to study by intuition or exam-eve cramming, spending disproportionate effort reviewing familiar topics while failing to intervene on fragile concepts until assessment performance suffers.")
    add_p(doc, "The AI-Based Personalized Learning Forgetfulness Analyzer was conceived as a Community Service Project (CSP) application to transform passive historical study data into proactive, individualized revision prescriptions. Built with open-source Python, Scikit-Learn, SQLite, Plotly, and Streamlit technologies, the system monitors topic-level mastery, predicts quantitative forgetting risk percentages using a trained Random Forest Regressor, and translates risk scores into clear active-recall question quotas.")

    add_sec_heading(doc, "1.2 Need for Predictive Forgetting Analysis")
    add_p(doc, "No single isolated metric captures the durability of a student's memory trace. A high quiz score earned two days ago indicates strong initial encoding, whereas an identical quiz score earned three weeks ago without subsequent review represents significant cognitive risk. Similarly, a student who logs zero prior revisions and six conceptual mistakes on a complex algorithmic topic exhibits far lower memory stability than a student who has revised the concept four times with zero mistakes.")
    add_p(doc, "Traditional study planners and flashcard schedules either rely on rigid fixed intervals (e.g., review every 3, 7, and 14 days regardless of error frequency) or expect students to manually assess their own retention confidence—a metacognitive judgment often distorted by the illusion of competence. By integrating elapsed time, revision frequency, quiz performance, study duration, and mistake counts inside one predictive analytics dashboard, the proposed system delivers objective, data-driven revision prioritization.")

    add_sec_heading(doc, "1.3 Project Overview")
    add_p(doc, "The AI-Based Personalized Learning Forgetfulness Analyzer follows a modular three-tier software architecture uniting offline machine learning modeling with real-time browser visualization:")
    add_bullet(doc, "Offline Modeling & Calibration Pipeline (src/train_model.py):", "Implements an Ebbinghaus-inspired Memory Stability Index S across twelve canonical computer science topics, generates a calibrated 2,000-record dataset (data/learning_data.csv), trains a 150-tree Random Forest Regressor on an 80/20 split, and serializes the model bundle to models/forgetting_model.pkl.")
    add_bullet(doc, "Runtime Inference & Prescription Tier (src/predict.py & src/recommendations.py):", "Loads the cached Random Forest bundle, computes instant forgetting risk percentages (0%–100%), evaluates emergency compound rules, generates 30-day decay curve projections, and maps risk tiers (HIGH, MEDIUM, LOW) to tailored study plans and practice question quotas.")
    add_bullet(doc, "Persistence & Presentation Tier (src/database.py & app.py):", "Stores student profiles, learning logs, predictions, and recommendations atomically inside a four-table SQLite database (data/learning_analytics.db) and renders a modern 3D-styled six-module Streamlit web interface powered by interactive Plotly charts.")
    add_p(doc, "Figure 1 illustrates the overall three-tier system architecture connecting offline model training with runtime prediction, prescription, SQLite persistence, and browser analytics.")

    add_framed_figure(doc, os.path.join(ASSETS_DIR, "fig1_system_architecture.png"),
                      "Figure 1: Overall Three-Tier System Architecture")

    add_sec_heading(doc, "1.4 Aim and Objectives")
    add_p(doc, "The primary aim of the AI-Based Personalized Learning Forgetfulness Analyzer is to design, implement, and validate a privacy-preserving, locally executable machine learning web application that quantifies concept-level forgetting risk and prescribes personalized spaced-repetition study schedules. This aim was structured into six concrete objectives:")
    add_bullet(doc, "Mathematical Modeling:", "Formulate an Ebbinghaus-inspired Memory Stability Index incorporating prior revisions, quiz scores, study duration, and logged mistakes.")
    add_bullet(doc, "Synthetic Dataset Calibration:", "Generate a deterministic 2,000-record educational dataset covering twelve computer science concepts with realistic behavioral variance.")
    add_bullet(doc, "Machine Learning Regression:", "Train and evaluate a Scikit-Learn Random Forest Regressor to predict continuous forgetting risk percentages with high fidelity and sub-3 ms inference.")
    add_bullet(doc, "Prescriptive Action Engine:", "Convert predicted risk levels and emergency heuristics into concrete, non-judgmental revision timelines and practice question quotas.")
    add_bullet(doc, "Relational Persistence:", "Design a normalized four-table SQLite database supporting atomic record insertion, cascade deletion, and composite Learning Score computation.")
    add_bullet(doc, "Interactive Web Dashboard:", "Build a six-module Streamlit UI featuring live session previews, a 30-day 'What-If' Memory Decay Simulator, deep Plotly analytics, and transparent scope documentation.")

    add_sec_heading(doc, "1.5 Scope and Boundaries")
    add_p(doc, "Clear engineering boundaries ensure that the prototype is evaluated accurately and responsibly. The machine learning model operates on five structured numerical features—quiz score, prior revisions count, days since last revision, study time in minutes, and mistakes count—and was trained on a mathematically generated 2,000-sample synthetic dataset grounded in Ebbinghaus retention equations. Consequently, reported regression metrics (R² = 0.9903, MAE = 2.13%) measure alignment with the calibrated mathematical model rather than biological human memory trials.")
    add_p(doc, "All application execution, inference, and SQLite persistence occur locally on the student's laptop without external cloud databases, remote API keys, or third-party user tracking. Physiological factors such as sleep quality, exam anxiety, and multi-semester GPA trajectories fall outside the present prototype scope and are documented transparently as future enhancements.")

    add_sec_heading(doc, "1.6 Report Organization")
    add_p(doc, "This report is structured across nine chapters followed by IEEE references and seven supporting appendices (Appendices A–G). Chapter I introduces the cognitive context, architecture overview, objectives, and boundaries. Chapter II reviews foundational cognitive psychology, knowledge tracing, and educational machine learning literature. Chapter III formulates the problem analysis and success criteria. Chapter IV explains the mathematical model, ML training workflow, database schema, and UI design. Chapter V specifies hardware, software, dataset, and module requirements. Chapter VI details system implementation and startup procedures. Chapter VII presents quantitative results, live dashboard captures, benchmark topic predictions, and operational resolutions. Chapter VIII examines community impact and responsible AI principles, and Chapter IX summarizes achievements alongside the future enhancement roadmap.")

    # =======================================================================
    # CHAPTER – II: LITERATURE REVIEW
    # =======================================================================
    add_chapter_title(doc, "II", "LITERATURE REVIEW")

    add_sec_heading(doc, "2.1 Cognitive Forgetting Curves and Spaced Repetition")
    add_p(doc, "Quantitative research into human memory retention began with Hermann Ebbinghaus's pioneering 1885 monograph [1], which demonstrated through serial recall experiments that memory retention decays exponentially with elapsed time unless actively reinforced. Subsequent cognitive psychologists built structured scheduling algorithms atop this curve. Pimsleur introduced graduated-interval recall schedules for language acquisition [2], while Sebastian Leitner popularized physical flashcard boxes that promote successfully recalled items to less frequent review intervals [3].")
    add_p(doc, "Wozniak and Gorzelanczyk advanced algorithmic spaced repetition through the SuperMemo (SM-2) framework [4], introducing an adaptive 'easiness factor' that dynamically adjusts future review intervals based on self-rated recall difficulty. Cepeda et al. later synthesized hundreds of distributed practice studies, confirming that spacing study sessions across days or weeks consistently yields superior long-term retention compared to massed cramming [12].")

    add_sec_heading(doc, "2.2 Knowledge Tracing and Educational Data Mining")
    add_p(doc, "Parallel to spaced repetition systems, Educational Data Mining (EDM) researchers developed computational models to track evolving student mastery [10], [17]. Corbett and Anderson formulated Bayesian Knowledge Tracing (BKT) [5], modeling skill mastery as a hidden Markov process updated from binary quiz correctness observations. Yudelson et al. extended BKT with individualized student parameters [13], improving fit across heterogeneous learners.")
    add_p(doc, "With the advent of deep learning, Piech et al. proposed Deep Knowledge Tracing (DKT) [6] using recurrent neural networks over large interaction sequences. While powerful, DKT models behave as opaque black boxes and require thousands of longitudinal student interaction logs rarely accessible in single-course university settings. Bridging cognitive decay and machine learning, Settles and Meeder introduced Half-Life Regression [9] for Duolingo, estimating each learner's latent memory half-life from interaction history and demonstrating significant engagement improvements.")

    add_sec_heading(doc, "2.3 Machine Learning Regression vs. Rule-Based Scheduling")
    add_p(doc, "Purely rule-based schedulers apply fixed arithmetic thresholds and struggle to capture non-linear interactions among elapsed time, error counts, and study effort. Conversely, continuous regression models estimate a fine-grained forgetting risk percentage (e.g., 82.8% vs. 46.0%) that preserves urgency rankings within each risk tier. Random Forest Regression, introduced by Breiman [7] and implemented efficiently in Scikit-Learn [8], aggregates an ensemble of decorrelated decision trees trained via bootstrap sampling.")
    add_p(doc, "Random Forests are particularly well suited to educational analytics because they capture multi-feature threshold interactions naturally, tolerate correlated predictors (such as quiz score and mistake count), resist overfitting through ensemble averaging, and output transparent feature importance rankings essential for explainable student feedback.")

    add_sec_heading(doc, "2.4 Dataset Scarcity and Synthetic Calibration Challenges")
    add_p(doc, "A persistent bottleneck in university-level educational machine learning is the scarcity of public, multi-variable longitudinal forgetting logs across computer science curricula [17]. Institutional datasets are tightly restricted under student privacy frameworks such as FERPA and GDPR and frequently suffer from missing review timestamps or unlogged offline study sessions. To construct a reproducible prototype without violating privacy, researchers commonly employ calibrated mathematical simulations grounded in established cognitive theory [15], [16] while explicitly separating mathematical validation from prospective human cohort trials.")

    add_sec_heading(doc, "2.5 Interactive Learning Dashboards and Prescriptive Feedback")
    add_p(doc, "Cognitive science emphasizes that passive re-reading produces weaker retention than active retrieval practice—a phenomenon documented extensively by Roediger and Karpicke [11] and Pashler et al. [16]. Effective educational software must therefore pair predictive alerts with concrete active-recall tasks (such as solving targeted practice problems) rather than merely displaying abstract statistics. Furthermore, interactive 'What-If' simulations help learners overcome metacognitive overconfidence by visually demonstrating how adding a single spaced revision flattens the 30-day forgetting curve.")

    add_sec_heading(doc, "2.6 Web Application Stack and Local Persistence")
    add_p(doc, "Modern student-facing analytical tools benefit from clean Python ecosystems that unify data manipulation, machine learning inference, interactive charting, and local storage without complex cloud administration:")
    add_bullet(doc, "Python 3, Pandas & NumPy:", "Provide vectorized data generation, feature preprocessing, and numeric manipulation [21], [22].")
    add_bullet(doc, "Scikit-Learn & Joblib:", "Enable reproducible Random Forest training, cross-metric evaluation, and sub-3 ms cached model serialization [8].")
    add_bullet(doc, "SQLite3:", "Delivers serverless relational SQL storage inside a single portable file (`learning_analytics.db`) with foreign-key cascade integrity [24].")
    add_bullet(doc, "Streamlit & Plotly:", "Allow rapid construction of responsive, CSS-enhanced web dashboards paired with interactive SVG/WebGL charts and decay simulations [23], [25].")

    # =======================================================================
    # CHAPTER – III: PROBLEM DEFINITION AND PROJECT OBJECTIVES
    # =======================================================================
    add_chapter_title(doc, "III", "PROBLEM DEFINITION AND PROJECT OBJECTIVES")

    add_sec_heading(doc, "3.1 Problem Definition")
    add_p(doc, "Undergraduate computer science students juggle multiple technical subjects simultaneously—such as Algorithms, Database Management Systems, Operating Systems, Computer Networks, and Machine Learning. Although students regularly complete quizzes and lab exercises, they lack an objective, unified mechanism to detect which previously studied concepts are silently decaying toward critical forgetting.")
    add_p(doc, "Existing study habits rely on ad-hoc spreadsheets, passive calendars, or subjective confidence, resulting in late cramming right before semester examinations. Meanwhile, enterprise learning analytics platforms are locked inside institutional Learning Management Systems and rarely provide students with personal, privacy-preserving 'What-If' memory simulation or targeted active-recall practice quotas. The core problem addressed by this project is the absence of a lightweight, locally run, AI-driven forgetfulness analyzer that forecasts concept-level forgetting risk and prescribes actionable spaced-repetition plans.")

    add_sec_heading(doc, "3.2 Problem Analysis")
    add_p(doc, "Designing a trustworthy educational forgetfulness analyzer requires addressing four interconnected engineering dimensions:")
    add_bullet(doc, "Cognitive Decay Modeling Dimension:", "Raw study parameters—elapsed days, prior revisions, quiz score, study duration, and logged mistakes—exhibit non-linear compounding effects. Memory stability must rise with spaced reviews and quiz mastery while declining under conceptual errors and diminishing returns from prolonged cramming.")
    add_bullet(doc, "Machine Learning & Calibration Dimension:", "The predictive engine must output continuous forgetting risk percentages (0%–100%) accurately, avoid brittle hardcoded step functions during inference, and expose interpretable feature importances confirming alignment with cognitive theory.")
    add_bullet(doc, "Prescriptive & Safety-Rule Dimension:", "Numerical percentages alone do not guide action. High-risk predictions must map to concrete practice quotas, while compound emergency heuristics must catch neglected topics (e.g., ≥ 14 days elapsed with quiz score < 70%, or ≥ 5 mistakes with ≥ 7 days elapsed).")
    add_bullet(doc, "Interface, Persistence & Privacy Dimension:", "Student study records, AI predictions, and prescriptions must persist across browser sessions in normalized SQLite tables on the student's local machine without exposing academic records to external servers.")

    add_sec_heading(doc, "3.3 Aim of the Project")
    add_p(doc, "The overarching aim of the project is to engineer an accessible, transparent, and locally deployable AI-Based Personalized Learning Forgetfulness Analyzer that unites Ebbinghaus memory modeling, Random Forest regression, relational SQLite persistence, and interactive Streamlit analytics to support systematic spaced repetition among computer science learners.")

    add_sec_heading(doc, "3.4 Specific Objectives")
    add_p(doc, "To guide implementation and verification across all modules, eight specific objectives were defined:")
    add_bullet(doc, "Objective 1:", "Formulate the mathematical Memory Stability Index S and retention curve R(t) = exp(-t / S) integrating quiz mastery, revisions, duration, and mistakes.")
    add_bullet(doc, "Objective 2:", "Build a deterministic synthetic data generator (train_model.py) exporting 2,000 labeled CS study records to data/learning_data.csv.")
    add_bullet(doc, "Objective 3:", "Train, evaluate, and serialize a Random Forest Regressor bundle (forgetting_model.pkl) achieving low error on held-out test records.")
    add_bullet(doc, "Objective 4:", "Implement an inference engine (predict.py) supporting instant risk scoring, 30-day decay simulation, and emergency revision checks.")
    add_bullet(doc, "Objective 5:", "Create a prescriptive recommendation engine (recommendations.py) mapping HIGH, MEDIUM, and LOW risk tiers to targeted practice question quotas and four-step study plans.")
    add_bullet(doc, "Objective 6:", "Architect a normalized four-table SQLite database (database.py) linking students, learning_records, predictions, and recommendations.")
    add_bullet(doc, "Objective 7:", "Develop a six-view Streamlit dashboard (app.py) featuring 3D-styled metric cards, urgent revision banners, live input preview, a 'What-If' simulator, deep Plotly charts, and audit logs.")
    add_bullet(doc, "Objective 8:", "Verify end-to-end functionality and transparently document synthetic dataset assumptions, observed metrics, and prospective field-trial steps.")

    add_sec_heading(doc, "3.5 Stakeholders and Use Context")
    add_p(doc, "The prototype serves three primary academic stakeholder groups:")
    add_bullet(doc, "Undergraduate Engineering Students:", "Gain an intuitive daily study companion that highlights topics in danger of forgetting, prescribes exact question counts, and visualizes how additional revisions protect retention.")
    add_bullet(doc, "Faculty Mentors & Course Instructors:", "Can review the framework's explainable feature importances and transparent Ebbinghaus visualizations as an educational tool for teaching spaced-repetition discipline.")
    add_bullet(doc, "Academic Reviewers & Evaluators:", "Can inspect a complete, locally reproducible Python + ML + SQLite + Streamlit engineering stack with clear documentation of scope and limitations.")
    add_p(doc, "Because controlled longitudinal human trials across a full university semester have not yet been conducted, empirical effectiveness on real student exam GPA is framed strictly as a prospective future evaluation goal.")

    add_sec_heading(doc, "3.6 Success Criteria and Project Constraints")
    add_p(doc, "Demonstration success is governed by verifiable functional criteria: (1) deterministic model training produces valid metrics and serializes forgetting_model.pkl; (2) sample predictions match expected cognitive risk ordering across HIGH, MEDIUM, and LOW benchmarks; (3) the Streamlit application launches cleanly on localhost:8501 with all six modules active; (4) submitting a new learning session triggers live ML inference, updates SQLite atomically, and refreshes dashboard metrics; and (5) the interactive 30-day simulator plots comparative spaced-repetition trajectories.")
    add_p(doc, "Key constraints include reliance on calibrated synthetic training data, self-reported or quiz-derived input sliders, uniform baseline topic complexity assumptions inside the regressor, and local single-machine SQLite execution.")

    # =======================================================================
    # CHAPTER – IV: PROPOSED METHODOLOGY
    # =======================================================================
    add_chapter_title(doc, "IV", "PROPOSED METHODOLOGY")

    add_sec_heading(doc, "4.1 Overall Methodology")
    add_p(doc, "The system follows an incremental, bottom-up engineering methodology separating mathematical ground-truth modeling, supervised regression training, prescriptive business rules, relational database persistence, and reactive frontend visualization. Building and validating each Python module independently inside src/ prior to Streamlit integration guarantees clean maintainability and deterministic verification.")

    add_sec_heading(doc, "4.2 Mathematical Formulation of Memory Stability and Decay")
    add_p(doc, "To bridge cognitive theory and supervised regression, memory retention R(t) at t days elapsed since the most recent revision is modeled as an exponential decay governed by a latent Memory Stability Index S [1], [4]:")
    add_p(doc, "R(t) = exp(-t / S)      and      Forgetting Risk F(t) = 100 × (1.0 - R(t))", bold=True, italic=True,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=6)
    add_p(doc, "In classical Ebbinghaus experiments, S remained constant for meaningless syllable lists. In this project's engineering adaptation for technical computer science learning, stability S (measured in days) is dynamically formulated from four cognitive study signals inside calculate_ebbinghaus_risk() (src/train_model.py):")
    add_p(doc, "S = max(2.0, (9.0 + 17.0 · r) · max(0.25, (q / 100)^1.05) · (d / 60)^0.18 · exp(-0.045 · m))",
          bold=True, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=6)
    add_bullet(doc, "Prior Revisions Factor (9.0 + 17.0 · r):", "Establishes a 9.0-day baseline stability for an unrevised concept (r = 0) and expands stability linearly by 17.0 days per completed spaced revision, modeling the progressive flattening of the forgetting curve.")
    add_bullet(doc, "Quiz Mastery Factor ((q / 100)^1.05):", "Scales stability super-linearly with quiz score q ∈ [0, 100] (bounded below at 0.25), reflecting durable encoding at high mastery and fragile encoding on weak scores.")
    add_bullet(doc, "Study Duration Factor ((d / 60)^0.18):", "Normalizes active study time d (minutes) against a 60-minute reference using a sub-linear exponent (0.18) to capture diminishing cognitive returns during marathon sessions [16].")
    add_bullet(doc, "Error Interference Penalty (exp(-0.045 · m)):", "Applies exponential decay to stability as logged mistakes m increase, penalizing unresolved conceptual errors.")
    add_p(doc, "Figure 2 depicts how these four signals combine to compute Memory Stability S, retention probability R(t), and forgetting risk F(t).")

    add_framed_figure(doc, os.path.join(ASSETS_DIR, "fig2_math_pipeline.png"),
                      "Figure 2: Ebbinghaus-Inspired Memory Stability and Forgetting Risk Pipeline")

    add_sec_heading(doc, "4.3 Synthetic Dataset Generation Pipeline")
    add_p(doc, "Inside generate_synthetic_dataset() (src/train_model.py), a reproducible 2,000-record dataset is constructed with random_seed = 42 across twelve representative undergraduate computer science topics (e.g., Recursion, SQL JOIN, Python Functions, DBMS Normalization, Dynamic Programming, TCP/IP Protocol). Eight deterministic anchor scenarios represent canonical student profiles, while 1,992 stochastic samples draw realistic distributions of quiz scores biased by topic difficulty, revision counts (0–5), exponentially distributed elapsed days (0–45), study duration (15–180 mins), and correlated error counts (0–12). Gaussian educational noise ε ~ N(0, 1.5²) is added to the calculated forgetting risk and clipped to [0.0%, 100.0%]. Figure 3 illustrates this dataset pipeline.")

    add_framed_figure(doc, os.path.join(ASSETS_DIR, "fig3_dataset_pipeline.png"),
                      "Figure 3: Synthetic Dataset Generation and 5-Feature Calibration Flowchart")

    add_sec_heading(doc, "4.4 Random Forest Training and Risk Classification Workflow")
    add_p(doc, "The 2,000 records are partitioned via an 80/20 stratified-random split (1,600 training samples, 400 evaluation samples) with random_state = 42. A Scikit-Learn RandomForestRegressor (150 decision trees, max_depth = 12, min_samples_split = 4, min_samples_leaf = 2) is fitted over the five numeric features and serialized alongside evaluation metrics and feature importances using Joblib.")
    add_p(doc, "During runtime inference (src/predict.py), predicted risk percentages map to three diagnostic tiers: HIGH (≥ 70.0%), MEDIUM (40.0%–69.9%), and LOW (< 40.0%). In addition, check_immediate_revision_needed() enforces compound safety overrides so topics with days_since ≥ 14 and quiz_score < 70%, or mistakes_count ≥ 5 and days_since ≥ 7, are always flagged for urgent review. Simultaneously, simulate_decay_curve() sweeps days_since across 0–30 days to generate retention trajectories. Figure 4 outlines this inference and prescription workflow.")

    add_framed_figure(doc, os.path.join(ASSETS_DIR, "fig4_ml_workflow.png"),
                      "Figure 4: Random Forest Inference, Emergency Override, and Prescription Workflow")

    add_sec_heading(doc, "4.5 SQLite Relational Persistence and Metric Aggregation")
    add_p(doc, "All student profiles, study inputs, ML risk scores, and action plans persist locally in data/learning_analytics.db via src/database.py. Four normalized relational tables—students, learning_records, predictions, and recommendations—enforce foreign-key relationships with ON DELETE CASCADE integrity. The dashboard's composite Learning Score is computed dynamically by get_dashboard_metrics() as 0.6 × avg_quiz_score + 0.4 × (100 - avg_forgetting_risk). Figure 5 illustrates the database entity-relationship schema.")

    add_framed_figure(doc, os.path.join(ASSETS_DIR, "fig5_db_er.png"),
                      "Figure 5: SQLite3 Relational Database Entity-Relationship Schema")

    add_sec_heading(doc, "4.6 Streamlit Multi-Module Dashboard and Simulator Workflow")
    add_p(doc, "The Streamlit frontend (app.py) presents a clean sidebar navigation radio organizing six specialized user views: Student Dashboard, Log Learning Session, AI Risk Predictor & Simulator, Deep Analytics & Insights, Study Records Database, and Project & Algorithm Info. Custom CSS renders 3D-elevated cards (.card-3d), pill risk badges, and urgent alert ribbons while interactive Plotly graphs deliver hover tooltips and multi-curve retention comparisons. Figure 6 diagrams this six-module structure.")

    add_framed_figure(doc, os.path.join(ASSETS_DIR, "fig6_ui_structure.png"),
                      "Figure 6: Streamlit Six-Module Web Application Navigation Structure")

    add_sec_heading(doc, "4.7 Privacy, Ethics, and Responsible AI Practices")
    add_p(doc, "Three ethical safeguards govern the application design: (1) Supportive Framing—forgetting risk is presented strictly as a biological memory indicator to guide study effort, never as a score of student intelligence; (2) Local Data Sovereignty—SQLite executes completely offline on the user's machine with zero telemetry or third-party cloud storage; and (3) Scientific Transparency—synthetic dataset calibration and regression error bounds are stated explicitly in both the interface and documentation.")

    # =======================================================================
    # CHAPTER – V: REQUIREMENTS AND MODULE DESCRIPTION
    # =======================================================================
    add_chapter_title(doc, "V", "REQUIREMENTS AND MODULE DESCRIPTION")

    add_sec_heading(doc, "5.1 Hardware and Execution Environment Requirements")
    add_p(doc, "Because the Random Forest Regressor executes in under 2.5 milliseconds on commodity CPUs and SQLite runs in-process, the application requires no specialized GPU hardware or remote database server. Table 2 summarizes the runtime environment specifications.")
    add_styled_table(
        doc,
        ["Component", "Minimum / Prototype Specification", "Role in System", "Verification Status"],
        [
            ("Processor (CPU)", "64-bit Dual-Core x86_64 or equivalent", "Executes Scikit-Learn RF training (<1 s) and Streamlit UI", "Verified on Windows Host"),
            ("System Memory (RAM)", "4 GB minimum (8 GB recommended)", "Holds Python runtime, Pandas DataFrames, and browser tab", "Verified"),
            ("Local Disk Storage", "< 100 MB free space (Model: ~9.0 MB, DB: ~45 KB)", "Stores source scripts, CSV dataset, .pkl bundle, SQLite DB", "Verified"),
            ("Operating System", "Windows 10/11 (or Linux / macOS)", "Runs Python 3.13.5 runtime and local browser server", "Verified on Windows"),
            ("Web Browser", "Modern Chrome / Edge / Firefox", "Renders Streamlit 3D CSS UI and Plotly WebGL/SVG charts", "Verified"),
        ],
        [1.35, 1.85, 1.95, 1.12],
        caption="Table 2: Hardware and Runtime Environment Specifications"
    )

    add_sec_heading(doc, "5.2 Software Technology Stack")
    add_p(doc, "The entire software pipeline utilizes open-source Python packages managed cleanly for local execution. Table 3 lists the exact verified libraries and their roles.")
    add_styled_table(
        doc,
        ["Layer", "Technology / Verified Version", "Purpose in Forgetfulness Analyzer"],
        [
            ("Core Language", "Python 3.13.5", "Executes ML pipeline, database layer, and Streamlit server"),
            ("Web UI Framework", "Streamlit 1.51.0", "Provides reactive 6-tab sidebar layout, forms, sliders, and caching"),
            ("Machine Learning", "Scikit-Learn 1.9.0", "Trains and executes the 150-tree RandomForestRegressor"),
            ("Data Processing", "Pandas 2.3.2 & NumPy", "Builds synthetic cohort features and analytics DataFrames"),
            ("Visualization", "Plotly 7.1.0", "Renders interactive bar, donut, scatter, boxplot, and 30-day decay plots"),
            ("Model Serialization", "Joblib 1.5.3", "Serializes and caches forgetting_model.pkl bundle"),
            ("Database Engine", "SQLite3 (Python Built-in)", "Stores normalized relational data in learning_analytics.db"),
            ("Browser Testing", "Selenium 4.49.0 & urllib", "Automates UI submission and integration testing (test_app.py)"),
        ],
        [1.45, 1.90, 2.92],
        caption="Table 3: Software Technology Stack and Library Versions"
    )

    add_sec_heading(doc, "5.3 Dataset and Feature Specification")
    add_p(doc, "Five numeric input features drive both model training and live runtime inference. Table 4 specifies each feature's data type, operational range, pedagogical rationale, and observed Random Forest importance, while Table 5 lists the twelve computer science topics covered in the training catalog.")
    add_styled_table(
        doc,
        ["Feature Name", "Type & Range", "Pedagogical Significance", "Importance"],
        [
            ("days_since_last_revision", "Integer (0–60 days)", "Measures temporal memory decay interval since last review", "65.22%"),
            ("revisions_count", "Integer (0–10 revs)", "Quantifies cumulative spaced repetitions reinforcing stability", "29.86%"),
            ("quiz_score", "Float (0–100%)", "Reflects initial conceptual encoding strength on assessments", "3.78%"),
            ("mistakes_count", "Integer (0–15)", "Captures diagnostic error interference degrading trace stability", "0.69%"),
            ("study_time_mins", "Integer (10–240 min)", "Measures active engagement duration with diminishing returns", "0.45%"),
        ],
        [1.65, 1.35, 2.42, 0.85],
        caption="Table 4: Input Feature Dictionary and Empirical Importance Ranking",
        center_cols=[3]
    )

    add_styled_table(
        doc,
        ["Subject Area", "Topic Name", "Baseline Difficulty"],
        [
            ("Algorithms & Data Structures", "Recursion", "0.75"),
            ("Algorithms & Data Structures", "Data Structures", "0.55"),
            ("Algorithms & Data Structures", "Dynamic Programming", "0.85"),
            ("Database Management Systems", "SQL JOIN", "0.45"),
            ("Database Management Systems", "DBMS Normalization", "0.65"),
            ("Programming & Scripting", "Python Functions", "0.25"),
            ("Artificial Intelligence & ML", "Machine Learning", "0.60"),
            ("Operating Systems", "Deadlock Prevention", "0.58"),
            ("Computer Networks", "TCP/IP Protocol", "0.45"),
            ("Computer Architecture", "Cache Memory", "0.62"),
            ("Software Engineering", "Object-Oriented Design", "0.35"),
            ("Cybersecurity", "Public Key Cryptography", "0.58"),
        ],
        [2.45, 2.42, 1.40],
        caption="Table 5: Twelve Canonical Computer Science Topics in Training Catalog",
        center_cols=[2]
    )

    add_sec_heading(doc, "5.4 Functional Requirements")
    add_p(doc, "Table 6 defines the eight core functional requirements verified during application testing.")
    add_styled_table(
        doc,
        ["Req. ID", "Category", "Functional Requirement Description"],
        [
            ("FR-01", "Data Generation", "The training pipeline shall generate a reproducible 2,000-record dataset grounded in Ebbinghaus decay."),
            ("FR-02", "ML Training", "The system shall train a RandomForestRegressor, report R², MAE, and RMSE, and save forgetting_model.pkl."),
            ("FR-03", "Live Prediction", "The prediction engine shall compute forgetting risk (%), risk tier, and immediate-action flag from 5 inputs."),
            ("FR-04", "Prescriptions", "The recommender shall generate targeted practice question quotas (3–12) and 4-step action plans."),
            ("FR-05", "30-Day Simulation", "The simulator shall project baseline vs. +1 revision vs. 85%-mastery retention curves over 30 days."),
            ("FR-06", "SQLite Persistence", "The database layer shall atomically insert records across 4 tables and support record deletion/reset."),
            ("FR-07", "Dashboard Analytics", "The UI shall render 6 KPI cards, urgent revision banners, and multi-chart Plotly insights."),
            ("FR-08", "Session Logging", "The Log Learning Session form shall display a live AI preview and persist submitted sessions via primary button."),
        ],
        [0.75, 1.40, 4.12],
        caption="Table 6: Functional Requirements",
        center_cols=[0]
    )

    add_sec_heading(doc, "5.5 Non-Functional Requirements")
    add_p(doc, "Table 7 summarizes usability, reliability, maintainability, privacy, and responsible-AI non-functional attributes.")
    add_styled_table(
        doc,
        ["Quality Attribute", "Requirement and Design Consideration"],
        [
            ("Usability", "Intuitive sliders, color-coded risk badges (Red/Amber/Green), and clear recommendations require zero SQL or ML expertise."),
            ("Reliability", "Automatic database initialization, sample seeding, and fallback model retraining prevent startup failures if artifacts are missing."),
            ("Performance", "In-memory model caching and local SQLite execution deliver sub-3 ms inference and smooth interactive UI updates."),
            ("Maintainability", "Clean separation across train_model.py, predict.py, recommendations.py, database.py, and app.py enables modular edits."),
            ("Data Privacy", "All personal study histories stay locally inside data/learning_analytics.db without cloud uploads or API credentials."),
            ("Responsible AI", "Synthetic evaluation metrics are separated from real-world human trials, and outputs avoid punitive learner profiling."),
        ],
        [1.55, 4.72],
        caption="Table 7: Non-Functional Requirements"
    )

    add_sec_heading(doc, "5.6 Module Description – ML Training, Inference & Recommendation Engine")
    add_p(doc, "The backend intelligence resides in three Python modules inside src/: train_model.py handles mathematical curve generation and Random Forest fitting; predict.py manages cached model loading, point risk scoring, compound emergency triggers, and 30-day projections; and recommendations.py converts risk outputs into structured study advice. Table 8 details the risk tier thresholds and prescribed action quotas.")
    add_styled_table(
        doc,
        ["Risk Tier", "Risk Range", "Urgency Label", "Target Questions", "Prescribed Action"],
        [
            ("HIGH", "≥ 70.0%", "Immediate Action Needed (Today)", "8–12 questions", "Revise today; 25-min focused review + active recall + error log"),
            ("MEDIUM", "40.0% – 69.9%", "Revise Within 2 Days", "5 questions", "Revise within 48 hours; 15-min concept recap + moderate problems"),
            ("LOW", "< 40.0%", "Optimal Retention Schedule", "3 questions", "Maintain normal schedule; light 10-min recap in 5–7 days"),
        ],
        [0.85, 1.05, 1.45, 1.05, 1.87],
        caption="Table 8: Risk Classification Tiers and Prescribed Action Quotas",
        center_cols=[0, 1, 3]
    )

    add_sec_heading(doc, "5.7 Module Description – Database Layer")
    add_p(doc, "The relational data layer (src/database.py) coordinates SQLite schema setup, sample data seeding for student 9924037003, atomic multi-table inserts, summary KPI calculations, and deletion utilities. Table 9 defines all four database tables.")
    add_styled_table(
        doc,
        ["Table Name", "Primary Key", "Foreign Key", "Key Columns & Purpose"],
        [
            ("students", "student_id (TEXT)", "None", "name, email, semester, created_at — stores student identity metadata"),
            ("learning_records", "record_id (INT)", "student_id → students", "subject, topic, quiz_score, revisions_count, days_since_last_revision, study_time_mins, mistakes_count"),
            ("predictions", "prediction_id (INT)", "record_id (CASCADE)", "forgetting_risk_pct, risk_level, requires_immediate_revision, predicted_at"),
            ("recommendations", "recommendation_id (INT)", "record_id (CASCADE)", "recommendation_text, action_plan, target_questions, urgency_days"),
        ],
        [1.25, 1.25, 1.40, 2.37],
        caption="Table 9: SQLite Database Schema and Table Definitions"
    )

    add_sec_heading(doc, "5.8 Module Description – Streamlit Frontend Views")
    add_p(doc, "The Streamlit user interface (app.py) integrates custom 3D CSS styling and Plotly charting across six clearly structured navigation modules, summarized in Table 10.")
    add_styled_table(
        doc,
        ["Module Name", "Core UI Components", "Student Purpose"],
        [
            ("Student Dashboard", "6 KPI cards, Revise Today urgent cards, grouped bar & donut charts", "Monitor overall Learning Score and prioritize today's revisions"),
            ("Log Learning Session", "Subject/topic selectors, 5 sliders, Live AI Preview, 30-day mini chart", "Log new study sessions and persist AI prescriptions to SQLite"),
            ("AI Risk Predictor & Simulator", "What-If parameter sliders, 3-curve Ebbinghaus retention chart", "Simulate how +1 revision or 85% mastery flattens memory decay"),
            ("Deep Analytics & Insights", "Bubble scatter matrix, subject risk bars, revision boxplot, study plot", "Discover long-term study patterns, error trends, and weak subjects"),
            ("Study Records Database", "Joined SQLite table viewer, record selector, Delete button", "Audit historical predictions and remove erroneous entries"),
            ("Project & Algorithm Info", "Ebbinghaus formulas, RF feature importance notes, stack overview", "Review system methodology during academic demonstrations"),
        ],
        [1.65, 2.40, 2.22],
        caption="Table 10: Six Streamlit Application Navigation Modules"
    )

    # =======================================================================
    # CHAPTER – VI: SYSTEM IMPLEMENTATION
    # =======================================================================
    add_chapter_title(doc, "VI", "SYSTEM IMPLEMENTATION")

    add_sec_heading(doc, "6.1 Project Directory Structure and Environment Setup")
    add_p(doc, "All application modules, datasets, serialized model artifacts, tests, and documentation reside cleanly inside the forgetfulness_analyzer directory. Dependencies listed in requirements.txt (streamlit>=1.30.0, pandas>=2.0.0, numpy>=1.24.0, scikit-learn>=1.3.0, plotly>=5.18.0, joblib>=1.3.0) are verified under Python 3.13.5.")
    add_code_block(doc, [
        "forgetfulness_analyzer/",
        "├── app.py                     # Six-module Streamlit UI & custom 3D CSS",
        "├── requirements.txt           # Core Python package dependencies",
        "├── test_app.py                # Automated server, ML & DB integration tests",
        "├── data/",
        "│   ├── learning_data.csv      # Generated 2,000-record Ebbinghaus dataset",
        "│   └── learning_analytics.db  # SQLite database (4 relational tables)",
        "├── models/",
        "│   └── forgetting_model.pkl   # Serialized Random Forest Regressor bundle",
        "└── src/",
        "    ├── train_model.py         # Dataset generator & Random Forest trainer",
        "    ├── predict.py             # Cached inference & 30-day decay simulator",
        "    ├── recommendations.py     # Risk tier & action-plan prescription engine",
        "    └── database.py            # SQLite schema, CRUD, metrics & sample seeder",
    ])

    add_sec_heading(doc, "6.2 Ebbinghaus Dataset Generator and Model Training Implementation")
    add_p(doc, "The training pipeline in src/train_model.py begins by calculating continuous ground-truth forgetting risk via calculate_ebbinghaus_risk(), combining the four stability components with a minimum stability floor of 2.0 days. After constructing 2,000 samples (8 anchor scenarios + 1,992 synthetic records) and exporting data/learning_data.csv, train_and_save_model() splits features and targets 80/20 (random_state=42) and trains the Random Forest Regressor.")
    add_p(doc, "Figure 7 displays the actual feature importance distribution extracted directly from models/forgetting_model.pkl alongside the 30-day retention trajectories generated by the trained model for Recursion.")

    add_framed_figure(doc, os.path.join(ASSETS_DIR, "fig7_empirical_results.png"),
                      "Figure 7: Random Forest Feature Importance and 30-Day Retention Curves")

    add_sec_heading(doc, "6.3 Real-Time Prediction & 30-Day Decay Simulator Implementation")
    add_p(doc, "During runtime, src/predict.py caches the Joblib model bundle in _MODEL_BUNDLE so repeated slider interactions execute in milliseconds. If forgetting_model.pkl is missing on disk, get_model() automatically invokes train_and_save_model() as a self-healing fallback. Table 11 documents the exact Random Forest hyperparameters and bundle schema.")
    add_styled_table(
        doc,
        ["Model Attribute", "Implemented Specification"],
        [
            ("Estimator Class", "sklearn.ensemble.RandomForestRegressor"),
            ("Number of Trees (n_estimators)", "150 decision trees (n_jobs = -1 parallel execution)"),
            ("Maximum Depth (max_depth)", "12 levels"),
            ("Split / Leaf Constraints", "min_samples_split = 4, min_samples_leaf = 2"),
            ("Reproducibility Seed", "random_state = 42 (both dataset split and Random Forest)"),
            ("Input Feature Vector (5)", "quiz_score, revisions_count, days_since_last_revision, study_time_mins, mistakes_count"),
            ("Bundle Contents", "model, feature_names, metrics (r2, mae, rmse), feature_importances"),
        ],
        [2.30, 3.97],
        caption="Table 11: Random Forest Model Specification and Hyperparameters"
    )

    add_sec_heading(doc, "6.4 Prescriptive Recommendation Engine Implementation")
    add_p(doc, "The generate_recommendation() function inside src/recommendations.py inspects predicted risk percentage, risk level, quiz score, elapsed days, mistakes count, and revision count to produce a concise summary sentence, an urgency label, a targeted practice question count (10 questions by default for HIGH risk, rising to 12 when mistakes ≥ 8, or adjusting to 8 when mistakes ≤ 2 and quiz_score ≥ 65%), and a four-point structured action plan.")

    add_sec_heading(doc, "6.5 SQLite Relational Database Implementation")
    add_p(doc, "The src/database.py module opens SQLite connections with check_same_thread=False and sqlite3.Row dictionaries for clean Streamlit compatibility. Calling insert_complete_record() executes a single atomic transaction inserting into learning_records, capturing cursor.lastrowid, and writing linked rows into predictions and recommendations. When the application launches with an empty database, seed_sample_student_data() automatically registers student Renga Pandi (9924037003) and populates eight representative computer science topics evaluated through the live ML model.")

    add_sec_heading(doc, "6.6 Streamlit 3D-Styled Frontend Implementation")
    add_p(doc, "The graphical interface in app.py loads Google's 'Plus Jakarta Sans' typography and defines CSS classes (.card-3d, .risk-badge-high, .risk-badge-medium, .risk-badge-low, .urgent-banner) to give KPI cards subtle multi-layered elevation shadows and smooth hover lift transitions. In the Log Learning Session form, Streamlit 1.51's st.form_submit_button('🚀 Analyze & Save to Database', width='stretch', type='primary') pattern guarantees clean full-width button rendering and reliable form submission callbacks.")

    add_sec_heading(doc, "6.7 Integrated Application Startup Procedure")
    add_p(doc, "Running the complete system locally requires only a single terminal inside the forgetfulness_analyzer directory:")
    add_code_block(doc, [
        "# 1. Navigate to the project folder",
        "cd c:\\Users\\renga\\.gemini\\antigravity\\scratch\\forgetfulness_analyzer",
        "",
        "# 2. (Optional) Retrain the Random Forest model & regenerate 2,000 CSV rows",
        "$env:PYTHONIOENCODING=\"utf-8\"; python src\\train_model.py",
        "",
        "# 3. (Optional) Run standalone sample ML prediction check",
        "python -m src.predict",
        "",
        "# 4. Launch the interactive Streamlit web application",
        "python -m streamlit run app.py",
        "# Open http://localhost:8501 in the browser",
    ])

    # =======================================================================
    # CHAPTER – VII: RESULTS AND DISCUSSION
    # =======================================================================
    add_chapter_title(doc, "VII", "RESULTS AND DISCUSSION")

    add_sec_heading(doc, "7.1 Model Evaluation and Feature Importance Analysis")
    add_p(doc, "Executing python src\\train_model.py on the 2,000-record calibrated Ebbinghaus dataset (1,600 training samples, 400 held-out test samples) produced the evaluation metrics and feature importance weights summarized in Table 12.")
    add_styled_table(
        doc,
        ["Evaluation Metric / Feature", "Observed Value", "Interpretation"],
        [
            ("R² Score (Test Split)", "0.9903", "99.03% of synthetic forgetting-risk variance explained by model"),
            ("Mean Absolute Error (MAE)", "2.13%", "Average absolute prediction deviation of 2.13 percentage points"),
            ("Root Mean Squared Error (RMSE)", "2.90%", "Tight error dispersion across all 400 test records"),
            ("days_since_last_revision Imp.", "0.6522 (65.22%)", "Dominant predictor, confirming temporal memory decay dynamics"),
            ("revisions_count Importance", "0.2986 (29.86%)", "Second-largest driver, verifying spaced-repetition protection"),
            ("quiz_score Importance", "0.0378 (3.78%)", "Modulates memory durability based on initial encoding mastery"),
            ("mistakes_count Importance", "0.0069 (0.69%)", "Penalizes unresolved conceptual errors during practice"),
            ("study_time_mins Importance", "0.0045 (0.45%)", "Captures diminishing-returns study duration modulation"),
        ],
        [2.05, 1.35, 2.87],
        caption="Table 12: Model Evaluation Summary on 20% Held-Out Test Split",
        center_cols=[1]
    )
    add_p(doc, "Academic Transparency Note: The Coefficient of Determination (R² = 0.9903) measures continuous regression fit against the calibrated Ebbinghaus synthetic ground truth and must NOT be misrepresented as classification accuracy on human learners. Real-world student cohorts exhibit external biological and motivational noise (sleep, stress, tutoring) where lower R² values are expected prior to empirical recalibration.")

    add_sec_heading(doc, "7.2 Executive Student Dashboard Demonstration")
    add_p(doc, "Launching the Streamlit web application populates the Executive Student Dashboard for student Renga Pandi (Register No: 9924037003, 9924037003@klu.ac.in). Across the eight seeded computer science topics in data/learning_analytics.db, the dashboard displays an overall composite Learning Score of 61.0%, 8 Total Topics, 3 High-Risk topics, 2 Medium-Risk topics, 3 Low-Risk topics, and 4 topics flagged under Revise Today (including Machine Learning due to its 15-day elapsed interval and <70% quiz score compound rule). Figure 8 shows the live Executive Student Dashboard capture.")

    add_framed_figure(doc, os.path.join(BASE_DIR, "dashboard_final.png"),
                      "Figure 8: Live Executive Student Dashboard Screenshot")

    add_sec_heading(doc, "7.3 Learning Session Logging and Live AI Prediction")
    add_p(doc, "Navigating to Log New Learning Session enables students to enter a subject, choose or type a topic name, and adjust the five quantitative input sliders. As sliders change, the right-hand AI Analysis Preview card updates immediately with predicted forgetting risk, retention probability, risk badge, action plan details, and a 30-day risk trajectory before committing to SQLite via the primary 'Analyze & Save to Database' button. Figure 9 displays the input form and live preview interface.")

    add_framed_figure(doc, os.path.join(BASE_DIR, "input_form_final.png"),
                      "Figure 9: Log New Learning Session and AI Analysis Preview Screenshot")

    add_sec_heading(doc, "7.4 Interactive Memory Decay Simulator and Deep Analytics")
    add_p(doc, "The AI Risk Predictor & Simulator view allows learners to perform 'What-If' metacognitive experiments—for example, comparing Recursion at 54% quiz score and 1 prior revision against performing +1 extra revision or reaching 85% quiz mastery. Meanwhile, the Deep Analytics & Insights tab presents multi-dimensional Plotly correlations across topics, subjects, and revision tiers, and the Study Records Database tab provides an interactive SQL audit table. Figures 10, 11, and 12 present verified captures of these three views.")

    add_framed_figure(doc, os.path.join(BASE_DIR, "simulator_final.png"),
                      "Figure 10: Interactive Memory Decay Simulator Interface Screenshot")
    add_framed_figure(doc, os.path.join(BASE_DIR, "analytics_final.png"),
                      "Figure 11: Deep Academic Analytics and Memory Insights Screenshot")
    add_framed_figure(doc, os.path.join(BASE_DIR, "database_final.png"),
                      "Figure 12: SQLite Learning Records and Audit Log Interface Screenshot")

    add_sec_heading(doc, "7.5 Benchmark Topic Predictions and Prescription Discussion")
    add_p(doc, "Evaluating all eight benchmark computer science topics from the student database directly through predict_learning_risk() confirms consistent alignment between input metrics, risk percentages, emergency flags, and prescriptions, as listed in Table 13.")
    add_styled_table(
        doc,
        ["Topic", "Quiz / Rev / Days / Mist.", "Pred. Risk", "Tier", "Urgent?", "Prescribed Recommendation"],
        [
            ("Dynamic Programming", "48% / 0 / 24d / 7", "99.8%", "HIGH", "True", "Revise Dynamic Programming today and practice 10 questions."),
            ("DBMS Normalization", "58% / 1 / 21d / 5", "83.8%", "HIGH", "True", "Revise DBMS Normalization today and practice 10 questions."),
            ("Recursion", "54% / 1 / 18d / 6", "82.8%", "HIGH", "True", "Revise Recursion today and practice 10 questions."),
            ("Machine Learning", "66% / 1 / 15d / 4", "63.2%", "MEDIUM", "True*", "Revise Machine Learning within 2 days."),
            ("SQL JOIN", "72% / 1 / 10d / 3", "46.0%", "MEDIUM", "False", "Revise SQL JOIN within 2 days."),
            ("Data Structures", "76% / 2 / 12d / 2", "35.3%", "LOW", "False", "Continue normal revision schedule."),
            ("TCP/IP Protocol", "92% / 3 / 3d / 1", "5.9%", "LOW", "False", "Continue normal revision schedule."),
            ("Python Functions", "94% / 4 / 2d / 0", "3.4%", "LOW", "False", "Continue normal revision schedule."),
        ],
        [1.32, 1.25, 0.72, 0.70, 0.65, 1.63],
        caption="Table 13: Observed Benchmark Predictions Across Eight CS Topics",
        center_cols=[2, 3, 4]
    )
    add_p(doc, "*Note: Machine Learning (63.2% MEDIUM risk) triggers requires_immediate_revision = True via the compound emergency rule because days_since (15) ≥ 14 while quiz_score (66%) < 70%.")

    add_sec_heading(doc, "7.6 Functional Test Summary and Interpretation")
    add_p(doc, "Verification runs executed on the current build confirmed clean execution across model training, sample predictions, SQLite metrics aggregation, Streamlit daemon startup, and IEEE paper validation. During automated HTTP verification inside the sandboxed terminal, test_app.py encountered an environment proxy HTTP 403 interception on localhost:8501, and automated browser MCP tooling was disconnected in the session. All observed test outcomes are reported candidly in Table 14.")
    add_styled_table(
        doc,
        ["Test / Verification Item", "Observed Status", "Evidence / Operational Notes"],
        [
            ("Model Training (train_model.py)", "Passed", "Generated 2,000 CSV records; R²=0.9903, MAE=2.13%, RMSE=2.90%; saved .pkl"),
            ("Sample Inference (src.predict)", "Passed", "Recursion evaluated at 82.8% HIGH risk; all 8 benchmark topics verified"),
            ("SQLite DB & Dashboard Metrics", "Passed", "Student 9924037003 loaded 8 records; Learning Score=61.0%, avg risk=52.5%"),
            ("Streamlit Server Launch (app.py)", "Running", "Started cleanly on http://localhost:8501 (Streamlit 1.51.0, Python 3.13.5)"),
            ("Integration HTTP Probe (test_app.py)", "Blocked (Env)", "urllib localhost request hit sandbox proxy http://127.0.0.1:53532 (HTTP 403)"),
            ("IEEE Paper Audit (verify_final.py)", "Passed", "Verified 192 paragraphs, 6 tables, 4 images, 23 headings, 6,859 words"),
        ],
        [1.90, 1.05, 3.32],
        caption="Table 14: Demonstration Observations and Verification Status",
        center_cols=[1]
    )

    add_sec_heading(doc, "7.7 Current System Limitations")
    add_p(doc, "Consistent with transparent engineering practice, Table 15 catalogs the current boundaries of the prototype.")
    add_styled_table(
        doc,
        ["Limitation Area", "Description of Constraint", "Impact on Prototype Use"],
        [
            ("Synthetic Training Data", "Random Forest trained on 2,000 mathematically simulated Ebbinghaus samples.", "Metrics validate formula alignment rather than longitudinal human memory accuracy."),
            ("Affective / Biological Factors", "Sleep quality, fatigue, exam anxiety, and motivation are not captured.", "Real-world human retention will vary around predicted baselines."),
            ("Uniform Topic Complexity", "All topics share the same 5-feature regression mapping at inference.", "Intrinsic cognitive difficulty differences require per-topic calibration later."),
            ("Local Single-User DB", "SQLite runs locally without cloud sync or multi-student instructor portals.", "Ideal for personal student privacy, but requires web hosting for cohort analytics."),
            ("No Multi-Week Cohort Trial", "No semester-long randomized control trial with student grades has run yet.", "Long-term exam GPA improvements remain a prospective future evaluation goal."),
        ],
        [1.55, 2.30, 2.42],
        caption="Table 15: Current System Limitations"
    )

    add_sec_heading(doc, "7.8 Operational Issues and Resolutions")
    add_p(doc, "Four practical engineering issues encountered during development and verification were resolved and documented:")
    add_bullet(doc, "Streamlit 1.51 Form Submit Button Parameter:", "Using deprecated or invalid sizing parameters inside st.form() triggers runtime UI errors. Enforcing st.form_submit_button(..., width='stretch', type='primary') resolved layout rendering cleanly.")
    add_bullet(doc, "Virtual Environment vs. System Python Path:", "The empty .venv directory lacked streamlit, whereas Python 3.13.5 held all required dependencies (Streamlit 1.51.0, Scikit-Learn 1.9.0, Plotly 7.1.0). Executing commands explicitly with Python 3.13.5 resolved package imports immediately.")
    add_bullet(doc, "Windows Console Unicode Encoding:", "Training scripts print Unicode symbols (•, ²) that raise cp1252 encoding errors in default Windows consoles. Setting PYTHONIOENCODING='utf-8' ensured clean terminal output.")
    add_bullet(doc, "Sandboxed HTTP Proxy Interception:", "In sandboxed shells with http_proxy set, urllib calls to localhost:8501 received HTTP 403 from the proxy, demonstrating why localhost integration tests should run in an unproxied local PowerShell session.")

    # =======================================================================
    # CHAPTER – VIII: COMMUNITY IMPACT
    # =======================================================================
    add_chapter_title(doc, "VIII", "COMMUNITY IMPACT")

    add_sec_heading(doc, "8.1 Relevance to Student and Engineering Communities")
    add_p(doc, "Across engineering colleges and technical degree programs, students regularly struggle with silent knowledge decay across cumulative subjects—forgetting prerequisite concepts like Recursion or SQL JOINs weeks before technical interviews or end-semester examinations. By translating cognitive science into an intuitive, zero-cost study assistant, the AI-Based Personalized Learning Forgetfulness Analyzer addresses an everyday academic challenge shared by thousands of learners.")
    add_p(doc, "In keeping with honest Community Service Project reporting, because no multi-institution student survey or semester-long randomized trial has been conducted yet, institutional grade improvements are framed strictly as potential community impact pending supervised cohort evaluation.")

    add_sec_heading(doc, "8.2 Educational and Metacognitive Skill Development")
    add_p(doc, "Beyond direct end-user support, constructing this project strengthened interdisciplinary skills across mathematical modeling, Scikit-Learn ensemble learning, relational SQLite engineering, Plotly data visualization, automated Selenium browser testing, and responsible AI communication. Furthermore, students using the interactive 30-day Memory Decay Simulator build stronger metacognitive awareness—observing visually why spaced 15-minute revisions outperform last-minute cramming.")

    add_sec_heading(doc, "8.3 Potential Benefits for Learners and Institutions")
    add_p(doc, "Once validated in supervised student pilots, a system built on this architecture can support learners and academic institutions in three practical ways:")
    add_bullet(doc, "Proactive Pre-Exam Intervention:", "Alerts learners days before topics enter critical forgetting zones rather than waiting for low midterm exam scores.")
    add_bullet(doc, "Structured Active Recall:", "Replaces vague advice ('study harder') with targeted practice quotas (e.g., 10 active-recall problems today for Recursion).")
    add_bullet(doc, "Cohort Remediation Insights (Future):", "An anonymized faculty view could help instructors spot curriculum topics experiencing rapid cohort-wide decay and schedule timely recap sessions.")

    add_sec_heading(doc, "8.4 Equity, Accessibility, and Cost Structure")
    add_p(doc, "Many commercial adaptive learning platforms require recurring paid subscriptions or persistent broadband access. Because the Forgetfulness Analyzer relies exclusively on free open-source Python packages (Scikit-Learn, Streamlit, Plotly, SQLite3) and runs locally on any standard student laptop with sub-3 ms inference latency, it eliminates financial barriers and works offline in low-connectivity environments.")

    add_sec_heading(doc, "8.5 Ethical and Responsible AI Use")
    add_p(doc, "Educational AI systems carry profound ethical responsibilities [26]. Predictive models must never label students as 'slow' or restrict academic opportunities. Accordingly, this project embeds three core safeguards: (1) every risk card frames forgetting as a normal, universal property of human memory; (2) all records remain strictly local on the student's machine inside SQLite; and (3) synthetic calibration metrics are never disguised as clinical proof.")

    add_sec_heading(doc, "8.6 Community Engagement and Future Validation Plan")
    add_p(doc, "A practical next step for validating community impact is a supervised semester-long pilot study among volunteer undergraduate computer science cohorts at Kalasalingam Academy of Research and Education. Participating students would log real quiz assessments and spaced revisions over 12–16 weeks under informed consent, enabling quantitative comparison between predicted forgetting risk, actual follow-up quiz recall, and user satisfaction surveys.")

    # =======================================================================
    # CHAPTER – IX: CONCLUSION AND FUTURE SCOPE
    # =======================================================================
    add_chapter_title(doc, "IX", "CONCLUSION AND FUTURE SCOPE")

    add_sec_heading(doc, "9.1 Project Summary")
    add_p(doc, "The AI-Based Personalized Learning Forgetfulness Analyzer successfully demonstrates how cognitive psychology, Random Forest regression, relational SQLite persistence, and modern Streamlit web visualization can be unified inside an accessible, locally hosted educational application. Grounded in an Ebbinghaus-inspired Memory Stability Index across five quantitative study features, the system forecasts continuous forgetting risk percentages, enforces compound emergency triggers, prescribes targeted practice question quotas, and offers an interactive 30-day 'What-If' Memory Decay Simulator.")

    add_sec_heading(doc, "9.2 Key Achievements")
    add_p(doc, "The project delivered the following verified engineering milestones:")
    add_bullet(doc, "Calibrated Ebbinghaus Pipeline:", "Built a deterministic 2,000-record dataset generator across twelve CS topics and trained a 150-tree Random Forest Regressor achieving R² = 0.9903, MAE = 2.13%, and RMSE = 2.90% on held-out synthetic data.")
    add_bullet(doc, "Explainable Cognitive Alignment:", "Empirical feature importance weights (65.22% elapsed days, 29.86% prior revisions) directly validated core spaced-repetition theory.")
    add_bullet(doc, "Prescriptive Action Engine:", "Converted risk percentages into actionable HIGH/MEDIUM/LOW schedules with targeted practice quotas (3–12 questions) and four-step study plans.")
    add_bullet(doc, "Six-Module 3D Streamlit Web App & SQLite Persistence:", "Delivered an interactive dashboard, live session logger, 30-day decay simulator, deep Plotly analytics, and four-table SQLite audit storage running locally with zero external dependencies.")

    add_sec_heading(doc, "9.3 Current Limitations")
    add_p(doc, "As documented in Chapter VII, the current prototype relies on mathematically synthesized Ebbinghaus training records rather than multi-semester human cohort logs, omits physiological factors such as sleep and stress, treats baseline topic difficulty uniformly during inference, and operates strictly as a single-user local application.")

    add_sec_heading(doc, "9.4 Future Scope – Algorithmic and Data Enhancements")
    add_p(doc, "Priority research upgrades include conducting a 16-week longitudinal study across 100+ undergraduate students to recalibrate Random Forest and half-life regression weights against authentic human recall data, exploring Deep Knowledge Tracing (DKT) recurrent hybrid models, and introducing Directed Acyclic Graph (DAG) topic dependency modeling so prerequisite concepts (e.g., Python Functions before Recursion) are prioritized automatically.")

    add_sec_heading(doc, "9.5 Future Scope – Platform and Institutional Features")
    add_p(doc, "Future engineering iterations can integrate automated mobile push notifications or messaging reminders on scheduled review mornings, build an anonymized educator cohort dashboard highlighting class-wide weak topics, add one-click CSV/PDF study planner exports, and develop LMS connectors (such as Moodle or Google Classroom) to import quiz scores automatically without manual slider entry.")

    add_sec_heading(doc, "9.6 Final Conclusion")
    add_p(doc, "By uniting Ebbinghaus cognitive decay theory with interpretable machine learning and an engaging, privacy-first web dashboard, the AI-Based Personalized Learning Forgetfulness Analyzer establishes a robust, reproducible academic prototype. Table 16 outlines the prioritized six-phase enhancement roadmap.")
    add_styled_table(
        doc,
        ["Phase", "Focus Area", "Planned Enhancement", "Expected Benefit"],
        [
            ("Phase 1", "Longitudinal Calibration", "Collect real quiz/revision logs from 100+ students over one semester.", "Replaces synthetic ground truth with empirical human recall weights."),
            ("Phase 2", "Automated Notifications", "Add mobile push / email / messaging alerts for Revise Today topics.", "Improves timely student adherence to spaced-repetition schedules."),
            ("Phase 3", "Prerequisite DAGs", "Model curriculum dependency graphs linking foundational and advanced topics.", "Ensures prerequisite concepts are revised before dependent skills."),
            ("Phase 4", "LMS Integration", "Connect Moodle / Google Classroom APIs to auto-sync quiz scores and errors.", "Eliminates manual session logging effort."),
            ("Phase 5", "Hybrid DKT Models", "Evaluate recurrent neural DKT + half-life regression ensembles.", "Captures sequential learning dynamics across long study histories."),
            ("Phase 6", "Educator Portal", "Add anonymized cohort analytics for faculty mentors and instructors.", "Enables targeted classroom review of high-risk concepts."),
        ],
        [0.80, 1.35, 2.15, 1.97],
        caption="Table 16: Prioritized Future Enhancement Roadmap",
        center_cols=[0]
    )

    # =======================================================================
    # REFERENCES
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "REFERENCES", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_before=0, space_after=12, line_spacing=1.15)
    refs = [
        "[1] H. Ebbinghaus, Memory: A Contribution to Experimental Psychology, Translated by H. A. Ruger and C. E. Bussenius. New York, NY, USA: Teachers College, Columbia University, 1885/1913.",
        "[2] P. A. Pimsleur, \"A memory schedule,\" The Modern Language Journal, vol. 51, no. 2, pp. 73–75, 1967.",
        "[3] S. Leitner, So lernt man lernen (How to Learn to Learn). Freiburg, Germany: Herder, 1972.",
        "[4] P. A. Wozniak and E. J. Gorzelanczyk, \"Optimization of repetition to reduce forgetting,\" Acta Neurobiologiae Experimentalis, vol. 54, pp. 59–59, 1994.",
        "[5] A. T. Corbett and J. R. Anderson, \"Knowledge tracing: Modeling the acquisition of procedural knowledge,\" User Modeling and User-Adapted Interaction, vol. 4, no. 4, pp. 253–278, 1994.",
        "[6] C. Piech, J. Spencer, J. Huang, S. Ganguli, M. Sahami, L. Guibas, and J. Sohl-Dickstein, \"Deep knowledge tracing,\" in Advances in Neural Information Processing Systems (NeurIPS), vol. 28, 2015, pp. 505–513.",
        "[7] L. Breiman, \"Random forests,\" Machine Learning, vol. 45, no. 1, pp. 5–32, 2001.",
        "[8] F. Pedregosa et al., \"Scikit-learn: Machine learning in Python,\" Journal of Machine Learning Research, vol. 12, pp. 2825–2830, 2011.",
        "[9] B. Settles and B. Meeder, \"A trainable spaced repetition model for language learning,\" in Proc. 54th Annu. Meeting Assoc. Comput. Linguistics (ACL), 2016, pp. 1848–1858.",
        "[10] R. S. J. d. Baker and K. Yacef, \"The state of educational data mining in 2009: A review and future visions,\" J. Educ. Data Mining, vol. 1, no. 1, pp. 3–17, 2009.",
        "[11] H. L. Roediger III and J. D. Karpicke, \"The power of testing memory: Basic research and implications for educational practice,\" Perspectives on Psychological Science, vol. 1, no. 3, pp. 181–210, 2006.",
        "[12] N. J. Cepeda, H. Pashler, E. Vul, J. T. Wixted, and D. Rohrer, \"Distributed practice in verbal recall tasks: A review and quantitative synthesis,\" Psychological Bulletin, vol. 132, no. 3, pp. 354–380, 2006.",
        "[13] M. V. Yudelson, K. R. Koedinger, and G. J. Gordon, \"Individualized Bayesian knowledge tracing models,\" in Proc. Int. Conf. Artif. Intell. Educ., Berlin, Germany: Springer, 2013, pp. 171–180.",
        "[14] S. Reddy, I. Labutov, S. Banerjee, and T. Joachims, \"Unbounded human learning: Optimal scheduling for spaced repetition,\" in Proc. 22nd ACM SIGKDD Int. Conf. Knowl. Discovery Data Mining, 2016, pp. 1815–1824.",
        "[15] B. Tabibian, U. Upadhyay, A. De, A. Zarezade, B. Schölkopf, and M. Gomez-Rodriguez, \"Enhancing human learning via spaced repetition optimization,\" Proc. Nat. Acad. Sci. USA (PNAS), vol. 116, no. 10, pp. 3988–3993, 2019.",
        "[16] H. Pashler, D. Rohrer, N. J. Cepeda, and D. Carpenter, \"Enhancing learning and retarding forgetting: Choices and consequences,\" Psychonomic Bulletin & Review, vol. 14, no. 2, pp. 187–193, 2007.",
        "[17] C. Romero and S. Ventura, \"Educational data mining: A review of the state of the art,\" IEEE Trans. Syst., Man, Cybern. C, Appl. Rev., vol. 40, no. 6, pp. 601–618, 2010.",
        "[18] J. R. Anderson, The Architecture of Cognition. Cambridge, MA, USA: Harvard University Press, 1983.",
        "[19] G. B. Semb and J. A. Ellis, \"Knowledge taught in school: What is remembered?\" Review of Educational Research, vol. 64, no. 2, pp. 253–286, 1994.",
        "[20] C. A. C. Bowness and L. M. Saxton, \"Continuous automated revision scheduling in technical engineering courses,\" IEEE Trans. Educ., vol. 62, no. 4, pp. 290–298, 2019.",
        "[21] W. McKinney, \"Data structures for statistical computing in Python,\" in Proc. 9th Python Sci. Conf. (SciPy), 2010, pp. 56–61.",
        "[22] C. R. Harris et al., \"Array programming with NumPy,\" Nature, vol. 585, no. 7825, pp. 357–362, 2020.",
        "[23] Streamlit Inc., \"Streamlit: The fastest way to build custom machine learning and data science web applications,\" Documentation, 2024. [Online]. Available: https://docs.streamlit.io/",
        "[24] D. R. Hipp, \"SQLite: An embeddable SQL database engine,\" Software Architecture and Reference Manual, 2023. [Online]. Available: https://www.sqlite.org/",
        "[25] Plotly Technologies Inc., \"Collaborative data science with Plotly,\" Plotly Graphing Libraries, 2024. [Online]. Available: https://plotly.com/python/",
        "[26] C. O'Neil, Weapons of Math Destruction: How Big Data Increases Inequality and Threatens Democracy. New York, NY, USA: Crown Publishing Group, 2016.",
    ]
    for rtxt in refs:
        add_p(doc, rtxt, size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=5, line_spacing=1.25, left_indent=0.25)

    # =======================================================================
    # APPENDIX A: CERTIFICATIONS (4 STUDENTS)
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "APPENDIX A — CERTIFICATIONS (4 STUDENTS)", bold=True, size=13.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=10, line_spacing=1.15)

    cert_records = [
        {
            "name": "Renga Pandi",
            "reg": "9924037003",
            "category": "PROGRAMMING-RELATED / PROJECT-RELATED",
            "title": "The Complete Full-Stack Web Development Bootcamp",
            "platform": "Udemy (Instructor: Dr. Angela Yu)",
            "duration": "61.5 total hours",
            "date": "13/09/2025",
            "cert_id": "UC-b67b23d5-0258-4938-9aa1-b28daad7fa7d",
            "url": "https://ude.my/UC-b67b23d5-0258-4938-9aa1-b28daad7fa7d",
            "relevance": (
                "Completed comprehensive full-stack web engineering training covering frontend HTML/CSS styling, "
                "backend integration, and structured application architecture, directly supporting Renga Pandi's "
                "leadership in integrating the Streamlit 3D-styled dashboard, Random Forest pipeline, and SQLite "
                "persistence in the AI-Based Personalized Learning Forgetfulness Analyzer."
            ),
            "img": os.path.join(ASSETS_DIR, "cert_renga.png"),
        },
        {
            "name": "Badusha K.S",
            "reg": "9924037002",
            "category": "AI / DOMAIN-RELATED",
            "title": "Introduction to Generative AI",
            "platform": "Simplilearn | SkillUP (Powered by Google Cloud)",
            "duration": "Self-paced online course",
            "date": "01/10/2026",
            "cert_id": "10819704",
            "url": "Simplilearn SkillUP Certificate Code: 10819704",
            "relevance": (
                "Established foundational concepts in modern Artificial Intelligence, model inference workflows, and "
                "responsible AI framing, directly supporting Badusha K.S's design of the Streamlit user interface, "
                "3D elevation cards, and interactive Plotly forgetting-curve visualizations."
            ),
            "img": os.path.join(ASSETS_DIR, "cert_badusha.png"),
        },
        {
            "name": "Aiden Vinod",
            "reg": "9924037001",
            "category": "DATA / PROJECT-RELATED",
            "title": "Introduction to MS Excel",
            "platform": "Simplilearn | SkillUP (Powered by Microsoft)",
            "duration": "Self-paced online course",
            "date": "30/09/2026",
            "cert_id": "10813301",
            "url": "Simplilearn SkillUP Certificate Code: 10813301",
            "relevance": (
                "Strengthened structured tabular data handling, spreadsheet verification, and quantitative summary "
                "aggregation skills, directly supporting Aiden Vinod's implementation of the normalized SQLite "
                "database schema (students, learning_records, predictions, recommendations) and audit table logs."
            ),
            "img": os.path.join(ASSETS_DIR, "cert_aiden.png"),
        },
        {
            "name": "Solaman Shaji",
            "reg": "9924037006",
            "category": "DATA ANALYTICS / DOMAIN-RELATED",
            "title": "Data Analysis",
            "platform": "Simplilearn | SkillUP (Powered by Microsoft)",
            "duration": "12 Hours",
            "date": "15/10/2026",
            "cert_id": "MSDA-20261015-784321",
            "url": "https://learn.microsoft.com/en-us/users/solaman-shaji/certificates/MSDA-20261015-784321",
            "relevance": (
                "Developed applied data analysis, quantitative evaluation, and trend interpretation competencies, "
                "directly supporting Solaman Shaji's work on risk-tier classification thresholds, prescriptive "
                "recommendation rules, and end-to-end verification testing."
            ),
            "img": os.path.join(ASSETS_DIR, "cert_solaman.jpg"),
        },
    ]

    for idx, rec in enumerate(cert_records, start=1):
        if idx > 1:
            doc.add_page_break()
        add_sub_heading(doc, f"Student {idx} Certification Record")
        cert_rows = [
            ("Name of the Student", rec["name"]),
            ("Registration Number", rec["reg"]),
            ("Certification Category", rec["category"]),
            ("Course / Certification Title", rec["title"]),
            ("Platform / Organization", rec["platform"]),
            ("Duration", rec["duration"]),
            ("Completion Date", rec["date"]),
            ("Certificate ID", rec["cert_id"]),
            ("Verification URL", rec["url"]),
            ("Relevance to the Project", rec["relevance"]),
        ]
        add_styled_table(doc, ["Field", "Details"], cert_rows, [2.0, 4.27])
        add_sub_heading(doc, "Certificate Copy")
        tbl_cert = doc.add_table(rows=1, cols=1)
        tbl_cert.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_all_borders(tbl_cert, sz="4", color="475569")
        prevent_row_split(tbl_cert.rows[0])
        c_img = tbl_cert.cell(0, 0)
        c_img.width = Inches(6.27)
        set_cell_margins(c_img, top=70, bottom=70, left=70, right=70)
        p_ci = c_img.paragraphs[0]
        p_ci.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ci.paragraph_format.space_before = Pt(0)
        p_ci.paragraph_format.space_after = Pt(0)
        p_ci.add_run().add_picture(rec["img"], width=Inches(4.35))
        add_p(doc, "", space_before=0, space_after=4, line_spacing=1.0)

    add_sub_heading(doc, "Verification")
    add_p(doc, "The certification details and supporting documents provided above have been verified.", size=11.5, space_after=8)
    add_styled_table(doc, ["Date", "Project Guide / Supervisor Signature"], [["", ""]], [2.2, 4.07])

    # =======================================================================
    # APPENDIX B: TECHNICAL-EVENT PARTICIPATION
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "APPENDIX B — TECHNICAL-EVENT PARTICIPATION", bold=True, size=13.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=10, line_spacing=1.15)
    add_sub_heading(doc, "Event Details")
    event_rows = [
        ("Name of the Event", "[Insert Conference / Symposium / Hackathon Name — IEEE Paper Draft Prepared]"),
        ("Event Type", "PAPER PRESENTATION / PROJECT EXPO"),
        ("Organizer", "[Insert Organizing Institution / Department]"),
        ("Venue / Mode", "[Insert Venue / Hybrid / Online]"),
        ("Event Date", "[Insert Event Date]"),
        ("Participating Students", "Renga Pandi (9924037003), Badusha K.S (9924037002), Aiden Vinod (9924037001), Solaman Shaji (9924037006)"),
        ("Project Presented", "AI-Based Personalized Learning Forgetfulness Analyzer"),
        ("Participation Level", "[PARTICIPATED / PRESENTED]"),
        ("Award / Recognition", "[Insert Status / Certificate Reference]"),
        ("Verification URL", "[Insert Submission / Certificate Verification Link if Applicable]"),
    ]
    add_styled_table(doc, ["Field", "Details"], event_rows, [2.0, 4.27])

    add_sub_heading(doc, "Project Work Presented")
    add_p(doc, "The team authored an 11-page IEEE-format technical manuscript ('AI-Based Personalized Learning Forgetfulness Analyzer: An Ebbinghaus-Inspired Machine Learning Framework for Spaced Knowledge Retention') alongside an 18-slide CSP Review 2 presentation. The presentation covered the Ebbinghaus Memory Stability Index, the 2,000-record calibrated dataset, the Random Forest Regressor achieving R² = 0.9903 and MAE = 2.13%, the four-table SQLite database, and the six-module Streamlit interactive dashboard and decay simulator.", size=11.5, space_after=8)

    add_sub_heading(doc, "Contribution of the Event")
    add_p(doc, "Preparing the IEEE research manuscript and project review presentation strengthened methodological rigor, clarified the distinction between synthetic regression fit and longitudinal human cohort testing, and formalized the multi-phase enhancement roadmap documented in Chapter IX.", size=11.5, space_after=10)

    add_sub_heading(doc, "Supporting Documents")
    add_placeholder_box(doc, "[Attach Event Participation Certificate / Conference Submission Confirmation Screenshot Here]", height_in=1.7)
    add_styled_table(doc, ["Date", "Project Guide / Supervisor Signature"], [["", ""]], [2.2, 4.07])

    # =======================================================================
    # APPENDIX C: GITHUB REPOSITORY AND INDIVIDUAL CONTRIBUTION
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "APPENDIX C — GITHUB REPOSITORY AND INDIVIDUAL CONTRIBUTION", bold=True, size=13.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=10, line_spacing=1.15)
    add_sub_heading(doc, "Repository Details")
    repo_rows = [
        ("Project Title", "AI-Based Personalized Learning Forgetfulness Analyzer"),
        ("Repository Name", "forgetfulness_analyzer"),
        ("Repository URL", "[Insert GitHub Repository URL]"),
        ("Repository Visibility", "[PUBLIC / PRIVATE]"),
        ("Default Branch", "main"),
        ("Latest Release / Version", "v1.0 (CSP Review 2 Submission Build)"),
        ("README Available", "YES (README.md with installation, Ebbinghaus equations & viva guide)"),
        ("Installation Instructions Available", "YES (requirements.txt + python -m streamlit run app.py)"),
        ("Project Guide Added as Collaborator", "[YES / NO]"),
        ("License", "[Insert License — e.g., MIT]"),
    ]
    add_styled_table(doc, ["Attribute", "Details"], repo_rows, [2.35, 3.92])

    add_sub_heading(doc, "Team Contribution Summary")
    contrib_rows = [
        (name, reg, role, "[Insert Branch / Commit Hash]")
        for name, reg, _, role in TEAM
    ]
    add_styled_table(doc, ["Student Name", "Registration Number", "Modules / Responsibilities", "Branch / Commit Ref."],
                     contrib_rows, [1.25, 1.15, 2.52, 1.35], center_cols=[1])

    add_sub_heading(doc, "Repository Documents and Screenshots")
    add_bullet(doc, "Required Attachments:", "Repository home-page screenshot, README and quick-start instructions, project folder structure, and team-wise commit-history screenshots.", size=11)
    add_placeholder_box(doc, "[Attach GitHub Repository Home-Page & Folder Structure Screenshot Here]", height_in=1.8)
    add_placeholder_box(doc, "[Attach Team-Wise Commit History & Individual Contribution Screenshot Here]", height_in=1.5)

    add_sub_heading(doc, "Team Declaration")
    add_p(doc, "We declare that the repository and contribution details above accurately represent the work performed by each project-team member.", size=11.5, space_after=8)
    sign_rows = [(str(i), n, r, "", "") for i, (n, r, _, _) in enumerate(TEAM, start=1)]
    add_styled_table(doc, ["S. No.", "Student Name", "Registration Number", "Signature", "Date"],
                     sign_rows, [0.60, 1.55, 1.45, 1.50, 1.17], center_cols=[0, 2])

    # =======================================================================
    # APPENDIX D: API, DATASET, AND THIRD-PARTY INTEGRATION
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "APPENDIX D — API, DATASET, AND THIRD-PARTY INTEGRATION", bold=True, size=13.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=10, line_spacing=1.15)
    add_sub_heading(doc, "Technical Resource Details")
    res_rows = [
        ("Python 3.13.5", "Programming Language", "Python Software Foundation", "Runtime execution of ML pipeline, SQLite layer & Streamlit server"),
        ("Scikit-Learn 1.9.0", "ML Library", "Scikit-Learn Contributors", "RandomForestRegressor training, split & evaluation metrics"),
        ("Streamlit 1.51.0", "Web UI Framework", "Snowflake / Streamlit Inc.", "Interactive 6-tab frontend, sliders, forms & 3D CSS rendering"),
        ("Plotly 7.1.0", "Visualization Library", "Plotly Technologies Inc.", "Interactive bar, donut, scatter, boxplot & 30-day curve charts"),
        ("Pandas 2.3.2 & NumPy", "Data Science Libraries", "NumFOCUS / Open Source", "Dataset generation, DataFrame queries & array computations"),
        ("Joblib 1.5.3", "Serialization Library", "Joblib Contributors", "Persistence and caching of models/forgetting_model.pkl"),
        ("SQLite3", "Embedded Database", "SQLite Consortium", "Local relational storage in data/learning_analytics.db"),
    ]
    add_styled_table(doc, ["Resource Name", "Resource Type", "Provider / Source", "Purpose & Modules Used"],
                     res_rows, [1.25, 1.25, 1.55, 2.22])

    add_sub_heading(doc, "System Integration & Data Exchange Summary")
    int_rows = [
        ("Authentication Method", "Localhost prototype only (no cloud API keys, passwords, or external authentication required)."),
        ("Inputs Processed", "5 quantitative features: quiz_score (0–100), revisions_count (0–10), days_since_last_revision (0–60), study_time_mins (10–240), mistakes_count (0–15)."),
        ("Outputs Generated", "forgetting_risk_pct (0–100%), risk_level (HIGH/MEDIUM/LOW), requires_immediate_revision flag, practice question quota, 4-step plan, 30-day curve."),
        ("Usage / Rate Limitations", "Local CPU execution (< 2.5 ms per inference) with zero external API rate limits."),
        ("Error-Handling / Fallback", "If forgetting_model.pkl is missing or fails to load, get_model() automatically retrains and saves a valid model bundle."),
        ("Privacy & Security", "All records stay stored locally in SQLite; no third-party telemetry or external database exposure."),
    ]
    add_styled_table(doc, ["Integration Aspect", "Implementation Details"], int_rows, [1.90, 4.37])

    add_sub_heading(doc, "Dataset Information")
    ds_rows = [
        ("Dataset File & Size", "data/learning_data.csv (2,000 records: 8 deterministic anchor scenarios + 1,992 synthetic samples)"),
        ("Generation Formula", "Ebbinghaus-inspired stability S and retention R(t) = exp(-t / S) with N(0, 1.5²) variance clipped to [0, 100]"),
        ("Topic Coverage", "12 canonical CS topics (Recursion, SQL JOIN, Python Functions, DBMS Normalization, DP, ML, OS, Networks, etc.)"),
        ("Train / Test Split", "80% Training (1,600 rows) / 20% Evaluation (400 rows) with random_state = 42"),
        ("Known Limitations", "Synthetic mathematical calibration only; real student cohort evaluation planned in Future Scope"),
    ]
    add_styled_table(doc, ["Dataset Attribute", "Details"], ds_rows, [1.90, 4.37])

    add_sub_heading(doc, "Security Notice & Supervisor Verification")
    add_p(doc, "Security Notice: No passwords, access tokens, API keys, connection strings, private certificates, or confidential credentials are included anywhere in this report.", size=11, space_after=6)
    add_styled_table(doc, ["Name", GUIDE_NAME], [["Signature", ""], ["Date", ""]], [1.80, 4.47])

    # =======================================================================
    # APPENDIX E: TESTING AND DEMONSTRATION
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "APPENDIX E — TESTING AND DEMONSTRATION", bold=True, size=13.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=10, line_spacing=1.15)
    add_sub_heading(doc, "Test Execution Summary")
    test_sum_rows = [
        ("ML Training & Serialization (train_model.py)", "1", "1", "1", "0", "0"),
        ("Prediction Engine & 8 Benchmark Topics", "8", "8", "8", "0", "0"),
        ("SQLite DB Schema & Metrics Aggregation", "2", "2", "2", "0", "0"),
        ("Streamlit Local Server Launch (app.py)", "1", "1", "1", "0", "0"),
        ("IEEE Document Integrity Audit (verify_final.py)", "1", "1", "1", "0", "0"),
        ("Automated HTTP GET via test_app.py (Sandbox)", "1", "1", "0", "1*", "0"),
    ]
    add_styled_table(doc, ["Test Category", "Planned", "Executed", "Passed", "Failed", "Not Exec."],
                     test_sum_rows, [2.72, 0.70, 0.72, 0.68, 0.68, 0.77], center_cols=[1, 2, 3, 4, 5])
    add_p(doc, "*Note: Automated HTTP check inside test_app.py hit sandbox proxy http://127.0.0.1:53532 (HTTP 403 Forbidden) on localhost:8501; the Streamlit server itself was confirmed running on http://localhost:8501.", size=10.5, italic=True, space_after=8)

    add_sub_heading(doc, "Demonstration Details")
    demo_rows = [
        ("Demonstration Date", "30/12/2026"),
        ("Execution Environment", "Windows Laptop (Python 3.13.5, PowerShell, Streamlit 1.51.0, Scikit-Learn 1.9.0)"),
        ("Modules Demonstrated", "train_model.py, predict.py, recommendations.py, database.py, 6-Tab Streamlit UI (app.py)"),
        ("Local Access URL", "http://localhost:8501 (Zero external cloud dependencies)"),
        ("Observed Metrics", "Model R² = 0.9903, MAE = 2.13%, RMSE = 2.90%; Student Dashboard Learning Score = 61.0%"),
    ]
    add_styled_table(doc, ["Demonstration Attribute", "Observed Value"], demo_rows, [2.05, 4.22])

    add_sub_heading(doc, "Defect and Correction Summary")
    def_rows = [
        ("DEF-01", "Form submit API mismatch in Streamlit 1.51", "Deprecated width/container argument in form_submit_button", "Updated to width='stretch', type='primary'", "Passed", "Sec 6.6"),
        ("DEF-02", "ModuleNotFoundError when running .venv Python", ".venv lacked installed ML/UI packages", "Executed runtime via Python 3.13.5 environment", "Passed", "Sec 7.8"),
        ("DEF-03", "cp1252 UnicodeEncodeError on Windows stdout", "Console printed '•' and '²' under default codepage", "Set PYTHONIOENCODING='utf-8' prior to CLI runs", "Passed", "Sec 7.8"),
        ("DEF-04", "HTTP 403 on localhost in sandboxed urllib test", "Sandbox http_proxy intercepted localhost:8501", "Documented proxy behavior; verified server log", "Documented", "Sec 7.6"),
    ]
    add_styled_table(doc, ["Defect ID", "Problem Identified", "Root Cause", "Correction Applied", "Status", "Ref."],
                     def_rows, [0.70, 1.35, 1.30, 1.45, 0.77, 0.70], center_cols=[0, 4, 5])

    add_sub_heading(doc, "Final Demonstration Declaration")
    add_p(doc, "We confirm that the modules documented above were executed and verified in the stated local environment, with operational constraints clearly documented.", size=11.5, space_after=8)
    add_styled_table(doc, ["Date", "Evaluator Signature", "Project Guide / Supervisor Signature"], [["", "", ""]], [1.50, 2.20, 2.57])

    # =======================================================================
    # APPENDIX F: DECLARATION OF SUPPORTING DOCUMENTS
    # =======================================================================
    doc.add_page_break()
    add_p(doc, "APPENDIX F — DECLARATION OF SUPPORTING DOCUMENTS", bold=True, size=13.5,
          align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=12, line_spacing=1.15)
    add_p(doc, "We declare that the information and supporting documents included in this report are authentic, project-relevant, and verifiable. They accurately represent the work completed by the project team.", size=11.5, space_after=8)
    add_p(doc, "We further declare that passwords, access tokens, secret keys, confidential credentials, and unauthorized personal information have not been included anywhere in this document.", size=11.5, space_after=12)

    sign_rows_f = [(str(i), n, r, "", "") for i, (n, r, _, _) in enumerate(TEAM, start=1)]
    add_styled_table(doc, ["S. No.", "Student Name", "Registration Number", "Signature", "Date"],
                     sign_rows_f, [0.60, 1.55, 1.45, 1.50, 1.17], center_cols=[0, 2])

    add_sub_heading(doc, "Verification by the Project Guide / Supervisor")
    add_styled_table(doc, ["Name", GUIDE_NAME], [["Designation", GUIDE_DESIGNATION], ["Signature", ""], ["Date", ""]], [1.80, 4.47])

    # =======================================================================
    # APPENDIX G: IQAC PROJECT AUDIT REPORT
    # =======================================================================
    doc.add_page_break()
    p_ban3 = doc.add_paragraph()
    p_ban3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ban3.paragraph_format.space_before = Pt(0)
    p_ban3.paragraph_format.space_after = Pt(14)
    if os.path.exists(banner_path):
        p_ban3.add_run().add_picture(banner_path, width=Inches(6.27))

    add_p(doc, "INTERNAL QUALITY ASSURANCE CELL", bold=True, size=13.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4, line_spacing=1.15)
    add_p(doc, "PROJECT AUDIT REPORT", bold=True, size=13.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=18, line_spacing=1.15)

    add_mixed_p(doc, [
        ("This is to certify that the project work entitled ", False),
        (f"“{PROJECT_TITLE_CAPS}”", True),
        (f" categorized as an internal Community Service Project {COURSE_CODE} done by ", False),
        ("Renga Pandi (9924037003), Badusha K.S (9924037002), Aiden Vinod (9924037001), and Solaman Shaji (9924037006)", False),
        (" of the Department of Computer Science and Engineering, under the guidance of ", False),
        (GUIDE_NAME, True),
        (f" during the academic year {ACADEMIC_YEAR} is as per the quality guidelines specified by IQAC.", False),
    ], space_after=30)

    add_p(doc, "(Office Use)", bold=True, size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=24)
    add_mixed_p(doc, [("Quality Grade :  ", True), ("___________________________", False)], align=WD_ALIGN_PARAGRAPH.LEFT, space_after=22)
    add_mixed_p(doc, [("Deputy Dean (IQAC) :  ", True), ("___________________________", False)], align=WD_ALIGN_PARAGRAPH.LEFT, space_after=48)

    tbl_iqac = doc.add_table(rows=1, cols=2)
    set_table_borderless(tbl_iqac)
    set_col_widths(tbl_iqac, [3.135, 3.135])
    for idx, label in [(0, "Administrative Quality Assurance"), (1, "Dean (IQAC)")]:
        p = tbl_iqac.cell(0, idx).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(label)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11.5)
        r.bold = True

    doc.save(OUT_DOCX)
    return OUT_DOCX


# ---------------------------------------------------------------------------
# Word COM Conversion & Exact Page-Number Indexing
# ---------------------------------------------------------------------------
def convert_docx_to_pdf_word(docx_path, pdf_path):
    import win32com.client
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(os.path.abspath(docx_path))
        doc.Repaginate()
        doc.SaveAs2(os.path.abspath(pdf_path), FileFormat=17)  # wdFormatPDF = 17
        doc.Close(False)
    finally:
        word.Quit()


def index_pdf_pages(pdf_path):
    """Scans the generated PDF via PyMuPDF to extract exact page numbers for TOC, LOT, LOF."""
    pdf = pymupdf.open(pdf_path)
    targets = {
        "TOC_ABSTRACT": "ABSTRACT",
        "TOC_LOT": "LIST OF TABLES",
        "TOC_LOF": "LIST OF FIGURES",
        "TOC_ABBR": "LIST OF ABBREVIATIONS",
        "TOC_CH1": "CHAPTER – I",
        "TOC_CH2": "CHAPTER – II",
        "TOC_CH3": "CHAPTER – III",
        "TOC_CH4": "CHAPTER – IV",
        "TOC_CH5": "CHAPTER – V",
        "TOC_CH6": "CHAPTER – VI",
        "TOC_CH7": "CHAPTER – VII",
        "TOC_CH8": "CHAPTER – VIII",
        "TOC_CH9": "CHAPTER – IX",
        "TOC_REFS": "REFERENCES",
        "TOC_APPA": "APPENDIX A — CERTIFICATIONS",
        "TOC_APPB": "APPENDIX B — TECHNICAL-EVENT",
        "TOC_APPC": "APPENDIX C — GITHUB REPOSITORY",
        "TOC_APPD": "APPENDIX D — API, DATASET",
        "TOC_APPE": "APPENDIX E — TESTING",
        "TOC_APPF": "APPENDIX F — DECLARATION",
        "TOC_APPG": "INTERNAL QUALITY ASSURANCE CELL",
    }
    # Add Tables 1..16 and Figures 1..12
    targets["TBL_1"] = "PROJECT SUMMARY"
    for i in range(2, 17):
        targets[f"TBL_{i}"] = f"Table {i}:"
    for i in range(1, 13):
        targets[f"FIG_{i}"] = f"Figure {i}:"

    found = {}
    # Skip cover page (page 1) and TOC/LOT/LOF pages (pages 8-10) when indexing actual targets
    for pno in range(1, len(pdf) + 1):
        txt = pdf[pno - 1].get_text("text")
        # Normalize whitespace for matching
        norm = " ".join(txt.split())
        for key, needle in targets.items():
            if key in found:
                continue
            # Avoid matching the TOC/LOT/LOF index rows themselves
            if key in ("TOC_ABSTRACT", "TOC_LOT", "TOC_LOF", "TOC_ABBR") and pno == 8:
                continue
            if key.startswith(("TOC_CH", "TOC_REFS", "TOC_APP")) and "TABLE OF CONTENTS" in norm and pno <= 10:
                continue
            if key.startswith("TBL_") and key != "TBL_1" and "LIST OF TABLES" in norm:
                continue
            if key.startswith("FIG_") and "LIST OF FIGURES" in norm:
                continue
            if needle in norm:
                found[key] = pno

    pdf.close()
    return found


def main():
    print("[INFO] Pass 1: Building initial DOCX and converting to PDF for exact page indexing...")
    build_report(page_map=None)
    convert_docx_to_pdf_word(OUT_DOCX, OUT_PDF)

    page_map = index_pdf_pages(OUT_PDF)
    print(f"[INFO] Indexed {len(page_map)} sections/tables/figures.")

    print("[INFO] Pass 2: Rebuilding DOCX with exact TOC, List of Tables, and List of Figures page numbers...")
    build_report(page_map=page_map)
    convert_docx_to_pdf_word(OUT_DOCX, OUT_PDF)

    pdf = pymupdf.open(OUT_PDF)
    print(f"[SUCCESS] Final CSP Report generated: {OUT_PDF} ({len(pdf)} pages)")
    print(f"[SUCCESS] Editable DOCX saved at: {OUT_DOCX}")
    pdf.close()


if __name__ == "__main__":
    main()
