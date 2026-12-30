"""
Comprehensive IEEE Research Paper Generator for:
'AI-Based Personalized Learning Forgetfulness Analyzer'
Authorship: Renga Pandi, Kalasalingam Academy of Research and Education
Target length: 7-9 pages in standard IEEE two-column format.
Output: AI_Based_Personalized_Learning_Forgetfulness_Analyzer_IEEE_Paper.docx
"""

import os
import sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# Set stdout encoding for safety
sys.stdout.reconfigure(encoding='utf-8')

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_FILE = os.path.join(BASE_DIR, "AI_Based_Personalized_Learning_Forgetfulness_Analyzer_IEEE_Paper.docx")

def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_table_borders(table, color="D3D3D3"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

def add_ieee_heading1(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.05
    p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(title)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(10)
    run.bold = True
    return p

def add_ieee_heading2(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.05
    p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(title)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(10)
    run.italic = True
    return p

def add_ieee_heading3(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.05
    p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(title)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(9.5)
    run.italic = True
    return p

def add_p(doc, text, bold_prefix=None, italic_prefix=None, space_after=3):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.05
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    if bold_prefix:
        r_b = p.add_run(bold_prefix)
        r_b.font.name = 'Times New Roman'
        r_b.font.size = Pt(10)
        r_b.bold = True
        
    if italic_prefix:
        r_i = p.add_run(italic_prefix)
        r_i.font.name = 'Times New Roman'
        r_i.font.size = Pt(10)
        r_i.italic = True

    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(10)
    return p

def add_bullet_p(doc, bold_prefix, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.05
    p.paragraph_format.left_indent = Inches(0.18)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    rb = p.add_run(f"• {bold_prefix} ")
    rb.font.name = 'Times New Roman'
    rb.font.size = Pt(9.5)
    rb.bold = True
    
    rt = p.add_run(text)
    rt.font.name = 'Times New Roman'
    rt.font.size = Pt(9.5)
    return p

def add_equation_p(doc, eq_text, eq_num):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.1
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    req = p.add_run(eq_text)
    req.font.name = 'Times New Roman'
    req.font.size = Pt(10)
    req.italic = True
    
    # Right-aligned number
    rnum = p.add_run(f"\t\t({eq_num})")
    rnum.font.name = 'Times New Roman'
    rnum.font.size = Pt(10)
    return p

def add_table_header_caption(doc, table_num, table_title):
    p1 = doc.add_paragraph()
    p1.paragraph_format.space_before = Pt(8)
    p1.paragraph_format.space_after = Pt(1)
    p1.paragraph_format.keep_with_next = True
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p1.add_run(table_num)
    r1.font.name = 'Times New Roman'
    r1.font.size = Pt(9)
    r1.bold = True
    
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(4)
    p2.paragraph_format.keep_with_next = True
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run(table_title)
    r2.font.name = 'Times New Roman'
    r2.font.size = Pt(8.5)
    r2.bold = True

def add_figure_with_caption(doc, image_filename, fig_num_text, caption_text):
    image_path = os.path.join(BASE_DIR, image_filename)
    if os.path.exists(image_path):
        p_img = doc.add_paragraph()
        p_img.paragraph_format.space_before = Pt(6)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_img = p_img.add_run()
        # Scale to fit single IEEE column (3.35 inches)
        run_img.add_picture(image_path, width=Inches(3.35))
        
        p_cap = doc.add_paragraph()
        p_cap.paragraph_format.space_before = Pt(2)
        p_cap.paragraph_format.space_after = Pt(6)
        p_cap.paragraph_format.line_spacing = 1.05
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        r_f = p_cap.add_run(fig_num_text + " ")
        r_f.font.name = 'Times New Roman'
        r_f.font.size = Pt(8.5)
        r_f.italic = True
        
        r_c = p_cap.add_run(caption_text)
        r_c.font.name = 'Times New Roman'
        r_c.font.size = Pt(8.5)
    else:
        print(f"[WARN] Image not found: {image_path}")

print("Formatting primitives ready.")
