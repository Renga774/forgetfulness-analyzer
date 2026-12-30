import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def set_borderless(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none"/>
            <w:bottom w:val="none"/>
            <w:insideH w:val="none"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

doc = docx.Document()
section = doc.sections[0]
section.page_width = Inches(8.27)
section.page_height = Inches(11.69)
section.left_margin = Inches(0.625)
section.right_margin = Inches(0.625)

# 4-column table
table4 = doc.add_table(rows=1, cols=4)
set_borderless(table4)
table4.alignment = WD_TABLE_ALIGNMENT.CENTER

authors = [
    ("Renga Pandi", "9924037003@klu.ac.in"),
    ("Badusha K.S", "9924037002@klu.ac.in"),
    ("Aiden Vinod", "9924037001@klu.ac.in"),
    ("Solaman Shaji", "9924037006@klu.ac.in")
]

for i, (name, email) in enumerate(authors):
    cell = table4.cell(0, i)
    cell.width = Inches(1.755)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.05
    
    r_name = p.add_run(f"{name}\n")
    r_name.font.name = "Times New Roman"
    r_name.font.size = Pt(10)
    r_name.bold = True
    
    r_affil = p.add_run(
        "Department of Computer Science and Engineering\n"
        "Kalasalingam Academy of Research and Education\n"
        "Anand Nagar, Krishnankoil\n"
        "Tamil Nadu 626126, India\n"
    )
    r_affil.font.name = "Times New Roman"
    r_affil.font.size = Pt(8)
    
    r_email = p.add_run(email)
    r_email.font.name = "Times New Roman"
    r_email.font.size = Pt(8)

doc.save("test_4col_authors.docx")
print("Saved test_4col_authors.docx successfully!")
