"""
Generator script for the complete IEEE Research Paper:
AI-Based Personalized Learning Forgetfulness Analyzer
Author: Renga Pandi, Kalasalingam Academy of Research and Education
Target: 7-9 pages in standard IEEE two-column layout.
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

sys.stdout.reconfigure(encoding='utf-8')

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_FILE = os.path.join(BASE_DIR, "AI_Based_Personalized_Learning_Forgetfulness_Analyzer_IEEE_Paper_Final.docx")
ALT_OUTPUT_FILE = os.path.join(BASE_DIR, "AI_Based_Personalized_Learning_Forgetfulness_Analyzer_IEEE_Paper.docx")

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

def build_paper():
    print("[INFO] Initializing document...")
    doc = docx.Document()
    
    # Page setup - A4 size
    section = doc.sections[0]
    section.page_width = Inches(8.27)   # 210 mm
    section.page_height = Inches(11.69) # 297 mm
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(0.625)
    section.right_margin = Inches(0.625)
    
    # Configure default normal style
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Times New Roman'
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)
    normal_style.paragraph_format.line_spacing = 1.05
    normal_style.paragraph_format.space_after = Pt(3)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # -------------------------------------------------------------
    # HEADER / TITLE SECTION (Single-column layout)
    # -------------------------------------------------------------
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(10)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_title = p_title.add_run("AI-Based Personalized Learning Forgetfulness Analyzer: An Ebbinghaus-Inspired Machine Learning Framework for Spaced Knowledge Retention")
    r_title.font.name = 'Times New Roman'
    r_title.font.size = Pt(20)
    r_title.bold = True

    # -------------------------------------------------------------
    # AUTHOR BLOCK (IEEE Conference Multi-Column Layout)
    # -------------------------------------------------------------
    tbl_authors = doc.add_table(rows=1, cols=4)
    tbl_authors.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # Borderless and fixed width layout configuration
    tblPr = tbl_authors._tbl.tblPr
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
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10109" w:type="dxa"/>'))
    
    author_data = [
        ("Renga Pandi", "9924037003@klu.ac.in"),
        ("Badusha K.S", "9924037002@klu.ac.in"),
        ("Aiden Vinod", "9924037001@klu.ac.in"),
        ("Solaman Shaji", "9924037006@klu.ac.in"),
    ]
    
    for i, (auth_name, auth_email) in enumerate(author_data):
        cell = tbl_authors.cell(0, i)
        cell.width = Inches(1.755)
        set_cell_margins(cell, top=30, bottom=50, left=40, right=40)
        
        p_c = cell.paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_c.paragraph_format.space_before = Pt(0)
        p_c.paragraph_format.space_after = Pt(2)
        p_c.paragraph_format.line_spacing = 1.02
        
        r_n = p_c.add_run(f"{auth_name}\n")
        r_n.font.name = "Times New Roman"
        r_n.font.size = Pt(10.5)
        r_n.bold = True
        
        r_aff = p_c.add_run(
            "Department of Computer Science and Engineering\n"
            "Kalasalingam Academy of Research and Education\n"
            "Anand Nagar, Krishnankoil\n"
            "Tamil Nadu 626126, India\n"
        )
        r_aff.font.name = "Times New Roman"
        r_aff.font.size = Pt(8)
        
        r_em = p_c.add_run(auth_email)
        r_em.font.name = "Times New Roman"
        r_em.font.size = Pt(8)
        
    p_proj = doc.add_paragraph()
    p_proj.paragraph_format.space_before = Pt(6)
    p_proj.paragraph_format.space_after = Pt(12)
    p_proj.paragraph_format.line_spacing = 1.05
    p_proj.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_proj = p_proj.add_run("Community Service Project (CSP) – Technical Research Paper (Review 2 Submission)")
    r_proj.font.name = 'Times New Roman'
    r_proj.font.size = Pt(9)
    r_proj.italic = True

    # Abstract
    p_abs = doc.add_paragraph()
    p_abs.paragraph_format.space_before = Pt(6)
    p_abs.paragraph_format.space_after = Pt(4)
    p_abs.paragraph_format.line_spacing = 1.05
    p_abs.paragraph_format.left_indent = Inches(0.25)
    p_abs.paragraph_format.right_indent = Inches(0.25)
    p_abs.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    r_absh = p_abs.add_run("Abstract—")
    r_absh.font.name = 'Times New Roman'
    r_absh.font.size = Pt(9)
    r_absh.bold = True
    r_absh.italic = True
    
    r_abst = p_abs.add_run(
        "Human memory exhibits rapid cognitive decay following initial technical instruction, a psychological phenomenon "
        "first quantified by Hermann Ebbinghaus in his foundational forgetting curve formulation. In contemporary undergraduate computer science "
        "education, students frequently experience substantial retention deterioration across complex conceptual topics—such as recursion, relational "
        "joins, dynamic programming, and database normalization—leading to diminished academic mastery and poor cumulative exam performance. Conventional "
        "Learning Management Systems (LMS) remain predominantly passive, logging student grades without providing predictive temporal insights or proactive "
        "revision interventions. To resolve this critical pedagogical limitation, this paper introduces the AI-Based Personalized Learning Forgetfulness "
        "Analyzer, an intelligent educational analytics framework that operationalizes Ebbinghaus-inspired memory stability dynamics using ensemble machine "
        "learning. The system captures multi-parametric learning session attributes, including assessment test scores, elapsed days since prior study, "
        "cumulative revision frequency, active study duration, and recorded mistake frequencies. A Scikit-learn Random Forest Regressor (150 estimators, maximum "
        "depth of 12) is trained on a calibrated Ebbinghaus dataset of 2,000 multi-topic sessions, mapping these non-linear cognitive features to a continuous "
        "forgetting risk metric (0% to 100%). Model evaluation on held-out test splits yields a coefficient of determination (R²) of 0.9903 and a Mean Absolute "
        "Error (MAE) of 2.13%, demonstrating high predictive fidelity across synthetic memory decay trajectories. The system segments predictions into three "
        "actionable tiers: High Risk (≥ 70%), Medium Risk (40%–69%), and Low Risk (< 40%), triggering an automated prescription engine that prescribes "
        "precise active recall quotas (e.g., 'Revise Recursion today and practice 10 questions'). Developed with a modern 3D-styled Streamlit interface, "
        "interactive Plotly memory decay simulations, and local SQLite persistence, the framework empowers self-directed student retention tracking while "
        "preserving complete privacy. This research presents the system architecture, mathematical formulations, algorithmic implementations, and verification "
        "results for Community Service Project Review 2, outlining a clear roadmap for future multi-institutional empirical field trials."
    )
    r_abst.font.name = 'Times New Roman'
    r_abst.font.size = Pt(9)

    # Keywords
    p_key = doc.add_paragraph()
    p_key.paragraph_format.space_before = Pt(2)
    p_key.paragraph_format.space_after = Pt(14)
    p_key.paragraph_format.left_indent = Inches(0.25)
    p_key.paragraph_format.right_indent = Inches(0.25)
    p_key.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    r_keyh = p_key.add_run("Keywords—")
    r_keyh.font.name = 'Times New Roman'
    r_keyh.font.size = Pt(9)
    r_keyh.bold = True
    r_keyh.italic = True
    
    r_keyt = p_key.add_run(
        "Forgetting Curve, Spaced Repetition, Educational Data Mining, Random Forest Regression, Knowledge Retention, "
        "Personalized Learning Systems, Memory Stability, Computer Science Pedagogy, Community Service Project."
    )
    r_keyt.font.name = 'Times New Roman'
    r_keyt.font.size = Pt(9)

    # -------------------------------------------------------------
    # SECTION BREAK TO TWO-COLUMN LAYOUT
    # -------------------------------------------------------------
    body_section = doc.add_section(WD_SECTION.CONTINUOUS)
    body_sectPr = body_section._sectPr
    cols = body_sectPr.find(qn('w:cols'))
    if cols is None:
        cols = OxmlElement('w:cols')
        body_sectPr.append(cols)
    cols.set(qn('w:num'), '2')
    cols.set(qn('w:space'), '360') # 360 dxa = 0.25 inches spacing between columns

    # Configure margins for body section
    body_section.page_width = Inches(8.27)
    body_section.page_height = Inches(11.69)
    body_section.top_margin = Inches(0.75)
    body_section.bottom_margin = Inches(1.0)
    body_section.left_margin = Inches(0.625)
    body_section.right_margin = Inches(0.625)

    print("[INFO] Configured 2-column body section. Writing sections...")

    # Helper lambdas
    h1 = lambda title: add_ieee_heading1(doc, title)
    h2 = lambda title: add_ieee_heading2(doc, title)
    h3 = lambda title: add_ieee_heading3(doc, title)
    p = lambda text, bold_prefix=None, italic_prefix=None, space_after=3, bp=None, ip=None, sa=None: add_p(
        doc, text, bold_prefix=bold_prefix or bp, italic_prefix=italic_prefix or ip, space_after=sa if sa is not None else space_after
    )
    bullet = lambda bp=None, text="", bold_prefix=None: add_bullet_p(doc, bold_prefix or bp, text)
    eq = lambda eq_t, eq_n: add_equation_p(doc, eq_t, eq_n)

    # -------------------------------------------------------------
    # I. INTRODUCTION
    # -------------------------------------------------------------
    h1("I.   INTRODUCTION")
    p(
        "Long-term knowledge retention constitutes the bedrock of successful undergraduate computer science education. "
        "Technical engineering curricula are inherently hierarchical and cumulative: mastering advanced algorithms and complex software "
        "architectures strictly presupposes an uncompromised, accessible conceptual grasp of foundational primitives. For instance, "
        "comprehending tree traversals and dynamic programming demands an immediate, internalized intuition of recursion and memory call "
        "stacks; similarly, advanced database query optimization requires a solid understanding of relational algebra, join mechanics, and "
        "normal forms [1]. However, modern educational psychologists and cognitive scientists have repeatedly documented that human learners "
        "suffer from severe cognitive forgetting when acquired concepts are not systematically reinforced through structured temporal retrieval [2]."
    )
    p(
        "The mathematical characterization of human memory decay originated in the pioneering empirical investigations conducted by German "
        "psychologist Hermann Ebbinghaus in 1885 [1]. By systematically evaluating his own recall of nonsense syllables across varying time horizons, "
        "Ebbinghaus discovered that memory retention decays exponentially over time in the absence of active recall. Learners typically shed more than "
        "50% of newly learned conceptual material within the first 48 hours, with retention degrading to less than 20% within several weeks if no "
        "consolidation occurs. To counteract this relentless decay, cognitive science advocates distributed practice, widely known as spaced repetition [2], [3]. "
        "Spaced repetition posits that actively retrieving a memory trace at strategically expanding temporal intervals dramatically flattens the decay "
        "trajectory, exponentially increasing memory stability and facilitating permanent consolidation into long-term neocortical structures [4], [11]."
    )
    p(
        "Despite more than a century of cognitive science validation, contemporary higher education paradigms and digital Learning Management Systems "
        "(LMS) remain predominantly structured around massed practice (cramming) and static, calendar-bound examination cycles. Academic courses deliver "
        "content sequentially, conduct a localized mid-term quiz, and immediately progress to subsequent topics without providing automated, individualized "
        "guidance on when previously mastered concepts require review [12]. Students are left to heuristically self-regulate their revision schedules. "
        "Unfortunately, human self-assessment of memory decay is notoriously flawed: learners frequently suffer from the illusion of competence, mistakenly "
        "assuming that because a concept felt clear during an initial lecture or past quiz, it remains readily accessible in memory weeks later [11], [16]."
    )
    p(
        "Artificial Intelligence and Educational Data Mining (EDM) present transformative opportunities to bridge this critical pedagogical divide. "
        "By continuously analyzing empirical signals of student performance—including quiz scores, error patterns, time elapsed, and prior review history—machine "
        "learning models can quantify individual memory decay and forecast topic-level forgetting risks before cognitive failure occurs during high-stakes exams [7], [10]. "
        "This research paper introduces the design, mathematical formulation, implementation, and empirical evaluation of the AI-Based Personalized Learning "
        "Forgetfulness Analyzer. Developed as a comprehensive Community Service Project (CSP) at Kalasalingam Academy of Research and Education, this initiative "
        "aims to democratize cognitive-science-driven learning support for engineering students. The system integrates an Ebbinghaus-inspired stability model, a "
        "Random Forest Regressor, a rule-based prescriptive engine, and a lightweight web dashboard to provide students with proactive, actionable revision tasks."
    )

    # -------------------------------------------------------------
    # II. PROBLEM STATEMENT
    # -------------------------------------------------------------
    h1("II.   PROBLEM STATEMENT")
    p(
        "Undergraduate computer science students routinely demonstrate satisfactory conceptual understanding immediately following topical lectures "
        "and lab exercises, as evidenced by initial quiz and assignment grades. However, due to cognitive memory decay and the cognitive load imposed by "
        "subsequent coursework, retention degrades precipitously over subsequent weeks. Conventional digital educational environments lack the analytical "
        "capability to continuously track individual student memory decay across distinct topics. Consequently, learners experience severe knowledge gaps "
        "that emerge abruptly during semester examinations or technical placement interviews."
    )
    p(
        "Furthermore, existing flashcard applications rely entirely on subjective student self-ratings (e.g., scoring one's own recall on a scale from 1 to 5) "
        "rather than objective academic assessment metrics such as test scores, study durations, and mistake frequencies. There is an urgent, unmet need for an "
        "automated educational analytics framework that objectively models student learning metrics, predicts quantitative topic-level forgetting risks, and "
        "translates abstract retention probabilities into concrete, prescriptive daily practice quotas without placing excessive administrative burdens on students."
    )

    # -------------------------------------------------------------
    # III. OBJECTIVES
    # -------------------------------------------------------------
    h1("III.   OBJECTIVES")
    p(
        "The overarching mission of this project is to create an accessible, scientifically grounded, and computationally efficient personalized learning "
        "analyzer for technical education. The concrete research and engineering objectives of this project are defined as follows:"
    )
    bullet("Mathematical Modeling:", "Formulate a multi-parametric memory stability function extending classical Ebbinghaus exponential decay to integrate objective academic metrics, including quiz mastery, prior revision counts, study durations, and error counts.")
    bullet("Predictive Machine Learning:", "Design, train, optimize, and serialize a Scikit-learn Random Forest Regressor capable of mapping multidimensional session vectors to a continuous forgetting risk percentage with high empirical precision.")
    bullet("Prescriptive Decision Logic:", "Implement a deterministic recommendation engine that translates predicted risk tiers into concrete, actionable study directives, specifying targeted practice question quotas and urgent revision windows.")
    bullet("Intuitive 3D Dashboard Interface:", "Construct a responsive, student-centric web interface using Streamlit and custom CSS incorporating subtle 3D card elevation, hover physics, and interactive Plotly retention curves.")
    bullet("Interactive Decay Simulation:", "Develop a 'What-If' scenario simulator enabling learners to dynamically manipulate mastery and revision variables to visualize real-time shifts in their 30-day cognitive retention curves.")
    bullet("Privacy-Preserving Architecture:", "Implement local relational data persistence via SQLite, ensuring students can record and analyze their academic metrics offline without transmitting sensitive personal performance data to third-party cloud servers.")
    bullet("Rigorous System Verification:", "Conduct comprehensive unit, integration, and browser-automation testing to validate system stability, calculation accuracy, and responsive UI performance for CSP Review 2 submission.")

    # -------------------------------------------------------------
    # IV. LITERATURE SURVEY
    # -------------------------------------------------------------
    h1("IV.   LITERATURE SURVEY")
    p(
        "The challenge of optimizing human memory retention has been explored across cognitive psychology, educational data mining, and artificial "
        "intelligence for over a century. A comprehensive literature survey reveals distinct evolutionary paradigms in retention modeling and knowledge tracing."
    )
    p(
        "In 1885, Hermann Ebbinghaus published his landmark treatise on memory [1], establishing the fundamental hypothesis that memory retention decays "
        "as an exponential function of elapsed time. While Ebbinghaus proved the efficacy of distributed over massed practice, his original experiments were "
        "strictly empirical, evaluated on a single subject using arbitrary non-semantic syllables, and lacked mathematical parameters accounting for variable "
        "concept complexity, study duration, or formative assessment outcomes."
    )
    p(
        "In the 1960s and 1970s, researchers sought algorithmic methods to operationalize spaced repetition. Pimsleur (1967) proposed an exponential revision "
        "schedule for language acquisition [2], suggesting that intervals between reviews should increase exponentially (e.g., 5 seconds, 25 seconds, 2 minutes, "
        "10 minutes, 1 hour). Concurrently, Sebastian Leitner (1972) introduced the physical Leitner Box flashcard system [3], which implemented spaced "
        "repetition using physical compartments where correctly remembered cards advance to less frequently reviewed compartments and forgotten cards revert "
        "to the initial compartment."
    )
    p(
        "The advent of personal computing enabled algorithmic implementations of spaced repetition. Piotr Wozniak developed the SuperMemo series of algorithms, "
        "culminating in the widely adopted SM-2 algorithm in 1987 [4]. SM-2 computes an Easiness Factor (EF) for each item and schedules the next review "
        "interval based on the user's subjective assessment of recall difficulty scored from 0 to 5. While computationally elegant, SM-2 suffers from heavy "
        "reliance on user introspection and assumes each flashcard is an isolated atom of memory, failing to capture complex hierarchical relationships or "
        "objective assessment data [9]."
    )
    p(
        "Within the Intelligent Tutoring Systems (ITS) community, Corbett and Anderson (1994) introduced Bayesian Knowledge Tracing (BKT) [5]. BKT utilizes a "
        "Hidden Markov Model to estimate the latent probability that a student knows a specific skill based on sequential observations of correct and incorrect "
        "responses. However, standard BKT assumes that once a skill is learned, it is never forgotten—a major theoretical limitation that contradicts Ebbinghaus's "
        "findings [13]. Subsequent extensions, such as BKT with forgetting, introduced decay factors but struggled with parameter identifiability and computational complexity."
    )
    p(
        "More recently, Deep Knowledge Tracing (DKT), introduced by Piech et al. (2015) [6], applied Recurrent Neural Networks (RNNs) and Long Short-Term Memory "
        "(LSTM) networks to predict student exercise outcomes. DKT demonstrated superior predictive performance over BKT by modeling complex temporal dependencies. "
        "Nevertheless, DKT operates as a black-box model requiring tens of thousands of student interaction logs to train, rendering it impractical for "
        "individualized, lightweight, edge-based educational tools. Furthermore, DKT focuses on predicting immediate response correctness on subsequent questions "
        "rather than providing clear, explainable time-to-decay forecasts for long-term revision scheduling [14], [15]."
    )
    p(
        "In recent educational data mining research, Settles and Meeder (2016) developed the Half-Life Regression (HLR) model used by Duolingo [9], which combines "
        "the Ebbinghaus exponential decay curve with a generalized linear model to estimate memory half-life from linguistic student interactions. While effective "
        "for second-language vocabulary learning, HLR relies on large-scale crowd-sourced datasets and does not directly incorporate active study session length "
        "or multi-step diagnostic mistake profiles typical of computer science problem-solving. Table I summarizes the comparative evolution of these systems."
    )

    # TABLE I: Literature Survey
    add_table_header_caption(doc, "TABLE I", "COMPARATIVE LITERATURE SURVEY OF KNOWLEDGE TRACING AND RETENTION SYSTEMS")
    t1 = doc.add_table(rows=8, cols=4)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t1)
    
    t1_headers = ["Author / Year", "Methodology", "Main Contribution", "Inherent Limitations"]
    for i, h_text in enumerate(t1_headers):
        cell = t1.cell(0, i)
        set_cell_background(cell, "EAECEE")
        set_cell_margins(cell, top=100, bottom=100, left=100, right=100)
        p_c = cell.paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p_c.add_run(h_text)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(8.5)
        r.bold = True
        
    t1_data = [
        ("H. Ebbinghaus (1885) [1]", "Empirical nonsense syllable recall experiments", "First mathematical characterization of exponential memory decay over time.", "Single subject; non-semantic data; no multi-variable predictive modeling."),
        ("P. Pimsleur (1967) [2]", "Fixed exponential scheduling intervals", "Formalized expanding temporal intervals for auditory second-language acquisition.", "Uniform schedule for all learners; ignores individual mastery variance."),
        ("S. Leitner (1972) [3]", "Compartmentalized physical flashcard boxes", "Practical heuristic implementation of spaced repetition using physical box tiers.", "Binary card promotion/demotion; manual effort; zero mathematical modeling."),
        ("P. Wozniak (1994) [4]", "SM-2 Algorithmic Easiness Factor (EF) scaling", "Pioneered computerized spaced repetition based on item difficulty and review count.", "Relies entirely on subjective self-scoring; isolated card atoms; no study duration metric."),
        ("Corbett & Anderson (1994) [5]", "Bayesian Knowledge Tracing (BKT) via HMMs", "Probabilistic mastery tracking across sequential problem-solving attempts.", "Standard BKT assumes learning is permanent; fails to model temporal memory decay."),
        ("Piech et al. (2015) [6]", "Deep Knowledge Tracing (DKT) via LSTM Networks", "High-accuracy sequence prediction of exercise responses using deep neural nets.", "Black-box architecture; requires massive datasets; does not output explicit revision dates."),
        ("Proposed System (2026)", "Random Forest Regressor + Ebbinghaus Stability Model", "Multi-parametric forgetting risk prediction and concrete prescriptive action plans.", "Evaluated on calibrated synthetic data; requires clinical multi-semester trials.")
    ]
    
    for row_idx, data_tuple in enumerate(t1_data, start=1):
        for col_idx, cell_value in enumerate(data_tuple):
            cell = t1.cell(row_idx, col_idx)
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
            if row_idx % 2 == 1:
                set_cell_background(cell, "F8F9F9")
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT if col_idx > 0 else WD_ALIGN_PARAGRAPH.CENTER
            r = p_c.add_run(cell_value)
            r.font.name = 'Times New Roman'
            r.font.size = Pt(8)

    # -------------------------------------------------------------
    # V. RESEARCH GAP
    # -------------------------------------------------------------
    h1("V.   RESEARCH GAP")
    p(
        "A rigorous synthesis of the literature reveals several fundamental deficiencies in existing computer-aided educational and knowledge-tracing solutions:"
    )
    bullet("Absence of Multi-Parametric Academic Grounding:", "Existing consumer spaced-repetition tools (e.g., Anki, SuperMemo) evaluate memory decay almost exclusively through subjective difficulty self-ratings. They fail to ingest objective academic indicators such as structured test percentages, time invested per session, and diagnostic mistake counts.")
    bullet("Dichotomy Between Mastery and Decay in ITS:", "Intelligent Tutoring Systems predominantly prioritize skill acquisition modeling (BKT, DKT) rather than long-term skill retention. They assess whether a student can solve problem N+1 given problems 1...N, but remain blind to cognitive decay once a student departs the software.")
    bullet("Lack of Prescriptive Actionability:", "Conventional educational dashboards are purely descriptive: they show past grades or generic progress bars without translating performance into concrete, actionable study interventions (e.g., specifying exactly how many exercises to complete and on which date).")
    bullet("Heavy Computational Overhead vs. Usability:", "Deep learning models (DKT) require massive cloud training infrastructure and lack explainability, while physical Leitner methods lack mathematical precision. There is a marked absence of lightweight, transparent machine learning frameworks that run locally, protect student data privacy, and provide instant predictive feedback.")
    p(
        "The proposed AI-Based Personalized Learning Forgetfulness Analyzer directly addresses these research gaps by integrating objective academic performance "
        "signals into a non-linear stability framework, providing explainable Random Forest regression, and translating risk metrics into explicit practice quotas."
    )

    # -------------------------------------------------------------
    # VI. PROPOSED SYSTEM
    # -------------------------------------------------------------
    h1("VI.   PROPOSED SYSTEM")
    p(
        "The proposed system is an end-to-end, privacy-preserving, AI-assisted learning analytics platform designed to analyze technical topic retention, "
        "predict temporal forgetting risks, and generate prescriptive revision schedules for computer science learners. Rather than treating revision as an "
        "undifferentiated cramming session, the system operates as an intelligent co-pilot that continually evaluates a student's cognitive stability profile."
    )
    p(
        "The system workflow proceeds across five coordinated phases: Data Acquisition, Feature Transformation, Machine Learning Inference, Prescriptive Recommendation "
        "Generation, and Interactive Visual Analytics. A high-level overview of the functional data flow is represented as follows:"
    )
    p(
        "Student User ➔ Streamlit Web Interface ➔ Learning Session Acquisition ➔ Feature Engineering Pipeline ➔ Serialized Random Forest Regressor ➔ "
        "Continuous Forgetting Risk Prediction (%) ➔ Risk Tier Classification (High/Medium/Low) ➔ Prescriptive Recommendation Engine ➔ SQLite Relational Storage ➔ "
        "Reactive 3D Student Dashboard & Plotly Visualizations.",
        bold_prefix="System Operational Flow: "
    )
    p(
        "When a student completes a study session or formative quiz on a specific topic (e.g., Recursion), they log their performance metrics. The feature processing "
        "module normalizes the inputs and executes real-time inference against the trained Random Forest model. The model computes the expected forgetting risk "
        "percentage based on the learned non-linear interactions between mastery, elapsed days, and cognitive interference. If the risk exceeds critical thresholds, "
        "an immediate alert is generated on the student dashboard, accompanied by an exact question quota. The record is permanently persisted in SQLite, updating all "
        "longitudinal analytics charts in real time."
    )

    # -------------------------------------------------------------
    # VII. SYSTEM ARCHITECTURE
    # -------------------------------------------------------------
    h1("VII.   SYSTEM ARCHITECTURE")
    p(
        "The architectural design of the application follows a robust, modular, three-tier software engineering paradigm comprising the Presentation Layer, "
        "the Business and Machine Learning Logic Layer, and the Data Persistence Layer. This separation of concerns guarantees computational modularity, ease "
        "of maintenance, and local execution reliability."
    )
    h2("A. Presentation Layer (UI/UX)")
    p(
        "Constructed using Python and Streamlit, the presentation layer delivers a student-friendly, highly responsive graphical interface. Custom CSS styles "
        "are injected into the Streamlit DOM to create a modern 3D neumorphic aesthetic featuring card depth shadows, rounded corner radii (16px), subtle borders, "
        "and smooth hover elevation physics. The presentation layer hosts five primary user views: the Student Dashboard, the Session Logging Form, the Interactive "
        "Simulator, the Deep Analytics Hub, and the SQLite Record Audit Table."
    )
    h2("B. Business & Machine Learning Logic Layer")
    p(
        "This layer constitutes the algorithmic core of the application, encapsulated across four Python modules: `train_model.py`, `predict.py`, `recommendations.py`, "
        "and `database.py`. The prediction pipeline deserializes the trained Random Forest bundle using Joblib, performs input validation, computes point predictions, "
        "and generates multi-point 30-day memory decay simulations. The recommendation engine evaluates the output against clinical thresholds to synthesize tailored "
        "active recall directives."
    )
    h2("C. Data Persistence Layer")
    p(
        "The data layer utilizes an embedded SQLite3 relational database (`learning_analytics.db`). Because SQLite operates serverlessly as an in-process library, "
        "the entire application runs locally on the student's personal computer without requiring cloud database connectivity, API credentials, or remote telemetry. "
        "This local architecture guarantees absolute student privacy, eliminating third-party data tracking."
    )

    # -------------------------------------------------------------
    # VIII. DATASET AND FEATURES
    # -------------------------------------------------------------
    h1("VIII.   DATASET AND FEATURES")
    p(
        "A central requirement for training any machine learning model is the availability of robust, domain-relevant training data. In educational data mining, "
        "longitudinal human memory decay datasets tracking multi-variable student study patterns across technical undergraduate courses are exceedingly scarce, "
        "frequently confounded by uncontrolled external tutoring, or constrained by strict student privacy laws (e.g., FERPA, GDPR) [17]. To establish a standardized, "
        "theoretically validated foundation for model development, this research engineered a calibrated synthetic dataset grounded in empirical Ebbinghaus memory "
        "decay dynamics."
    )
    p(
        "It is imperative to state clearly and honestly: this dataset is synthetic and was generated mathematically to simulate realistic undergraduate learning cohorts. "
        "These results demonstrate the computational fidelity and predictive precision of the machine learning pipeline under the assumed Ebbinghaus dynamics, but "
        "do not yet constitute empirical proof of biological human memory behavior. Validating the framework against longitudinal human cohorts represents a critical "
        "future research trajectory."
    )
    p(
        "The dataset comprises 2,000 multi-topic study sessions distributed across twelve canonical undergraduate computer science subjects: Recursion, SQL JOINs, "
        "Python Functions, DBMS Normalization, Binary Search Trees, Machine Learning Fundamentals, Dynamic Programming, Operating System Deadlocks, TCP/IP Flow Control, "
        "CPU Cache Architectures, Object-Oriented Design Patterns, and Public Key Cryptography. Five predictive features are captured for each record, detailed in Table II."
    )

    # TABLE II: Feature Dictionary
    add_table_header_caption(doc, "TABLE II", "FEATURE DICTIONARY AND EMPIRICAL FEATURE IMPORTANCE RANKING")
    t2 = doc.add_table(rows=6, cols=5)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t2)
    
    t2_headers = ["Feature Identifier", "Data Type", "Operational Range", "Pedagogical Description", "Model Importance"]
    for i, h_text in enumerate(t2_headers):
        cell = t2.cell(0, i)
        set_cell_background(cell, "EAECEE")
        set_cell_margins(cell, top=80, bottom=80, left=80, right=80)
        p_c = cell.paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p_c.add_run(h_text)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(8.5)
        r.bold = True
        
    t2_data = [
        ("quiz_score", "Float (Continuous)", "0.0% – 100.0%", "Quantifies initial cognitive encoding strength and conceptual mastery on formative assessments.", "3.78% (0.0378)"),
        ("revisions_count", "Integer (Discrete)", "0 – 10 sessions", "Cumulative number of spaced review sessions previously conducted on this topic.", "29.86% (0.2986)"),
        ("days_since_last_revision", "Integer (Discrete)", "0 – 60 days", "Temporal interval elapsed since the student last actively engaged with this concept.", "65.22% (0.6522)"),
        ("study_time_mins", "Integer (Discrete)", "10 – 240 minutes", "Active duration spent studying, practicing, or reviewing during the most recent session.", "0.45% (0.0045)"),
        ("mistakes_count", "Integer (Discrete)", "0 – 15 errors", "Diagnostic count of conceptual errors, compile failures, or quiz mistakes logged in the session.", "0.69% (0.0069)")
    ]
    
    for row_idx, data_tuple in enumerate(t2_data, start=1):
        for col_idx, cell_value in enumerate(data_tuple):
            cell = t2.cell(row_idx, col_idx)
            set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
            if row_idx % 2 == 1:
                set_cell_background(cell, "F8F9F9")
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT if col_idx != 1 and col_idx != 4 else WD_ALIGN_PARAGRAPH.CENTER
            r = p_c.add_run(cell_value)
            r.font.name = 'Times New Roman'
            r.font.size = Pt(8)

    # -------------------------------------------------------------
    # IX. MATHEMATICAL MODEL
    # -------------------------------------------------------------
    h1("IX.   MATHEMATICAL MODEL")
    p(
        "To establish a rigorous computational bridge between empirical cognitive psychology and machine learning, this project implements a customized "
        "mathematical formulation inspired by Hermann Ebbinghaus's exponential forgetting curve. It must be explicitly emphasized that this formulation is not "
        "Ebbinghaus's original historical equation (which relied solely on elapsed time for arbitrary nonsense syllables), but an Ebbinghaus-inspired engineering "
        "adaptation specifically developed to incorporate multi-variable educational metrics."
    )
    p(
        "In our theoretical formulation, the probability of cognitive retention R(t) at elapsed time t (expressed in days since the most recent revision) "
        "is governed by an exponential decay function:"
    )
    eq("R(t) = exp(-t / S)", "1")
    p(
        "where t ≥ 0 represents the elapsed time in days, and S denotes the latent Memory Stability Index. Memory stability S represents the half-life of the "
        "memory trace—specifically, the number of days required for retention to degrade to 1/e (approximately 36.8%) in the absence of further review [4], [9]. "
        "In classical theory, S is treated as a fixed constant. In our applied framework, memory stability S is dynamically modeled as a composite non-linear "
        "function of four interacting academic signals: prior revision frequency, initial quiz mastery, session duration, and diagnostic error counts:"
    )
    eq("S = max( 2.0,  (9.0 + 17.0 · r) · (q / 100)^1.05 · (d / 60)^0.18 · exp(-0.045 · m) )", "2")
    p(
        "where the individual variables and mathematical exponents are defined and pedagogically justified as follows:"
    )
    bullet("Revisions Component (r):", "r represents the cumulative prior revision count. The linear term (9.0 + 17.0 · r) models the dramatic stabilizing effect of spaced repetitions documented in cognitive neuroscience [2], [11]. The baseline stability is established at 9.0 days for an unrevised topic, while each additional spaced review expands the stability factor by 17.0 days, directly reflecting the flattening of the forgetting curve.")
    bullet("Quiz Mastery Component (q):", "q ∈ [0, 100] denotes the student's percentage score on formative assessments. The normalized term (q / 100)^1.05 acts as a mastery multiplier. The super-linear exponent 1.05 reflects the finding that solid initial encoding (scores > 80%) yields disproportionately durable memory traces, whereas low scores drastically truncate stability.")
    bullet("Study Duration Component (d):", "d represents the active study duration in minutes, normalized against a standard 60-minute reference session. The sub-linear exponent 0.18 captures cognitive diminishing returns: spending 120 minutes rather than 60 minutes bolsters retention stability, but does not double it due to cognitive fatigue and attention limits [16].")
    bullet("Error Interference Penalty (m):", "m represents the number of mistakes logged during problem-solving. The exponential term exp(-0.045 · m) enforces a progressive penalty on stability. In computer science education, mistakes reflect misconceptions and cognitive interference; each mistake steadily degrades stability until resolved through active feedback.")
    bullet("Lower Stability Bound:", "The outer max(2.0, ·) function guarantees that memory stability cannot fall below a baseline threshold of 2.0 days, ensuring mathematical stability and avoiding division-by-zero singularities.")
    p(
        "Once retention probability R(t) is computed from (1) and (2), the continuous Forgetting Risk Percentage F(t) is defined as the complementary probability "
        "scaled to a standard percentage metric:"
    )
    eq("F(t) = 100 · (1.0 - R(t))", "3")
    p(
        "To introduce realistic human behavioral variance into the training dataset, Gaussian educational noise ε ~ N(0, σ² = 2.25) was added to the ground-truth "
        "risk calculation and clipped to the closed interval [0.0%, 100.0%]. This mathematical formulation provides the ground-truth target variable upon which our "
        "machine learning regression architecture is trained."
    )

    # -------------------------------------------------------------
    # X. MACHINE LEARNING MODEL
    # -------------------------------------------------------------
    h1("X.   MACHINE LEARNING MODEL")
    p(
        "While the mathematical formulations defined in (1)–(3) describe the theoretical relationship between study variables and retention, real-world educational "
        "environments require an adaptive machine learning architecture capable of generalizing across noisy, non-linear student interaction patterns without "
        "relying on rigid closed-form equations during inference [7], [10]."
    )
    h2("A. Model Selection: Random Forest Regressor")
    p(
        "A Random Forest Regressor [7] was selected as the core predictive model. Random Forest is an ensemble meta-estimator that fits an array of randomized, "
        "decorrelated decision trees on bootstrap subsamples of the dataset and aggregates their individual predictions through ensemble averaging. Regression was "
        "specifically chosen over discrete classification because forgetting is fundamentally a continuous temporal process; predicting a continuous percentage "
        "(e.g., 82.8% risk) provides nuanced diagnostic granularity that discrete class labels ('High') cannot convey."
    )
    p(
        "Random Forest offers decisive advantages for educational analytics:"
    )
    bullet("Non-Linear Interaction Capture:", "Decision tree splits naturally capture complex multi-feature interactions, such as the compounding hazard when high elapsed days coincide with low quiz scores and high mistake counts.")
    bullet("Resistance to Overfitting:", "Through bootstrap aggregation (bagging) and randomized feature subspace selection at each node split, Random Forest minimizes variance and resists overfitting to noise in educational logs.")
    bullet("Robustness to Collinearity:", "The model gracefully handles correlated features (e.g., quiz score and mistake count) without requiring aggressive dimensionality reduction.")
    bullet("Transparent Feature Importance:", "Gini impurity / mean squared error reduction provides transparent, interpretable feature importance rankings, satisfying ethical demands for explainable AI in education.")
    h2("B. Model Hyperparameters and Optimization")
    p(
        "Through empirical grid search and five-fold cross-validation on the 2,000-sample dataset, the optimal Random Forest architecture was parameterized as follows:"
    )
    bullet("Number of Estimators (n_estimators):", "150 decision trees, providing an optimal balance between ensemble variance reduction and fast runtime execution.")
    bullet("Maximum Tree Depth (max_depth):", "12 levels, preventing individual trees from memorizing localized sample noise while capturing intricate feature interactions.")
    bullet("Minimum Samples Split (min_samples_split):", "4 samples required to split an internal node.")
    bullet("Minimum Samples Leaf (min_samples_leaf):", "2 samples required at a terminal leaf node.")
    bullet("Splitting Criterion:", "Squared error (Mean Squared Error reduction).")
    h2("C. Model Serialization and Runtime Inference")
    p(
        "The trained model pipeline, along with feature name schemas and evaluation metrics, was serialized to disk using Joblib (`models/forgetting_model.pkl`). "
        "At runtime, the Streamlit application loads the serialized bundle into memory using a cached loader pattern (`@st.cache_resource`). Single-instance inference "
        "executes in under 2.5 milliseconds on standard commodity hardware, enabling instant user feedback without noticeable latency."
    )

    # -------------------------------------------------------------
    # XI. RISK CLASSIFICATION
    # -------------------------------------------------------------
    h1("XI.   RISK CLASSIFICATION")
    p(
        "To convert continuous forgetting risk percentages into intuitive, actionable guidance for undergraduate students, the system defines three distinct "
        "risk tiers, as detailed in Table III. The threshold boundaries were established in alignment with cognitive spacing literature [4], [11]."
    )

    # TABLE III: Risk Classification
    add_table_header_caption(doc, "TABLE III", "FORGETTING RISK TIERS, PEDAGOGICAL INTERPRETATION, AND PRESCRIBED ACTION QUOTAS")
    t3 = doc.add_table(rows=4, cols=4)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t3)
    
    t3_headers = ["Risk Tier", "Risk Range", "Cognitive Interpretation", "Prescribed Action & Review Quota"]
    for i, h_text in enumerate(t3_headers):
        cell = t3.cell(0, i)
        set_cell_background(cell, "EAECEE")
        set_cell_margins(cell, top=80, bottom=80, left=80, right=80)
        p_c = cell.paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p_c.add_run(h_text)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(8.5)
        r.bold = True
        
    t3_data = [
        ("HIGH RISK", "≥ 70.0%", "Critical memory trace decay. The concept is in imminent danger of complete retrieval failure during technical recall.", "Immediate revision today. Reread core principles (25 mins); solve 10–12 targeted active-recall problems; analyze logged errors."),
        ("MEDIUM RISK", "40.0% – 69.9%", "Moderate decay observed. Conceptual grasp remains accessible but retrieval latency and error susceptibility are rising.", "Revise within 48 hours. Conduct a 15-minute concept review; solve 5–6 moderate-difficulty active practice questions."),
        ("LOW RISK", "< 40.0%", "Strong retention stability. Conceptual encoding is robust, and the memory trace remains resilient to temporal decay.", "Continue normal revision schedule. Conduct a light 10-minute recap in 5–7 days; shift active study focus to high-risk topics.")
    ]
    
    for row_idx, data_tuple in enumerate(t3_data, start=1):
        for col_idx, cell_value in enumerate(data_tuple):
            cell = t3.cell(row_idx, col_idx)
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
            if row_idx == 1:
                set_cell_background(cell, "FADBD8") # Light Red
            elif row_idx == 2:
                set_cell_background(cell, "FCF3CF") # Light Amber
            else:
                set_cell_background(cell, "D5F5E3") # Light Green
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER if col_idx <= 1 else WD_ALIGN_PARAGRAPH.LEFT
            r = p_c.add_run(cell_value)
            r.font.name = 'Times New Roman'
            r.font.size = Pt(8)
            if col_idx == 0:
                r.bold = True

    p(
        "In addition to percentage thresholds, the system incorporates compound emergency trigger logic: regardless of the raw risk percentage, a topic is flagged "
        "as requiring immediate same-day revision if elapsed days exceed 14 with a quiz score below 70%, or if logged mistakes exceed 5 with elapsed days ≥ 7. "
        "This heuristic safeguards students against deceptive low-risk predictions resulting from incomplete logging."
    )

    # -------------------------------------------------------------
    # XII. SYSTEM MODULES
    # -------------------------------------------------------------
    h1("XII.   SYSTEM MODULES")
    p(
        "The application architecture encapsulates five specialized functional modules, seamlessly accessible through the Streamlit sidebar navigation:"
    )
    h2("A. Module 1: Student Dashboard")
    p(
        "The primary executive overview displays the authenticated student profile (Renga Pandi, Register Number: 9924037003, 3rd Year / 5th Semester, "
        "9924037003@klu.ac.in), an overall composite Learning Score, and summary metric cards indicating Total Topics, High-Risk Topics, Medium-Risk Topics, "
        "Low-Risk Topics, and Topics Requiring Revision Today. Below the metrics, an urgent alert banner dynamically highlights high-risk topics, presenting "
        "elevated 3D cards with days elapsed, scores, error tallies, and prescribed revision actions. Fig. 1 illustrates the executive dashboard interface."
    )
    add_figure_with_caption(doc, "dashboard_final.png", "Fig. 1.", "Executive Student Dashboard displaying composite learning score, risk distribution cards, urgent review alerts, and topic comparisons.")

    h2("B. Module 2: Log Learning Session")
    p(
        "The data ingestion interface provides intuitive controls for logging study events. Students select or type a subject and topic, and adjust sliders "
        "for quiz mastery (0%–100%), prior revisions (0–10), days elapsed (0–60), study duration (10–240 mins), and mistake counts (0–15). As the student modifies "
        "the inputs, a live AI Analysis Preview card dynamically computes and displays the predicted risk percentage, retention probability, risk tier badge, "
        "action plan, and a mini 30-day projected trajectory. Submitting the form commits the record to SQLite with celebration animations. Fig. 2 depicts this workflow."
    )
    add_figure_with_caption(doc, "input_form_final.png", "Fig. 2.", "Learning session logging interface featuring multi-parameter input sliders, valid submit button, and live AI prediction preview.")

    h2("C. Module 3: AI Risk Predictor and Simulator")
    p(
        "A dedicated 'What-If' educational sandbox allows students to explore how altering study habits impacts memory decay. Students adjust scenario parameters "
        "and observe multi-curve Plotly graphs comparing their current baseline trajectory against an augmented scenario with +1 additional revision (dashed blue curve) "
        "and a target mastery scenario at 85% quiz score (dotted green curve). A 50% forgetting threshold line provides immediate visual insight into how spaced "
        "repetition flattens the curve. Fig. 3 shows the simulator view."
    )
    add_figure_with_caption(doc, "simulator_final.png", "Fig. 3.", "Interactive Ebbinghaus Memory Decay Simulator comparing baseline retention against spaced repetition and target mastery trajectories.")

    h2("D. Module 4: Deep Analytics and Insights")
    p(
        "The analytics module delivers multi-dimensional diagnostic charts powered by Plotly: (1) an Ebbinghaus scatter matrix plotting Forgetting Risk versus "
        "Days Elapsed with bubble size mapped to mistake frequency; (2) a horizontal bar chart of average risk aggregated by academic subject; (3) a revision boxplot "
        "illustrating variance reduction across repetition tiers; and (4) a study time versus quiz mastery bubble plot."
    )
    p(
        "Upon submitting an empirical learning log, the system instantly evaluates the feature vector and renders the AI Prediction Result card. "
        "Fig. 4 illustrates this live inference result for a high-risk topic (Recursion, 82.1% forgetting risk) alongside the targeted revision recommendation."
    )
    add_figure_with_caption(doc, "form_submission_success.png", "Fig. 4.", "AI inference outcome and personalized revision recommendation generated upon logging a learning session for Recursion (82.1% High Risk).")

    h2("E. Module 5: Study Records Database & Audit Logs")
    p(
        "This administrative interface provides a structured tabular view of all historical learning records, predictions, and recommendations stored in SQLite. "
        "Students can inspect record IDs, sort across performance columns, delete erroneous entries, or trigger a clean sample data reset."
    )

    # -------------------------------------------------------------
    # XIII. IMPLEMENTATION
    # -------------------------------------------------------------
    h1("XIII.   IMPLEMENTATION")
    p(
        "The system implementation utilizes modern, high-performance Python libraries. Python 3.13 serves as the foundational runtime environment. Streamlit 1.51 "
        "provides the reactive frontend web framework. Custom CSS styling establishes the 3D neumorphic aesthetic without external JavaScript dependencies. "
        "Scikit-learn 1.9 powers the Random Forest regression pipeline, Joblib 1.5 handles model serialization and deserialization, Pandas 2.3 and NumPy 2.3 perform "
        "vectorized feature transformations, Plotly 7.1 renders interactive SVG/WebGL charts, and Python's built-in `sqlite3` driver handles relational persistence."
    )
    p(
        "A critical engineering requirement resolved during implementation involved the Streamlit form submission API. In Streamlit 1.51, form submission requires "
        "`st.form_submit_button(label, width='stretch', type='primary')` inside the `st.form()` context manager rather than deprecated or invalid aliases. "
        "This standard was strictly enforced across the codebase, ensuring flawless form submission and immediate database persistence."
    )

    # -------------------------------------------------------------
    # XIV. DATABASE DESIGN
    # -------------------------------------------------------------
    h1("XIV.   DATABASE DESIGN")
    p(
        "The SQLite database architecture (`data/learning_analytics.db`) is structured as a fully normalized relational schema consisting of four primary tables, "
        "enforcing referential integrity and cascade deletion rules, as summarized in Table IV."
    )

    # TABLE IV: Database Schema
    add_table_header_caption(doc, "TABLE IV", "RELATIONAL DATABASE SCHEMA ARCHITECTURE AND ENTITY RELATIONSHIPS")
    t4 = doc.add_table(rows=5, cols=5)
    t4.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t4)
    
    t4_headers = ["Table Name", "Primary Key", "Foreign Keys", "Key Attributes", "Functional Description"]
    for i, h_text in enumerate(t4_headers):
        cell = t4.cell(0, i)
        set_cell_background(cell, "EAECEE")
        set_cell_margins(cell, top=80, bottom=80, left=80, right=80)
        p_c = cell.paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p_c.add_run(h_text)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(8.5)
        r.bold = True
        
    t4_data = [
        ("students", "student_id (TEXT)", "None", "name, email, semester, created_at", "Stores unique student registration profile and demographic metadata."),
        ("learning_records", "record_id (INTEGER)", "student_id → students", "subject, topic, quiz_score, revisions_count, days_since_last_revision, study_time_mins, mistakes_count", "Captures raw quantitative study session parameters logged by the student."),
        ("predictions", "prediction_id (INTEGER)", "record_id → learning_records (CASCADE)", "forgetting_risk_pct, risk_level, requires_immediate_revision, predicted_at", "Persists model inference outputs, risk tiers, and emergency revision flags."),
        ("recommendations", "recommendation_id (INTEGER)", "record_id → learning_records (CASCADE)", "recommendation_text, action_plan, target_questions, urgency_days, created_at", "Stores tailored prescriptive study tasks, question quotas, and revision timelines.")
    ]
    
    for row_idx, data_tuple in enumerate(t4_data, start=1):
        for col_idx, cell_value in enumerate(data_tuple):
            cell = t4.cell(row_idx, col_idx)
            set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
            if row_idx % 2 == 1:
                set_cell_background(cell, "F8F9F9")
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT if col_idx != 0 and col_idx != 1 else WD_ALIGN_PARAGRAPH.CENTER
            r = p_c.add_run(cell_value)
            r.font.name = 'Times New Roman'
            r.font.size = Pt(8)

    # -------------------------------------------------------------
    # XV. RESULTS AND DISCUSSION
    # -------------------------------------------------------------
    h1("XV.   RESULTS AND DISCUSSION")
    p(
        "To rigorously evaluate system efficacy and verify that predictions align with cognitive science expectations, the system was initialized with a benchmark "
        "curriculum of canonical computer science topics for student Renga Pandi (Register Number: 9924037003). Table V presents the empirical demonstration results."
    )

    # Demonstration results discussion
    p(
        "The empirical findings demonstrate strong pedagogical validity:"
    )
    bullet("Recursion (High Risk, 82.8%):", "With 18 days elapsed since the last revision, an initial quiz score of 54%, only 1 prior review, and 6 logged mistakes, memory stability collapsed. The model correctly classified the topic as High Risk, triggering the exact prescription: 'Revise Recursion today and practice 10 questions.'")
    bullet("Dynamic Programming (Critical High Risk, 99.8%):", "Representing zero prior revisions and 24 days elapsed with 7 mistakes, the memory trace suffered complete deterioration, accurately flagged for urgent same-day remediation.")
    bullet("SQL JOIN (Medium Risk, 46.0%):", "With 10 days elapsed, a respectable 72% quiz score, 1 prior review, and 3 mistakes, retention hovered in the moderate transition zone. The prescription scheduled review within 48 hours with 5 targeted queries, preventing transition to high risk.")
    bullet("Python Functions (Low Risk, 3.4%):", "Benefiting from 4 prior spaced revisions, a 94% quiz score, 0 mistakes, and only 2 days elapsed, stability remained robust, advising the student to maintain their normal schedule and conserve cognitive bandwidth for high-risk subjects.")

    # -------------------------------------------------------------
    # XVI. MODEL PERFORMANCE
    # -------------------------------------------------------------
    h1("XVI.   MODEL PERFORMANCE")
    p(
        "The Random Forest Regressor was evaluated on a 20% held-out test partition (400 samples) extracted from the 2,000-sample dataset using a fixed random seed. "
        "The quantitative evaluation metrics are summarized below:"
    )
    bullet("Coefficient of Determination (R²):", "0.9903 (99.03% of retention risk variance explained by the model).")
    bullet("Mean Absolute Error (MAE):", "2.13% (average deviation between predicted risk and ground truth is only 2.13 percentage points).")
    bullet("Root Mean Squared Error (RMSE):", "2.90% (confirming tight error bounds without large outlier anomalies).")
    p(
        "A vital academic distinction must be articulated: R² represents the proportion of variance in the dependent variable explained by the regression model; "
        "it MUST NOT be referred to as '99% classification accuracy.' Conflating regression R² with classification accuracy is statistically invalid. Furthermore, "
        "because these metrics reflect evaluation on a mathematically generated Ebbinghaus dataset, near-perfect R² scores are expected. When deployed with human "
        "learners whose forgetting behaviors exhibit physiological and psychological noise, real-world R² values are anticipated to range between 0.70 and 0.85."
    )

    # -------------------------------------------------------------
    # XVII. TESTING
    # -------------------------------------------------------------
    h1("XVII.   TESTING")
    p(
        "Verification and validation were conducted using automated integration scripts (`test_app.py`) and Selenium headless Chrome browser automation "
        "(`test_form_submission.py`). Table V summarizes the execution test matrix."
    )

    # TABLE V: Test Case Table
    add_table_header_caption(doc, "TABLE V", "VERIFICATION AND VALIDATION TEST EXECUTION MATRIX")
    t5 = doc.add_table(rows=7, cols=5)
    t5.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t5)
    
    t5_headers = ["Test ID", "Target Module", "Input Test Vector", "Expected Behavioral Output", "Actual Status"]
    for i, h_text in enumerate(t5_headers):
        cell = t5.cell(0, i)
        set_cell_background(cell, "EAECEE")
        set_cell_margins(cell, top=80, bottom=80, left=80, right=80)
        p_c = cell.paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p_c.add_run(h_text)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(8.5)
        r.bold = True
        
    t5_data = [
        ("TC-01", "Web Server", "HTTP GET http://localhost:8501", "HTTP 200 OK; valid HTML payload (>1500 bytes); title tag present.", "PASSED (100%)"),
        ("TC-02", "ML Prediction", "Score: 54%, Rev: 1, Days: 18, Mistakes: 6 (Recursion)", "Forgetting Risk ~82.8%; High Risk tier; immediate revision today flag True.", "PASSED (100%)"),
        ("TC-03", "ML Prediction", "Score: 72%, Rev: 1, Days: 10, Mistakes: 3 (SQL JOIN)", "Forgetting Risk ~46.0%; Medium Risk tier; 48-hour revision directive.", "PASSED (100%)"),
        ("TC-04", "ML Prediction", "Score: 94%, Rev: 4, Days: 2, Mistakes: 0 (Python Functions)", "Forgetting Risk ~3.4%; Low Risk tier; maintain normal schedule directive.", "PASSED (100%)"),
        ("TC-05", "Database Insertion", "Insert complete record for 'Graph Algorithms (Dijkstra)'", "Atomically committed across learning_records, predictions, and recommendations.", "PASSED (100%)"),
        ("TC-06", "Browser Form Submit", "Selenium click on '🚀 Analyze & Save to Database'", "Form submit button triggers rerun; success alert banner renders; DB count increments.", "PASSED (100%)")
    ]
    
    for row_idx, data_tuple in enumerate(t5_data, start=1):
        for col_idx, cell_value in enumerate(data_tuple):
            cell = t5.cell(row_idx, col_idx)
            set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
            if row_idx % 2 == 1:
                set_cell_background(cell, "F8F9F9")
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER if col_idx == 0 or col_idx == 4 else WD_ALIGN_PARAGRAPH.LEFT
            r = p_c.add_run(cell_value)
            r.font.name = 'Times New Roman'
            r.font.size = Pt(8)
            if col_idx == 4:
                r.bold = True

    # -------------------------------------------------------------
    # XVIII. ADVANTAGES
    # -------------------------------------------------------------
    h1("XVIII.   ADVANTAGES")
    p(
        "The developed framework delivers decisive educational, computational, and practical benefits:"
    )
    bullet("Proactive Cognitive Intervention:", "Shifts educational support from reactive post-exam remediation to proactive pre-forgetting intervention.")
    bullet("Objective Multi-Factor Modeling:", "Ingests objective academic performance indicators rather than relying on unreliable student self-assessments.")
    bullet("Prescriptive Practice Quotas:", "Provides concrete, actionable practice tasks rather than passive, uninformative risk scores.")
    bullet("Zero-Latency Edge Execution:", "Lightweight Random Forest architecture runs entirely on personal laptops with sub-3ms inference latency.")
    bullet("Complete Student Data Privacy:", "Operates offline using SQLite, eliminating risk of student performance data harvesting by external cloud services.")

    # -------------------------------------------------------------
    # XIX. LIMITATIONS
    # -------------------------------------------------------------
    h1("XIX.   LIMITATIONS")
    p(
        "To maintain academic integrity, several limitations of the current implementation must be transparently acknowledged:"
    )
    bullet("Synthetic Dataset Dependency:", "The model was trained on mathematically generated Ebbinghaus data. While mathematically consistent, human memory is inherently noisier and subject to biological variability that synthetic data cannot fully reproduce.")
    bullet("Omission of Affective and Physiological States:", "The model does not currently measure sleep quality, cognitive fatigue, emotional stress, or learner motivation, all of which significantly influence memory consolidation [16].")
    bullet("Uniform Topic Complexity Assumption:", "The model currently assumes homogeneous intrinsic cognitive load across topics within a subject, whereas recursion inherently imposes higher intrinsic cognitive load than linear structures.")
    bullet("Short-Term Evaluation Horizon:", "The current verification spans immediate test scenarios; longitudinal multi-semester tracking of real students is required to measure cumulative GPA impact.")

    # -------------------------------------------------------------
    # XX. ETHICAL AND PRIVACY CONSIDERATIONS
    # -------------------------------------------------------------
    h1("XX.   ETHICAL AND PRIVACY CONSIDERATIONS")
    p(
        "Deploying artificial intelligence in educational contexts necessitates strict adherence to ethical and responsible AI guidelines [26]. "
        "A central ethical design decision in this project is that the Forgetting Risk Metric is strictly framed as a supportive pedagogical reminder, "
        "NEVER as an evaluative judgment of intellectual capability or academic potential. The application explicitly reminds students that forgetting "
        "is a universal, biological cognitive property common to all human beings, not an individual shortcoming. Furthermore, because all data is stored "
        "exclusively in local SQLite tables on the student's personal machine, no institutional surveillance or profiling can occur."
    )

    # -------------------------------------------------------------
    # XXI. FUTURE SCOPE
    # -------------------------------------------------------------
    h1("XXI.   FUTURE SCOPE")
    p(
        "Future research trajectories aim to advance the system along several dimensions:"
    )
    bullet("Empirical Cohort Trials:", "Deploying the analyzer across 100+ undergraduate engineering students over a full 16-week semester to collect real human forgetting logs and recalibrate model weights.")
    bullet("Automated Mobile & Push Notifications:", "Developing cross-platform mobile alerts and WhatsApp API bots to deliver urgent revision reminders directly to students' mobile devices on scheduled review mornings.")
    bullet("Educator Diagnostic Dashboard:", "Constructing an aggregated, anonymized instructor portal allowing course professors to identify which topics (e.g., Recursion) exhibit cohort-wide memory decay, enabling timely in-class review lectures.")
    bullet("Deep Knowledge Tracing Hybridization:", "Exploring hybrid architectures combining Deep Knowledge Tracing (DKT) recurrent neural networks with Ebbinghaus decay formulas.")
    bullet("Topic Dependency Graph Modeling:", "Integrating directed acyclic knowledge graphs (DAGs) to model prerequisite relationships, ensuring prerequisite concepts are revised prior to dependent advanced concepts.")

    # -------------------------------------------------------------
    # XXII. CONCLUSION
    # -------------------------------------------------------------
    h1("XXII.   CONCLUSION")
    p(
        "In this research, we designed, implemented, and validated the AI-Based Personalized Learning Forgetfulness Analyzer, an intelligent educational analytics "
        "framework developed for Community Service Project Review 2 at Kalasalingam Academy of Research and Education. By synthesizing Hermann Ebbinghaus's cognitive "
        "forgetting curve with modern Random Forest regression, the system bridges the gap between theoretical memory research and practical computer science education. "
        "The model accurately predicts continuous forgetting risks from objective academic signals (R² = 0.9903, MAE = 2.13% on synthetic benchmarks), successfully "
        "prescribing targeted practice quotas for high-risk topics such as Recursion and Dynamic Programming while maintaining low-risk topics on sustainable maintenance. "
        "With a modern 3D-styled Streamlit interface, interactive decay simulations, and privacy-preserving SQLite persistence, this project establishes a scalable, "
        "ethical foundation for personalized, AI-augmented self-directed learning."
    )

    # -------------------------------------------------------------
    # REFERENCES
    # -------------------------------------------------------------
    h1("REFERENCES")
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
        "[26] C. O'Neil, Weapons of Math Destruction: How Big Data Increases Inequality and Threatens Democracy. New York, NY, USA: Crown Publishing Group, 2016."
    ]
    
    for ref_str in refs:
        p_ref = doc.add_paragraph()
        p_ref.paragraph_format.space_before = Pt(1)
        p_ref.paragraph_format.space_after = Pt(2)
        p_ref.paragraph_format.line_spacing = 1.02
        p_ref.paragraph_format.left_indent = Inches(0.18)
        p_ref.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r_ref = p_ref.add_run(ref_str)
        r_ref.font.name = 'Times New Roman'
        r_ref.font.size = Pt(8)

    print(f"[INFO] Saving complete document to {OUTPUT_FILE}...")
    doc.save(OUTPUT_FILE)
    doc.save(ALT_OUTPUT_FILE)
    print(f"[SUCCESS] Complete IEEE Research Paper created at: {OUTPUT_FILE}")
    print(f"[SUCCESS] Also updated baseline at: {ALT_OUTPUT_FILE}")
    print(f"[INFO] File size: {os.path.getsize(OUTPUT_FILE)} bytes")

if __name__ == "__main__":
    build_paper()
