"""
Generator script for CSP Review 2 Presentation & Viva Notes:
AI-Based Personalized Learning Forgetfulness Analyzer
Authors: Renga Pandi, Badusha K.S, Aiden Vinod, Solaman Shaji
Department of Computer Science and Engineering, Kalasalingam Academy of Research and Education
Target: Comprehensive slide-by-slide speaker notes, viva Q&A guide, and evaluation defense points.
Output: CSP_Review_2_Presentation_Notes.docx
"""

import os
import sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

sys.stdout.reconfigure(encoding='utf-8')

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_FILE = os.path.join(BASE_DIR, "CSP_Review_2_Presentation_Notes.docx")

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

def build_notes():
    doc = docx.Document()
    
    # Page setup - A4 size
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    
    # Styles
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Calibri'
    normal_style.font.size = Pt(10.5)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(4)

    # Document Header / Title
    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t = p_t.add_run("CSP REVIEW 2 — PRESENTATION & VIVA PREPARATION NOTES\n")
    r_t.font.name = 'Calibri'
    r_t.font.size = Pt(20)
    r_t.bold = True
    r_t.font.color.rgb = RGBColor(15, 34, 64)

    r_sub = p_t.add_run("AI-Based Personalized Learning Forgetfulness Analyzer\n")
    r_sub.font.name = 'Calibri'
    r_sub.font.size = Pt(14)
    r_sub.bold = True
    r_sub.font.color.rgb = RGBColor(37, 99, 235)

    r_meta = p_t.add_run("Team Members: Renga Pandi (9924037003) | Badusha K.S (9924037002) | Aiden Vinod (9924037001) | Solaman Shaji (9924037006)\nDepartment of Computer Science and Engineering | Kalasalingam Academy of Research and Education")
    r_meta.font.name = 'Calibri'
    r_meta.font.size = Pt(9.5)
    r_meta.font.color.rgb = RGBColor(100, 116, 139)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # Executive Summary Card
    callout = doc.add_table(rows=1, cols=1)
    callout.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_cell = callout.cell(0, 0)
    set_cell_background(c_cell, "F1F5F9")
    set_cell_margins(c_cell, top=100, bottom=100, left=150, right=150)
    set_table_borders(callout, color="CBD5E1")
    
    p_c = c_cell.paragraphs[0]
    rc_h = p_c.add_run("🎯 CRITICAL OBJECTIVE FOR REVIEW 2 VIVA:\n")
    rc_h.bold = True
    rc_h.font.size = Pt(11)
    rc_h.font.color.rgb = RGBColor(15, 34, 64)
    rc_b = p_c.add_run(
        "Review 1 was conceptual ('We propose to build this system'). Review 2 must firmly establish that the proposed system is "
        "COMPLETELY IMPLEMENTED, OPERATIONAL, TESTED, AND DEMONSTRATED. Emphasize actual software modules, live user interactions, "
        "real-time ML inference, persistent SQLite database storage, test verification tables, and the comprehensive 9-page IEEE research paper deliverable."
    )
    rc_b.font.size = Pt(10)
    rc_b.font.color.rgb = RGBColor(51, 65, 85)

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # Slide by Slide Detailed Notes
    slides_data = [
        (
            1, "Title Slide", "All Team Members", "45 Seconds",
            "Introduce the project title, team members, department, and set an authoritative technical tone.",
            [
                "Good morning, respected professors and evaluation committee members.",
                "We are here to present our Community Service Project Review 2 on the 'AI-Based Personalized Learning Forgetfulness Analyzer'.",
                "Our team comprises Renga Pandi (Team Lead and ML Pipeline), Badusha K.S (Frontend Architecture), Aiden Vinod (Database and SQLite Engine), and Solaman Shaji (Testing and Quality Assurance).",
                "While Review 1 focused on conceptual formulation, Review 2 demonstrates our completed, fully functioning software implementation, empirical testing, and formal IEEE documentation."
            ],
            "Point out the subtitle clearly: 'Review 2 — Technical Implementation, Testing & Verification'.",
            "Why is this a Community Service Project (CSP)?",
            "This project addresses academic distress and memory retention decay among engineering undergraduates, helping students systematically prioritize weak topics and reduce exam anxiety through automated, scientifically grounded revision quotas."
        ),
        (
            2, "Problem Statement", "Renga Pandi", "60 Seconds",
            "Explain the psychological reality of memory decay, the failure of static revision schedules, and the illusion of competence.",
            [
                "In computer science education, knowledge is strictly cumulative: mastering dynamic programming requires mastering recursion; optimizing complex SQL queries requires understanding normalization and relational joins.",
                "However, human memory exhibits rapid cognitive decay. As established by Hermann Ebbinghaus, learners lose 50% to 70% of newly learned technical details within 48 to 72 hours without spaced review.",
                "Currently, students rely on rigid calendar schedules or last-minute cramming. Well-understood topics are redundantly over-revised, while fragile topics decay completely before exams.",
                "Learners suffer from an 'illusion of competence'—assuming a past quiz pass guarantees long-term retention. Our system solves this by predicting topic-level forgetting risk and prescribing concrete revision quotas."
            ],
            "Emphasize the bottom takeaway quote: 'Therefore, the project aims to estimate topic-level forgetting risk and recommend when revision should be performed.'",
            "How does your problem statement differ from a general flashcard app?",
            "Flashcard apps like Anki use binary recall (pass/fail) on isolated cards. Our system operates at the multi-topic curriculum level, integrating quiz scores, study duration, past revisions, and mistake counts to predict topic-level risk and prescribe actionable practice problem quotas."
        ),
        (
            3, "Project Objectives & Implementation Status", "Badusha K.S", "60 Seconds",
            "Prove that every proposed objective has been successfully realized in working software.",
            [
                "For Review 2, our primary milestone was transitioning all five foundational objectives into verified, working software.",
                "Objective 1: Multi-factor learning retention estimation based on cognitive signals — Implemented and Tested.",
                "Objective 2: AI forgetting risk prediction engine utilizing Random Forest regression — Implemented and Tested.",
                "Objective 3: Actionable 3-tier risk stratification (High, Medium, Low) with emergency triggers — Implemented and Operational.",
                "Objective 4: Personalized revision quota generation prescribing targeted question counts — Implemented and Operating.",
                "Objective 5: An interactive 3D web application with memory decay simulation and analytics — Implemented and Demonstrated live."
            ],
            "Highlight the green checkmarks: '✓ Implemented & Tested' on each card.",
            "Are all objectives fully working right now?",
            "Yes, professors. Every single objective corresponds to a working code module in app.py and our src/ packages, backed by our SQLite database and trained Random Forest model weights."
        ),
        (
            4, "System Architecture and Workflow", "Aiden Vinod", "75 Seconds",
            "Walk through the end-to-end data pipeline from user input to dashboard update.",
            [
                "Our system architecture is structured into a streamlined, high-performance 5-stage pipeline.",
                "First, the Learner Interaction stage collects student activity via an intuitive Streamlit interface.",
                "Second, the Feature Processing pipeline normalizes five cognitive parameters and calculates our vectorized memory stability index.",
                "Third, the Machine Learning Engine feeds this feature vector into our serialized Random Forest Regressor to compute continuous forgetting risk (0% to 100%).",
                "Fourth, the Prescriptive Engine classifies the topic into risk tiers and assigns specific question practice quotas and urgency tags.",
                "Finally, the Persistence Layer writes the record to SQLite and triggers real-time reactivity across all dashboard cards and Plotly charts."
            ],
            "Follow the horizontal arrows on the slide from left to right.",
            "Why did you choose a 5-stage pipeline architecture?",
            "This modular decoupling ensures high cohesion and low coupling. Feature engineering, machine learning inference, and database persistence can be tested and upgraded independently without breaking the user interface."
        ),
        (
            5, "Technologies Used in Implementation", "Solaman Shaji", "60 Seconds",
            "Defend the choice of Python, Streamlit, Scikit-learn, Plotly, and SQLite.",
            [
                "We intentionally selected a robust, modern, and privacy-preserving technology stack.",
                "For the frontend, Python 3.13 and Streamlit 1.51 provide reactive web controls augmented by custom neumorphic 3D CSS for depth and focus.",
                "For machine learning, Scikit-learn 1.9 powers our Random Forest Regressor, with Joblib 1.5 for rapid model serialization and NumPy 2.3 for vectorized mathematical operations.",
                "For analytics, Plotly Express and Graph Objects 7.1 deliver interactive, client-side WebGL and SVG charts.",
                "For persistence, SQLite 3 provides a lightweight, zero-configuration relational database with full ACID compliance and referential integrity.",
                "Critically, this entire stack runs locally with zero external API dependencies, zero cloud hosting costs, and complete student privacy."
            ],
            "Point out the three functional groupings: Frontend, ML, and Data Engineering.",
            "Why SQLite instead of MongoDB or PostgreSQL?",
            "SQLite is serverless, embeds directly into the Python application, requires zero daemon configuration, and preserves 100% of student study history locally on the user's workstation, aligning with student data privacy ethics."
        ),
        (
            6, "Implemented Project Modules Overview", "Badusha K.S", "60 Seconds",
            "Summarize the six interconnected functional modules.",
            [
                "The application architecture encapsulates six comprehensive modules, all accessible through the sidebar navigation.",
                "Module 1 is the Student Dashboard, presenting executive metrics, topic distribution, and urgent alerts.",
                "Module 2 is Log Learning Session, providing multi-parameter input sliders with real-time prediction previews.",
                "Module 3 is the AI Risk Predictor, performing automated non-linear regression and emergency thresholding.",
                "Module 4 is the Interactive Memory Decay Simulator, a what-if sandbox demonstrating Ebbinghaus retention curves.",
                "Module 5 is Deep Analytics & Insights, delivering multi-dimensional scatter correlation matrices and subject breakdowns.",
                "Module 6 is Study Records & Database, offering a full relational audit trail with individual record deletion.",
                "All six modules share unified state and react immediately upon new data submission."
            ],
            "Refer to the 2x3 grid showing all six working components.",
            "Can a student use Module 4 without logging a real session?",
            "Yes, Module 4 functions as an educational simulation sandbox where students can experiment with theoretical study scenarios without modifying their actual recorded study history in SQLite."
        ),
        (
            7, "Module 1 — Student Dashboard", "Renga Pandi", "75 Seconds",
            "Walk through the actual screenshot of the executive dashboard.",
            [
                "Here on Slide 7, we present the actual working Student Dashboard as rendered by our Streamlit application.",
                "At the top, you can see the authenticated student identity—Renga Pandi, Register Number 9924037003, 3rd Year (5th Semester).",
                "Our executive metric is the composite Learning Score (currently 81%), which balances mastery against topic neglect.",
                "Six 3D cards display topic totals: 8 Total Topics logged, with 3 High-Risk, 2 Medium-Risk, 3 Low-Risk, and urgent same-day review alerts.",
                "Below the summary, dynamic alert banners highlight critical topics like Recursion and Dynamic Programming, displaying exact quiz scores, elapsed days, mistake counts, and prescribed actions."
            ],
            "Point to Fig. 1 screenshot: the student profile, the 81% learning score, and the 3D metric cards.",
            "How is the 81% Learning Score calculated?",
            "It is a weighted composite metric that evaluates average quiz mastery, penalizes topics with high forgetting risk and long unrevised intervals, and rewards active revision consistency across the curriculum."
        ),
        (
            8, "Module 2 — Log Learning Session", "Badusha K.S", "75 Seconds",
            "Explain the input controls, live preview, and form submission bug resolution.",
            [
                "Slide 8 displays our session logging interface, captured directly from our running environment in Fig. 2.",
                "Students input seven parameters: Subject, Topic Name, Quiz Score (0-100%), Prior Revisions (0-10), Days Elapsed (0-60), Study Duration (10-240 minutes), and Mistakes Count (0-15).",
                "A standout engineering feature is the Live AI Preview card on the right: as sliders move, the model computes retention % and urgency dynamically before the student submits.",
                "During development, we resolved a critical Streamlit API bug by strictly utilizing st.form_submit_button(width='stretch', type='primary') inside the st.form() context manager, ensuring 100% reliable database commits and celebratory animation feedback."
            ],
            "Point to the input sliders on the left and the dynamic preview card on the right in Fig. 2.",
            "What happens if a student enters invalid or zero study time?",
            "Input sliders enforce strict boundary constraints: study time has a minimum of 10 minutes, quiz score is clamped between 0% and 100%, and mistakes are bounded to non-negative integers."
        ),
        (
            9, "Module 3 — AI Forgetting Risk Prediction", "Renga Pandi", "75 Seconds",
            "Present the actual live inference output for the topic 'Recursion'.",
            [
                "Slide 9 highlights our actual AI prediction result card, captured in Fig. 3 following the submission of a study log for 'Recursion'.",
                "The learner scored 54% on the quiz, conducted 1 prior revision, logged 4 mistakes, and let 14 days elapse.",
                "Our Random Forest Regressor predicted a continuous Forgetting Risk of 82.1%, leaving a retention probability of only 17.9%.",
                "The system classified this as HIGH RISK and generated the personalized recommendation: 'Revise Recursion today and practice 10 questions.'",
                "Crucially, our system incorporates compound safety rules: if mistakes exceed 5 or elapsed days exceed 14, the topic is automatically escalated to same-day review, preventing dangerous complacency."
            ],
            "Point to the 82.1% risk percentage, the red HIGH RISK badge, and the 10 questions practice quota in Fig. 3.",
            "Why is the recommendation 10 questions specifically?",
            "Our recommendation engine stratifies question quotas based on risk severity: High Risk assigns 10–12 active problems with core concept review; Medium Risk assigns 5–6 problems; Low Risk prescribes normal maintenance."
        ),
        (
            10, "Module 4 — Interactive Memory Decay Simulator", "Solaman Shaji", "75 Seconds",
            "Explain the multi-curve decay simulation and the cognitive science foundation.",
            [
                "Slide 10 demonstrates Module 4, our Interactive Memory Decay Simulator shown in Fig. 4.",
                "This module provides learners with an interactive 'What-If' sandbox to visualize the power of spaced repetition.",
                "The solid line represents the baseline Ebbinghaus forgetting curve without review: R(t) = exp(-t/S).",
                "The dashed blue curve demonstrates how performing just +1 additional spaced revision flattens the decay trajectory, keeping retention well above 60% for weeks.",
                "The dotted green line plots the target mastery curve at 85% quiz performance.",
                "A horizontal dashed line at 50% retention indicates the critical forgetting threshold, visually proving that spaced retrieval prevents catastrophic cognitive decay."
            ],
            "Point to the solid baseline curve vs. the dashed blue spaced repetition curve in Fig. 4.",
            "Is the simulator using real math or static graphs?",
            "It computes live exponential math via NumPy for all 60 days using the exact stability formulation S, dynamically re-rendering the Plotly canvas on every slider adjustment."
        ),
        (
            11, "Module 5 — Deep Analytics & Insights", "Aiden Vinod", "60 Seconds",
            "Walk through the multi-dimensional correlation charts.",
            [
                "Slide 11 presents our Deep Analytics module captured in Fig. 5.",
                "The core visualization is a multi-dimensional scatter correlation plot mapping Forgetting Risk on the Y-axis against Days Elapsed on the X-axis.",
                "The diameter of each bubble represents the number of mistakes made, while bubble colors map to our risk tiers: Red for High, Amber for Medium, Green for Low.",
                "Additional analytics include subject-wise horizontal bars aggregating mean risk and revision boxplots showing variance reduction across review tiers.",
                "This gives students diagnostic insight into which subject areas are deteriorating fastest so they can allocate study time strategically."
            ],
            "Point to the bubble scatter plot in Fig. 5, highlighting how bubble size represents mistakes.",
            "How does this help students prepare for semester exams?",
            "Students can instantly spot high-risk clusters (large red bubbles on the far right) and prioritize them weeks before exams rather than realizing they forgot concepts during the test."
        ),
        (
            12, "Module 6 — Study Records and Database", "Aiden Vinod", "60 Seconds",
            "Explain the SQLite schema and relational database architecture.",
            [
                "Slide 12 demonstrates Module 6, our relational Study Records and Database interface shown in Fig. 6.",
                "The backend is powered by SQLite 3, structured into four normalized relational tables with foreign key cascades: students, learning_records, predictions, and recommendations.",
                "The interface displays a clean, sortable tabular view of all historical study sessions with record IDs, quiz scores, elapsed days, predicted risks, and assigned recommendations.",
                "Students can delete specific erroneous records or trigger a clean sample data re-seeding with one click.",
                "This provides a complete, transparent audit trail of student progress."
            ],
            "Point to the structured data table in Fig. 6 and the record action buttons below.",
            "What happens to predictions when a record is deleted?",
            "Foreign key constraints with ON DELETE CASCADE ensure that when a record is removed, its associated prediction and recommendation entries are cleanly purged, maintaining relational integrity."
        ),
        (
            13, "Implementation Results & Verification", "Renga Pandi", "75 Seconds",
            "Defend the implementation status of all modules and the ML evaluation metrics.",
            [
                "Slide 13 provides formal verification of our implementation results.",
                "As summarized in the table, all six core functional components—Dashboard, Session Logger, Risk Predictor, Simulator, Analytics, and Database—are fully WORKING and TESTED.",
                "Regarding machine learning, our Random Forest Regressor was evaluated on a benchmark dataset of 2,000 multi-topic synthetic study sessions calibrated to Ebbinghaus physics.",
                "The model achieved a Coefficient of Determination R² of 0.9903, a Mean Absolute Error (MAE) of 2.13%, and a Root Mean Squared Error (RMSE) of 2.90%.",
                "As an important point of academic honesty: R² measures the proportion of variance explained in continuous forgetting risk, not classification accuracy. Furthermore, long-term multi-cohort human trials are designated under Future Scope."
            ],
            "Walk through the table rows showing '✓ WORKING' and point to the R² and MAE metrics on the right card.",
            "Why is the R² so high (0.9903)?",
            "The Random Forest model is trained on a systematically calibrated synthetic dataset derived from our multi-variable stability formulation. The high R² proves that the 150 ensemble decision trees successfully learned the non-linear stability physics with minimal variance (MAE of only 2.13%)."
        ),
        (
            14, "Testing and Verification Matrix", "Solaman Shaji", "75 Seconds",
            "Present the 8 test cases and confirm 100% test pass rate.",
            [
                "Slide 14 details our quality assurance testing matrix, covering eight comprehensive test suites from TC-01 to TC-08.",
                "TC-01 verified application startup and SQLite table initialization with student profile loading.",
                "TC-02 verified multi-slider boundary clamping across scores, days, and mistakes.",
                "TC-03 verified real-time AI preview reactivity without form submission.",
                "TC-04 verified form submission and database persistence via Streamlit's official API.",
                "TC-05 verified compound emergency triggers forcing same-day reviews on high mistakes or elapsed intervals.",
                "TC-06 verified mathematical accuracy in plotting multi-curve simulator trajectories.",
                "TC-07 verified Plotly analytics rendering and interactive hover tooltips.",
                "TC-08 verified record deletion and automatic dashboard metric recalculation.",
                "All eight test suites achieved a 100% PASS rate with zero runtime exceptions."
            ],
            "Highlight the green '✓ PASS' status across all eight rows in the table.",
            "How did you test TC-04 (Form Submission)?",
            "We executed automated unit tests (test_form_submission.py) validating that st.form_submit_button correctly triggers insert_complete_record in database.py, verifies row insertion in SQLite, and confirms session state preservation."
        ),
        (
            15, "Live Project Demonstration Plan", "Badusha K.S & Renga Pandi", "60 Seconds",
            "Outline the live demonstration steps and invite evaluators to test the running app.",
            [
                "Slide 15 presents our live demonstration sequence for today's Review 2 evaluation.",
                "Our application is currently running locally on port 8501 with trained model weights and pre-seeded curriculum data.",
                "We are ready to execute a live demonstration across seven sequential steps: inspecting the authenticated dashboard, logging a new topic like 'Binary Search Trees', demonstrating live preview calculation, submitting to SQLite, observing dashboard card updates, running the interactive decay simulator, and inspecting the database audit table.",
                "We also invite the evaluation committee to suggest any arbitrary test values—such as a quiz score of 30% with 25 days elapsed—to observe our AI model's real-time risk prediction live."
            ],
            "Point to the seven sequential demonstration steps and the live readiness box on the right.",
            "Can we test the live application right now?",
            "Yes, professors! The Streamlit application is running and accessible on localhost:8501. We would be thrilled to demonstrate the live workflow."
        ),
        (
            16, "Limitations and Future Scope", "Solaman Shaji", "60 Seconds",
            "Demonstrate mature academic awareness by separating current constraints from future goals.",
            [
                "On Slide 16, we present an honest, balanced assessment of current limitations versus our future roadmap.",
                "Current limitations at Review 2: the model is calibrated on synthetic benchmark data; session logging relies on student self-reporting; the runtime is local single-user; and automated code execution is not yet integrated.",
                "Future Scope for Review 3 and production: integrating with campus LMS platforms like Moodle and Canvas via LTI 1.3; developing a VS Code telemetry extension to track compiler errors automatically; deploying a mobile push notification engine via WhatsApp/SMS; conducting multi-cohort longitudinal trials across 500+ undergraduate CSE students; and building a teacher portal with batch-level forgetfulness heatmaps."
            ],
            "Point to the red-accented Limitations on the left and the green-accented Future Scope on the right.",
            "How will you eliminate the need for manual logging in the future?",
            "By developing automated IDE extensions and LMS webhooks that capture quiz scores directly from Canvas/Moodle and compile-error timestamps directly from VS Code or GitHub commits."
        ),
        (
            17, "IEEE Research Paper Deliverable", "Renga Pandi", "75 Seconds",
            "Present the completed 22-section IEEE research paper deliverable.",
            [
                "Slide 17 showcases our formal academic documentation deliverable prepared specifically for CSP Review 2, shown in Fig. 7.",
                "We authored a complete, rigorous 22-section research paper titled 'AI-Based Personalized Learning Forgetfulness Analyzer: An Ebbinghaus-Inspired Machine Learning Framework for Spaced Knowledge Retention'.",
                "The paper includes all four team members, department, university, and official email addresses in standard IEEE conference format.",
                "Spanning 6,859 words—approximately 9 pages in IEEE two-column format—the paper features 5 formal IEEE tables, 4 embedded project screenshot figures, mathematical derivations of retention probability R(t) and memory stability S, an extensive literature review, database schema, verification matrices, and 26 peer-reviewed academic references.",
                "This paper establishes our formal theoretical foundation and technical documentation for Review 2."
            ],
            "Point to Fig. 7 screenshot of page 1 showing title, the 4-column author block, and abstract.",
            "Is this paper published in an IEEE conference?",
            "No, professors. We explicitly state in the paper and presentation that this is an IEEE-formatted technical research paper prepared and submitted as the academic deliverable for our CSP Review 2 evaluation."
        ),
        (
            18, "Conclusion & Thank You", "Renga Pandi & All", "45 Seconds",
            "Deliver a strong closing summary and open the floor for questions.",
            [
                "In conclusion, the AI-Based Personalized Learning Forgetfulness Analyzer has successfully progressed from the planning stage of Review 1 to a fully functional, tested, and demonstrated educational analytics system in Review 2.",
                "By combining Hermann Ebbinghaus's cognitive memory curve with modern Random Forest regression, our system replaces unguided cramming with objective, actionable daily revision quotas.",
                "With six completed modules, interactive Plotly visualizations, SQLite persistence, and a complete 9-page IEEE research paper, this project provides a solid technical foundation for personalized computer science learning.",
                "Thank you, respected committee members. We are now open for your questions and live demonstration."
            ],
            "Gesture to the closing slide, thanking the committee members respectfully.",
            "Final Closing Thought",
            "Be confident, professional, and invite the professors to view the live running application on screen."
        )
    ]

    for s_num, s_title, s_spk, s_time, s_obj, s_pts, s_vis, s_q, s_ans in slides_data:
        # Heading for each slide
        p_sh = doc.add_paragraph()
        p_sh.paragraph_format.space_before = Pt(14)
        p_sh.paragraph_format.space_after = Pt(2)
        p_sh.paragraph_format.keep_with_next = True
        r_sh = p_sh.add_run(f"SLIDE {s_num:02d}: {s_title.upper()}")
        r_sh.font.name = 'Calibri'
        r_sh.font.size = Pt(13)
        r_sh.bold = True
        r_sh.font.color.rgb = RGBColor(15, 34, 64)

        # Meta table (Speaker, Time, Objective)
        tbl_meta = doc.add_table(rows=2, cols=3)
        tbl_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(tbl_meta, color="E2E8F0")
        
        # Row 0 headers
        for col_idx, (m_h, m_v) in enumerate([("Primary Speaker", s_spk), ("Target Duration", s_time), ("Core Objective", s_obj)]):
            c_h = tbl_meta.cell(0, col_idx)
            set_cell_background(c_h, "F8FAFC")
            set_cell_margins(c_h, top=40, bottom=40, left=80, right=80)
            p = c_h.paragraphs[0]
            p.text = ""
            r1 = p.add_run(m_h)
            r1.font.name = 'Calibri'
            r1.font.size = Pt(8.5)
            r1.font.bold = True
            r1.font.color.rgb = RGBColor(100, 116, 139)

            c_v = tbl_meta.cell(1, col_idx)
            set_cell_margins(c_v, top=40, bottom=40, left=80, right=80)
            p2 = c_v.paragraphs[0]
            p2.text = ""
            r2 = p2.add_run(m_v)
            r2.font.name = 'Calibri'
            r2.font.size = Pt(9.5)
            r2.font.color.rgb = RGBColor(15, 23, 42)
            if col_idx < 2:
                r2.font.bold = True

        tbl_meta.columns[0].width = Inches(1.8)
        tbl_meta.columns[1].width = Inches(1.4)
        tbl_meta.columns[2].width = Inches(3.47)

        # Speaking Script
        p_lbl = doc.add_paragraph()
        p_lbl.paragraph_format.space_before = Pt(6)
        p_lbl.paragraph_format.space_after = Pt(2)
        p_lbl.paragraph_format.keep_with_next = True
        r_lbl = p_lbl.add_run("🎙️ Verbatim Speaking Script:")
        r_lbl.bold = True
        r_lbl.font.size = Pt(10)
        r_lbl.font.color.rgb = RGBColor(37, 99, 235)

        for pt in s_pts:
            p_pt = doc.add_paragraph()
            p_pt.paragraph_format.left_indent = Inches(0.2)
            p_pt.paragraph_format.space_after = Pt(2)
            r_b = p_pt.add_run("• ")
            r_b.bold = True
            r_b.font.color.rgb = RGBColor(37, 99, 235)
            r_t = p_pt.add_run(pt)
            r_t.font.size = Pt(10)

        # Slide visual cue
        p_vis = doc.add_paragraph()
        p_vis.paragraph_format.left_indent = Inches(0.2)
        p_vis.paragraph_format.space_after = Pt(3)
        r_vh = p_vis.add_run("👉 Visual Screen Action: ")
        r_vh.bold = True
        r_vh.font.size = Pt(9.5)
        r_vh.font.color.rgb = RGBColor(100, 116, 139)
        r_vt = p_vis.add_run(s_vis)
        r_vt.font.size = Pt(9.5)
        r_vt.font.italic = True

        # Viva Q&A Box
        q_box = doc.add_table(rows=1, cols=1)
        q_box.alignment = WD_TABLE_ALIGNMENT.CENTER
        q_cell = q_box.cell(0, 0)
        set_cell_background(q_cell, "F0FDF4")
        set_cell_margins(q_cell, top=60, bottom=60, left=100, right=100)
        set_table_borders(q_box, color="BBF7D0")
        
        pq = q_cell.paragraphs[0]
        pq.paragraph_format.space_after = Pt(2)
        rq_h = pq.add_run("❓ Anticipated Viva Question: ")
        rq_h.bold = True
        rq_h.font.size = Pt(9.5)
        rq_h.font.color.rgb = RGBColor(22, 101, 52)
        rq_t = pq.add_run(s_q)
        rq_t.font.size = Pt(9.5)
        rq_t.font.bold = True

        pa = q_cell.add_paragraph()
        pa.paragraph_format.space_after = Pt(0)
        ra_h = pa.add_run("💡 Model Viva Answer: ")
        ra_h.bold = True
        ra_h.font.size = Pt(9.5)
        ra_h.font.color.rgb = RGBColor(22, 101, 52)
        ra_t = pa.add_run(s_ans)
        ra_t.font.size = Pt(9.5)

        doc.add_paragraph().paragraph_format.space_after = Pt(8)

    print(f"[INFO] Saving complete notes document to {OUTPUT_FILE}...")
    doc.save(OUTPUT_FILE)
    print(f"[SUCCESS] Notes document created at: {OUTPUT_FILE}")
    print(f"[INFO] File size: {os.path.getsize(OUTPUT_FILE)} bytes")

if __name__ == "__main__":
    build_notes()
