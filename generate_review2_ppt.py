"""
Generator script for CSP Review 2 PowerPoint Presentation:
AI-Based Personalized Learning Forgetfulness Analyzer
Authors: Renga Pandi, Badusha K.S, Aiden Vinod, Solaman Shaji
Department of Computer Science and Engineering, Kalasalingam Academy of Research and Education
Target: 18 professional academic/technical slides in 16:9 widescreen layout.
Output: CSP_Review_2_AI_Based_Personalized_Learning_Forgetfulness_Analyzer.pptx
"""

import os
import sys
import pptx
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

sys.stdout.reconfigure(encoding='utf-8')

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_PPTX = os.path.join(BASE_DIR, "CSP_Review_2_AI_Based_Personalized_Learning_Forgetfulness_Analyzer.pptx")

# -------------------------------------------------------------
# COLOR PALETTE (Professional Academic CSE Technology Theme)
# -------------------------------------------------------------
NAVY_PRIMARY = RGBColor(15, 34, 64)      # #0F2240 Deep Executive Navy
BLUE_ACCENT  = RGBColor(37, 99, 235)     # #2563EB Tech Royal Blue
BLUE_LIGHT   = RGBColor(96, 165, 250)    # #60A5FA Cyan / Light Blue
SLATE_DARK   = RGBColor(15, 23, 42)      # #0F172A Primary Title
SLATE_BODY   = RGBColor(51, 65, 85)      # #334155 Body text
SLATE_MUTED  = RGBColor(100, 116, 139)   # #64748B Secondary / Captions
WHITE        = RGBColor(255, 255, 255)   # #FFFFFF Clean White
CARD_BG      = RGBColor(255, 255, 255)   # Card fill
CARD_BORDER  = RGBColor(226, 232, 240)   # #E2E8F0 Subtle Border
BG_LIGHT     = RGBColor(248, 250, 252)   # #F8FAFC Ultra-light slate background
GREEN_PASS   = RGBColor(16, 185, 129)   # #10B981 Success / Working green
AMBER_WARN   = RGBColor(245, 158, 11)    # #F59E0B Warning amber
RED_ALERT    = RGBColor(239, 68, 68)     # #EF4444 Alert red

FONT_HEADING = "Calibri"
FONT_BODY = "Calibri"

def create_deck():
    prs = pptx.Presentation()
    # 16:9 Widescreen dimensions
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6] # Blank slide layout

    def add_slide_background(slide, color=BG_LIGHT):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = color
        bg.line.color.rgb = color
        return bg

    def add_header(slide, title_text, category_text, slide_num):
        # Top banner line
        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.08))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = BLUE_ACCENT
        top_bar.line.color.rgb = BLUE_ACCENT

        # Category / Super-title
        tx_cat = slide.shapes.add_textbox(Inches(0.8), Inches(0.28), Inches(9.0), Inches(0.3))
        tf_c = tx_cat.text_frame
        tf_c.word_wrap = True
        tf_c.margin_left = tf_c.margin_top = tf_c.margin_right = tf_c.margin_bottom = 0
        p_c = tf_c.paragraphs[0]
        p_c.text = category_text.upper()
        p_c.font.name = FONT_HEADING
        p_c.font.size = Pt(9.5)
        p_c.font.bold = True
        p_c.font.color.rgb = BLUE_ACCENT

        # Slide Main Title
        tx_title = slide.shapes.add_textbox(Inches(0.8), Inches(0.55), Inches(9.5), Inches(0.6))
        tf_t = tx_title.text_frame
        tf_t.word_wrap = True
        tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
        p_t = tf_t.paragraphs[0]
        p_t.text = title_text
        p_t.font.name = FONT_HEADING
        p_t.font.size = Pt(22)
        p_t.font.bold = True
        p_t.font.color.rgb = SLATE_DARK

        # Slide Number Badge (Top Right)
        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.6), Inches(0.38), Inches(0.95), Inches(0.32))
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(238, 242, 255)
        badge.line.color.rgb = RGBColor(199, 210, 254)
        tf_b = badge.text_frame
        tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
        p_b = tf_b.paragraphs[0]
        p_b.alignment = PP_ALIGN.CENTER
        p_b.text = f"{slide_num:02d} / 18"
        p_b.font.name = FONT_HEADING
        p_b.font.size = Pt(10)
        p_b.font.bold = True
        p_b.font.color.rgb = BLUE_ACCENT

        # Bottom Footer line
        foot_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(7.08), Inches(11.733), Inches(0.01))
        foot_line.fill.solid()
        foot_line.fill.fore_color.rgb = CARD_BORDER
        foot_line.line.color.rgb = CARD_BORDER

        # Footer Text
        tx_f = slide.shapes.add_textbox(Inches(0.8), Inches(7.12), Inches(11.733), Inches(0.3))
        tf_f = tx_f.text_frame
        tf_f.margin_left = tf_f.margin_top = tf_f.margin_right = tf_f.margin_bottom = 0
        p_fl = tf_f.paragraphs[0]
        p_fl.text = "AI-Based Personalized Learning Forgetfulness Analyzer  |  CSP Review 2  |  Kalasalingam Academy of Research and Education"
        p_fl.font.name = FONT_BODY
        p_fl.font.size = Pt(8.5)
        p_fl.font.color.rgb = SLATE_MUTED

    # =============================================================
    # SLIDE 1: TITLE SLIDE
    # =============================================================
    s1 = prs.slides.add_slide(blank_layout)
    add_slide_background(s1, NAVY_PRIMARY)

    # Accent decorative banner
    acc_top = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.12))
    acc_top.fill.solid()
    acc_top.fill.fore_color.rgb = BLUE_ACCENT
    acc_top.line.color.rgb = BLUE_ACCENT

    # Tag / Super-badge
    s1_badge = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(0.85), Inches(3.2), Inches(0.42))
    s1_badge.fill.solid()
    s1_badge.fill.fore_color.rgb = RGBColor(30, 58, 138)
    s1_badge.line.color.rgb = BLUE_LIGHT
    p_s1b = s1_badge.text_frame.paragraphs[0]
    p_s1b.alignment = PP_ALIGN.CENTER
    p_s1b.text = "COMMUNITY SERVICE PROJECT (CSP)"
    p_s1b.font.name = FONT_HEADING
    p_s1b.font.size = Pt(10.5)
    p_s1b.font.bold = True
    p_s1b.font.color.rgb = BLUE_LIGHT

    # Main Project Title
    tx_s1_t = s1.shapes.add_textbox(Inches(1.0), Inches(1.4), Inches(11.3), Inches(1.5))
    tf_s1_t = tx_s1_t.text_frame
    tf_s1_t.word_wrap = True
    tf_s1_t.margin_left = tf_s1_t.margin_top = tf_s1_t.margin_right = tf_s1_t.margin_bottom = 0
    p1 = tf_s1_t.paragraphs[0]
    p1.text = "AI-Based Personalized Learning\nForgetfulness Analyzer"
    p1.font.name = FONT_HEADING
    p1.font.size = Pt(36)
    p1.font.bold = True
    p1.font.color.rgb = WHITE

    # Subtitle
    tx_s1_sub = s1.shapes.add_textbox(Inches(1.0), Inches(3.05), Inches(11.3), Inches(0.6))
    tf_s1_sub = tx_s1_sub.text_frame
    tf_s1_sub.margin_left = tf_s1_sub.margin_top = tf_s1_sub.margin_right = tf_s1_sub.margin_bottom = 0
    p_sub = tf_s1_sub.paragraphs[0]
    p_sub.text = "REVIEW 2 — TECHNICAL IMPLEMENTATION, TESTING & VERIFICATION"
    p_sub.font.name = FONT_HEADING
    p_sub.font.size = Pt(14)
    p_sub.font.bold = True
    p_sub.font.color.rgb = RGBColor(147, 197, 253)

    p_desc = tf_s1_sub.add_paragraph()
    p_desc.text = "An Ebbinghaus-Inspired Machine Learning Framework for Spaced Knowledge Retention & Continuous Decay Prediction"
    p_desc.font.name = FONT_BODY
    p_desc.font.size = Pt(12)
    p_desc.font.italic = True
    p_desc.font.color.rgb = RGBColor(203, 213, 225)

    # Team Members Block (4 clean side-by-side cards)
    team = [
        ("Renga Pandi", "9924037003", "9924037003@klu.ac.in", "Team Lead / ML Pipeline"),
        ("Badusha K.S", "9924037002", "9924037002@klu.ac.in", "Frontend & UI Design"),
        ("Aiden Vinod", "9924037001", "9924037001@klu.ac.in", "Database & SQLite Engine"),
        ("Solaman Shaji", "9924037006", "9924037006@klu.ac.in", "Testing & Verification")
    ]

    card_w = Inches(2.65)
    card_gap = Inches(0.24)
    start_x = Inches(1.0)
    card_y = Inches(4.0)
    card_h = Inches(1.85)

    for i, (name, reg, email, role) in enumerate(team):
        cx = start_x + i * (card_w + card_gap)
        cbox = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, card_y, card_w, card_h)
        cbox.fill.solid()
        cbox.fill.fore_color.rgb = RGBColor(26, 46, 82)
        cbox.line.color.rgb = RGBColor(59, 130, 246)
        
        tf_cb = cbox.text_frame
        tf_cb.margin_left = tf_cb.margin_right = Inches(0.15)
        tf_cb.margin_top = Inches(0.15)
        tf_cb.word_wrap = True
        
        pn = tf_cb.paragraphs[0]
        pn.text = name
        pn.font.name = FONT_HEADING
        pn.font.size = Pt(13)
        pn.font.bold = True
        pn.font.color.rgb = WHITE
        
        pr = tf_cb.add_paragraph()
        pr.text = f"Reg No: {reg}"
        pr.font.name = FONT_BODY
        pr.font.size = Pt(10)
        pr.font.bold = True
        pr.font.color.rgb = RGBColor(96, 165, 250)
        
        pe = tf_cb.add_paragraph()
        pe.text = email
        pe.font.name = FONT_BODY
        pe.font.size = Pt(9)
        pe.font.color.rgb = RGBColor(203, 213, 225)
        
        pro = tf_cb.add_paragraph()
        pro.text = f"Role: {role}"
        pro.font.name = FONT_BODY
        pro.font.size = Pt(8.5)
        pro.font.italic = True
        pro.font.color.rgb = RGBColor(148, 163, 184)

    # Department & University Footer
    tx_dept = s1.shapes.add_textbox(Inches(1.0), Inches(6.15), Inches(11.3), Inches(0.7))
    tf_d = tx_dept.text_frame
    tf_d.margin_left = tf_d.margin_top = tf_d.margin_right = tf_d.margin_bottom = 0
    pd1 = tf_d.paragraphs[0]
    pd1.text = "Department of Computer Science and Engineering"
    pd1.font.name = FONT_HEADING
    pd1.font.size = Pt(12)
    pd1.font.bold = True
    pd1.font.color.rgb = WHITE

    pd2 = tf_d.add_paragraph()
    pd2.text = "Kalasalingam Academy of Research and Education (Deemed to be University), Tamil Nadu, India"
    pd2.font.name = FONT_BODY
    pd2.font.size = Pt(10.5)
    pd2.font.color.rgb = RGBColor(148, 163, 184)

    # =============================================================
    # SLIDE 2: PROBLEM STATEMENT
    # =============================================================
    s2 = prs.slides.add_slide(blank_layout)
    add_slide_background(s2)
    add_header(s2, "Problem Statement", "CSP Review 2  |  Project Motivation", 2)

    # 3 Structured Problem Cards
    col_w = Inches(3.68)
    gap_x = Inches(0.34)
    y_top = Inches(1.4)
    h_box = Inches(4.3)

    cards_p2 = [
        (
            "1. Rapid Cognitive Forgetting",
            RGBColor(239, 68, 68),
            [
                "Human memory decays exponentially in the absence of spaced, active retrieval (Ebbinghaus Forgetting Curve).",
                "Cognitive studies indicate that students typically forget 50%–70% of technical details within 48 to 72 hours.",
                "Massed practice (cramming right before exams) fails to consolidate knowledge into permanent long-term memory."
            ]
        ),
        (
            "2. Flaws of Static Schedules",
            RGBColor(245, 158, 11),
            [
                "Students rely on rigid, calendar-bound revision schedules that treat all topics uniformly.",
                "Fixed schedules fail to account for individual topic difficulty, conceptual mastery, or prior practice history.",
                "Result: Well-understood concepts are redundantly over-revised, while fragile topics decay completely."
            ]
        ),
        (
            "3. Illusion of Competence",
            RGBColor(37, 99, 235),
            [
                "Learners suffer from an illusion of competence—assuming a topic once learned or passed in a quiz remains mastered.",
                "Cumulative CS curricula (Recursion -> DP, Normalization -> SQL) collapse when prerequisites are forgotten.",
                "Students lack real-time predictive alarms indicating exact topic decay risk and required practice volume."
            ]
        )
    ]

    for i, (head, bar_col, points) in enumerate(cards_p2):
        bx = Inches(0.8) + i * (col_w + gap_x)
        card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bx, y_top, col_w, h_box)
        card.fill.solid()
        card.fill.fore_color.rgb = WHITE
        card.line.color.rgb = CARD_BORDER
        card.line.width = Pt(1)

        # Accent top line inside card
        acc = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, bx, y_top, col_w, Inches(0.08))
        acc.fill.solid()
        acc.fill.fore_color.rgb = bar_col
        acc.line.color.rgb = bar_col

        tx = s2.shapes.add_textbox(bx + Inches(0.2), y_top + Inches(0.2), col_w - Inches(0.4), h_box - Inches(0.35))
        tf = tx.text_frame
        tf.word_wrap = True
        p_h = tf.paragraphs[0]
        p_h.text = head
        p_h.font.name = FONT_HEADING
        p_h.font.size = Pt(14)
        p_h.font.bold = True
        p_h.font.color.rgb = SLATE_DARK

        for pt in points:
            p_pt = tf.add_paragraph()
            p_pt.text = f"•  {pt}"
            p_pt.font.name = FONT_BODY
            p_pt.font.size = Pt(10.5)
            p_pt.font.color.rgb = SLATE_BODY
            p_pt.space_before = Pt(8)

    # Bottom summary box
    s2_sum = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(5.9), Inches(11.733), Inches(0.95))
    s2_sum.fill.solid()
    s2_sum.fill.fore_color.rgb = RGBColor(238, 242, 255)
    s2_sum.line.color.rgb = RGBColor(199, 210, 254)
    tf_sum = s2_sum.text_frame
    tf_sum.margin_left = tf_sum.margin_right = Inches(0.3)
    tf_sum.margin_top = Inches(0.15)
    p_s2_1 = tf_sum.paragraphs[0]
    p_s2_1.text = "🎯 Core Project Mandate:"
    p_s2_1.font.name = FONT_HEADING
    p_s2_1.font.size = Pt(11)
    p_s2_1.font.bold = True
    p_s2_1.font.color.rgb = BLUE_ACCENT
    p_s2_2 = tf_sum.add_paragraph()
    p_s2_2.text = "\"Therefore, the project aims to estimate topic-level forgetting risk and recommend when revision should be performed with personalized practice quotas.\""
    p_s2_2.font.name = FONT_BODY
    p_s2_2.font.size = Pt(12)
    p_s2_2.font.bold = True
    p_s2_2.font.color.rgb = SLATE_DARK

    # =============================================================
    # SLIDE 3: OBJECTIVES
    # =============================================================
    s3 = prs.slides.add_slide(blank_layout)
    add_slide_background(s3)
    add_header(s3, "Project Objectives & Implementation Status", "CSP Review 2  |  REVIEW 2 VERIFICATION", 3)

    objs = [
        (
            "1. Multi-Factor Learning Retention Estimation",
            "Model memory stability index S based on quiz score, days elapsed, revision frequency, study duration, and recorded mistakes.",
            "✓ IMPLEMENTED & TESTED",
            GREEN_PASS
        ),
        (
            "2. AI Forgetting Risk Prediction Engine",
            "Train and deploy a Scikit-learn Random Forest Regressor to predict continuous forgetting risk percentage (0% to 100%).",
            "✓ IMPLEMENTED & TESTED",
            GREEN_PASS
        ),
        (
            "3. Actionable 3-Tier Risk Stratification",
            "Classify topics into High Risk (>=70%), Medium Risk (40-69%), and Low Risk (<40%) with emergency compound trigger heuristics.",
            "✓ IMPLEMENTED & TESTED",
            GREEN_PASS
        ),
        (
            "4. Personalized Revision Quota Generation",
            "Prescribe actionable same-day revision quotas (e.g. 'Revise Recursion today; solve 10 questions') based on diagnostic risk levels.",
            "✓ IMPLEMENTED & TESTED",
            GREEN_PASS
        ),
        (
            "5. Interactive 3D Web Dashboard & Simulator",
            "Develop an interactive Streamlit application with Ebbinghaus decay simulations, multi-dimensional Plotly analytics, and SQLite persistence.",
            "✓ IMPLEMENTED & DEMONSTRATED",
            BLUE_ACCENT
        )
    ]

    obj_y = Inches(1.35)
    obj_h = Inches(1.0)
    obj_gap = Inches(0.12)

    for i, (title, desc, status, badge_col) in enumerate(objs):
        cy = obj_y + i * (obj_h + obj_gap)
        c = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), cy, Inches(11.733), obj_h)
        c.fill.solid()
        c.fill.fore_color.rgb = WHITE
        c.line.color.rgb = CARD_BORDER

        # Left status indicator strip
        strip = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), cy, Inches(0.12), obj_h)
        strip.fill.solid()
        strip.fill.fore_color.rgb = badge_col
        strip.line.color.rgb = badge_col

        # Text inside
        tx = s3.shapes.add_textbox(Inches(1.15), cy + Inches(0.12), Inches(8.3), obj_h - Inches(0.24))
        tf = tx.text_frame
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        tf.word_wrap = True
        pt1 = tf.paragraphs[0]
        pt1.text = title
        pt1.font.name = FONT_HEADING
        pt1.font.size = Pt(13)
        pt1.font.bold = True
        pt1.font.color.rgb = SLATE_DARK

        pt2 = tf.add_paragraph()
        pt2.text = desc
        pt2.font.name = FONT_BODY
        pt2.font.size = Pt(10)
        pt2.font.color.rgb = SLATE_BODY
        pt2.space_before = Pt(2)

        # Status Badge Pill (Right)
        pill = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.65), cy + Inches(0.25), Inches(2.6), Inches(0.48))
        pill.fill.solid()
        pill.fill.fore_color.rgb = RGBColor(236, 253, 245) if badge_col == GREEN_PASS else RGBColor(239, 246, 255)
        pill.line.color.rgb = badge_col
        tf_p = pill.text_frame
        tf_p.margin_left = tf_p.margin_top = tf_p.margin_right = tf_p.margin_bottom = 0
        pp = tf_p.paragraphs[0]
        pp.alignment = PP_ALIGN.CENTER
        pp.text = status
        pp.font.name = FONT_HEADING
        pp.font.size = Pt(10.5)
        pp.font.bold = True
        pp.font.color.rgb = badge_col

    # Bottom emphasis note
    tx_bot = s3.shapes.add_textbox(Inches(0.8), Inches(6.8), Inches(11.733), Inches(0.3))
    tf_b = tx_bot.text_frame
    tf_b.margin_left = tf_b.margin_top = 0
    p_b = tf_b.paragraphs[0]
    p_b.text = "★ Review 2 Achievement: All five core technical objectives have transitioned from theoretical formulation to functional, verified software code."
    p_b.font.name = FONT_BODY
    p_b.font.size = Pt(9.5)
    p_b.font.bold = True
    p_b.font.color.rgb = BLUE_ACCENT

    # =============================================================
    # SLIDE 4: SYSTEM ARCHITECTURE & ACTUAL WORKFLOW
    # =============================================================
    s4 = prs.slides.add_slide(blank_layout)
    add_slide_background(s4)
    add_header(s4, "System Architecture and End-to-End Workflow", "CSP Review 2  |  SYSTEM DESIGN", 4)

    # 5 Sequential Process Blocks across horizontal space
    steps = [
        ("1. Learner Interaction", "Student selects subject/topic; inputs quiz score, elapsed days, study time & mistakes.", NAVY_PRIMARY),
        ("2. Feature Processing", "Normalizes 5 inputs; applies vectorized Ebbinghaus stability indexing math.", BLUE_ACCENT),
        ("3. AI Risk Modeling", "Scikit-learn Random Forest Regressor predicts continuous forgetting risk (0-100%).", NAVY_PRIMARY),
        ("4. Prescriptive Engine", "Classifies into 3 risk tiers; triggers compound rules; sets practice quotas.", BLUE_ACCENT),
        ("5. Relational Sync & UI", "Commits record to SQLite DB; updates 3D metrics, charts & decay curves.", NAVY_PRIMARY)
    ]

    b_w = Inches(2.15)
    b_gap = Inches(0.24)
    start_bx = Inches(0.8)
    b_y = Inches(1.5)
    b_h = Inches(3.6)

    for i, (stitle, sdesc, col) in enumerate(steps):
        bx = start_bx + i * (b_w + b_gap)
        box = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bx, b_y, b_w, b_h)
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = CARD_BORDER

        # Header band on each block
        band = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, bx, b_y, b_w, Inches(0.55))
        band.fill.solid()
        band.fill.fore_color.rgb = col
        band.line.color.rgb = col
        p_band = band.text_frame.paragraphs[0]
        p_band.text = stitle
        p_band.alignment = PP_ALIGN.CENTER
        p_band.font.name = FONT_HEADING
        p_band.font.size = Pt(10.5)
        p_band.font.bold = True
        p_band.font.color.rgb = WHITE

        # Body inside block
        tx_b = s4.shapes.add_textbox(bx + Inches(0.12), b_y + Inches(0.7), b_w - Inches(0.24), b_h - Inches(0.8))
        tf_b = tx_b.text_frame
        tf_b.word_wrap = True
        p_bd = tf_b.paragraphs[0]
        p_bd.text = sdesc
        p_bd.font.name = FONT_BODY
        p_bd.font.size = Pt(10)
        p_bd.font.color.rgb = SLATE_BODY

        # Connector arrow between blocks (except last)
        if i < len(steps) - 1:
            arr = s4.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, bx + b_w + Inches(0.04), b_y + Inches(1.6), Inches(0.16), Inches(0.25))
            arr.fill.solid()
            arr.fill.fore_color.rgb = BLUE_ACCENT
            arr.line.color.rgb = BLUE_ACCENT

    # Explanation banner at bottom
    s4_sum = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(5.4), Inches(11.733), Inches(1.3))
    s4_sum.fill.solid()
    s4_sum.fill.fore_color.rgb = RGBColor(241, 245, 249)
    s4_sum.line.color.rgb = CARD_BORDER
    tf_s4 = s4_sum.text_frame
    tf_s4.margin_left = tf_s4.margin_right = Inches(0.3)
    tf_s4.margin_top = Inches(0.15)
    p_s4_h = tf_s4.paragraphs[0]
    p_s4_h.text = "Operational Architectural Summary:"
    p_s4_h.font.name = FONT_HEADING
    p_s4_h.font.size = Pt(11)
    p_s4_h.font.bold = True
    p_s4_h.font.color.rgb = NAVY_PRIMARY

    p_s4_t = tf_s4.add_paragraph()
    p_s4_t.text = "\"The system collects learner activity, processes learning features, estimates forgetting risk, generates a personalized revision recommendation, stores the learning record, and updates the dashboard.\""
    p_s4_t.font.name = FONT_BODY
    p_s4_t.font.size = Pt(11.5)
    p_s4_t.font.color.rgb = SLATE_DARK
    p_s4_t.space_before = Pt(3)

    # =============================================================
    # SLIDE 5: TECHNOLOGIES USED
    # =============================================================
    s5 = prs.slides.add_slide(blank_layout)
    add_slide_background(s5)
    add_header(s5, "Technologies Used in Actual Implementation", "CSP Review 2  |  TECHNOLOGY STACK", 5)

    tech_stacks = [
        (
            "Frontend & UI Framework",
            BLUE_ACCENT,
            [
                ("Python 3.13", "Foundational backend programming language runtime."),
                ("Streamlit 1.51", "Reactive web presentation framework for rapid interactive deployment."),
                ("Custom 3D CSS", "Modern card depth, hover animations, color-coded risk indicators.")
            ]
        ),
        (
            "Machine Learning & Modeling",
            NAVY_PRIMARY,
            [
                ("Scikit-learn 1.9", "Random Forest Regressor (150 estimators, max depth 12)."),
                ("Joblib 1.5", "High-performance model serialization and deserialization (forgetting_model.pkl)."),
                ("NumPy 2.3", "Vectorized evaluation of exponential retention curves: R(t) = exp(-t/S).")
            ]
        ),
        (
            "Data Engineering & Analytics",
            BLUE_ACCENT,
            [
                ("Pandas 2.3", "DataFrame transformations, session aggregation, tabular manipulations."),
                ("Plotly Express & GO 7.1", "Interactive SVG/WebGL charts, scatter plots, multi-curve decay visualizers."),
                ("SQLite 3", "Self-contained relational database (learning_analytics.db) with foreign keys.")
            ]
        )
    ]

    t_w = Inches(3.68)
    t_gap = Inches(0.34)
    t_y = Inches(1.4)
    t_h = Inches(4.3)

    for i, (title, bar_col, items) in enumerate(tech_stacks):
        tx = Inches(0.8) + i * (t_w + t_gap)
        box = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, tx, t_y, t_w, t_h)
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = CARD_BORDER

        # Top strip
        strip = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, tx, t_y, t_w, Inches(0.08))
        strip.fill.solid()
        strip.fill.fore_color.rgb = bar_col
        strip.line.color.rgb = bar_col

        tbox = s5.shapes.add_textbox(tx + Inches(0.2), t_y + Inches(0.2), t_w - Inches(0.4), t_h - Inches(0.35))
        tf = tbox.text_frame
        tf.word_wrap = True
        pt = tf.paragraphs[0]
        pt.text = title
        pt.font.name = FONT_HEADING
        pt.font.size = Pt(14)
        pt.font.bold = True
        pt.font.color.rgb = SLATE_DARK

        for tool_name, tool_desc in items:
            p1 = tf.add_paragraph()
            p1.text = f"• {tool_name}"
            p1.font.name = FONT_HEADING
            p1.font.size = Pt(11)
            p1.font.bold = True
            p1.font.color.rgb = BLUE_ACCENT
            p1.space_before = Pt(10)

            p2 = tf.add_paragraph()
            p2.text = tool_desc
            p2.font.name = FONT_BODY
            p2.font.size = Pt(9.5)
            p2.font.color.rgb = SLATE_BODY
            p2.space_before = Pt(2)

    # Verification note
    tx_tv = s5.shapes.add_textbox(Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.8))
    tf_tv = tx_tv.text_frame
    p_tv = tf_tv.paragraphs[0]
    p_tv.text = "★ Engineering Verification: Zero external API dependencies or recurring cloud fees. Entire stack runs locally on standard workstation hardware with complete privacy and zero data leakage."
    p_tv.font.name = FONT_BODY
    p_tv.font.size = Pt(10.5)
    p_tv.font.bold = True
    p_tv.font.color.rgb = SLATE_DARK

    # =============================================================
    # SLIDE 6: IMPLEMENTED MODULES OVERVIEW
    # =============================================================
    s6 = prs.slides.add_slide(blank_layout)
    add_slide_background(s6)
    add_header(s6, "Implemented Project Modules (6 Working Components)", "CSP Review 2  |  MODULE ARCHITECTURE", 6)

    mods = [
        ("MODULE 1: Student Dashboard", "Executive retention score, topic counts, urgent alerts, and individual 3D topic cards.", "✓ IMPLEMENTED & TESTED"),
        ("MODULE 2: Log Learning Session", "Multi-parameter input sliders with live AI analysis preview and validated database submit.", "✓ IMPLEMENTED & TESTED"),
        ("MODULE 3: AI Risk Predictor", "Random Forest regression predicting continuous forgetting risk %, retention rate & urgency.", "✓ IMPLEMENTED & TESTED"),
        ("MODULE 4: Memory Decay Simulator", "Metacognitive 'What-If' sandbox comparing baseline decay against spaced review curves.", "✓ IMPLEMENTED & TESTED"),
        ("MODULE 5: Deep Analytics & Insights", "Interactive Plotly scatter matrices, subject risk breakdowns, and trend boxplots.", "✓ IMPLEMENTED & TESTED"),
        ("MODULE 6: Study Records / Database", "Persistent SQLite audit log with record deletion, referential integrity & data seeding.", "✓ IMPLEMENTED & TESTED")
    ]

    m_w = Inches(5.72)
    m_h = Inches(1.5)
    m_gap_x = Inches(0.29)
    m_gap_y = Inches(0.2)
    start_my = Inches(1.4)

    for i, (mtitle, mdesc, mstat) in enumerate(mods):
        row = i // 2
        col = i % 2
        mx = Inches(0.8) + col * (m_w + m_gap_x)
        my = start_my + row * (m_h + m_gap_y)

        c = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, mx, my, m_w, m_h)
        c.fill.solid()
        c.fill.fore_color.rgb = WHITE
        c.line.color.rgb = CARD_BORDER

        # Left blue strip
        strip = s6.shapes.add_shape(MSO_SHAPE.RECTANGLE, mx, my, Inches(0.1), m_h)
        strip.fill.solid()
        strip.fill.fore_color.rgb = BLUE_ACCENT
        strip.line.color.rgb = BLUE_ACCENT

        tx = s6.shapes.add_textbox(mx + Inches(0.25), my + Inches(0.12), m_w - Inches(0.4), m_h - Inches(0.24))
        tf = tx.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.text = mtitle
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(12.5)
        p1.font.bold = True
        p1.font.color.rgb = NAVY_PRIMARY

        p2 = tf.add_paragraph()
        p2.text = mdesc
        p2.font.name = FONT_BODY
        p2.font.size = Pt(10)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(3)

        p3 = tf.add_paragraph()
        p3.text = mstat
        p3.font.name = FONT_HEADING
        p3.font.size = Pt(9.5)
        p3.font.bold = True
        p3.font.color.rgb = GREEN_PASS
        p3.space_before = Pt(4)

    # Bottom note
    tx_s6_f = s6.shapes.add_textbox(Inches(0.8), Inches(6.6), Inches(11.733), Inches(0.4))
    tf_s6_f = tx_s6_f.text_frame
    p_sf = tf_s6_f.paragraphs[0]
    p_sf.text = "★ System Integration Status: All 6 modules are fully linked through unified session state, real-time database reactivity, and shared ML model weights."
    p_sf.font.name = FONT_BODY
    p_sf.font.size = Pt(10)
    p_sf.font.bold = True
    p_sf.font.color.rgb = BLUE_ACCENT

    # =============================================================
    # SLIDE 7: MODULE 1 — STUDENT DASHBOARD
    # =============================================================
    s7 = prs.slides.add_slide(blank_layout)
    add_slide_background(s7)
    add_header(s7, "Module 1 — Student Dashboard", "CSP Review 2  |  WORKING APPLICATION MODULES", 7)

    # Left: Image
    img_path = os.path.join(BASE_DIR, "dashboard_final.png")
    if os.path.exists(img_path):
        s7.shapes.add_picture(img_path, Inches(0.8), Inches(1.35), Inches(6.5), Inches(4.7))
        # Caption below image
        tx_cap = s7.shapes.add_textbox(Inches(0.8), Inches(6.15), Inches(6.5), Inches(0.4))
        p_c = tx_cap.text_frame.paragraphs[0]
        p_c.text = "Fig. 1. Personalized Learning Retention Dashboard (Actual Working UI)."
        p_c.font.name = FONT_BODY
        p_c.font.size = Pt(9.5)
        p_c.font.italic = True
        p_c.font.color.rgb = SLATE_MUTED

    # Right: Description Card
    card_r = s7.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.55), Inches(1.35), Inches(4.98), Inches(5.1))
    card_r.fill.solid()
    card_r.fill.fore_color.rgb = WHITE
    card_r.line.color.rgb = CARD_BORDER

    tx_r = s7.shapes.add_textbox(Inches(7.8), Inches(1.55), Inches(4.5), Inches(4.7))
    tf_r = tx_r.text_frame
    tf_r.word_wrap = True

    pr_h = tf_r.paragraphs[0]
    pr_h.text = "Dashboard Functional Capabilities"
    pr_h.font.name = FONT_HEADING
    pr_h.font.size = Pt(15)
    pr_h.font.bold = True
    pr_h.font.color.rgb = NAVY_PRIMARY

    items_s7 = [
        ("Student Profile Card", "Displays authenticated student name (Renga Pandi), Register No: 9924037003, and active semester standing."),
        ("Composite Learning Score", "Quantifies overall retention health (81%) by balancing quiz mastery, revision cadence, and error frequency."),
        ("Topic Count Metric Cards", "6 visual cards summarizing: Total Topics (8), High-Risk Topics (3), Medium-Risk (2), Low-Risk (3), and Urgent Today."),
        ("Urgent Revision Banners", "Highlight high-risk concepts (e.g. Recursion, Dynamic Programming) demanding same-day active study."),
        ("3D Topic Cards", "Each topic displays quiz performance, elapsed days, mistake counts, forgetting risk %, and targeted review quota.")
    ]

    for h_txt, b_txt in items_s7:
        p1 = tf_r.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10.5)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(8)

        p2 = tf_r.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 8: MODULE 2 — LOG LEARNING SESSION
    # =============================================================
    s8 = prs.slides.add_slide(blank_layout)
    add_slide_background(s8)
    add_header(s8, "Module 2 — Log Learning Session", "CSP Review 2  |  WORKING APPLICATION MODULES", 8)

    # Left: Image
    img_path8 = os.path.join(BASE_DIR, "input_form_final.png")
    if os.path.exists(img_path8):
        s8.shapes.add_picture(img_path8, Inches(0.8), Inches(1.35), Inches(6.5), Inches(4.7))
        tx_cap = s8.shapes.add_textbox(Inches(0.8), Inches(6.15), Inches(6.5), Inches(0.4))
        p_c = tx_cap.text_frame.paragraphs[0]
        p_c.text = "Fig. 2. Learning Session Logging and Analysis Interface (Actual Working UI)."
        p_c.font.name = FONT_BODY
        p_c.font.size = Pt(9.5)
        p_c.font.italic = True
        p_c.font.color.rgb = SLATE_MUTED

    # Right: Description Card
    card_r8 = s8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.55), Inches(1.35), Inches(4.98), Inches(5.1))
    card_r8.fill.solid()
    card_r8.fill.fore_color.rgb = WHITE
    card_r8.line.color.rgb = CARD_BORDER

    tx_r8 = s8.shapes.add_textbox(Inches(7.8), Inches(1.55), Inches(4.5), Inches(4.7))
    tf_r8 = tx_r8.text_frame
    tf_r8.word_wrap = True

    pr_h8 = tf_r8.paragraphs[0]
    pr_h8.text = "Session Logging Workflow & Inputs"
    pr_h8.font.name = FONT_HEADING
    pr_h8.font.size = Pt(15)
    pr_h8.font.bold = True
    pr_h8.font.color.rgb = NAVY_PRIMARY

    items_s8 = [
        ("7 Validated Input Controls", "Subject selection, Topic name, Quiz Score (0-100%), Prior Revisions (0-10), Days Elapsed (0-60), Study Time (10-240 mins), Mistakes Count (0-15)."),
        ("Real-Time AI Preview", "As student adjusts sliders, a dynamic preview card instantly recalculates forgetting risk %, retention %, and urgency tag."),
        ("Verified Submit Button", "Utilizes official Streamlit API st.form_submit_button(width='stretch', type='primary') inside st.form() for guaranteed form processing."),
        ("Persistent DB Commit", "Submitting inserts learning metadata, model predictions, and recommendation text into SQLite with visual celebration balloons.")
    ]

    for h_txt, b_txt in items_s8:
        p1 = tf_r8.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10.5)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(8)

        p2 = tf_r8.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 9: MODULE 3 — AI RISK PREDICTOR
    # =============================================================
    s9 = prs.slides.add_slide(blank_layout)
    add_slide_background(s9)
    add_header(s9, "Module 3 — AI Forgetting Risk Prediction", "CSP Review 2  |  WORKING APPLICATION MODULES", 9)

    # Left: Image
    img_path9 = os.path.join(BASE_DIR, "form_submission_success.png")
    if os.path.exists(img_path9):
        s9.shapes.add_picture(img_path9, Inches(0.8), Inches(1.35), Inches(6.5), Inches(4.7))
        tx_cap = s9.shapes.add_textbox(Inches(0.8), Inches(6.15), Inches(6.5), Inches(0.4))
        p_c = tx_cap.text_frame.paragraphs[0]
        p_c.text = "Fig. 3. AI Inference Outcome and Recommendation for 'Recursion' (82.1% High Risk)."
        p_c.font.name = FONT_BODY
        p_c.font.size = Pt(9.5)
        p_c.font.italic = True
        p_c.font.color.rgb = SLATE_MUTED

    # Right: Description Card
    card_r9 = s9.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.55), Inches(1.35), Inches(4.98), Inches(5.1))
    card_r9.fill.solid()
    card_r9.fill.fore_color.rgb = WHITE
    card_r9.line.color.rgb = CARD_BORDER

    tx_r9 = s9.shapes.add_textbox(Inches(7.8), Inches(1.55), Inches(4.5), Inches(4.7))
    tf_r9 = tx_r9.text_frame
    tf_r9.word_wrap = True

    pr_h9 = tf_r9.paragraphs[0]
    pr_h9.text = "Actual AI Prediction Results"
    pr_h9.font.name = FONT_HEADING
    pr_h9.font.size = Pt(15)
    pr_h9.font.bold = True
    pr_h9.font.color.rgb = NAVY_PRIMARY

    items_s9 = [
        ("Evaluated Topic", "Recursion (Quiz: 54%, Elapsed: 14 days, Revisions: 1, Mistakes: 4)."),
        ("Predicted Forgetting Risk", "82.1% (Imminent cognitive retrieval failure detected)."),
        ("Retention Probability", "17.9% active memory accessibility remaining."),
        ("Risk Classification Tier", "HIGH RISK (Triggered both percentage threshold >= 70% and mistake threshold)."),
        ("Personalized Recommendation", "\"Revise Recursion today and practice 10 questions.\""),
        ("Compound Rule Safety", "Emergency override triggers immediate review if mistakes >= 5 or elapsed days >= 14, preventing false-low complacency.")
    ]

    for h_txt, b_txt in items_s9:
        p1 = tf_r9.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10)
        p1.font.bold = True
        p1.font.color.rgb = RED_ALERT if "HIGH" in b_txt or "82.1%" in b_txt else BLUE_ACCENT
        p1.space_before = Pt(7)

        p2 = tf_r9.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 10: MODULE 4 — INTERACTIVE MEMORY DECAY SIMULATOR
    # =============================================================
    s10 = prs.slides.add_slide(blank_layout)
    add_slide_background(s10)
    add_header(s10, "Module 4 — Interactive Memory Decay Simulator", "CSP Review 2  |  WORKING APPLICATION MODULES", 10)

    # Left: Image
    img_path10 = os.path.join(BASE_DIR, "simulator_final.png")
    if os.path.exists(img_path10):
        s10.shapes.add_picture(img_path10, Inches(0.8), Inches(1.35), Inches(6.5), Inches(4.7))
        tx_cap = s10.shapes.add_textbox(Inches(0.8), Inches(6.15), Inches(6.5), Inches(0.4))
        p_c = tx_cap.text_frame.paragraphs[0]
        p_c.text = "Fig. 4. Interactive Ebbinghaus Memory Decay Simulator comparing decay curves."
        p_c.font.name = FONT_BODY
        p_c.font.size = Pt(9.5)
        p_c.font.italic = True
        p_c.font.color.rgb = SLATE_MUTED

    # Right: Description Card
    card_r10 = s10.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.55), Inches(1.35), Inches(4.98), Inches(5.1))
    card_r10.fill.solid()
    card_r10.fill.fore_color.rgb = WHITE
    card_r10.line.color.rgb = CARD_BORDER

    tx_r10 = s10.shapes.add_textbox(Inches(7.8), Inches(1.55), Inches(4.5), Inches(4.7))
    tf_r10 = tx_r10.text_frame
    tf_r10.word_wrap = True

    pr_h10 = tf_r10.paragraphs[0]
    pr_h10.text = "Metacognitive 'What-If' Sandbox"
    pr_h10.font.name = FONT_HEADING
    pr_h10.font.size = Pt(15)
    pr_h10.font.bold = True
    pr_h10.font.color.rgb = NAVY_PRIMARY

    items_s10 = [
        ("Interactive Sliders", "Students adjust quiz score, prior revisions, elapsed days, and mistakes to see how memory decay shifts in real time."),
        ("Baseline Forgetting Curve", "Solid line plotting exponential memory decay without further intervention: R(t) = exp(-t/S)."),
        ("Spaced Review Trajectory", "Dashed blue curve showing the retention boost achieved by performing just +1 additional spaced revision."),
        ("Target Mastery Benchmark", "Dotted green curve demonstrating the long-term stabilization achieved by mastering the concept at an 85% quiz level."),
        ("50% Forgetting Threshold", "Visual safety line highlighting the critical boundary below which retrieval latency turns into total concept failure.")
    ]

    for h_txt, b_txt in items_s10:
        p1 = tf_r10.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10.5)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(8)

        p2 = tf_r10.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 11: MODULE 5 — ANALYTICS & INSIGHTS
    # =============================================================
    s11 = prs.slides.add_slide(blank_layout)
    add_slide_background(s11)
    add_header(s11, "Module 5 — Deep Analytics & Insights", "CSP Review 2  |  WORKING APPLICATION MODULES", 11)

    # Left: Image
    img_path11 = os.path.join(BASE_DIR, "analytics_final.png")
    if os.path.exists(img_path11):
        s11.shapes.add_picture(img_path11, Inches(0.8), Inches(1.35), Inches(6.5), Inches(4.7))
        tx_cap = s11.shapes.add_textbox(Inches(0.8), Inches(6.15), Inches(6.5), Inches(0.4))
        p_c = tx_cap.text_frame.paragraphs[0]
        p_c.text = "Fig. 5. Multi-Dimensional Academic Analytics & Scatter Correlation Matrix."
        p_c.font.name = FONT_BODY
        p_c.font.size = Pt(9.5)
        p_c.font.italic = True
        p_c.font.color.rgb = SLATE_MUTED

    # Right: Description Card
    card_r11 = s11.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.55), Inches(1.35), Inches(4.98), Inches(5.1))
    card_r11.fill.solid()
    card_r11.fill.fore_color.rgb = WHITE
    card_r11.line.color.rgb = CARD_BORDER

    tx_r11 = s11.shapes.add_textbox(Inches(7.8), Inches(1.55), Inches(4.5), Inches(4.7))
    tf_r11 = tx_r11.text_frame
    tf_r11.word_wrap = True

    pr_h11 = tf_r11.paragraphs[0]
    pr_h11.text = "Analytical Visualizations"
    pr_h11.font.name = FONT_HEADING
    pr_h11.font.size = Pt(15)
    pr_h11.font.bold = True
    pr_h11.font.color.rgb = NAVY_PRIMARY

    items_s11 = [
        ("Forgetting Risk vs Days Elapsed", "Interactive scatter plot mapping risk % against elapsed time, with bubble diameter representing mistake frequency."),
        ("Color-Coded Risk Segmentation", "Bubbles automatically colored: Red (High Risk), Amber (Medium Risk), Green (Low Risk)."),
        ("Subject Vulnerability Breakdown", "Horizontal bar charts aggregating mean forgetting risk by engineering subject (Data Structures vs DBMS vs Algorithms)."),
        ("Revision Variance Analysis", "Boxplots illustrating how revision count reduces cognitive decay variance and stabilizes exam preparedness."),
        ("Actionable Pedagogical Value", "Enables students to identify neglected topics well in advance of semester end examinations.")
    ]

    for h_txt, b_txt in items_s11:
        p1 = tf_r11.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10.5)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(8)

        p2 = tf_r11.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 12: MODULE 6 — STUDY RECORDS & DATABASE
    # =============================================================
    s12 = prs.slides.add_slide(blank_layout)
    add_slide_background(s12)
    add_header(s12, "Module 6 — Study Records and Database", "CSP Review 2  |  WORKING APPLICATION MODULES", 12)

    # Left: Image
    img_path12 = os.path.join(BASE_DIR, "database_final.png")
    if os.path.exists(img_path12):
        s12.shapes.add_picture(img_path12, Inches(0.8), Inches(1.35), Inches(6.5), Inches(4.7))
        tx_cap = s12.shapes.add_textbox(Inches(0.8), Inches(6.15), Inches(6.5), Inches(0.4))
        p_c = tx_cap.text_frame.paragraphs[0]
        p_c.text = "Fig. 6. Relational Study Records & Audit Log Interface (SQLite Backend)."
        p_c.font.name = FONT_BODY
        p_c.font.size = Pt(9.5)
        p_c.font.italic = True
        p_c.font.color.rgb = SLATE_MUTED

    # Right: Description Card
    card_r12 = s12.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.55), Inches(1.35), Inches(4.98), Inches(5.1))
    card_r12.fill.solid()
    card_r12.fill.fore_color.rgb = WHITE
    card_r12.line.color.rgb = CARD_BORDER

    tx_r12 = s12.shapes.add_textbox(Inches(7.8), Inches(1.55), Inches(4.5), Inches(4.7))
    tf_r12 = tx_r12.text_frame
    tf_r12.word_wrap = True

    pr_h12 = tf_r12.paragraphs[0]
    pr_h12.text = "SQLite Relational Architecture"
    pr_h12.font.name = FONT_HEADING
    pr_h12.font.size = Pt(15)
    pr_h12.font.bold = True
    pr_h12.font.color.rgb = NAVY_PRIMARY

    items_s12 = [
        ("Database Engine", "SQLite 3 local file database (data/learning_analytics.db) with foreign key referential integrity."),
        ("Table: students", "Primary profile: student_id (9924037003), name (Renga Pandi), email, semester, created_at."),
        ("Table: learning_records", "Study session events: record_id, subject, topic, quiz_score, revisions, days_elapsed, study_time, mistakes."),
        ("Table: predictions", "Model outputs: prediction_id, record_id, forgetting_risk_pct, risk_level, requires_immediate_revision."),
        ("Table: recommendations", "Prescriptions: recommendation_id, record_id, recommendation_text, action_plan, target_questions, urgency."),
        ("Record Maintenance", "Full tabular audit log with individual record deletion and clean sample data re-seeding.")
    ]

    for h_txt, b_txt in items_s12:
        p1 = tf_r12.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(6)

        p2 = tf_r12.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 13: IMPLEMENTATION RESULTS
    # =============================================================
    s13 = prs.slides.add_slide(blank_layout)
    add_slide_background(s13)
    add_header(s13, "Implementation Results & Module Verification", "CSP Review 2  |  PROJECT VERIFICATION", 13)

    # Table of Implemented Features
    tbl_shape = s13.shapes.add_table(7, 3, Inches(0.8), Inches(1.4), Inches(7.5), Inches(4.3))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(2.6)
    tbl.columns[1].width = Inches(1.8)
    tbl.columns[2].width = Inches(3.1)

    headers_13 = ["Module / Feature", "Implementation Status", "Verification Details"]
    for j, h_text in enumerate(headers_13):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY_PRIMARY
        p = cell.text_frame.paragraphs[0]
        p.text = h_text
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_HEADING
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = WHITE

    row_data_13 = [
        ("Module 1: Student Dashboard", "WORKING", "Metric cards, topic alerts, reactive score"),
        ("Module 2: Log Learning Session", "WORKING", "7 input sliders, live preview, form submit"),
        ("Module 3: AI Risk Predictor", "WORKING", "Random Forest model, 3-tier risk logic"),
        ("Module 4: Memory Simulator", "WORKING", "Plotly multi-curve decay visualizer"),
        ("Module 5: Analytics & Insights", "WORKING", "Scatter matrix, subject bars, trend analysis"),
        ("Module 6: SQLite Database", "WORKING", "4 normalized tables, foreign keys, audit log")
    ]

    for i, (m_name, m_stat, m_det) in enumerate(row_data_13, start=1):
        c0 = tbl.cell(i, 0)
        c0.text_frame.paragraphs[0].text = m_name
        c0.text_frame.paragraphs[0].font.size = Pt(9.5)
        c0.text_frame.paragraphs[0].font.bold = True

        c1 = tbl.cell(i, 1)
        p1 = c1.text_frame.paragraphs[0]
        p1.text = f"✓ {m_stat}"
        p1.alignment = PP_ALIGN.CENTER
        p1.font.size = Pt(10)
        p1.font.bold = True
        p1.font.color.rgb = GREEN_PASS

        c2 = tbl.cell(i, 2)
        c2.text_frame.paragraphs[0].text = m_det
        c2.text_frame.paragraphs[0].font.size = Pt(9)
        c2.text_frame.paragraphs[0].font.color.rgb = SLATE_BODY

        # Alternating background
        for col_idx in range(3):
            cell = tbl.cell(i, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(248, 250, 252) if i % 2 == 1 else WHITE

    # Right Card: Model Evaluation
    card_ml = s13.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.55), Inches(1.4), Inches(3.98), Inches(4.3))
    card_ml.fill.solid()
    card_ml.fill.fore_color.rgb = WHITE
    card_ml.line.color.rgb = CARD_BORDER

    tx_ml = s13.shapes.add_textbox(Inches(8.75), Inches(1.6), Inches(3.58), Inches(3.9))
    tf_ml = tx_ml.text_frame
    tf_ml.word_wrap = True

    p_ml_h = tf_ml.paragraphs[0]
    p_ml_h.text = "Model Evaluation Metrics"
    p_ml_h.font.name = FONT_HEADING
    p_ml_h.font.size = Pt(14)
    p_ml_h.font.bold = True
    p_ml_h.font.color.rgb = NAVY_PRIMARY

    ml_metrics = [
        ("Benchmark Dataset", "2,000 multi-topic synthetic study sessions calibrated to Ebbinghaus stability physics."),
        ("R² (Coeff. of Determination)", "0.9903 (Measures proportion of variance explained; NOT classification accuracy)."),
        ("Mean Absolute Error (MAE)", "2.13% error margin on predicting continuous forgetting risk."),
        ("Root Mean Squared Error (RMSE)", "2.90% penalizing outliers."),
        ("Ensemble Architecture", "150 Decision Trees, max depth 12, bootstrap aggregation.")
    ]

    for mh, md in ml_metrics:
        p1 = tf_ml.add_paragraph()
        p1.text = f"• {mh}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(6)

        p2 = tf_ml.add_paragraph()
        p2.text = md
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # Bottom academic footnote
    tx_fn = s13.shapes.add_textbox(Inches(0.8), Inches(5.9), Inches(11.733), Inches(0.9))
    tf_fn = tx_fn.text_frame
    p_fn = tf_fn.paragraphs[0]
    p_fn.text = "★ Academic Transparency Note: Model metrics are evaluated against a calibrated synthetic cognitive dataset designed for technical coursework. Real-student clinical cohort evaluation across semesters is explicitly designated under Future Scope."
    p_fn.font.name = FONT_BODY
    p_fn.font.size = Pt(9.5)
    p_fn.font.italic = True
    p_fn.font.color.rgb = SLATE_MUTED

    # =============================================================
    # SLIDE 14: TESTING & VERIFICATION
    # =============================================================
    s14 = prs.slides.add_slide(blank_layout)
    add_slide_background(s14)
    add_header(s14, "Testing and Verification Matrix", "CSP Review 2  |  QUALITY ASSURANCE", 14)

    # Professional Testing Table
    tbl_t_shape = s14.shapes.add_table(9, 4, Inches(0.8), Inches(1.35), Inches(11.733), Inches(4.5))
    tbl_t = tbl_t_shape.table
    tbl_t.columns[0].width = Inches(1.2)
    tbl_t.columns[1].width = Inches(3.6)
    tbl_t.columns[2].width = Inches(3.6)
    tbl_t.columns[3].width = Inches(1.333)

    t_headers = ["Test ID", "Test Scenario", "Expected Result", "Status"]
    for j, h_text in enumerate(t_headers):
        cell = tbl_t.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY_PRIMARY
        p = cell.text_frame.paragraphs[0]
        p.text = h_text
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_HEADING
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = WHITE

    test_cases = [
        ("TC-01", "Application Startup & Database Connection", "App launches; loads Renga Pandi profile and SQLite tables.", "PASS"),
        ("TC-02", "Session Input Validation & Bounds", "Validates 0-100% quiz, 0-60 days, 0-15 mistakes without crashes.", "PASS"),
        ("TC-03", "Real-Time AI Preview Calculation", "Dynamic preview updates prediction immediately as sliders move.", "PASS"),
        ("TC-04", "Form Submission & SQLite Persistence", "st.form_submit_button commits record; triggers celebratory UI.", "PASS"),
        ("TC-05", "Emergency Rule Heuristics", "Forces same-day review if mistakes >= 5 or elapsed days >= 14.", "PASS"),
        ("TC-06", "Memory Simulator Multi-Curve Rendering", "Plots baseline, +1 spaced review, and 85% target curves accurately.", "PASS"),
        ("TC-07", "Plotly Analytics Correlation Matrix", "Renders risk vs days scatter with mistake bubble sizes & tooltips.", "PASS"),
        ("TC-08", "Record Deletion & Metric Re-Sync", "Deleting a study record updates database and resets dashboard cards.", "PASS")
    ]

    for i, (tid, tscen, texp, tstat) in enumerate(test_cases, start=1):
        c0 = tbl_t.cell(i, 0)
        c0.text_frame.paragraphs[0].text = tid
        c0.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        c0.text_frame.paragraphs[0].font.size = Pt(9.5)
        c0.text_frame.paragraphs[0].font.bold = True

        c1 = tbl_t.cell(i, 1)
        c1.text_frame.paragraphs[0].text = tscen
        c1.text_frame.paragraphs[0].font.size = Pt(9.5)

        c2 = tbl_t.cell(i, 2)
        c2.text_frame.paragraphs[0].text = texp
        c2.text_frame.paragraphs[0].font.size = Pt(9)
        c2.text_frame.paragraphs[0].font.color.rgb = SLATE_BODY

        c3 = tbl_t.cell(i, 3)
        p3 = c3.text_frame.paragraphs[0]
        p3.text = f"✓ {tstat}"
        p3.alignment = PP_ALIGN.CENTER
        p3.font.size = Pt(10)
        p3.font.bold = True
        p3.font.color.rgb = GREEN_PASS

        for col_idx in range(4):
            cell = tbl_t.cell(i, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(248, 250, 252) if i % 2 == 1 else WHITE

    # Bottom summary
    tx_tsum = s14.shapes.add_textbox(Inches(0.8), Inches(6.1), Inches(11.733), Inches(0.6))
    tf_tsum = tx_tsum.text_frame
    p_ts = tf_tsum.paragraphs[0]
    p_ts.text = "★ Quality Assurance Summary: 8/8 comprehensive test suites executed with 100% pass rate. Verified zero runtime crashes, complete UI reactivity, and strict database referential integrity."
    p_ts.font.name = FONT_BODY
    p_ts.font.size = Pt(10)
    p_ts.font.bold = True
    p_ts.font.color.rgb = BLUE_ACCENT

    # =============================================================
    # SLIDE 15: LIVE PROJECT DEMONSTRATION
    # =============================================================
    s15 = prs.slides.add_slide(blank_layout)
    add_slide_background(s15)
    add_header(s15, "Live Project Demonstration Plan", "CSP Review 2  |  LIVE EVALUATION", 15)

    # Left: Steps Card
    card_steps = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.35), Inches(6.8), Inches(5.1))
    card_steps.fill.solid()
    card_steps.fill.fore_color.rgb = WHITE
    card_steps.line.color.rgb = CARD_BORDER

    tx_st = s15.shapes.add_textbox(Inches(1.0), Inches(1.55), Inches(6.4), Inches(4.7))
    tf_st = tx_st.text_frame
    tf_st.word_wrap = True

    p_st_h = tf_st.paragraphs[0]
    p_st_h.text = "Live Demonstration Sequence for Review 2"
    p_st_h.font.name = FONT_HEADING
    p_st_h.font.size = Pt(15)
    p_st_h.font.bold = True
    p_st_h.font.color.rgb = NAVY_PRIMARY

    demo_steps = [
        ("Step 1: Open Application & Authenticate", "Launch Streamlit on http://localhost:8501; confirm student profile (Renga Pandi, 9924037003)."),
        ("Step 2: Inspect Executive Dashboard", "Examine overall learning score (81%), topic distribution cards, and urgent review alerts."),
        ("Step 3: Log a New Learning Session", "Select subject 'Data Structures', enter topic 'Binary Search Trees', adjust sliders."),
        ("Step 4: Dynamic Prediction Preview", "Demonstrate instantaneous calculation of risk % and recommendation before form submission."),
        ("Step 5: Form Submission & DB Commit", "Click 'Analyze & Save to Database', verify SQLite insertion and celebration balloons."),
        ("Step 6: Run Interactive Simulator", "Navigate to Simulator; adjust revisions slider to observe curve flattening in real time."),
        ("Step 7: Analytics & Audit Log Review", "Inspect scatter matrix and verify the newly added record in the Study Records database.")
    ]

    for sh, sd in demo_steps:
        p1 = tf_st.add_paragraph()
        p1.text = f"{sh}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(5)

        p2 = tf_st.add_paragraph()
        p2.text = sd
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # Right Card: Demo Readiness Badge
    card_ready = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.85), Inches(1.35), Inches(4.68), Inches(5.1))
    card_ready.fill.solid()
    card_ready.fill.fore_color.rgb = RGBColor(238, 242, 255)
    card_ready.line.color.rgb = RGBColor(199, 210, 254)

    tx_rd = s15.shapes.add_textbox(Inches(8.1), Inches(1.6), Inches(4.2), Inches(4.6))
    tf_rd = tx_rd.text_frame
    tf_rd.word_wrap = True

    prd_h = tf_rd.paragraphs[0]
    prd_h.text = "⚡ System Readiness Status"
    prd_h.font.name = FONT_HEADING
    prd_h.font.size = Pt(15)
    prd_h.font.bold = True
    prd_h.font.color.rgb = BLUE_ACCENT

    items_rd = [
        ("Local Runtime Active", "Streamlit server running on http://localhost:8501."),
        ("Trained ML Weights Ready", "models/forgetting_model.pkl pre-loaded into memory."),
        ("Sample Database Seeded", "8 representative technical topics ready for immediate inspection."),
        ("Interactive Viva Ready", "Evaluator can suggest any arbitrary inputs (e.g., 90% score, 30 days ago, 6 mistakes) to observe real-time AI response.")
    ]

    for rh, rd in items_rd:
        p1 = tf_rd.add_paragraph()
        p1.text = f"• {rh}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10.5)
        p1.font.bold = True
        p1.font.color.rgb = NAVY_PRIMARY
        p1.space_before = Pt(10)

        p2 = tf_rd.add_paragraph()
        p2.text = rd
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(2)

    # Prominent callout
    tx_call = s15.shapes.add_textbox(Inches(8.1), Inches(5.3), Inches(4.2), Inches(0.9))
    tf_c = tx_call.text_frame
    p_c = tf_c.paragraphs[0]
    p_c.text = "\"Working project demonstration will be performed live during Review 2 evaluation.\""
    p_c.font.name = FONT_HEADING
    p_c.font.size = Pt(12)
    p_c.font.bold = True
    p_c.font.color.rgb = BLUE_ACCENT

    # =============================================================
    # SLIDE 16: LIMITATIONS & FUTURE SCOPE
    # =============================================================
    s16 = prs.slides.add_slide(blank_layout)
    add_slide_background(s16)
    add_header(s16, "Limitations and Future Scope", "CSP Review 2  |  PROJECT ROADMAP", 16)

    col16_w = Inches(5.72)
    col16_h = Inches(5.0)

    # Left: Limitations
    c_lim = s16.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.4), col16_w, col16_h)
    c_lim.fill.solid()
    c_lim.fill.fore_color.rgb = WHITE
    c_lim.line.color.rgb = CARD_BORDER

    # Red top accent
    acc_l = s16.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.4), col16_w, Inches(0.08))
    acc_l.fill.solid()
    acc_l.fill.fore_color.rgb = RED_ALERT
    acc_l.line.color.rgb = RED_ALERT

    tx_lim = s16.shapes.add_textbox(Inches(1.05), Inches(1.6), col16_w - Inches(0.5), col16_h - Inches(0.4))
    tf_lim = tx_lim.text_frame
    tf_lim.word_wrap = True

    p_lh = tf_lim.paragraphs[0]
    p_lh.text = "CURRENT SYSTEM LIMITATIONS"
    p_lh.font.name = FONT_HEADING
    p_lh.font.size = Pt(14)
    p_lh.font.bold = True
    p_lh.font.color.rgb = RED_ALERT

    lim_points = [
        ("Synthetic Calibration Benchmark", "Model currently trained on 2,000 synthetic study sessions calibrated to Ebbinghaus physics; real-student clinical cohort data is limited at this review stage."),
        ("Dependence on Self-Reporting", "Prediction fidelity currently relies on accurate student reporting of study time and mistake frequencies."),
        ("Single-User Local Runtime", "Application runs locally with SQLite persistence rather than multi-tenant cloud authentication."),
        ("Absence of Automated Code Grading", "System assesses quiz scores and mistakes but does not directly compile or execute student programming code.")
    ]

    for lh, ld in lim_points:
        p1 = tf_lim.add_paragraph()
        p1.text = f"• {lh}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10.5)
        p1.font.bold = True
        p1.font.color.rgb = NAVY_PRIMARY
        p1.space_before = Pt(8)

        p2 = tf_lim.add_paragraph()
        p2.text = ld
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(2)

    # Right: Future Scope
    c_fut = s16.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.81), Inches(1.4), col16_w, col16_h)
    c_fut.fill.solid()
    c_fut.fill.fore_color.rgb = WHITE
    c_fut.line.color.rgb = CARD_BORDER

    # Green top accent
    acc_f = s16.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.81), Inches(1.4), col16_w, Inches(0.08))
    acc_f.fill.solid()
    acc_f.fill.fore_color.rgb = GREEN_PASS
    acc_f.line.color.rgb = GREEN_PASS

    tx_fut = s16.shapes.add_textbox(Inches(7.06), Inches(1.6), col16_w - Inches(0.5), col16_h - Inches(0.4))
    tf_fut = tx_fut.text_frame
    tf_fut.word_wrap = True

    p_fh = tf_fut.paragraphs[0]
    p_fh.text = "FUTURE RESEARCH & DEVELOPMENT SCOPE"
    p_fh.font.name = FONT_HEADING
    p_fh.font.size = Pt(14)
    p_fh.font.bold = True
    p_fh.font.color.rgb = GREEN_PASS

    fut_points = [
        ("Campus LMS Integration", "Integrate with Moodle / Canvas via LTI 1.3 standards to automatically ingest quiz scores and assignments."),
        ("IDE & Git Commit Telemetry", "Develop VS Code extension tracking compile errors, test failures, and coding cadence automatically."),
        ("Mobile Push Notification Engine", "Deliver timed revision alerts via Android app / WhatsApp push notifications when decay approaches 70%."),
        ("Multi-Cohort Longitudinal Trials", "Conduct semester-long clinical trials across 500+ undergraduate CSE students to validate retention boosts."),
        ("Teacher & Mentor Analytics Portal", "Provide faculty with batch-level forgetfulness heatmaps to adjust classroom review schedules dynamically.")
    ]

    for fh, fd in fut_points:
        p1 = tf_fut.add_paragraph()
        p1.text = f"• {fh}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10.5)
        p1.font.bold = True
        p1.font.color.rgb = NAVY_PRIMARY
        p1.space_before = Pt(6)

        p2 = tf_fut.add_paragraph()
        p2.text = fd
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 17: IEEE RESEARCH PAPER DELIVERABLE
    # =============================================================
    s17 = prs.slides.add_slide(blank_layout)
    add_slide_background(s17)
    add_header(s17, "IEEE Research Paper Deliverable", "CSP Review 2  |  ACADEMIC DOCUMENTATION", 17)

    # Left: Image of Paper Page 1
    img_path17 = os.path.join(BASE_DIR, "ieee_paper_page1.png")
    if os.path.exists(img_path17):
        s17.shapes.add_picture(img_path17, Inches(0.8), Inches(1.35), Inches(4.3), Inches(5.1))
        tx_cap = s17.shapes.add_textbox(Inches(0.8), Inches(6.5), Inches(4.3), Inches(0.4))
        p_c = tx_cap.text_frame.paragraphs[0]
        p_c.text = "Fig. 7. First Page of IEEE Technical Paper Deliverable."
        p_c.font.name = FONT_BODY
        p_c.font.size = Pt(9)
        p_c.font.italic = True
        p_c.font.color.rgb = SLATE_MUTED

    # Right: Description Card
    card_r17 = s17.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.35), Inches(1.35), Inches(7.18), Inches(5.1))
    card_r17.fill.solid()
    card_r17.fill.fore_color.rgb = WHITE
    card_r17.line.color.rgb = CARD_BORDER

    tx_r17 = s17.shapes.add_textbox(Inches(5.6), Inches(1.55), Inches(6.7), Inches(4.7))
    tf_r17 = tx_r17.text_frame
    tf_r17.word_wrap = True

    pr_h17 = tf_r17.paragraphs[0]
    pr_h17.text = "IEEE-Format Technical Research Paper"
    pr_h17.font.name = FONT_HEADING
    pr_h17.font.size = Pt(15)
    pr_h17.font.bold = True
    pr_h17.font.color.rgb = NAVY_PRIMARY

    items_s17 = [
        ("Paper Title", "AI-Based Personalized Learning Forgetfulness Analyzer: An Ebbinghaus-Inspired Machine Learning Framework for Spaced Knowledge Retention."),
        ("Authorship", "Renga Pandi, Badusha K.S, Aiden Vinod, Solaman Shaji (Department of Computer Science and Engineering, Kalasalingam Academy of Research and Education)."),
        ("Comprehensive Scale", "Complete 22-section academic research paper spanning 6,859 words (~9 pages in IEEE two-column format)."),
        ("Formal Elements", "5 formal IEEE tables, 4 embedded project screenshot figures, mathematical derivations (R(t), S, F), and 26 peer-reviewed academic references [1]-[26]."),
        ("Key Sections Covered", "Abstract, Literature Survey (Table I), Research Gap, System Architecture, Feature Importances (Table II), Random Forest Modeling, Risk Tiers (Table III), Database Design (Table IV), Testing Matrix (Table V), Limitations, and Future Scope."),
        ("Deliverable Role", "Prepared and submitted as official technical academic documentation for CSP Review 2 evaluation (not claiming external publication).")
    ]

    for h_txt, b_txt in items_s17:
        p1 = tf_r17.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_HEADING
        p1.font.size = Pt(10)
        p1.font.bold = True
        p1.font.color.rgb = BLUE_ACCENT
        p1.space_before = Pt(6)

        p2 = tf_r17.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 18: CONCLUSION & THANK YOU
    # =============================================================
    s18 = prs.slides.add_slide(blank_layout)
    add_slide_background(s18, NAVY_PRIMARY)

    # Top accent line
    acc18 = s18.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.12))
    acc18.fill.solid()
    acc18.fill.fore_color.rgb = BLUE_ACCENT
    acc18.line.color.rgb = BLUE_ACCENT

    # Conclusion Card in Dark Theme
    c18 = s18.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(0.85), Inches(11.333), Inches(2.6))
    c18.fill.solid()
    c18.fill.fore_color.rgb = RGBColor(26, 46, 82)
    c18.line.color.rgb = RGBColor(59, 130, 246)

    tx_c18 = s18.shapes.add_textbox(Inches(1.3), Inches(1.05), Inches(10.733), Inches(2.2))
    tf_c18 = tx_c18.text_frame
    tf_c18.word_wrap = True

    p_ch = tf_c18.paragraphs[0]
    p_ch.text = "Review 2 Project Summary & Conclusion"
    p_ch.font.name = FONT_HEADING
    p_ch.font.size = Pt(16)
    p_ch.font.bold = True
    p_ch.font.color.rgb = BLUE_LIGHT

    p_ct = tf_c18.add_paragraph()
    p_ct.text = "\"The AI-Based Personalized Learning Forgetfulness Analyzer has been implemented as an interactive Streamlit-based learning analytics system. The system analyzes learner activity, estimates topic-level forgetting risk, generates personalized revision recommendations, stores learning records, and presents insights through an interactive dashboard. The implemented modules provide a practical foundation for personalized revision and future adaptive learning systems.\""
    p_ct.font.name = FONT_BODY
    p_ct.font.size = Pt(12)
    p_ct.font.color.rgb = WHITE
    p_ct.space_before = Pt(8)

    # Big Thank You block
    tx_ty = s18.shapes.add_textbox(Inches(1.0), Inches(3.7), Inches(11.333), Inches(1.3))
    tf_ty = tx_ty.text_frame
    tf_ty.margin_left = tf_ty.margin_top = 0
    p_ty = tf_ty.paragraphs[0]
    p_ty.alignment = PP_ALIGN.CENTER
    p_ty.text = "THANK YOU!"
    p_ty.font.name = FONT_HEADING
    p_ty.font.size = Pt(36)
    p_ty.font.bold = True
    p_ty.font.color.rgb = WHITE

    p_qd = tf_ty.add_paragraph()
    p_qd.alignment = PP_ALIGN.CENTER
    p_qd.text = "Questions & Discussion  |  CSP Review 2 Evaluation"
    p_qd.font.name = FONT_HEADING
    p_qd.font.size = Pt(15)
    p_qd.font.bold = True
    p_qd.font.color.rgb = RGBColor(147, 197, 253)
    p_qd.space_before = Pt(4)

    # Team contact line
    tx_tc = s18.shapes.add_textbox(Inches(1.0), Inches(5.2), Inches(11.333), Inches(1.5))
    tf_tc = tx_tc.text_frame
    tf_tc.margin_left = tf_tc.margin_top = 0

    p_names = tf_tc.paragraphs[0]
    p_names.alignment = PP_ALIGN.CENTER
    p_names.text = "Team Members: Renga Pandi (9924037003)  •  Badusha K.S (9924037002)  •  Aiden Vinod (9924037001)  •  Solaman Shaji (9924037006)"
    p_names.font.name = FONT_HEADING
    p_names.font.size = Pt(11)
    p_names.font.bold = True
    p_names.font.color.rgb = RGBColor(226, 232, 240)

    p_dept = tf_tc.add_paragraph()
    p_dept.alignment = PP_ALIGN.CENTER
    p_dept.text = "Department of Computer Science and Engineering  |  Kalasalingam Academy of Research and Education"
    p_dept.font.name = FONT_BODY
    p_dept.font.size = Pt(10.5)
    p_dept.font.color.rgb = RGBColor(148, 163, 184)
    p_dept.space_before = Pt(4)

    p_email = tf_tc.add_paragraph()
    p_email.alignment = PP_ALIGN.CENTER
    p_email.text = "Primary Contact: 9924037003@klu.ac.in  |  Application Live on Localhost:8501"
    p_email.font.name = FONT_BODY
    p_email.font.size = Pt(10)
    p_email.font.color.rgb = BLUE_LIGHT
    p_email.space_before = Pt(4)

    print(f"[INFO] Saving complete presentation to {OUTPUT_PPTX}...")
    prs.save(OUTPUT_PPTX)
    print(f"[SUCCESS] Presentation created at: {OUTPUT_PPTX}")
    print(f"[INFO] File size: {os.path.getsize(OUTPUT_PPTX)} bytes")

if __name__ == "__main__":
    create_deck()
