"""
Premium Presentation Generator for CSP Review 2:
AI-Based Personalized Learning Forgetfulness Analyzer
Redesigned for University CSE Project Review (Review 2).
Output: CSP_Review_2_AI_Based_Personalized_Learning_Forgetfulness_Analyzer_BEAUTIFUL.pptx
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
OUTPUT_PPTX = os.path.join(BASE_DIR, "CSP_Review_2_AI_Based_Personalized_Learning_Forgetfulness_Analyzer_BEAUTIFUL.pptx")

# -------------------------------------------------------------
# PREMIUM COLOR SYSTEM
# -------------------------------------------------------------
NAVY_HERO     = RGBColor(11, 23, 44)       # #0B172C Deep Tech Navy
NAVY_SURFACE  = RGBColor(19, 36, 64)       # #132440 Elevated Navy Card
BLUE_PRIMARY  = RGBColor(37, 99, 235)      # #2563EB Royal Tech Blue
BLUE_GLOW     = RGBColor(96, 165, 250)     # #60A5FA Soft Blue Accent
CYAN_ACCENT   = RGBColor(14, 165, 233)     # #0EA5E9 Sky Cyan
PURPLE_ACCENT = RGBColor(124, 58, 237)     # #7C3AED Subtle Tech Violet
SLATE_DARK    = RGBColor(15, 23, 42)       # #0F172A Primary Headings
SLATE_BODY    = RGBColor(51, 65, 85)       # #334155 Body Text
SLATE_MUTED   = RGBColor(100, 116, 139)    # #64748B Subtitles & Captions
WHITE         = RGBColor(255, 255, 255)    # #FFFFFF Clean White
CARD_WHITE    = RGBColor(255, 255, 255)    # Surface White
CARD_BORDER   = RGBColor(226, 232, 240)    # #E2E8F0 Subtle Stroke
BORDER_FOCUS  = RGBColor(199, 210, 254)    # #C7D2FE Highlight Stroke
BG_CANVAS     = RGBColor(248, 250, 252)    # #F8FAFC Ultra-clean canvas
GREEN_PASS    = RGBColor(16, 185, 129)     # #10B981 Success / Working Green
GREEN_BG      = RGBColor(236, 253, 245)     # #ECFDF5 Green Pill
AMBER_WARN    = RGBColor(245, 158, 11)     # #F59E0B Warning Amber
AMBER_BG      = RGBColor(254, 243, 199)     # #FEF3C7 Amber Pill
RED_ALERT     = RGBColor(239, 68, 68)      # #EF4444 Alert Red
RED_BG        = RGBColor(254, 226, 226)     # #FEE2E2 Red Pill

FONT_TITLE = "Segoe UI"
FONT_BODY  = "Segoe UI"

def build_presentation():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # -------------------------------------------------------------
    # CORE DESIGN PRIMITIVES
    # -------------------------------------------------------------
    def apply_canvas_bg(slide, color=BG_CANVAS):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = color
        bg.line.fill.background()
        return bg

    def apply_slide_header(slide, title, category, slide_num, dark=False):
        # Top accent gradient simulation line
        bar1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(4.5), Inches(0.08))
        bar1.fill.solid()
        bar1.fill.fore_color.rgb = BLUE_PRIMARY
        bar1.line.fill.background()

        bar2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.5), 0, Inches(4.5), Inches(0.08))
        bar2.fill.solid()
        bar2.fill.fore_color.rgb = CYAN_ACCENT
        bar2.line.fill.background()

        bar3 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(9.0), 0, Inches(4.333), Inches(0.08))
        bar3.fill.solid()
        bar3.fill.fore_color.rgb = PURPLE_ACCENT
        bar3.line.fill.background()

        # Category pill
        cat_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.28), Inches(3.2), Inches(0.3))
        cat_box.fill.solid()
        cat_box.fill.fore_color.rgb = RGBColor(224, 231, 255) if not dark else NAVY_SURFACE
        cat_box.line.color.rgb = BORDER_FOCUS if not dark else BLUE_PRIMARY
        cat_box.line.width = Pt(1)
        tf_c = cat_box.text_frame
        tf_c.margin_left = tf_c.margin_right = tf_c.margin_top = tf_c.margin_bottom = 0
        p_c = tf_c.paragraphs[0]
        p_c.alignment = PP_ALIGN.CENTER
        p_c.text = category.upper()
        p_c.font.name = FONT_TITLE
        p_c.font.size = Pt(9)
        p_c.font.bold = True
        p_c.font.color.rgb = BLUE_PRIMARY if not dark else BLUE_GLOW

        # Title
        tx_t = slide.shapes.add_textbox(Inches(0.8), Inches(0.62), Inches(9.8), Inches(0.55))
        tf_t = tx_t.text_frame
        tf_t.margin_left = tf_t.margin_right = tf_t.margin_top = tf_t.margin_bottom = 0
        p_t = tf_t.paragraphs[0]
        p_t.text = title
        p_t.font.name = FONT_TITLE
        p_t.font.size = Pt(23)
        p_t.font.bold = True
        p_t.font.color.rgb = SLATE_DARK if not dark else WHITE

        # Slide Number Pill
        num_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.65), Inches(0.32), Inches(0.9), Inches(0.32))
        num_box.fill.solid()
        num_box.fill.fore_color.rgb = RGBColor(241, 245, 249) if not dark else NAVY_SURFACE
        num_box.line.color.rgb = CARD_BORDER if not dark else BLUE_PRIMARY
        tf_n = num_box.text_frame
        tf_n.margin_left = tf_n.margin_right = tf_n.margin_top = tf_n.margin_bottom = 0
        p_n = tf_n.paragraphs[0]
        p_n.alignment = PP_ALIGN.CENTER
        p_n.text = f"{slide_num:02d} / 18"
        p_n.font.name = FONT_TITLE
        p_n.font.size = Pt(9.5)
        p_n.font.bold = True
        p_n.font.color.rgb = SLATE_MUTED if not dark else BLUE_GLOW

        # Bottom Footer
        foot_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(7.05), Inches(11.733), Inches(0.01))
        foot_line.fill.solid()
        foot_line.fill.fore_color.rgb = CARD_BORDER if not dark else RGBColor(30, 58, 95)
        foot_line.line.fill.background()

        tx_f = slide.shapes.add_textbox(Inches(0.8), Inches(7.12), Inches(11.733), Inches(0.28))
        tf_f = tx_f.text_frame
        tf_f.margin_left = tf_f.margin_right = tf_f.margin_top = tf_f.margin_bottom = 0
        p_f = tf_f.paragraphs[0]
        p_f.text = "AI-Based Personalized Learning Forgetfulness Analyzer  |  CSP Review 2  |  Kalasalingam Academy of Research and Education"
        p_f.font.name = FONT_BODY
        p_f.font.size = Pt(8.5)
        p_f.font.color.rgb = SLATE_MUTED if not dark else RGBColor(148, 163, 184)

    def add_card(slide, left, top, width, height, bg_color=CARD_WHITE, border_color=CARD_BORDER, border_width=1):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = bg_color
        card.line.color.rgb = border_color
        card.line.width = Pt(border_width)
        return card

    def add_browser_frame(slide, left, top, width, height, img_path, caption=None):
        # Outer Browser Shell
        shell = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        shell.fill.solid()
        shell.fill.fore_color.rgb = CARD_WHITE
        shell.line.color.rgb = RGBColor(203, 213, 225)
        shell.line.width = Pt(1.5)

        # Chrome Header Bar
        bar_h = Inches(0.35)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, bar_h)
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor(241, 245, 249)
        bar.line.color.rgb = RGBColor(203, 213, 225)
        bar.line.width = Pt(1)

        # 3 macOS/Chrome window dots
        dot_r = Inches(0.09)
        d_y = top + Inches(0.12)
        c_red = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.15), d_y, dot_r, dot_r)
        c_red.fill.solid(); c_red.fill.fore_color.rgb = RGBColor(248, 113, 113); c_red.line.fill.background()
        c_amb = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.28), d_y, dot_r, dot_r)
        c_amb.fill.solid(); c_amb.fill.fore_color.rgb = RGBColor(251, 191, 36); c_amb.line.fill.background()
        c_grn = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.41), d_y, dot_r, dot_r)
        c_grn.fill.solid(); c_grn.fill.fore_color.rgb = RGBColor(74, 222, 128); c_grn.line.fill.background()

        # Simulated URL bar
        url_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left + Inches(0.65), top + Inches(0.06), width - Inches(0.85), Inches(0.22))
        url_box.fill.solid(); url_box.fill.fore_color.rgb = WHITE
        url_box.line.color.rgb = RGBColor(226, 232, 240)
        tf_u = url_box.text_frame
        tf_u.margin_left = Inches(0.1); tf_u.margin_top = 0
        pu = tf_u.paragraphs[0]
        pu.text = "🔒 http://localhost:8501  —  Personalized Learning Retention Dashboard"
        pu.font.name = FONT_BODY
        pu.font.size = Pt(8)
        pu.font.color.rgb = SLATE_MUTED

        # Insert Image
        if os.path.exists(img_path):
            img_top = top + bar_h
            img_h = height - bar_h
            slide.shapes.add_picture(img_path, left + Inches(0.01), img_top, width - Inches(0.02), img_h - Inches(0.01))

        # Optional Caption below
        if caption:
            tx_c = slide.shapes.add_textbox(left, top + height + Inches(0.06), width, Inches(0.3))
            p_cap = tx_c.text_frame.paragraphs[0]
            p_cap.text = caption
            p_cap.font.name = FONT_BODY
            p_cap.font.size = Pt(9.5)
            p_cap.font.italic = True
            p_cap.font.color.rgb = SLATE_MUTED

    # =============================================================
    # SLIDE 1: COVER SLIDE (Hero Dark Technology Aesthetic)
    # =============================================================
    s1 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s1, NAVY_HERO)

    # Decorative tech accent lines in background
    acc1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.12))
    acc1.fill.solid(); acc1.fill.fore_color.rgb = BLUE_PRIMARY; acc1.line.fill.background()

    # Abstract Technology / AI badge
    s1_pill = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(0.85), Inches(4.5), Inches(0.42))
    s1_pill.fill.solid(); s1_pill.fill.fore_color.rgb = NAVY_SURFACE
    s1_pill.line.color.rgb = BLUE_PRIMARY; s1_pill.line.width = Pt(1.5)
    p_sp = s1_pill.text_frame.paragraphs[0]
    p_sp.alignment = PP_ALIGN.CENTER
    p_sp.text = "⚡  COMMUNITY SERVICE PROJECT (CSP) — REVIEW 2"
    p_sp.font.name = FONT_TITLE
    p_sp.font.size = Pt(10.5)
    p_sp.font.bold = True
    p_sp.font.color.rgb = CYAN_ACCENT

    # Main Project Title
    tx_s1_t = s1.shapes.add_textbox(Inches(1.0), Inches(1.4), Inches(11.3), Inches(1.5))
    tf_s1_t = tx_s1_t.text_frame; tf_s1_t.word_wrap = True
    tf_s1_t.margin_left = tf_s1_t.margin_top = tf_s1_t.margin_right = tf_s1_t.margin_bottom = 0
    p1 = tf_s1_t.paragraphs[0]
    p1.text = "AI-Based Personalized Learning\nForgetfulness Analyzer"
    p1.font.name = FONT_TITLE
    p1.font.size = Pt(36)
    p1.font.bold = True
    p1.font.color.rgb = WHITE

    # Subtitle
    tx_s1_sub = s1.shapes.add_textbox(Inches(1.0), Inches(3.08), Inches(11.3), Inches(0.65))
    tf_s1_sub = tx_s1_sub.text_frame
    tf_s1_sub.margin_left = tf_s1_sub.margin_top = tf_s1_sub.margin_right = tf_s1_sub.margin_bottom = 0
    p_sub = tf_s1_sub.paragraphs[0]
    p_sub.text = "TECHNICAL IMPLEMENTATION, TESTING & VERIFICATION"
    p_sub.font.name = FONT_TITLE
    p_sub.font.size = Pt(13)
    p_sub.font.bold = True
    p_sub.font.color.rgb = BLUE_GLOW

    p_sub2 = tf_s1_sub.add_paragraph()
    p_sub2.text = "An Ebbinghaus-Inspired Machine Learning Framework for Spaced Knowledge Retention & Continuous Decay Prediction"
    p_sub2.font.name = FONT_BODY
    p_sub2.font.size = Pt(11.5)
    p_sub2.font.italic = True
    p_sub2.font.color.rgb = RGBColor(203, 213, 225)
    p_sub2.space_before = Pt(3)

    # 4 Team Member Cards
    team = [
        ("Renga Pandi", "9924037003", "9924037003@klu.ac.in", "Lead / ML Pipeline"),
        ("Badusha K.S", "9924037002", "9924037002@klu.ac.in", "Frontend & UI Design"),
        ("Aiden Vinod", "9924037001", "9924037001@klu.ac.in", "Database & SQLite"),
        ("Solaman Shaji", "9924037006", "9924037006@klu.ac.in", "Testing & Verification")
    ]
    card_w = Inches(2.68)
    card_gap = Inches(0.24)
    start_x = Inches(1.0)
    card_y = Inches(4.0)
    card_h = Inches(1.9)

    for i, (name, reg, email, role) in enumerate(team):
        cx = start_x + i * (card_w + card_gap)
        cbox = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, cx, card_y, card_w, card_h)
        cbox.fill.solid(); cbox.fill.fore_color.rgb = NAVY_SURFACE
        cbox.line.color.rgb = RGBColor(59, 130, 246); cbox.line.width = Pt(1.5)

        tf = cbox.text_frame
        tf.margin_left = tf.margin_right = Inches(0.18)
        tf.margin_top = Inches(0.16)
        tf.word_wrap = True

        p_nm = tf.paragraphs[0]
        p_nm.text = name
        p_nm.font.name = FONT_TITLE
        p_nm.font.size = Pt(13.5)
        p_nm.font.bold = True
        p_nm.font.color.rgb = WHITE

        p_rg = tf.add_paragraph()
        p_rg.text = f"ID: {reg}"
        p_rg.font.name = FONT_BODY
        p_rg.font.size = Pt(10.5)
        p_rg.font.bold = True
        p_rg.font.color.rgb = CYAN_ACCENT
        p_rg.space_before = Pt(2)

        p_em = tf.add_paragraph()
        p_em.text = email
        p_em.font.name = FONT_BODY
        p_em.font.size = Pt(9)
        p_em.font.color.rgb = RGBColor(203, 213, 225)
        p_em.space_before = Pt(2)

        p_ro = tf.add_paragraph()
        p_ro.text = f"Role: {role}"
        p_ro.font.name = FONT_BODY
        p_ro.font.size = Pt(8.5)
        p_ro.font.italic = True
        p_ro.font.color.rgb = RGBColor(148, 163, 184)
        p_ro.space_before = Pt(3)

    # University Footer
    tx_dept = s1.shapes.add_textbox(Inches(1.0), Inches(6.15), Inches(11.3), Inches(0.75))
    tf_d = tx_dept.text_frame
    tf_d.margin_left = tf_d.margin_top = 0
    pd1 = tf_d.paragraphs[0]
    pd1.text = "Department of Computer Science and Engineering"
    pd1.font.name = FONT_TITLE
    pd1.font.size = Pt(12)
    pd1.font.bold = True
    pd1.font.color.rgb = WHITE

    pd2 = tf_d.add_paragraph()
    pd2.text = "Kalasalingam Academy of Research and Education (Deemed to be University), Tamil Nadu, India"
    pd2.font.name = FONT_BODY
    pd2.font.size = Pt(10.5)
    pd2.font.color.rgb = RGBColor(148, 163, 184)

    # =============================================================
    # SLIDE 2: PROBLEM STATEMENT (3 Beautiful Visual Cards)
    # =============================================================
    s2 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s2)
    apply_slide_header(s2, "Problem Statement", "CSP Review 2  |  Project Motivation", 2)

    col_w = Inches(3.68)
    gap_x = Inches(0.34)
    y_top = Inches(1.35)
    h_box = Inches(4.35)

    cards_s2 = [
        (
            "🧠 Rapid Cognitive Forgetting",
            RED_ALERT,
            RED_BG,
            [
                ("Ebbinghaus Decay Reality", "Human memory decays exponentially when learning material is not systematically reinforced through spaced retrieval."),
                ("Massive Retention Loss", "Cognitive psychology shows that students shed 50% to 70% of newly learned technical details within 48 to 72 hours."),
                ("Cramming Failure", "Massed practice (cramming right before exams) fails to consolidate knowledge into permanent long-term memory.")
            ]
        ),
        (
            "📅 Static Revision Schedules",
            AMBER_WARN,
            AMBER_BG,
            [
                ("Rigid Calendar Paradigms", "Students typically follow static, calendar-bound schedules that treat every technical topic identically."),
                ("No Mastery Awareness", "Fixed intervals ignore individual topic difficulty, conceptual mastery, or prior mistake frequency."),
                ("Misallocated Effort", "Strong topics are over-revised unnecessarily, while fragile prerequisite topics are neglected completely.")
            ]
        ),
        (
            "⚠️ Illusion of Competence",
            BLUE_PRIMARY,
            RGBColor(238, 242, 255),
            [
                ("False Sense of Mastery", "Learners mistakenly assume that because a topic felt easy in a past quiz, it remains readily accessible weeks later."),
                ("Cumulative CS Failure", "Computer science curricula are hierarchical: forgetting recursion breaks dynamic programming; forgetting normal forms breaks DB design."),
                ("No Predictive Triggers", "Modern LMS platforms record past scores passively without providing automated retention decay alarms.")
            ]
        )
    ]

    for i, (title, color, fill_pill, items) in enumerate(cards_s2):
        bx = Inches(0.8) + i * (col_w + gap_x)
        c = add_card(s2, bx, y_top, col_w, h_box, border_color=CARD_BORDER, border_width=1.5)

        # Top Accent Ribbon
        rib = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, bx, y_top, col_w, Inches(0.08))
        rib.fill.solid(); rib.fill.fore_color.rgb = color; rib.line.fill.background()

        # Card Title
        tx = s2.shapes.add_textbox(bx + Inches(0.25), y_top + Inches(0.2), col_w - Inches(0.5), h_box - Inches(0.3))
        tf = tx.text_frame; tf.word_wrap = True
        pt = tf.paragraphs[0]
        pt.text = title
        pt.font.name = FONT_TITLE
        pt.font.size = Pt(13.5)
        pt.font.bold = True
        pt.font.color.rgb = SLATE_DARK

        for head_pt, desc_pt in items:
            p1 = tf.add_paragraph()
            p1.text = f"• {head_pt}:"
            p1.font.name = FONT_TITLE
            p1.font.size = Pt(10.5)
            p1.font.bold = True
            p1.font.color.rgb = color
            p1.space_before = Pt(9)

            p2 = tf.add_paragraph()
            p2.text = desc_pt
            p2.font.name = FONT_BODY
            p2.font.size = Pt(9.5)
            p2.font.color.rgb = SLATE_BODY
            p2.space_before = Pt(1)

    # Bottom Core Mandate Banner
    s2_bot = add_card(s2, Inches(0.8), Inches(5.9), Inches(11.733), Inches(0.95), bg_color=RGBColor(238, 242, 255), border_color=BORDER_FOCUS, border_width=1.5)
    tf_sb = s2_bot.text_frame
    tf_sb.margin_left = tf_sb.margin_right = Inches(0.35); tf_sb.margin_top = Inches(0.12)
    p_sb1 = tf_sb.paragraphs[0]
    p_sb1.text = "🎯 CORE PROJECT MANDATE:"
    p_sb1.font.name = FONT_TITLE
    p_sb1.font.size = Pt(10.5)
    p_sb1.font.bold = True
    p_sb1.font.color.rgb = BLUE_PRIMARY

    p_sb2 = tf_sb.add_paragraph()
    p_sb2.text = "\"Estimate topic-level forgetting risk and recommend when revision should be performed with personalized practice quotas.\""
    p_sb2.font.name = FONT_TITLE
    p_sb2.font.size = Pt(12)
    p_sb2.font.bold = True
    p_sb2.font.color.rgb = SLATE_DARK
    p_sb2.space_before = Pt(2)

    # =============================================================
    # SLIDE 3: OBJECTIVES (Numbered Cards with Green Badges)
    # =============================================================
    s3 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s3)
    apply_slide_header(s3, "Project Objectives & Implementation Status", "CSP Review 2  |  Review 2 Verification", 3)

    objs = [
        ("01", "Multi-Factor Learning Retention Estimation", "Quantifies memory stability index S based on quiz score, days elapsed, revision frequency, study duration, and recorded mistakes.", "✓ IMPLEMENTED & TESTED"),
        ("02", "AI Forgetting Risk Prediction Engine", "Trains and deploys a Scikit-learn Random Forest Regressor to predict continuous forgetting risk percentage (0% to 100%).", "✓ IMPLEMENTED & TESTED"),
        ("03", "Actionable 3-Tier Risk Stratification", "Classifies topics into High Risk (>=70%), Medium Risk (40-69%), and Low Risk (<40%) with emergency compound trigger heuristics.", "✓ IMPLEMENTED & TESTED"),
        ("04", "Personalized Revision Quota Generation", "Prescribes targeted active-recall question quotas (e.g. 'Revise Recursion today; solve 10 questions') based on diagnostic risk severity.", "✓ IMPLEMENTED & TESTED"),
        ("05", "Interactive 3D Web Dashboard & Simulator", "Delivers an interactive Streamlit application with Ebbinghaus memory decay simulations, multi-dimensional Plotly analytics, and SQLite persistence.", "✓ IMPLEMENTED & DEMONSTRATED")
    ]

    obj_y = Inches(1.35)
    obj_h = Inches(0.98)
    obj_gap = Inches(0.1)

    for i, (num, title, desc, status) in enumerate(objs):
        cy = obj_y + i * (obj_h + obj_gap)
        c = add_card(s3, Inches(0.8), cy, Inches(11.733), obj_h, border_color=CARD_BORDER, border_width=1.5)

        # Number circle badge on left
        nb = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.95), cy + Inches(0.18), Inches(0.65), Inches(0.6))
        nb.fill.solid(); nb.fill.fore_color.rgb = RGBColor(238, 242, 255)
        nb.line.color.rgb = BORDER_FOCUS; nb.line.width = Pt(1)
        p_nb = nb.text_frame.paragraphs[0]
        p_nb.alignment = PP_ALIGN.CENTER
        p_nb.text = num
        p_nb.font.name = FONT_TITLE
        p_nb.font.size = Pt(13)
        p_nb.font.bold = True
        p_nb.font.color.rgb = BLUE_PRIMARY

        # Text block
        tx = s3.shapes.add_textbox(Inches(1.75), cy + Inches(0.12), Inches(7.5), obj_h - Inches(0.24))
        tf = tx.text_frame; tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p1 = tf.paragraphs[0]
        p1.text = title
        p1.font.name = FONT_TITLE
        p1.font.size = Pt(13)
        p1.font.bold = True
        p1.font.color.rgb = SLATE_DARK

        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = FONT_BODY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(2)

        # Status badge pill on right
        sb = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.45), cy + Inches(0.25), Inches(2.85), Inches(0.46))
        sb.fill.solid(); sb.fill.fore_color.rgb = GREEN_BG
        sb.line.color.rgb = GREEN_PASS; sb.line.width = Pt(1.5)
        p_s = sb.text_frame.paragraphs[0]
        p_s.alignment = PP_ALIGN.CENTER
        p_s.text = status
        p_s.font.name = FONT_TITLE
        p_s.font.size = Pt(10)
        p_s.font.bold = True
        p_s.font.color.rgb = GREEN_PASS

    # Bottom achievement banner
    s3_bot = add_card(s3, Inches(0.8), Inches(6.8), Inches(11.733), Inches(0.35), bg_color=RGBColor(241, 245, 249), border_color=CARD_BORDER)
    p_ach = s3_bot.text_frame.paragraphs[0]
    p_ach.text = "★ Review 2 Milestone Achieved: All five core technical objectives have transitioned from theoretical formulation to functional, verified software code."
    p_ach.alignment = PP_ALIGN.CENTER
    p_ach.font.name = FONT_TITLE
    p_ach.font.size = Pt(9.5)
    p_ach.font.bold = True
    p_ach.font.color.rgb = BLUE_PRIMARY

    # =============================================================
    # SLIDE 4: SYSTEM ARCHITECTURE (Flow Diagram with Process Connectors)
    # =============================================================
    s4 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s4)
    apply_slide_header(s4, "System Architecture and End-to-End Workflow", "CSP Review 2  |  System Design", 4)

    steps_s4 = [
        ("01", "Learner Activity", "Student inputs session metadata:\n• Subject & Topic\n• Quiz Score (0-100%)\n• Days Elapsed & Mistakes\n• Study Duration (mins)", NAVY_HERO, WHITE),
        ("02", "Feature Processing", "Vectorizes 5 input signals;\ncalculates memory stability:\nS = f(quiz, revs, t, mistakes)\nNormalizes cognitive parameters.", BLUE_PRIMARY, WHITE),
        ("03", "AI Inference Model", "Scikit-Learn Random Forest\nRegressor (150 trees, depth 12)\nPredicts continuous Forgetting\nRisk (0% to 100%) in real time.", PURPLE_ACCENT, WHITE),
        ("04", "Prescriptive Engine", "Classifies into 3 Risk Tiers;\nTriggers emergency rules;\nAssigns question quotas (10,\n5, or maintain schedule).", BLUE_PRIMARY, WHITE),
        ("05", "Persistence & UI", "SQLite commits records;\nUpdates 3D Metric Cards;\nRefreshes Plotly Decay Curves\nand Study Records Audit Log.", NAVY_HERO, WHITE)
    ]

    bx_w = Inches(2.15)
    bx_gap = Inches(0.24)
    start_bx = Inches(0.8)
    bx_y = Inches(1.4)
    bx_h = Inches(3.8)

    for i, (num, h_txt, b_txt, col, text_col) in enumerate(steps_s4):
        bx = start_bx + i * (bx_w + bx_gap)
        c = add_card(s4, bx, bx_y, bx_w, bx_h, border_color=col if col == PURPLE_ACCENT else CARD_BORDER, border_width=2 if col == PURPLE_ACCENT else 1)

        # Header ribbon with number
        hr = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, bx, bx_y, bx_w, Inches(0.65))
        hr.fill.solid(); hr.fill.fore_color.rgb = col; hr.line.fill.background()
        p_hr = hr.text_frame.paragraphs[0]
        p_hr.text = f"{num}. {h_txt}"
        p_hr.alignment = PP_ALIGN.CENTER
        p_hr.font.name = FONT_TITLE
        p_hr.font.size = Pt(10.5)
        p_hr.font.bold = True
        p_hr.font.color.rgb = text_col

        # Highlight tag on ML box
        if col == PURPLE_ACCENT:
            ml_tag = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bx + Inches(0.15), bx_y + Inches(0.72), bx_w - Inches(0.3), Inches(0.26))
            ml_tag.fill.solid(); ml_tag.fill.fore_color.rgb = RGBColor(245, 243, 255)
            ml_tag.line.color.rgb = PURPLE_ACCENT; ml_tag.line.width = Pt(1)
            p_ml = ml_tag.text_frame.paragraphs[0]
            p_ml.alignment = PP_ALIGN.CENTER
            p_ml.text = "⚡ CORE AI ENGINE"
            p_ml.font.name = FONT_TITLE; p_ml.font.size = Pt(8.5); p_ml.font.bold = True; p_ml.font.color.rgb = PURPLE_ACCENT

        # Body text
        tx_body = s4.shapes.add_textbox(bx + Inches(0.14), bx_y + (Inches(1.05) if col == PURPLE_ACCENT else Inches(0.75)), bx_w - Inches(0.28), Inches(2.6))
        tf_b = tx_body.text_frame; tf_b.word_wrap = True
        tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
        p_bd = tf_b.paragraphs[0]
        p_bd.text = b_txt
        p_bd.font.name = FONT_BODY
        p_bd.font.size = Pt(9.5)
        p_bd.font.color.rgb = SLATE_BODY

        # Connector Arrow (except last)
        if i < len(steps_s4) - 1:
            arr = s4.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, bx + bx_w + Inches(0.04), bx_y + Inches(1.8), Inches(0.16), Inches(0.24))
            arr.fill.solid(); arr.fill.fore_color.rgb = BLUE_PRIMARY; arr.line.fill.background()

    # Bottom summary box
    s4_bot = add_card(s4, Inches(0.8), Inches(5.45), Inches(11.733), Inches(1.3), bg_color=RGBColor(241, 245, 249), border_color=CARD_BORDER, border_width=1.5)
    tf_s4 = s4_bot.text_frame
    tf_s4.margin_left = tf_s4.margin_right = Inches(0.35); tf_s4.margin_top = Inches(0.15)
    p_s4_1 = tf_s4.paragraphs[0]
    p_s4_1.text = "END-TO-END WORKFLOW INTEGRATION:"
    p_s4_1.font.name = FONT_TITLE
    p_s4_1.font.size = Pt(11)
    p_s4_1.font.bold = True
    p_s4_1.font.color.rgb = NAVY_HERO

    p_s4_2 = tf_s4.add_paragraph()
    p_s4_2.text = "\"The system collects learner activity, processes learning features, estimates forgetting risk, generates a personalized revision recommendation, stores the learning record, and updates the dashboard.\""
    p_s4_2.font.name = FONT_BODY
    p_s4_2.font.size = Pt(11.5)
    p_s4_2.font.bold = True
    p_s4_2.font.color.rgb = SLATE_DARK
    p_s4_2.space_before = Pt(3)

    # =============================================================
    # SLIDE 5: TECHNOLOGY STACK (4 Structured Cards + Local-First Banner)
    # =============================================================
    s5 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s5)
    apply_slide_header(s5, "Technology Stack & Architecture", "CSP Review 2  |  Engineering Stack", 5)

    stacks = [
        (
            "🖥️ FRONTEND / UI",
            BLUE_PRIMARY,
            [
                ("Python 3.13", "Foundational high-performance execution runtime."),
                ("Streamlit 1.51", "Reactive web presentation framework for rapid stateful interactions."),
                ("Custom 3D CSS", "Neumorphic card elevation, hover depth, and responsive color-coded badges.")
            ]
        ),
        (
            "🧠 MACHINE LEARNING",
            PURPLE_ACCENT,
            [
                ("Scikit-learn 1.9", "RandomForestRegressor with 150 estimators and max depth 12."),
                ("Joblib 1.5", "High-performance model serialization and instant deserialization."),
                ("NumPy 2.3", "Vectorized mathematical computation of memory stability: S = f(quiz, rev, t, m).")
            ]
        ),
        (
            "📊 DATA & ANALYTICS",
            CYAN_ACCENT,
            [
                ("Pandas 2.3", "Session aggregation, DataFrame transformations, and audit queries."),
                ("Plotly 7.1", "Dynamic SVG/WebGL charts, scatter matrices, and decay curves."),
                ("Interactive Tooltips", "Real-time hover diagnostics across all student performance plots.")
            ]
        ),
        (
            "🗃️ DATABASE PERSISTENCE",
            NAVY_HERO,
            [
                ("SQLite 3", "Embedded serverless relational engine (data/learning_analytics.db)."),
                ("Normalized Schema", "4 relational tables: students, records, predictions, recommendations."),
                ("Foreign Key Cascades", "Enforces strict relational integrity and automatic record cleanup.")
            ]
        )
    ]

    st_w = Inches(2.72)
    st_gap = Inches(0.28)
    st_y = Inches(1.35)
    st_h = Inches(4.35)

    for i, (title, col, items) in enumerate(stacks):
        sx = Inches(0.8) + i * (st_w + st_gap)
        c = add_card(s5, sx, st_y, st_w, st_h, border_color=CARD_BORDER, border_width=1.5)

        rib = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, sx, st_y, st_w, Inches(0.08))
        rib.fill.solid(); rib.fill.fore_color.rgb = col; rib.line.fill.background()

        tx = s5.shapes.add_textbox(sx + Inches(0.18), st_y + Inches(0.2), st_w - Inches(0.36), st_h - Inches(0.3))
        tf = tx.text_frame; tf.word_wrap = True
        pt = tf.paragraphs[0]
        pt.text = title
        pt.font.name = FONT_TITLE
        pt.font.size = Pt(13)
        pt.font.bold = True
        pt.font.color.rgb = SLATE_DARK

        for ih, idesc in items:
            p1 = tf.add_paragraph()
            p1.text = f"• {ih}:"
            p1.font.name = FONT_TITLE
            p1.font.size = Pt(10)
            p1.font.bold = True
            p1.font.color.rgb = col
            p1.space_before = Pt(8)

            p2 = tf.add_paragraph()
            p2.text = idesc
            p2.font.name = FONT_BODY
            p2.font.size = Pt(9)
            p2.font.color.rgb = SLATE_BODY
            p2.space_before = Pt(1)

    # Bottom Banner
    s5_bot = add_card(s5, Inches(0.8), Inches(5.9), Inches(11.733), Inches(0.85), bg_color=RGBColor(238, 242, 255), border_color=BORDER_FOCUS, border_width=1.5)
    tf_s5b = s5_bot.text_frame
    tf_s5b.margin_left = tf_s5b.margin_right = Inches(0.3); tf_s5b.margin_top = Inches(0.12)
    p_b1 = tf_s5b.paragraphs[0]
    p_b1.alignment = PP_ALIGN.CENTER
    p_b1.text = "🔒 ARCHITECTURAL PRIVACY GUARANTEE"
    p_b1.font.name = FONT_TITLE; p_b1.font.size = Pt(10); p_b1.font.bold = True; p_b1.font.color.rgb = BLUE_PRIMARY

    p_b2 = tf_s5b.add_paragraph()
    p_b2.alignment = PP_ALIGN.CENTER
    p_b2.text = "\"Local-first architecture  •  Zero external API dependency  •  Privacy-preserving data storage  •  Zero recurring cloud costs\""
    p_b2.font.name = FONT_TITLE; p_b2.font.size = Pt(11); p_b2.font.bold = True; p_b2.font.color.rgb = SLATE_DARK
    p_b2.space_before = Pt(2)

    # =============================================================
    # SLIDE 6: 6 IMPLEMENTED MODULES (2x3 Grid with Working Badges)
    # =============================================================
    s6 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s6)
    apply_slide_header(s6, "Six Implemented Project Modules", "CSP Review 2  |  Module Architecture", 6)

    mods_s6 = [
        ("01", "Student Dashboard", "Executive overview: Learning score (81%), topic counts, urgent alerts, and 3D topic cards.", "✓ WORKING"),
        ("02", "Log Learning Session", "7-parameter input sliders with live AI prediction preview and validated database submit.", "✓ WORKING"),
        ("03", "AI Risk Predictor", "Random Forest regression predicting continuous forgetting risk %, retention rate & urgency.", "✓ WORKING"),
        ("04", "Memory Decay Simulator", "Metacognitive 'What-If' sandbox comparing baseline decay against +1 spaced review curves.", "✓ WORKING"),
        ("05", "Deep Analytics & Insights", "Multi-dimensional Plotly correlation scatter matrices, subject bars & revision boxplots.", "✓ WORKING"),
        ("06", "Study Records / Database", "Persistent SQLite audit log with individual record deletion, cascade rules & sample reset.", "✓ WORKING")
    ]

    m_w = Inches(5.72)
    m_h = Inches(1.52)
    m_gap_x = Inches(0.29)
    m_gap_y = Inches(0.18)
    start_my = Inches(1.35)

    for i, (num, mtitle, mdesc, mstat) in enumerate(mods_s6):
        row = i // 2
        col = i % 2
        mx = Inches(0.8) + col * (m_w + m_gap_x)
        my = start_my + row * (m_h + m_gap_y)

        c = add_card(s6, mx, my, m_w, m_h, border_color=CARD_BORDER, border_width=1.5)

        # Number circle on left
        nb = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, mx + Inches(0.18), my + Inches(0.2), Inches(0.6), Inches(0.6))
        nb.fill.solid(); nb.fill.fore_color.rgb = RGBColor(238, 242, 255)
        nb.line.color.rgb = BORDER_FOCUS; nb.line.width = Pt(1)
        p_nb = nb.text_frame.paragraphs[0]
        p_nb.alignment = PP_ALIGN.CENTER
        p_nb.text = num
        p_nb.font.name = FONT_TITLE; p_nb.font.size = Pt(13); p_nb.font.bold = True; p_nb.font.color.rgb = BLUE_PRIMARY

        # Text inside
        tx = s6.shapes.add_textbox(mx + Inches(0.9), my + Inches(0.15), m_w - Inches(2.5), m_h - Inches(0.3))
        tf = tx.text_frame; tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p1 = tf.paragraphs[0]
        p1.text = mtitle
        p1.font.name = FONT_TITLE; p1.font.size = Pt(12.5); p1.font.bold = True; p1.font.color.rgb = NAVY_HERO

        p2 = tf.add_paragraph()
        p2.text = mdesc
        p2.font.name = FONT_BODY; p2.font.size = Pt(9.5); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(3)

        # Working Pill on right
        sb = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, mx + m_w - Inches(1.45), my + Inches(0.25), Inches(1.3), Inches(0.42))
        sb.fill.solid(); sb.fill.fore_color.rgb = GREEN_BG
        sb.line.color.rgb = GREEN_PASS; sb.line.width = Pt(1.5)
        p_s = sb.text_frame.paragraphs[0]
        p_s.alignment = PP_ALIGN.CENTER
        p_s.text = mstat
        p_s.font.name = FONT_TITLE; p_s.font.size = Pt(9.5); p_s.font.bold = True; p_s.font.color.rgb = GREEN_PASS

    # Bottom integration banner
    s6_bot = add_card(s6, Inches(0.8), Inches(6.6), Inches(11.733), Inches(0.35), bg_color=RGBColor(241, 245, 249), border_color=CARD_BORDER)
    p_s6b = s6_bot.text_frame.paragraphs[0]
    p_s6b.text = "★ 6/6 Core Modules Fully Integrated  •  Shared Session State  •  Real-Time Database Reactivity  •  Zero Incomplete Stubs"
    p_s6b.alignment = PP_ALIGN.CENTER
    p_s6b.font.name = FONT_TITLE; p_s6b.font.size = Pt(9.5); p_s6b.font.bold = True; p_s6b.font.color.rgb = BLUE_PRIMARY

    # =============================================================
    # SLIDE 7: MODULE 1 — STUDENT DASHBOARD (Large Screenshot + Callouts)
    # =============================================================
    s7 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s7)
    apply_slide_header(s7, "Module 1 — Student Dashboard", "CSP Review 2  |  Working Application Modules", 7)

    img_p7 = os.path.join(BASE_DIR, "dashboard_final.png")
    add_browser_frame(s7, Inches(0.8), Inches(1.35), Inches(6.8), Inches(4.7), img_p7, "Fig. 1. Personalized Learning Retention Dashboard — Actual Working UI")

    # Right Callout Card
    c7 = add_card(s7, Inches(7.85), Inches(1.35), Inches(4.68), Inches(5.1), border_color=CARD_BORDER, border_width=1.5)
    tx7 = s7.shapes.add_textbox(Inches(8.1), Inches(1.55), Inches(4.2), Inches(4.7))
    tf7 = tx7.text_frame; tf7.word_wrap = True

    p_h7 = tf7.paragraphs[0]
    p_h7.text = "Dashboard Functional Capabilities"
    p_h7.font.name = FONT_TITLE; p_h7.font.size = Pt(15); p_h7.font.bold = True; p_h7.font.color.rgb = NAVY_HERO

    items_s7 = [
        ("Student Profile Card", "Displays authenticated student name (Renga Pandi), Register No: 9924037003, and active 5th semester standing."),
        ("Composite Learning Score", "Quantifies curriculum health (81%) by balancing quiz mastery, revision cadence, and error frequency."),
        ("Topic Count Metric Cards", "6 visual cards summarizing: Total Topics (8), High-Risk (3), Medium-Risk (2), Low-Risk (3), and Urgent Today."),
        ("Urgent Revision Banners", "Highlight high-risk concepts (Recursion, Dynamic Programming) demanding immediate review."),
        ("3D Topic Cards", "Each topic displays score, elapsed days, mistake counts, forgetting risk %, and prescribed quota.")
    ]

    for h_txt, b_txt in items_s7:
        p1 = tf7.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10.5); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(8)
        p2 = tf7.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY; p2.font.size = Pt(9.5); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 8: MODULE 2 — LOG LEARNING SESSION (Screenshot + Process)
    # =============================================================
    s8 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s8)
    apply_slide_header(s8, "Module 2 — Log Learning Session", "CSP Review 2  |  Working Application Modules", 8)

    img_p8 = os.path.join(BASE_DIR, "input_form_final.png")
    add_browser_frame(s8, Inches(0.8), Inches(1.35), Inches(6.8), Inches(4.7), img_p8, "Fig. 2. Learning Session Logging and Analysis Interface — Actual Working UI")

    c8 = add_card(s8, Inches(7.85), Inches(1.35), Inches(4.68), Inches(5.1), border_color=CARD_BORDER, border_width=1.5)
    tx8 = s8.shapes.add_textbox(Inches(8.1), Inches(1.55), Inches(4.2), Inches(4.7))
    tf8 = tx8.text_frame; tf8.word_wrap = True

    p_h8 = tf8.paragraphs[0]
    p_h8.text = "Session Logging Workflow & Inputs"
    p_h8.font.name = FONT_TITLE; p_h8.font.size = Pt(15); p_h8.font.bold = True; p_h8.font.color.rgb = NAVY_HERO

    items_s8 = [
        ("7 Validated Input Controls", "Subject selection, Topic name, Quiz Score (0-100%), Prior Revisions (0-10), Days Elapsed (0-60), Study Duration (10-240 mins), Mistakes Count (0-15)."),
        ("Real-Time AI Preview", "As student moves sliders, dynamic preview card instantly recalculates forgetting risk %, retention %, and urgency tag."),
        ("Verified Submit Button", "Utilizes official Streamlit API st.form_submit_button(width='stretch', type='primary') inside st.form() for guaranteed form processing."),
        ("Persistent DB Commit", "Submitting inserts learning metadata, predictions, and recommendations into SQLite with visual celebration balloons.")
    ]

    for h_txt, b_txt in items_s8:
        p1 = tf8.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10.5); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(8)
        p2 = tf8.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY; p2.font.size = Pt(9.5); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # Process strip on right card bottom
    proc_pill = s8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.0), Inches(5.75), Inches(4.38), Inches(0.48))
    proc_pill.fill.solid(); proc_pill.fill.fore_color.rgb = RGBColor(238, 242, 255)
    proc_pill.line.color.rgb = BORDER_FOCUS; proc_pill.line.width = Pt(1)
    p_pr = proc_pill.text_frame.paragraphs[0]
    p_pr.alignment = PP_ALIGN.CENTER
    p_pr.text = "INPUT  →  LIVE AI PREVIEW  →  RISK  →  QUOTA  →  SQLITE"
    p_pr.font.name = FONT_TITLE; p_pr.font.size = Pt(9); p_pr.font.bold = True; p_pr.font.color.rgb = BLUE_PRIMARY

    # =============================================================
    # SLIDE 9: MODULE 3 — AI RISK PREDICTOR (Diagnostic Dashboard)
    # =============================================================
    s9 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s9)
    apply_slide_header(s9, "Module 3 — AI Forgetting Risk Prediction", "CSP Review 2  |  Working Application Modules", 9)

    img_p9 = os.path.join(BASE_DIR, "form_submission_success.png")
    add_browser_frame(s9, Inches(0.8), Inches(1.35), Inches(6.8), Inches(4.7), img_p9, "Fig. 3. AI Inference Outcome and Recommendation for 'Recursion' (82.1% High Risk)")

    # Diagnostic KPI Highlights on Right
    c9 = add_card(s9, Inches(7.85), Inches(1.35), Inches(4.68), Inches(5.1), border_color=CARD_BORDER, border_width=1.5)

    # Big KPI Metric Box (Red Alert Theme)
    kpi_box = s9.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.1), Inches(1.55), Inches(4.18), Inches(1.2))
    kpi_box.fill.solid(); kpi_box.fill.fore_color.rgb = RED_BG
    kpi_box.line.color.rgb = RED_ALERT; kpi_box.line.width = Pt(2)

    tf_k = kpi_box.text_frame; tf_k.margin_left = tf_k.margin_right = Inches(0.2); tf_k.margin_top = Inches(0.12)
    pk1 = tf_k.paragraphs[0]
    pk1.text = "82.1%  FORGETTING RISK"
    pk1.font.name = FONT_TITLE; pk1.font.size = Pt(17); pk1.font.bold = True; pk1.font.color.rgb = RED_ALERT

    pk2 = tf_k.add_paragraph()
    pk2.text = "CRITICAL HIGH RISK  |  Retention Probability: 17.9%"
    pk2.font.name = FONT_TITLE; pk2.font.size = Pt(10.5); pk2.font.bold = True; pk2.font.color.rgb = SLATE_DARK
    pk2.space_before = Pt(2)

    # Details
    tx9 = s9.shapes.add_textbox(Inches(8.1), Inches(2.9), Inches(4.18), Inches(3.4))
    tf9 = tx9.text_frame; tf9.word_wrap = True

    p_d_h = tf9.paragraphs[0]
    p_d_h.text = "Inference Case Diagnostic: 'Recursion'"
    p_d_h.font.name = FONT_TITLE; p_d_h.font.size = Pt(13); p_d_h.font.bold = True; p_d_h.font.color.rgb = NAVY_HERO

    items_s9 = [
        ("Input Features Evaluated", "Topic: Recursion | Quiz Score: 54% | Days Elapsed: 14 days | Prior Revisions: 1 | Mistakes: 4 errors logged."),
        ("Prescribed Action Quota", "\"Revise Recursion today and practice 10 questions.\""),
        ("Urgency Tag", "Same-Day Action Required (Urgency: 0 days)."),
        ("Compound Rule Safety", "Emergency override triggers immediate review if mistakes >= 5 or elapsed days >= 14, preventing false-low complacency.")
    ]

    for h_txt, b_txt in items_s9:
        p1 = tf9.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(6)
        p2 = tf9.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY; p2.font.size = Pt(9); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 10: MODULE 4 — MEMORY DECAY SIMULATOR (Scientific Layout)
    # =============================================================
    s10 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s10)
    apply_slide_header(s10, "Module 4 — Interactive Memory Decay Simulator", "CSP Review 2  |  Working Application Modules", 10)

    img_p10 = os.path.join(BASE_DIR, "simulator_final.png")
    add_browser_frame(s10, Inches(0.8), Inches(1.35), Inches(6.8), Inches(4.7), img_p10, "Fig. 4. Interactive Ebbinghaus Memory Decay Simulator comparing retention trajectories")

    c10 = add_card(s10, Inches(7.85), Inches(1.35), Inches(4.68), Inches(5.1), border_color=CARD_BORDER, border_width=1.5)

    # Equation Badge
    eq_box = s10.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.1), Inches(1.55), Inches(4.18), Inches(0.95))
    eq_box.fill.solid(); eq_box.fill.fore_color.rgb = RGBColor(238, 242, 255)
    eq_box.line.color.rgb = BORDER_FOCUS; eq_box.line.width = Pt(1.5)
    tf_eq = eq_box.text_frame; tf_eq.margin_left = tf_eq.margin_right = Inches(0.2); tf_eq.margin_top = Inches(0.1)
    pe1 = tf_eq.paragraphs[0]
    pe1.alignment = PP_ALIGN.CENTER
    pe1.text = "Retention Decay Equation:"
    pe1.font.name = FONT_TITLE; pe1.font.size = Pt(9.5); pe1.font.bold = True; pe1.font.color.rgb = BLUE_PRIMARY
    pe2 = tf_eq.add_paragraph()
    pe2.alignment = PP_ALIGN.CENTER
    pe2.text = "R(t) = exp( - t / S )"
    pe2.font.name = FONT_TITLE; pe2.font.size = Pt(15); pe2.font.bold = True; pe2.font.color.rgb = NAVY_HERO
    pe2.space_before = Pt(2)

    tx10 = s10.shapes.add_textbox(Inches(8.1), Inches(2.65), Inches(4.18), Inches(3.6))
    tf10 = tx10.text_frame; tf10.word_wrap = True

    items_s10 = [
        ("Baseline Forgetting Curve", "Solid line plotting exponential memory decay without further intervention: R(t) = exp(-t/S)."),
        ("Spaced Review Trajectory", "Dashed blue curve demonstrating how performing just +1 additional spaced revision flattens the decay slope significantly."),
        ("Target Mastery Benchmark", "Dotted green curve demonstrating long-term stabilization achieved by mastering the concept at an 85% quiz level."),
        ("50% Forgetting Threshold", "Visual safety line highlighting the critical boundary below which retrieval latency turns into total concept failure.")
    ]

    for h_txt, b_txt in items_s10:
        p1 = tf10.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(6)
        p2 = tf10.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY; p2.font.size = Pt(9); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 11: MODULE 5 — DEEP ANALYTICS & INSIGHTS (Chart Focused)
    # =============================================================
    s11 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s11)
    apply_slide_header(s11, "Module 5 — Deep Analytics & Memory Insights", "CSP Review 2  |  Working Application Modules", 11)

    img_p11 = os.path.join(BASE_DIR, "analytics_final.png")
    add_browser_frame(s11, Inches(0.8), Inches(1.35), Inches(6.8), Inches(4.7), img_p11, "Fig. 5. Multi-Dimensional Academic Analytics & Scatter Correlation Matrix")

    c11 = add_card(s11, Inches(7.85), Inches(1.35), Inches(4.68), Inches(5.1), border_color=CARD_BORDER, border_width=1.5)
    tx11 = s11.shapes.add_textbox(Inches(8.1), Inches(1.55), Inches(4.2), Inches(4.7))
    tf11 = tx11.text_frame; tf11.word_wrap = True

    p_h11 = tf11.paragraphs[0]
    p_h11.text = "Analytical Visualizations"
    p_h11.font.name = FONT_TITLE; p_h11.font.size = Pt(15); p_h11.font.bold = True; p_h11.font.color.rgb = NAVY_HERO

    items_s11 = [
        ("Risk vs Days Elapsed", "Interactive scatter plot mapping risk % against elapsed time, with bubble diameter representing mistake frequency."),
        ("Risk Segmentation", "Color-coded bubbles: Red (High Risk), Amber (Medium Risk), Green (Low Risk) for immediate visual triage."),
        ("Subject Vulnerability Breakdown", "Horizontal bar charts aggregating mean forgetting risk by engineering subject (Data Structures vs DBMS vs Algorithms)."),
        ("Revision Variance Analysis", "Boxplots illustrating how revision count reduces cognitive decay variance and stabilizes exam preparedness."),
        ("Actionable Value", "Enables students to identify neglected topics well in advance of semester end examinations.")
    ]

    for h_txt, b_txt in items_s11:
        p1 = tf11.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10.5); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(8)
        p2 = tf11.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY; p2.font.size = Pt(9.5); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 12: MODULE 6 — STUDY RECORDS & DATABASE (Architecture + View)
    # =============================================================
    s12 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s12)
    apply_slide_header(s12, "Module 6 — Study Records and Database", "CSP Review 2  |  Working Application Modules", 12)

    # Left: Database Architecture Card
    c12_l = add_card(s12, Inches(0.8), Inches(1.35), Inches(4.8), Inches(5.1), border_color=CARD_BORDER, border_width=1.5)
    tx12 = s12.shapes.add_textbox(Inches(1.05), Inches(1.55), Inches(4.3), Inches(4.7))
    tf12 = tx12.text_frame; tf12.word_wrap = True

    p_h12 = tf12.paragraphs[0]
    p_h12.text = "SQLite 3 Relational Architecture"
    p_h12.font.name = FONT_TITLE; p_h12.font.size = Pt(15); p_h12.font.bold = True; p_h12.font.color.rgb = NAVY_HERO

    # Database file pill
    db_pill = s12.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.05), Inches(2.0), Inches(4.3), Inches(0.42))
    db_pill.fill.solid(); db_pill.fill.fore_color.rgb = RGBColor(238, 242, 255)
    db_pill.line.color.rgb = BORDER_FOCUS
    p_dp = db_pill.text_frame.paragraphs[0]; p_dp.alignment = PP_ALIGN.CENTER
    p_dp.text = "🗄️ Database File: data/learning_analytics.db"
    p_dp.font.name = FONT_TITLE; p_dp.font.size = Pt(9.5); p_dp.font.bold = True; p_dp.font.color.rgb = BLUE_PRIMARY

    tables_s12 = [
        ("STUDENTS", "student_id (9924037003), name, email, semester, created_at."),
        ("LEARNING_RECORDS", "record_id, student_id, subject, topic, quiz_score, revisions, days_elapsed, study_mins, mistakes."),
        ("PREDICTIONS", "prediction_id, record_id, forgetting_risk_pct, risk_level, requires_immediate_revision."),
        ("RECOMMENDATIONS", "recommendation_id, record_id, recommendation_text, action_plan, target_questions, urgency.")
    ]

    tx12_t = s12.shapes.add_textbox(Inches(1.05), Inches(2.55), Inches(4.3), Inches(3.7))
    tf12_t = tx12_t.text_frame; tf12_t.word_wrap = True

    for th, td in tables_s12:
        p1 = tf12_t.add_paragraph()
        p1.text = f"• Table: {th}"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(6)
        p2 = tf12_t.add_paragraph()
        p2.text = td
        p2.font.name = FONT_BODY; p2.font.size = Pt(9); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # Right: Actual Screenshot of Database Interface
    img_p12 = os.path.join(BASE_DIR, "database_final.png")
    add_browser_frame(s12, Inches(5.85), Inches(1.35), Inches(6.68), Inches(4.7), img_p12, "Fig. 6. Relational Study Records & Audit Log Interface — Actual Working UI")

    # =============================================================
    # SLIDE 13: IMPLEMENTATION RESULTS (KPI Verification Dashboard)
    # =============================================================
    s13 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s13)
    apply_slide_header(s13, "Implementation Results & Module Verification", "CSP Review 2  |  Project Verification", 13)

    # Hero KPI on top left
    kpi_h13 = s13.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.35), Inches(6.8), Inches(1.0))
    kpi_h13.fill.solid(); kpi_h13.fill.fore_color.rgb = GREEN_BG
    kpi_h13.line.color.rgb = GREEN_PASS; kpi_h13.line.width = Pt(2)
    tf_kh = kpi_h13.text_frame; tf_kh.margin_left = Inches(0.3); tf_kh.margin_top = Inches(0.12)
    p_kh1 = tf_kh.paragraphs[0]
    p_kh1.text = "6 / 6  MODULES FULLY OPERATIONAL"
    p_kh1.font.name = FONT_TITLE; p_kh1.font.size = Pt(17); p_kh1.font.bold = True; p_kh1.font.color.rgb = GREEN_PASS
    p_kh2 = tf_kh.add_paragraph()
    p_kh2.text = "100% of planned architectural components implemented, tested, and actively verified."
    p_kh2.font.name = FONT_TITLE; p_kh2.font.size = Pt(10.5); p_kh2.font.bold = True; p_kh2.font.color.rgb = SLATE_DARK
    p_kh2.space_before = Pt(2)

    # 6 Feature Cards in a 2x3 mini grid
    feat_cards = [
        ("Student Dashboard", "WORKING"),
        ("Learning Session Form", "WORKING"),
        ("AI Risk Predictor", "WORKING"),
        ("Memory Decay Simulator", "WORKING"),
        ("Analytics & Insights", "WORKING"),
        ("SQLite Relational DB", "WORKING")
    ]
    fc_w = Inches(3.28)
    fc_h = Inches(0.85)
    for i, (fn, fs) in enumerate(feat_cards):
        r = i // 2
        c = i % 2
        fx = Inches(0.8) + c * (fc_w + Inches(0.24))
        fy = Inches(2.5) + r * (fc_h + Inches(0.12))
        fc = add_card(s13, fx, fy, fc_w, fc_h, border_color=CARD_BORDER, border_width=1.5)
        tf_f = fc.text_frame; tf_f.margin_left = Inches(0.18); tf_f.margin_top = Inches(0.12)
        pf1 = tf_f.paragraphs[0]
        pf1.text = fn
        pf1.font.name = FONT_TITLE; pf1.font.size = Pt(11); pf1.font.bold = True; pf1.font.color.rgb = SLATE_DARK
        pf2 = tf_f.add_paragraph()
        pf2.text = f"✓ {fs}"
        pf2.font.name = FONT_TITLE; pf2.font.size = Pt(10); pf2.font.bold = True; pf2.font.color.rgb = GREEN_PASS
        pf2.space_before = Pt(2)

    # Right: Model Benchmark Metrics Card
    c13_r = add_card(s13, Inches(7.85), Inches(1.35), Inches(4.68), Inches(4.35), border_color=CARD_BORDER, border_width=1.5)
    tx13_r = s13.shapes.add_textbox(Inches(8.1), Inches(1.55), Inches(4.18), Inches(3.9))
    tf13_r = tx13_r.text_frame; tf13_r.word_wrap = True

    p_mr_h = tf13_r.paragraphs[0]
    p_mr_h.text = "Model Benchmark Evaluation"
    p_mr_h.font.name = FONT_TITLE; p_mr_h.font.size = Pt(15); p_mr_h.font.bold = True; p_mr_h.font.color.rgb = NAVY_HERO

    ml_points = [
        ("Benchmark Dataset", "2,000 multi-topic synthetic study sessions calibrated to Ebbinghaus physics."),
        ("R² (Coeff. of Determination)", "0.9903 (Measures proportion of variance explained; NOT classification accuracy)."),
        ("Mean Absolute Error (MAE)", "2.13% error margin on predicting continuous forgetting risk."),
        ("Root Mean Squared Error (RMSE)", "2.90% penalizing outliers."),
        ("Ensemble Architecture", "150 Decision Trees, max depth 12, bootstrap aggregation.")
    ]

    for mh, md in ml_points:
        p1 = tf13_r.add_paragraph()
        p1.text = f"• {mh}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(6)
        p2 = tf13_r.add_paragraph()
        p2.text = md
        p2.font.name = FONT_BODY; p2.font.size = Pt(9); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # Bottom Academic Transparency Note
    s13_bot = add_card(s13, Inches(0.8), Inches(5.95), Inches(11.733), Inches(0.85), bg_color=RGBColor(241, 245, 249), border_color=CARD_BORDER)
    p_fn = s13_bot.text_frame.paragraphs[0]
    p_fn.text = "★ Academic Transparency Note: Model metrics are evaluated against a calibrated synthetic cognitive dataset designed for technical coursework. Real-student clinical cohort evaluation across semesters is explicitly designated under Future Scope."
    p_fn.alignment = PP_ALIGN.CENTER
    p_fn.font.name = FONT_BODY; p_fn.font.size = Pt(9.5); p_fn.font.italic = True; p_fn.font.color.rgb = SLATE_MUTED

    # =============================================================
    # SLIDE 14: TESTING & QA (QA Dashboard with Pass Badges)
    # =============================================================
    s14 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s14)
    apply_slide_header(s14, "Testing and Verification Matrix", "CSP Review 2  |  Quality Assurance", 14)

    # Dual KPI Pills
    kpi_t1 = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.35), Inches(5.72), Inches(0.7))
    kpi_t1.fill.solid(); kpi_t1.fill.fore_color.rgb = GREEN_BG
    kpi_t1.line.color.rgb = GREEN_PASS; kpi_t1.line.width = Pt(1.5)
    p_kt1 = kpi_t1.text_frame.paragraphs[0]; p_kt1.alignment = PP_ALIGN.CENTER
    p_kt1.text = "8 / 8  TEST SUITES EXECUTED & PASSED"
    p_kt1.font.name = FONT_TITLE; p_kt1.font.size = Pt(12); p_kt1.font.bold = True; p_kt1.font.color.rgb = GREEN_PASS

    kpi_t2 = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.81), Inches(1.35), Inches(5.72), Inches(0.7))
    kpi_t2.fill.solid(); kpi_t2.fill.fore_color.rgb = RGBColor(238, 242, 255)
    kpi_t2.line.color.rgb = BORDER_FOCUS; kpi_t2.line.width = Pt(1.5)
    p_kt2 = kpi_t2.text_frame.paragraphs[0]; p_kt2.alignment = PP_ALIGN.CENTER
    p_kt2.text = "100%  VERIFIED PASS RATE (ZERO RUNTIME CRASHES)"
    p_kt2.font.name = FONT_TITLE; p_kt2.font.size = Pt(12); p_kt2.font.bold = True; p_kt2.font.color.rgb = BLUE_PRIMARY

    # Testing Table
    tbl_t_shape = s14.shapes.add_table(9, 4, Inches(0.8), Inches(2.2), Inches(11.733), Inches(4.0))
    tbl_t = tbl_t_shape.table
    tbl_t.columns[0].width = Inches(1.2)
    tbl_t.columns[1].width = Inches(3.6)
    tbl_t.columns[2].width = Inches(5.6)
    tbl_t.columns[3].width = Inches(1.333)

    t_headers = ["Test ID", "Test Scenario", "Expected Outcome", "Status"]
    for j, h_text in enumerate(t_headers):
        cell = tbl_t.cell(0, j)
        cell.fill.solid(); cell.fill.fore_color.rgb = NAVY_HERO
        p = cell.text_frame.paragraphs[0]
        p.text = h_text
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_TITLE; p.font.size = Pt(10.5); p.font.bold = True; p.font.color.rgb = WHITE

    test_cases = [
        ("TC-01", "Application Startup & Database Connection", "App launches; loads Renga Pandi profile and SQLite tables without error.", "PASS"),
        ("TC-02", "Session Input Validation & Bounds", "Validates 0-100% quiz, 0-60 days, 0-15 mistakes within boundary limits.", "PASS"),
        ("TC-03", "Real-Time AI Preview Calculation", "Dynamic preview updates prediction immediately as sliders adjust.", "PASS"),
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
        c0.text_frame.paragraphs[0].font.size = Pt(9); c0.text_frame.paragraphs[0].font.bold = True

        c1 = tbl_t.cell(i, 1)
        c1.text_frame.paragraphs[0].text = tscen
        c1.text_frame.paragraphs[0].font.size = Pt(9)

        c2 = tbl_t.cell(i, 2)
        c2.text_frame.paragraphs[0].text = texp
        c2.text_frame.paragraphs[0].font.size = Pt(8.5); c2.text_frame.paragraphs[0].font.color.rgb = SLATE_BODY

        c3 = tbl_t.cell(i, 3)
        p3 = c3.text_frame.paragraphs[0]
        p3.text = f"✓ {tstat}"
        p3.alignment = PP_ALIGN.CENTER
        p3.font.size = Pt(9.5); p3.font.bold = True; p3.font.color.rgb = GREEN_PASS

        for col_idx in range(4):
            cell = tbl_t.cell(i, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(248, 250, 252) if i % 2 == 1 else WHITE

    # Bottom summary
    s14_bot = add_card(s14, Inches(0.8), Inches(6.35), Inches(11.733), Inches(0.4), bg_color=RGBColor(241, 245, 249), border_color=CARD_BORDER)
    p_ts = s14_bot.text_frame.paragraphs[0]
    p_ts.text = "★ Quality Assurance Summary: 8/8 comprehensive test suites executed with 100% pass rate. Verified zero runtime crashes and strict referential integrity."
    p_ts.alignment = PP_ALIGN.CENTER
    p_ts.font.name = FONT_BODY; p_ts.font.size = Pt(9.5); p_ts.font.bold = True; p_ts.font.color.rgb = BLUE_PRIMARY

    # =============================================================
    # SLIDE 15: LIVE DEMONSTRATION (Numbered Journey Flow)
    # =============================================================
    s15 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s15)
    apply_slide_header(s15, "Live Project Demonstration Plan", "CSP Review 2  |  Live Evaluation", 15)

    # 8-Step Numbered Journey Cards
    steps_s15 = [
        ("01", "Open Application", "Launch Streamlit on localhost:8501; verify student identity (Renga Pandi)."),
        ("02", "Inspect Dashboard", "Review 6 metric cards (Learning Score: 81%, 3 High, 2 Med, 3 Low Risk)."),
        ("03", "Log Study Session", "Input topic 'Binary Search Trees', Quiz: 60%, Elapsed: 12 days, Mistakes: 4."),
        ("04", "Live AI Preview", "Observe dynamic AI prediction calculation before committing to database."),
        ("05", "Submit to SQLite", "Click 'Analyze & Save to Database', verify SQLite insertion & celebration UI."),
        ("06", "Memory Simulator", "Navigate to Simulator; adjust revisions slider to observe curve flattening."),
        ("07", "Plotly Analytics", "Inspect multi-dimensional bubble scatter plot and subject risk bars."),
        ("08", "Study Records Table", "Inspect the SQLite audit table and demonstrate record deletion/maintenance.")
    ]

    card_w15 = Inches(2.72)
    card_h15 = Inches(1.15)
    gap_x15 = Inches(0.28)
    gap_y15 = Inches(0.18)

    for i, (num, title, desc) in enumerate(steps_s15):
        r = i // 4
        c = i % 4
        sx = Inches(0.8) + c * (card_w15 + gap_x15)
        sy = Inches(1.4) + r * (card_h15 + gap_y15)

        card = add_card(s15, sx, sy, card_w15, card_h15, border_color=CARD_BORDER, border_width=1.5)

        # Number pill inside
        np = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, sx + Inches(0.12), sy + Inches(0.12), Inches(0.45), Inches(0.32))
        np.fill.solid(); np.fill.fore_color.rgb = RGBColor(238, 242, 255)
        np.line.color.rgb = BORDER_FOCUS
        p_np = np.text_frame.paragraphs[0]; p_np.alignment = PP_ALIGN.CENTER
        p_np.text = num
        p_np.font.name = FONT_TITLE; p_np.font.size = Pt(9.5); p_np.font.bold = True; p_np.font.color.rgb = BLUE_PRIMARY

        tx = s15.shapes.add_textbox(sx + Inches(0.65), sy + Inches(0.1), card_w15 - Inches(0.75), card_h15 - Inches(0.15))
        tf = tx.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = 0
        p1 = tf.paragraphs[0]
        p1.text = title
        p1.font.name = FONT_TITLE; p1.font.size = Pt(11); p1.font.bold = True; p1.font.color.rgb = SLATE_DARK

        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = FONT_BODY; p2.font.size = Pt(8.5); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(2)

    # Bottom Live Demonstration Ready Banner
    s15_bot = add_card(s15, Inches(0.8), Inches(4.2), Inches(11.733), Inches(2.5), bg_color=NAVY_HERO, border_color=BLUE_PRIMARY, border_width=2)
    tf_s15 = s15_bot.text_frame; tf_s15.margin_left = tf_s15.margin_right = Inches(0.35); tf_s15.margin_top = Inches(0.18)

    p_lb1 = tf_s15.paragraphs[0]
    p_lb1.text = "⚡ LIVE DEMONSTRATION READY — SYSTEM ACTIVE ON LOCALHOST"
    p_lb1.font.name = FONT_TITLE; p_lb1.font.size = Pt(14); p_lb1.font.bold = True; p_lb1.font.color.rgb = CYAN_ACCENT

    p_lb2 = tf_s15.add_paragraph()
    p_lb2.text = "• Local Runtime URL: http://localhost:8501 (Streamlit 1.51 runtime active in background)\n" \
                 "• Pre-loaded Model: models/forgetting_model.pkl (Scikit-learn Random Forest Regressor ready for inference)\n" \
                 "• Persistent Database: data/learning_analytics.db (SQLite database initialized with 8 canonical technical topics)\n" \
                 "• Evaluator Viva Interaction: The committee is warmly invited to suggest arbitrary inputs (e.g. 90% score, 30 days ago, 6 mistakes) to observe real-time AI prediction live!"
    p_lb2.font.name = FONT_BODY; p_lb2.font.size = Pt(11); p_lb2.font.color.rgb = WHITE
    p_lb2.space_before = Pt(6)

    # =============================================================
    # SLIDE 16: LIMITATIONS & FUTURE SCOPE (Split Screen Comparison)
    # =============================================================
    s16 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s16)
    apply_slide_header(s16, "Limitations and Future Scope", "CSP Review 2  |  Project Roadmap", 16)

    col16_w = Inches(5.72)
    col16_h = Inches(5.1)

    # Left: Limitations (Amber Accent)
    c_lim = add_card(s16, Inches(0.8), Inches(1.35), col16_w, col16_h, border_color=CARD_BORDER, border_width=1.5)
    acc_l = s16.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.35), col16_w, Inches(0.08))
    acc_l.fill.solid(); acc_l.fill.fore_color.rgb = AMBER_WARN; acc_l.line.fill.background()

    tx_lim = s16.shapes.add_textbox(Inches(1.05), Inches(1.55), col16_w - Inches(0.5), col16_h - Inches(0.4))
    tf_lim = tx_lim.text_frame; tf_lim.word_wrap = True
    p_lh = tf_lim.paragraphs[0]
    p_lh.text = "CURRENT SYSTEM LIMITATIONS"
    p_lh.font.name = FONT_TITLE; p_lh.font.size = Pt(14); p_lh.font.bold = True; p_lh.font.color.rgb = AMBER_WARN

    lim_items = [
        ("Synthetic Calibration Benchmark", "Model currently trained on 2,000 synthetic study sessions calibrated to Ebbinghaus physics; real-student clinical cohort data is limited at this review stage."),
        ("Dependence on Self-Reporting", "Prediction fidelity currently relies on accurate student reporting of study time and mistake frequencies."),
        ("Single-User Local Runtime", "Application runs locally with SQLite persistence rather than multi-tenant cloud authentication."),
        ("Absence of Automated Code Grading", "System assesses quiz scores and mistakes but does not directly compile or execute student programming code.")
    ]

    for lh, ld in lim_items:
        p1 = tf_lim.add_paragraph()
        p1.text = f"• {lh}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10.5); p1.font.bold = True; p1.font.color.rgb = NAVY_HERO
        p1.space_before = Pt(8)
        p2 = tf_lim.add_paragraph()
        p2.text = ld
        p2.font.name = FONT_BODY; p2.font.size = Pt(9.5); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(2)

    # Right: Future Scope (Blue Accent)
    c_fut = add_card(s16, Inches(6.81), Inches(1.35), col16_w, col16_h, border_color=CARD_BORDER, border_width=1.5)
    acc_f = s16.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.81), Inches(1.35), col16_w, Inches(0.08))
    acc_f.fill.solid(); acc_f.fill.fore_color.rgb = BLUE_PRIMARY; acc_f.line.fill.background()

    tx_fut = s16.shapes.add_textbox(Inches(7.06), Inches(1.55), col16_w - Inches(0.5), col16_h - Inches(0.4))
    tf_fut = tx_fut.text_frame; tf_fut.word_wrap = True
    p_fh = tf_fut.paragraphs[0]
    p_fh.text = "FUTURE RESEARCH & DEVELOPMENT SCOPE"
    p_fh.font.name = FONT_TITLE; p_fh.font.size = Pt(14); p_fh.font.bold = True; p_fh.font.color.rgb = BLUE_PRIMARY

    fut_items = [
        ("Campus LMS Integration", "Integrate with Moodle / Canvas via LTI 1.3 standards to automatically ingest quiz scores and assignments."),
        ("IDE & Git Commit Telemetry", "Develop VS Code extension tracking compile errors, test failures, and coding cadence automatically."),
        ("Mobile Push Notification Engine", "Deliver timed revision alerts via Android app / WhatsApp push notifications when decay approaches 70%."),
        ("Multi-Cohort Longitudinal Trials", "Conduct semester-long clinical trials across 500+ undergraduate CSE students to validate retention boosts."),
        ("Teacher & Mentor Analytics Portal", "Provide faculty with batch-level forgetfulness heatmaps to adjust classroom review schedules dynamically.")
    ]

    for fh, fd in fut_items:
        p1 = tf_fut.add_paragraph()
        p1.text = f"• {fh}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10.5); p1.font.bold = True; p1.font.color.rgb = NAVY_HERO
        p1.space_before = Pt(6)
        p2 = tf_fut.add_paragraph()
        p2.text = fd
        p2.font.name = FONT_BODY; p2.font.size = Pt(9.5); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 17: IEEE RESEARCH PAPER DELIVERABLE (Academic Presentation)
    # =============================================================
    s17 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s17)
    apply_slide_header(s17, "IEEE Research Paper Deliverable", "CSP Review 2  |  Academic Documentation", 17)

    # Left: Actual Screenshot of IEEE Paper Page 1
    img_p17 = os.path.join(BASE_DIR, "ieee_paper_page1.png")
    if os.path.exists(img_p17):
        # A4 paper frame
        paper_w = Inches(3.9)
        paper_h = Inches(5.1)
        paper_box = s17.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.35), paper_w, paper_h)
        paper_box.fill.solid(); paper_box.fill.fore_color.rgb = WHITE
        paper_box.line.color.rgb = RGBColor(203, 213, 225); paper_box.line.width = Pt(1.5)
        s17.shapes.add_picture(img_p17, Inches(0.82), Inches(1.37), paper_w - Inches(0.04), paper_h - Inches(0.04))

        tx_cap17 = s17.shapes.add_textbox(Inches(0.8), Inches(6.5), paper_w, Inches(0.3))
        p_c17 = tx_cap17.text_frame.paragraphs[0]; p_c17.alignment = PP_ALIGN.CENTER
        p_c17.text = "Fig. 7. First Page of IEEE Technical Paper Deliverable"
        p_c17.font.name = FONT_BODY; p_c17.font.size = Pt(9); p_c17.font.italic = True; p_c17.font.color.rgb = SLATE_MUTED

    # Right: Research Paper Details Card
    c17_r = add_card(s17, Inches(4.95), Inches(1.35), Inches(7.58), Inches(5.1), border_color=CARD_BORDER, border_width=1.5)
    tx17 = s17.shapes.add_textbox(Inches(5.2), Inches(1.55), Inches(7.1), Inches(4.7))
    tf17 = tx17.text_frame; tf17.word_wrap = True

    p_h17 = tf17.paragraphs[0]
    p_h17.text = "IEEE-Format Technical Research Paper"
    p_h17.font.name = FONT_TITLE; p_h17.font.size = Pt(15); p_h17.font.bold = True; p_h17.font.color.rgb = NAVY_HERO

    # Paper Specs Tag Pill
    p_meta = tf17.add_paragraph()
    p_meta.text = "22 Full Sections  •  6,859 Words  •  ~9 Pages (IEEE 2-Column)  •  5 Tables  •  4 Figures  •  26 References"
    p_meta.font.name = FONT_TITLE; p_meta.font.size = Pt(9.5); p_meta.font.bold = True; p_meta.font.color.rgb = BLUE_PRIMARY
    p_meta.space_before = Pt(3)

    items_s17 = [
        ("Paper Title", "AI-Based Personalized Learning Forgetfulness Analyzer: An Ebbinghaus-Inspired Machine Learning Framework for Spaced Knowledge Retention."),
        ("Authorship Block", "Renga Pandi, Badusha K.S, Aiden Vinod, Solaman Shaji (Department of Computer Science and Engineering, Kalasalingam Academy of Research and Education)."),
        ("Theoretical Foundation", "Formal mathematical derivation of retention probability R(t) = exp(-t/S) and memory stability S index."),
        ("Key Formal Tables", "Table I (Literature Survey), Table II (Feature Dictionary & Importances), Table III (Risk Stratification Tiers), Table IV (Relational Database Schema), Table V (Verification Test Matrix)."),
        ("Embedded Visuals", "Includes high-resolution embedded screenshots of Dashboard, Input Form, Simulator, and AI Prediction Result Card."),
        ("Deliverable Role", "\"Prepared as technical academic documentation for CSP Review 2 evaluation\" (formally prepared technical research paper deliverable).")
    ]

    for h_txt, b_txt in items_s17:
        p1 = tf17.add_paragraph()
        p1.text = f"• {h_txt}:"
        p1.font.name = FONT_TITLE; p1.font.size = Pt(10); p1.font.bold = True; p1.font.color.rgb = BLUE_PRIMARY
        p1.space_before = Pt(6)
        p2 = tf17.add_paragraph()
        p2.text = b_txt
        p2.font.name = FONT_BODY; p2.font.size = Pt(9); p2.font.color.rgb = SLATE_BODY
        p2.space_before = Pt(1)

    # =============================================================
    # SLIDE 18: CONCLUSION & THANK YOU (Hero Closing Slide)
    # =============================================================
    s18 = prs.slides.add_slide(blank_layout)
    apply_canvas_bg(s18, NAVY_HERO)

    acc18 = s18.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.12))
    acc18.fill.solid(); acc18.fill.fore_color.rgb = BLUE_PRIMARY; acc18.line.fill.background()

    # Executive Completion Card
    c18 = add_card(s18, Inches(1.0), Inches(0.85), Inches(11.333), Inches(2.6), bg_color=NAVY_SURFACE, border_color=BLUE_PRIMARY, border_width=1.5)
    tf_c18 = c18.text_frame; tf_c18.word_wrap = True
    tf_c18.margin_left = tf_c18.margin_right = Inches(0.35); tf_c18.margin_top = Inches(0.2)

    p_c18_h = tf_c18.paragraphs[0]
    p_c18_h.text = "🎯 PROJECT COMPLETION & REVIEW 2 SYNTHESIS"
    p_c18_h.font.name = FONT_TITLE; p_c18_h.font.size = Pt(15); p_c18_h.font.bold = True; p_c18_h.font.color.rgb = CYAN_ACCENT

    p_c18_t = tf_c18.add_paragraph()
    p_c18_t.text = "\"The AI-Based Personalized Learning Forgetfulness Analyzer has been implemented as an interactive Streamlit-based learning analytics system. The system analyzes learner activity, estimates topic-level forgetting risk, generates personalized revision recommendations, stores learning records, and presents insights through an interactive dashboard. The implemented modules provide a practical foundation for personalized revision and future adaptive learning systems.\""
    p_c18_t.font.name = FONT_BODY; p_c18_t.font.size = Pt(11.5); p_c18_t.font.color.rgb = WHITE
    p_c18_t.space_before = Pt(6)

    # Big Prominent Thank You
    tx_ty = s18.shapes.add_textbox(Inches(1.0), Inches(3.7), Inches(11.333), Inches(1.3))
    tf_ty = tx_ty.text_frame; tf_ty.margin_left = tf_ty.margin_top = 0
    p_ty = tf_ty.paragraphs[0]; p_ty.alignment = PP_ALIGN.CENTER
    p_ty.text = "THANK YOU!"
    p_ty.font.name = FONT_TITLE; p_ty.font.size = Pt(36); p_ty.font.bold = True; p_ty.font.color.rgb = WHITE

    p_qd = tf_ty.add_paragraph(); p_qd.alignment = PP_ALIGN.CENTER
    p_qd.text = "Questions & Discussion  |  CSP Review 2 Evaluation"
    p_qd.font.name = FONT_TITLE; p_qd.font.size = Pt(15); p_qd.font.bold = True; p_qd.font.color.rgb = BLUE_GLOW
    p_qd.space_before = Pt(3)

    # Team Contact Details
    tx_tc = s18.shapes.add_textbox(Inches(1.0), Inches(5.2), Inches(11.333), Inches(1.5))
    tf_tc = tx_tc.text_frame; tf_tc.margin_left = tf_tc.margin_top = 0

    p_tm = tf_tc.paragraphs[0]; p_tm.alignment = PP_ALIGN.CENTER
    p_tm.text = "Renga Pandi (9924037003)   •   Badusha K.S (9924037002)   •   Aiden Vinod (9924037001)   •   Solaman Shaji (9924037006)"
    p_tm.font.name = FONT_TITLE; p_tm.font.size = Pt(11.5); p_tm.font.bold = True; p_tm.font.color.rgb = RGBColor(226, 232, 240)

    p_dp = tf_tc.add_paragraph(); p_dp.alignment = PP_ALIGN.CENTER
    p_dp.text = "Department of Computer Science and Engineering  |  Kalasalingam Academy of Research and Education"
    p_dp.font.name = FONT_BODY; p_dp.font.size = Pt(10.5); p_dp.font.color.rgb = RGBColor(148, 163, 184)
    p_dp.space_before = Pt(4)

    p_url = tf_tc.add_paragraph(); p_url.alignment = PP_ALIGN.CENTER
    p_url.text = "Primary Contact: 9924037003@klu.ac.in   |   Live Runtime: http://localhost:8501"
    p_url.font.name = FONT_BODY; p_url.font.size = Pt(10); p_url.font.color.rgb = CYAN_ACCENT
    p_url.space_before = Pt(4)

    print(f"[INFO] Saving beautiful presentation to {OUTPUT_PPTX}...")
    prs.save(OUTPUT_PPTX)
    print(f"[SUCCESS] Presentation created at: {OUTPUT_PPTX}")
    print(f"[INFO] File size: {os.path.getsize(OUTPUT_PPTX)} bytes")

if __name__ == "__main__":
    build_presentation()
