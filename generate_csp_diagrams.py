"""
Generates publication-grade technical architecture, pipeline, ER, and empirical ML diagrams
for the AI-Based Personalized Learning Forgetfulness Analyzer CSP Report.
"""

import os
import sys
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch
import joblib

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ASSETS_DIR = os.path.join(BASE_DIR, "report_assets")
os.makedirs(ASSETS_DIR, exist_ok=True)

# Clean academic palette matching reference report figures
GREEN_BG  = "#EBF8EE"
GREEN_BD  = "#2E8B57"
BLUE_BG   = "#EBF3FE"
BLUE_BD   = "#2563EB"
AMBER_BG  = "#FFF6E6"
AMBER_BD  = "#D97706"
PURPLE_BG = "#F5EEFF"
PURPLE_BD = "#7C3AED"
SLATE_BG  = "#F1F5F9"
SLATE_BD  = "#475569"
RED_BG    = "#FEECEC"
RED_BD    = "#DC2626"
TEXT_DARK = "#0F172A"
TEXT_MUTED = "#475569"

plt.rcParams["font.family"] = "DejaVu Sans"


def draw_box(ax, x, y, w, h, text, bg=BLUE_BG, bd=BLUE_BD, fontsize=8.8, bold=True, subtext=None, lw=1.6):
    box = FancyBboxPatch(
        (x, y), w, h,
        boxstyle="round,pad=0.004,rounding_size=0.022",
        facecolor=bg, edgecolor=bd, linewidth=lw
    )
    ax.add_patch(box)
    if subtext:
        ax.text(x + w / 2, y + h * 0.64, text, ha="center", va="center",
                fontsize=fontsize, fontweight="bold" if bold else "normal", color=TEXT_DARK)
        ax.text(x + w / 2, y + h * 0.30, subtext, ha="center", va="center",
                fontsize=max(7.2, fontsize - 1.3), color=TEXT_MUTED)
    else:
        ax.text(x + w / 2, y + h / 2, text, ha="center", va="center",
                fontsize=fontsize, fontweight="bold" if bold else "normal", color=TEXT_DARK)


def draw_arrow(ax, x1, y1, x2, y2, label=None, lx_off=0, ly_off=0.02, color="#334155"):
    ax.annotate(
        "", xy=(x2, y2), xytext=(x1, y1),
        arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.55", color=color, lw=1.5)
    )
    if label:
        mx = (x1 + x2) / 2 + lx_off
        my = (y1 + y2) / 2 + ly_off
        ax.text(mx, my, label, ha="center", va="center", fontsize=7.6, color=TEXT_MUTED,
                bbox=dict(boxstyle="round,pad=0.12", facecolor="white", edgecolor="none", alpha=0.85))


def make_fig1_system_architecture():
    fig, ax = plt.subplots(figsize=(10.5, 5.4), dpi=300)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.5, 0.95, "AI-Based Personalized Learning Forgetfulness Analyzer — Three-Tier System Architecture",
            ha="center", va="center", fontsize=11.2, fontweight="bold", color="#1E3A5F")

    # Path 1: Offline ML Training & Serialization Pipeline
    ax.text(0.04, 0.85, "Offline Pipeline: Calibrated Ebbinghaus Data Generation & Model Training",
            ha="left", va="center", fontsize=8.8, fontweight="bold", color=GREEN_BD)
    p1_bg = FancyBboxPatch((0.03, 0.65), 0.94, 0.17, boxstyle="round,pad=0.01,rounding_size=0.02",
                           facecolor="#F8FAFC", edgecolor="#CBD5E1", linewidth=1.0, linestyle="--")
    ax.add_patch(p1_bg)

    draw_box(ax, 0.04, 0.67, 0.20, 0.13, "Ebbinghaus Curve Engine", subtext="12 CS Topics & Stability S", bg=GREEN_BG, bd=GREEN_BD, fontsize=8.4)
    draw_box(ax, 0.29, 0.67, 0.19, 0.13, "Synthetic Dataset", subtext="2,000 Study Records (CSV)", bg=AMBER_BG, bd=AMBER_BD, fontsize=8.4)
    draw_box(ax, 0.53, 0.67, 0.21, 0.13, "Random Forest Trainer", subtext="150 Trees, Max Depth 12", bg=BLUE_BG, bd=BLUE_BD, fontsize=8.4)
    draw_box(ax, 0.79, 0.67, 0.17, 0.13, "Joblib Model Bundle", subtext="forgetting_model.pkl", bg=PURPLE_BG, bd=PURPLE_BD, fontsize=8.4)

    draw_arrow(ax, 0.245, 0.735, 0.285, 0.735, "Generate", ly_off=0.03)
    draw_arrow(ax, 0.485, 0.735, 0.525, 0.735, "80/20", ly_off=0.03)
    draw_arrow(ax, 0.745, 0.735, 0.785, 0.735, "Save", ly_off=0.03)

    # Path 2: Runtime Interactive Application
    ax.text(0.04, 0.57, "Runtime Pipeline: Interactive Student Analytics, Prediction & Prescription",
            ha="left", va="center", fontsize=8.8, fontweight="bold", color=BLUE_BD)

    draw_box(ax, 0.03, 0.22, 0.18, 0.28, "Student User\n(Browser UI)", subtext="Inputs: Score, Revisions,\nDays, Study Time, Mistakes", bg=RED_BG, bd=RED_BD, fontsize=8.4)
    draw_box(ax, 0.26, 0.22, 0.23, 0.28, "Streamlit Presentation Tier\n(app.py)", subtext="6 Views, 3D CSS Cards,\nPlotly Charts & Simulator", bg=BLUE_BG, bd=BLUE_BD, fontsize=8.4)
    draw_box(ax, 0.54, 0.37, 0.21, 0.16, "ML Inference Engine\n(src/predict.py)", subtext="Risk %, 30-Day Decay Curve", bg=PURPLE_BG, bd=PURPLE_BD, fontsize=8.3)
    draw_box(ax, 0.54, 0.15, 0.21, 0.16, "Recommendation Engine\n(recommendations.py)", subtext="HIGH/MED/LOW + Quota", bg=AMBER_BG, bd=AMBER_BD, fontsize=8.3)
    draw_box(ax, 0.80, 0.22, 0.17, 0.28, "SQLite3 Persistence\n(database.py)", subtext="learning_analytics.db\n(4 Relational Tables)", bg=GREEN_BG, bd=GREEN_BD, fontsize=8.3)

    draw_arrow(ax, 0.215, 0.36, 0.255, 0.36, "Interact", ly_off=0.03)
    draw_arrow(ax, 0.495, 0.44, 0.535, 0.44, "Features", ly_off=0.03)
    draw_arrow(ax, 0.645, 0.365, 0.645, 0.315, "Risk Tier", lx_off=0.055, ly_off=0)
    draw_arrow(ax, 0.87, 0.665, 0.66, 0.535, "Load .pkl", lx_off=0.055, ly_off=0.01, color=PURPLE_BD)
    draw_arrow(ax, 0.755, 0.44, 0.795, 0.44, "Store", ly_off=0.03)
    draw_arrow(ax, 0.755, 0.23, 0.795, 0.28, "Save", ly_off=-0.03)
    # Clean curved return arrow below boxes from SQLite back to Streamlit UI
    ax.annotate(
        "", xy=(0.375, 0.215), xytext=(0.885, 0.215),
        arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.55",
                        color=GREEN_BD, lw=1.5, connectionstyle="arc3,rad=-0.19")
    )
    ax.text(0.64, 0.08, "Query Dashboard Metrics & Audit Records", ha="center", va="center",
            fontsize=7.6, color=GREEN_BD, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none", alpha=0.9))

    ax.text(0.5, 0.025, "Note: All inference and SQLite storage execute locally on the user's machine with zero external cloud dependencies or API keys.",
            ha="center", va="center", fontsize=7.8, style="italic", color=TEXT_MUTED)

    fig.tight_layout(pad=0.3)
    fig.savefig(os.path.join(ASSETS_DIR, "fig1_system_architecture.png"), dpi=300)
    plt.close(fig)


def make_fig2_math_pipeline():
    fig, ax = plt.subplots(figsize=(10.2, 4.2), dpi=300)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.5, 0.92, "Ebbinghaus-Inspired Mathematical Memory Stability & Forgetting Risk Pipeline",
            ha="center", va="center", fontsize=11, fontweight="bold", color="#1E3A5F")

    # Left: 4 stability inputs
    draw_box(ax, 0.03, 0.67, 0.24, 0.14, "Quiz Mastery (q)", subtext="Score Factor: (q / 100)^1.05", bg=BLUE_BG, bd=BLUE_BD, fontsize=8.5)
    draw_box(ax, 0.03, 0.49, 0.24, 0.14, "Prior Revisions (r)", subtext="Spacing Boost: 9.0 + 17.0 × r", bg=GREEN_BG, bd=GREEN_BD, fontsize=8.5)
    draw_box(ax, 0.03, 0.31, 0.24, 0.14, "Study Duration (d)", subtext="Time Factor: (d / 60)^0.18", bg=AMBER_BG, bd=AMBER_BD, fontsize=8.5)
    draw_box(ax, 0.03, 0.13, 0.24, 0.14, "Logged Mistakes (m)", subtext="Penalty: exp(-0.045 × m)", bg=RED_BG, bd=RED_BD, fontsize=8.5)

    # Middle: Stability S
    draw_box(ax, 0.35, 0.36, 0.25, 0.30, "Memory Stability Index (S)",
             subtext="S = max(2.0, (9+17r)·(q/100)^1.05\n· (d/60)^0.18 · exp(-0.045m))", bg=PURPLE_BG, bd=PURPLE_BD, fontsize=9.0)

    # Right: Retention & Forgetting Risk
    draw_box(ax, 0.68, 0.50, 0.28, 0.23, "Retention Probability R(t)",
             subtext="R(t) = exp( -t / S )\nwhere t = days_since_last_revision", bg=GREEN_BG, bd=GREEN_BD, fontsize=8.8)
    draw_box(ax, 0.68, 0.18, 0.28, 0.23, "Forgetting Risk F(t)",
             subtext="F(t) = clip(100·(1 - R(t)) + ε, 0, 100)\nTarget Label (%) in Dataset", bg=RED_BG, bd=RED_BD, fontsize=8.8)

    for cy in [0.74, 0.56, 0.38, 0.20]:
        draw_arrow(ax, 0.27, cy, 0.35, 0.51)

    draw_arrow(ax, 0.60, 0.56, 0.68, 0.61, "t, S")
    draw_arrow(ax, 0.82, 0.50, 0.82, 0.41, "1 - R(t)", lx_off=0.055, ly_off=0)

    fig.tight_layout(pad=0.3)
    fig.savefig(os.path.join(ASSETS_DIR, "fig2_math_pipeline.png"), dpi=300)
    plt.close(fig)


def make_fig3_dataset_pipeline():
    fig, ax = plt.subplots(figsize=(10.2, 3.6), dpi=300)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.5, 0.89, "Synthetic Dataset Generation & 5-Feature Calibration Flowchart (train_model.py)",
            ha="center", va="center", fontsize=10.8, fontweight="bold", color="#1E3A5F")

    boxes = [
        ("1. Topic Catalog\n(12 CS Concepts)", "Baseline difficulty\n0.25 to 0.85", BLUE_BG, BLUE_BD),
        ("2. Anchor Scenarios\n(8 Benchmark Cases)", "Recursion, SQL JOIN,\nPython, DP, etc.", GREEN_BG, GREEN_BD),
        ("3. Stochastic Cohort\n(1,992 Records)", "Gaussian noise\nσ = 1.5% clipped [0,100]", AMBER_BG, AMBER_BD),
        ("4. Feature Matrix X\n(5 Numeric Signals)", "Score, Revisions, Days,\nTime, Mistakes", PURPLE_BG, PURPLE_BD),
        ("5. CSV Export & Split\n(2,000 Total Rows)", "learning_data.csv\n80% Train / 20% Test", SLATE_BG, SLATE_BD),
    ]
    xs = [0.02, 0.22, 0.42, 0.62, 0.82]
    w = 0.16
    for idx, (title, sub, bg, bd) in enumerate(boxes):
        draw_box(ax, xs[idx], 0.28, w, 0.42, title, subtext=sub, bg=bg, bd=bd, fontsize=8.0)
        if idx < len(boxes) - 1:
            draw_arrow(ax, xs[idx] + w + 0.005, 0.49, xs[idx + 1] - 0.005, 0.49)

    ax.text(0.5, 0.11, "Fixed random_seed=42 ensures deterministic reproducibility across training runs (1,600 training samples, 400 evaluation samples).",
            ha="center", va="center", fontsize=8.0, style="italic", color=TEXT_MUTED)

    fig.tight_layout(pad=0.3)
    fig.savefig(os.path.join(ASSETS_DIR, "fig3_dataset_pipeline.png"), dpi=300)
    plt.close(fig)


def make_fig4_ml_workflow():
    fig, ax = plt.subplots(figsize=(10.2, 4.3), dpi=300)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.5, 0.92, "Random Forest Inference, Emergency Override & Action Prescription Workflow",
            ha="center", va="center", fontsize=10.8, fontweight="bold", color="#1E3A5F")

    draw_box(ax, 0.03, 0.45, 0.18, 0.28, "5-Feature Input\nVector", subtext="quiz_score, revisions,\ndays_since, study_time,\nmistakes_count", bg=SLATE_BG, bd=SLATE_BD, fontsize=8.4)
    draw_box(ax, 0.26, 0.45, 0.22, 0.28, "Random Forest\nRegressor", subtext="150 Decision Trees\nMax Depth = 12\n(< 2.5 ms Inference)", bg=BLUE_BG, bd=BLUE_BD, fontsize=8.6)
    draw_box(ax, 0.53, 0.45, 0.21, 0.28, "Risk Tier & Emergency\nCheck", subtext="HIGH ≥ 70%\nMEDIUM 40–69.9%\nLOW < 40%\n+ Compound Rule", bg=PURPLE_BG, bd=PURPLE_BD, fontsize=8.3)

    # Right 3 tiers
    draw_box(ax, 0.79, 0.68, 0.18, 0.17, "HIGH RISK", subtext="Revise Today\n10–12 Questions", bg=RED_BG, bd=RED_BD, fontsize=8.4)
    draw_box(ax, 0.79, 0.44, 0.18, 0.17, "MEDIUM RISK", subtext="Within 2 Days\n5 Questions", bg=AMBER_BG, bd=AMBER_BD, fontsize=8.4)
    draw_box(ax, 0.79, 0.20, 0.18, 0.17, "LOW RISK", subtext="Normal Schedule\n3 Challenge Qs", bg=GREEN_BG, bd=GREEN_BD, fontsize=8.4)

    # Bottom 30-day simulator
    draw_box(ax, 0.26, 0.10, 0.48, 0.20, "30-Day Ebbinghaus Decay Curve Simulator",
             subtext="Evaluates d ∈ [0..30] for Baseline vs +1 Revision vs Target Mastery (85% Quiz Score)",
             bg=GREEN_BG, bd=GREEN_BD, fontsize=8.5)

    draw_arrow(ax, 0.21, 0.59, 0.26, 0.59, "Validate")
    draw_arrow(ax, 0.48, 0.59, 0.53, 0.59, "Risk %")
    draw_arrow(ax, 0.74, 0.65, 0.79, 0.76)
    draw_arrow(ax, 0.74, 0.58, 0.79, 0.52)
    draw_arrow(ax, 0.74, 0.51, 0.79, 0.29)
    draw_arrow(ax, 0.37, 0.45, 0.37, 0.30, "Project", lx_off=0.045, ly_off=0)

    fig.tight_layout(pad=0.3)
    fig.savefig(os.path.join(ASSETS_DIR, "fig4_ml_workflow.png"), dpi=300)
    plt.close(fig)


def make_fig5_db_er():
    fig, ax = plt.subplots(figsize=(10.2, 4.4), dpi=300)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.5, 0.93, "SQLite3 Relational Database Schema (learning_analytics.db)",
            ha="center", va="center", fontsize=11.0, fontweight="bold", color="#1E3A5F")

    def draw_table_box(x, y, w, h, title, fields, hdr_color, body_color):
        outer = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.01,rounding_size=0.015",
                               facecolor=body_color, edgecolor=hdr_color, linewidth=1.6)
        ax.add_patch(outer)
        hdr = FancyBboxPatch((x, y + h - 0.085), w, 0.085, boxstyle="round,pad=0.01,rounding_size=0.015",
                             facecolor=hdr_color, edgecolor=hdr_color, linewidth=1.0)
        ax.add_patch(hdr)
        ax.text(x + w / 2, y + h - 0.042, title, ha="center", va="center",
                fontsize=9.0, fontweight="bold", color="white")
        ax.text(x + 0.015, y + h - 0.12, fields, ha="left", va="top",
                fontsize=7.6, color=TEXT_DARK, linespacing=1.35)

    draw_table_box(
        0.03, 0.34, 0.22, 0.44, "students",
        "PK  student_id (TEXT)\n     name (TEXT)\n     email (TEXT)\n     semester (TEXT)\n     created_at (TIMESTAMP)",
        BLUE_BD, BLUE_BG
    )
    draw_table_box(
        0.34, 0.24, 0.28, 0.58, "learning_records",
        "PK  record_id (INTEGER)\nFK  student_id -> students\n     subject (TEXT)\n     topic (TEXT)\n     quiz_score (REAL)\n     revisions_count (INTEGER)\n     days_since_last_revision\n     study_time_mins (INTEGER)\n     mistakes_count (INTEGER)",
        GREEN_BD, GREEN_BG
    )
    draw_table_box(
        0.71, 0.52, 0.26, 0.32, "predictions",
        "PK  prediction_id (INT)\nFK  record_id (UNIQUE CASCADE)\n     forgetting_risk_pct (REAL)\n     risk_level (TEXT)\n     requires_immediate_revision",
        PURPLE_BD, PURPLE_BG
    )
    draw_table_box(
        0.71, 0.12, 0.26, 0.33, "recommendations",
        "PK  recommendation_id (INT)\nFK  record_id (UNIQUE CASCADE)\n     recommendation_text\n     action_plan (TEXT)\n     target_questions (INTEGER)\n     urgency_days (INTEGER)",
        AMBER_BD, AMBER_BG
    )

    draw_arrow(ax, 0.25, 0.56, 0.34, 0.56, "1 : N")
    draw_arrow(ax, 0.62, 0.62, 0.71, 0.68, "1 : 1")
    draw_arrow(ax, 0.62, 0.40, 0.71, 0.29, "1 : 1")

    ax.text(0.5, 0.04, "Atomic insertion ensures learning_records, predictions, and recommendations commit together with ON DELETE CASCADE integrity.",
            ha="center", va="center", fontsize=7.8, style="italic", color=TEXT_MUTED)

    fig.tight_layout(pad=0.3)
    fig.savefig(os.path.join(ASSETS_DIR, "fig5_db_er.png"), dpi=300)
    plt.close(fig)


def make_fig6_ui_structure():
    fig, ax = plt.subplots(figsize=(10.2, 4.6), dpi=300)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.5, 0.93, "Streamlit Six-Module Web Application Navigation & Layout Structure",
            ha="center", va="center", fontsize=11.0, fontweight="bold", color="#1E3A5F")

    draw_box(ax, 0.25, 0.69, 0.50, 0.16, "Ebbinghaus AI Sidebar & Profile Controller",
             subtext="Student ID: 9924037003 (Renga Pandi) | Sample Reset | Navigation Radio",
             bg=SLATE_BG, bd=SLATE_BD, fontsize=8.8)

    mods = [
        ("1. Student Dashboard", "6 Metric Cards, Urgent Alert Banner,\nRisk Bar & Donut Charts", BLUE_BG, BLUE_BD),
        ("2. Log Learning Session", "5 Quantitative Sliders,\nLive AI Preview & SQLite Save", GREEN_BG, GREEN_BD),
        ("3. AI Risk Predictor & Simulator", "What-If Sliders & 30-Day\nMulti-Curve Decay Trajectory", PURPLE_BG, PURPLE_BD),
        ("4. Deep Analytics & Insights", "Scatter Matrix, Subject Bars,\nRevision Boxplot & Study Plot", AMBER_BG, AMBER_BD),
        ("5. Study Records Database", "Audit Table of Joined SQLite\nRows & Record Deletion Tool", RED_BG, RED_BD),
        ("6. Project & Algorithm Info", "Ebbinghaus Equations, RF Metrics\n& System Architecture Summary", SLATE_BG, SLATE_BD),
    ]
    # Clean 3x2 grid below sidebar controller
    col_xs = [0.04, 0.36, 0.68]
    row_ys = [0.38, 0.08]
    w, h = 0.28, 0.22
    for idx, (t, s, bg, bd) in enumerate(mods):
        r = idx // 3
        c = idx % 3
        draw_box(ax, col_xs[c], row_ys[r], w, h, t, subtext=s, bg=bg, bd=bd, fontsize=8.4)
        if r == 0:
            draw_arrow(ax, 0.50, 0.685, col_xs[c] + w / 2, row_ys[0] + h + 0.005)
        else:
            # Side route arrows from sidebar to bottom row
            if c == 0:
                draw_arrow(ax, 0.25, 0.77, 0.02, 0.77)
                ax.plot([0.02, 0.02], [0.77, 0.19], color="#334155", lw=1.4)
                draw_arrow(ax, 0.02, 0.19, col_xs[0] - 0.004, 0.19)
            elif c == 2:
                draw_arrow(ax, 0.75, 0.77, 0.98, 0.77)
                ax.plot([0.98, 0.98], [0.77, 0.19], color="#334155", lw=1.4)
                draw_arrow(ax, 0.98, 0.19, col_xs[2] + w + 0.004, 0.19)
            else:
                draw_arrow(ax, 0.50, 0.38, 0.50, row_ys[1] + h + 0.005, color="#94A3B8")

    fig.tight_layout(pad=0.3)
    fig.savefig(os.path.join(ASSETS_DIR, "fig6_ui_structure.png"), dpi=300)
    plt.close(fig)


def make_fig7_empirical_results():
    """Plots actual model feature importances & 30-day decay curves from models/forgetting_model.pkl."""
    bundle = joblib.load(os.path.join(BASE_DIR, "models", "forgetting_model.pkl"))
    imps = bundle["feature_importances"]
    metrics = bundle["metrics"]

    from src.predict import simulate_decay_curve
    c_base = simulate_decay_curve(quiz_score=54.0, revisions_count=1, study_time_mins=45, mistakes_count=6, days_horizon=30)
    c_rev  = simulate_decay_curve(quiz_score=54.0, revisions_count=2, study_time_mins=45, mistakes_count=6, days_horizon=30)
    c_mast = simulate_decay_curve(quiz_score=85.0, revisions_count=2, study_time_mins=60, mistakes_count=1, days_horizon=30)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.1), dpi=300)

    # Subplot 1: Feature Importance
    label_map = {
        "days_since_last_revision": "Days Since Revision",
        "revisions_count": "Prior Revisions",
        "quiz_score": "Quiz Mastery Score",
        "mistakes_count": "Mistakes Count",
        "study_time_mins": "Study Duration (mins)"
    }
    items = sorted(imps.items(), key=lambda kv: kv[1])
    labels = [label_map[k] for k, _ in items]
    vals = [v * 100 for _, v in items]
    colors = ["#94A3B8", "#64748B", "#3B82F6", "#10B981", "#EF4444"]
    bars = ax1.barh(labels, vals, color=colors, edgecolor="#1E293B", linewidth=0.6)
    for bar, v in zip(bars, vals):
        ax1.text(v + 1.2, bar.get_y() + bar.get_height() / 2, f"{v:.2f}%", va="center", fontsize=8.2, fontweight="bold")
    ax1.set_xlim(0, 78)
    ax1.set_xlabel("Relative Feature Importance (%)", fontsize=8.8, fontweight="bold")
    ax1.set_title(f"Random Forest Feature Importance\n(R² = {metrics['r2']:.4f}, MAE = {metrics['mae']:.2f}%, RMSE = {metrics['rmse']:.2f}%)",
                  fontsize=9.3, fontweight="bold", color="#0F172A")
    ax1.grid(axis="x", linestyle="--", alpha=0.4)
    ax1.tick_params(labelsize=8.2)

    # Subplot 2: 30-Day Decay Curve Comparison for Recursion
    ax2.plot(c_base["days"], c_base["retention_rate"], color="#EF4444", lw=2.3, marker="o", markersize=3,
             label="Baseline (54% Quiz, 1 Rev, 6 Mistakes)")
    ax2.plot(c_rev["days"], c_rev["retention_rate"], color="#2563EB", lw=2.2, linestyle="--",
             label="+1 Revision (54% Quiz, 2 Revs)")
    ax2.plot(c_mast["days"], c_mast["retention_rate"], color="#10B981", lw=2.2, linestyle="-.",
             label="Target Mastery (85% Quiz, 2 Revs, 1 Mistake)")
    ax2.axhline(50, color="#64748B", linestyle=":", lw=1.2, label="50% Retention Threshold")
    ax2.axvline(18, color="#0F172A", linestyle="-", lw=1.1, alpha=0.7)
    ax2.text(18.5, 67, "Day 18\n(Recursion)", fontsize=7.6, color="#0F172A", fontweight="bold")
    ax2.set_ylim(0, 108)
    ax2.set_xlim(0, 30)
    ax2.set_xlabel("Days Elapsed Since Last Revision", fontsize=8.8, fontweight="bold")
    ax2.set_ylabel("Predicted Memory Retention (%)", fontsize=8.8, fontweight="bold")
    ax2.set_title("30-Day Ebbinghaus Retention Curves (Recursion)", fontsize=9.3, fontweight="bold", color="#0F172A")
    ax2.grid(True, linestyle="--", alpha=0.4)
    ax2.legend(loc="upper right", fontsize=6.6, framealpha=0.95)
    ax2.tick_params(labelsize=8.2)

    fig.tight_layout(pad=1.2)
    fig.savefig(os.path.join(ASSETS_DIR, "fig7_empirical_results.png"), dpi=300)
    plt.close(fig)


if __name__ == "__main__":
    make_fig1_system_architecture()
    make_fig2_math_pipeline()
    make_fig3_dataset_pipeline()
    make_fig4_ml_workflow()
    make_fig5_db_er()
    make_fig6_ui_structure()
    make_fig7_empirical_results()
    print("[SUCCESS] All 7 CSP report diagrams generated in:", ASSETS_DIR)
