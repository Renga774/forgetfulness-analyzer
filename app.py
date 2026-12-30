"""
AI-Based Personalized Learning Forgetfulness Analyzer
Streamlit Application with 3D-Style Modern UI, SQLite Persistence, and Random Forest ML
"""

import os
import textwrap
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go

# Local imports
from src.database import (
    init_db,
    add_or_get_student,
    list_students,
    insert_complete_record,
    get_student_records,
    get_dashboard_metrics,
    seed_sample_student_data,
    delete_record,
    reset_student_data
)
from src.predict import predict_learning_risk, simulate_decay_curve

# Initialize page configuration
st.set_page_config(
    page_title="AI Forgetfulness Analyzer | Smart Revision",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="expanded"
)

# -------------------------------------------------------------
# 3D-Style Modern CSS (Simple, attractive depth, smooth hover)
# -------------------------------------------------------------
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', sans-serif;
    }
    
    /* Subtle 3D Card Elevation */
    .card-3d {
        background: linear-gradient(135deg, rgba(255, 255, 255, 0.95), rgba(245, 247, 250, 0.9));
        border-radius: 16px;
        padding: 20px 22px;
        border: 1px solid rgba(226, 232, 240, 0.8);
        box-shadow: 0 10px 20px -5px rgba(0, 0, 0, 0.06), 0 4px 6px -2px rgba(0, 0, 0, 0.04), inset 0 1px 0 rgba(255, 255, 255, 0.9);
        transition: all 0.28s cubic-bezier(0.4, 0, 0.2, 1);
        margin-bottom: 16px;
    }
    
    .card-3d:hover {
        transform: translateY(-4px) scale(1.008);
        box-shadow: 0 18px 28px -6px rgba(0, 0, 0, 0.12), 0 8px 12px -4px rgba(0, 0, 0, 0.06), inset 0 1px 0 rgba(255, 255, 255, 0.9);
    }
    
    /* Specialized Risk Badges with slight 3D extrusion */
    .risk-badge-high {
        background: linear-gradient(135deg, #ef4444, #dc2626);
        color: white;
        padding: 6px 14px;
        border-radius: 9999px;
        font-weight: 700;
        font-size: 0.85rem;
        box-shadow: 0 4px 10px rgba(220, 38, 38, 0.35);
        display: inline-block;
        letter-spacing: 0.5px;
    }
    
    .risk-badge-medium {
        background: linear-gradient(135deg, #f59e0b, #d97706);
        color: white;
        padding: 6px 14px;
        border-radius: 9999px;
        font-weight: 700;
        font-size: 0.85rem;
        box-shadow: 0 4px 10px rgba(217, 119, 6, 0.35);
        display: inline-block;
        letter-spacing: 0.5px;
    }
    
    .risk-badge-low {
        background: linear-gradient(135deg, #10b981, #059669);
        color: white;
        padding: 6px 14px;
        border-radius: 9999px;
        font-weight: 700;
        font-size: 0.85rem;
        box-shadow: 0 4px 10px rgba(5, 150, 105, 0.35);
        display: inline-block;
        letter-spacing: 0.5px;
    }

    /* Metric Value 3D Emboss text */
    .metric-value-3d {
        font-size: 2.2rem;
        font-weight: 800;
        letter-spacing: -0.5px;
        background: linear-gradient(135deg, #1e293b 0%, #334155 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin: 4px 0;
    }
    
    .metric-label-3d {
        font-size: 0.85rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.6px;
        color: #64748b;
    }
    
    /* Urgent Alert 3D Ribbon */
    .urgent-banner {
        background: linear-gradient(135deg, #fff1f2, #ffe4e6);
        border-left: 5px solid #e11d48;
        border-radius: 12px;
        padding: 16px 20px;
        box-shadow: 0 6px 16px rgba(225, 29, 72, 0.12);
        margin-bottom: 22px;
    }
    
    /* Action Card */
    .rec-box {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 16px;
        margin-top: 10px;
        font-size: 0.95rem;
    }
</style>
""", unsafe_allow_html=True)

# -------------------------------------------------------------
# Database Setup & Initialization
# -------------------------------------------------------------
init_db()

# Ensure default student and sample records exist
default_student_id = "9924037003"
student_info = add_or_get_student(
    student_id=default_student_id,
    name="Renga Pandi",
    email="9924037003@klu.ac.in",
    semester="3rd Year (5th Semester)"
)

# Check if data exists; if empty, seed automatically
records = get_student_records(default_student_id)
if not records:
    seed_sample_student_data(default_student_id)
    records = get_student_records(default_student_id)

# -------------------------------------------------------------
# Sidebar Navigation & Student Profile
# -------------------------------------------------------------
with st.sidebar:
    st.markdown("""
    <div style='text-align: center; padding: 10px 0 20px 0;'>
        <div style='font-size: 2.8rem;'>🧠</div>
        <h2 style='margin: 0; font-size: 1.3rem; font-weight: 800; color: #1e293b;'>Ebbinghaus AI</h2>
        <p style='margin: 2px 0 0 0; font-size: 0.8rem; color: #64748b; font-weight: 500;'>Forgetfulness Analyzer</p>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("### 🎓 Student Profile")
    st.markdown(f"""
    <div class='card-3d' style='padding: 14px;'>
        <div style='font-weight: 700; color: #0f172a; font-size: 1.05rem;'>{student_info['name']}</div>
        <div style='color: #64748b; font-size: 0.85rem;'>Register No: <b>{student_info['student_id']}</b></div>
        <div style='color: #64748b; font-size: 0.85rem;'>{student_info['semester']}</div>
        <div style='color: #64748b; font-size: 0.82rem; margin-top: 4px;'>📧 {student_info['email']}</div>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("---")
    menu = st.radio(
        "Navigation",
        [
            "📊 Student Dashboard",
            "➕ Log Learning Session",
            "🧠 AI Risk Predictor & Simulator",
            "📈 Deep Analytics & Insights",
            "🗃️ Study Records Database",
            "ℹ️ Project & Algorithm Info"
        ],
        index=0
    )
    
    st.markdown("---")
    st.markdown("### ⚙️ Quick Actions")
    if st.button("🔄 Reset to Default Sample Data", use_container_width=True):
        seed_sample_student_data(default_student_id, force=True)
        st.success("Sample data reset successfully!")
        st.rerun()

# Fetch latest summary metrics
metrics = get_dashboard_metrics(default_student_id)
all_records = metrics["records"]

# -------------------------------------------------------------
# TAB 1: STUDENT DASHBOARD
# -------------------------------------------------------------
if menu == "📊 Student Dashboard":
    st.markdown("""
    <div style='display: flex; justify-content: space-between; align-items: flex-end; margin-bottom: 20px;'>
        <div>
            <h1 style='font-size: 2rem; font-weight: 800; color: #0f172a; margin: 0;'>
                Personalized Learning Retention Dashboard
            </h1>
            <p style='color: #64748b; font-size: 0.95rem; margin-top: 4px;'>
                AI-driven analysis based on Hermann Ebbinghaus's Forgetting Curve & Spaced Repetition
            </p>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    # 6 High-Impact 3D Metric Cards
    c1, c2, c3, c4, c5, c6 = st.columns(6)
    
    with c1:
        st.markdown(f"""
        <div class='card-3d' style='text-align: center;'>
            <div class='metric-label-3d'>Learning Score</div>
            <div class='metric-value-3d' style='background: linear-gradient(135deg, #2563eb, #1d4ed8); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>
                {metrics['overall_learning_score']}%
            </div>
            <div style='font-size: 0.75rem; color: #64748b;'>Retention & Mastery</div>
        </div>
        """, unsafe_allow_html=True)
        
    with c2:
        st.markdown(f"""
        <div class='card-3d' style='text-align: center;'>
            <div class='metric-label-3d'>Total Topics</div>
            <div class='metric-value-3d'>{metrics['total_topics']}</div>
            <div style='font-size: 0.75rem; color: #64748b;'>Active Curricula</div>
        </div>
        """, unsafe_allow_html=True)

    with c3:
        st.markdown(f"""
        <div class='card-3d' style='text-align: center; border-bottom: 3px solid #ef4444;'>
            <div class='metric-label-3d'>High-Risk</div>
            <div class='metric-value-3d' style='color: #ef4444; background: none; -webkit-text-fill-color: #ef4444;'>
                {metrics['high_risk_count']}
            </div>
            <div style='font-size: 0.75rem; color: #ef4444; font-weight: 600;'>Risk ≥ 70%</div>
        </div>
        """, unsafe_allow_html=True)

    with c4:
        st.markdown(f"""
        <div class='card-3d' style='text-align: center; border-bottom: 3px solid #f59e0b;'>
            <div class='metric-label-3d'>Medium-Risk</div>
            <div class='metric-value-3d' style='color: #f59e0b; background: none; -webkit-text-fill-color: #f59e0b;'>
                {metrics['medium_risk_count']}
            </div>
            <div style='font-size: 0.75rem; color: #f59e0b; font-weight: 600;'>Risk 40-69%</div>
        </div>
        """, unsafe_allow_html=True)

    with c5:
        st.markdown(f"""
        <div class='card-3d' style='text-align: center; border-bottom: 3px solid #10b981;'>
            <div class='metric-label-3d'>Low-Risk</div>
            <div class='metric-value-3d' style='color: #10b981; background: none; -webkit-text-fill-color: #10b981;'>
                {metrics['low_risk_count']}
            </div>
            <div style='font-size: 0.75rem; color: #10b981; font-weight: 600;'>Risk &lt; 40%</div>
        </div>
        """, unsafe_allow_html=True)

    with c6:
        st.markdown(f"""
        <div class='card-3d' style='text-align: center; background: linear-gradient(135deg, #fff1f2, #ffe4e6); border: 1px solid #fecdd3;'>
            <div class='metric-label-3d' style='color: #e11d48;'>Revise Today</div>
            <div class='metric-value-3d' style='color: #e11d48; background: none; -webkit-text-fill-color: #e11d48;'>
                {metrics['urgent_revision_today_count']}
            </div>
            <div style='font-size: 0.75rem; color: #be123c; font-weight: 600;'>Immediate Action</div>
        </div>
        """, unsafe_allow_html=True)

    # ---------------------------------------------------------
    # Urgent Topics Requiring Revision Today Banner
    # ---------------------------------------------------------
    urgent_records = [r for r in all_records if r["requires_immediate_revision"] == 1 or r["urgency_days"] == 0]
    
    if urgent_records:
        st.markdown(f"""
        <div class='urgent-banner'>
            <div style='display: flex; align-items: center; gap: 10px;'>
                <span style='font-size: 1.6rem;'>🚨</span>
                <div>
                    <h3 style='margin: 0; color: #9f1239; font-size: 1.15rem; font-weight: 700;'>
                        Attention Needed: {len(urgent_records)} Topics Require Revision Today!
                    </h3>
                    <p style='margin: 2px 0 0 0; color: #be123c; font-size: 0.88rem;'>
                        Memory decay is accelerating on these topics. Complete the personalized action items below to prevent critical forgetting.
                    </p>
                </div>
            </div>
        </div>
        """, unsafe_allow_html=True)
        
        # Display urgent topic action cards
        cols = st.columns(min(len(urgent_records), 3))
        for idx, rec in enumerate(urgent_records[:3]):
            with cols[idx % 3]:
                st.markdown(f"""
                <div class='card-3d' style='border-top: 4px solid #ef4444;'>
                    <div style='display: flex; justify-content: space-between; align-items: flex-start;'>
                        <div>
                            <span style='font-size: 0.75rem; text-transform: uppercase; font-weight: 700; color: #64748b;'>{rec['subject']}</span>
                            <h4 style='margin: 2px 0 4px 0; color: #0f172a; font-weight: 800; font-size: 1.15rem;'>{rec['topic']}</h4>
                        </div>
                        <span class='risk-badge-high'>{rec['forgetting_risk_pct']:.0f}% Risk</span>
                    </div>
                    <div style='font-size: 0.85rem; color: #475569; margin-top: 6px;'>
                        ⏱️ <b>{rec['days_since_last_revision']} days</b> since last revision &nbsp;|&nbsp; 📝 Quiz: <b>{rec['quiz_score']:.0f}%</b> &nbsp;|&nbsp; ❌ Mistakes: <b>{rec['mistakes_count']}</b>
                    </div>
                    <div class='rec-box' style='border-left: 3px solid #ef4444; background: #fff5f5;'>
                        <div style='font-weight: 700; color: #b91c1c; font-size: 0.9rem;'>🎯 Recommended Action:</div>
                        <div style='color: #1e293b; font-weight: 600; margin-top: 2px;'>"{rec['recommendation_text']}"</div>
                    </div>
                </div>
                """, unsafe_allow_html=True)

    # ---------------------------------------------------------
    # Topic Performance & Overview Charts (Plotly)
    # ---------------------------------------------------------
    st.markdown("### 📊 Active Topics & Risk Assessment")
    
    col_left, col_right = st.columns([3, 2])
    
    df_student = pd.DataFrame(all_records)
    
    with col_left:
        # Grouped Bar chart: Quiz Score vs Forgetting Risk per topic
        fig_bar = go.Figure()
        
        # Color mapping for risk level
        color_map = {"HIGH": "#ef4444", "MEDIUM": "#f59e0b", "LOW": "#10b981"}
        bar_colors = [color_map.get(lvl, "#3b82f6") for lvl in df_student["risk_level"]]
        
        fig_bar.add_trace(go.Bar(
            name="Forgetting Risk (%)",
            x=df_student["topic"],
            y=df_student["forgetting_risk_pct"],
            marker_color=bar_colors,
            text=[f"{r:.1f}%" for r in df_student["forgetting_risk_pct"]],
            textposition="auto"
        ))
        
        fig_bar.add_trace(go.Bar(
            name="Quiz Score (%)",
            x=df_student["topic"],
            y=df_student["quiz_score"],
            marker_color="#94a3b8",
            text=[f"{s:.0f}%" for s in df_student["quiz_score"]],
            textposition="auto"
        ))
        
        fig_bar.update_layout(
            title="<b>Topic Comparison: Forgetting Risk vs Quiz Score</b>",
            barmode="group",
            xaxis_tickangle=-25,
            height=370,
            margin=dict(l=20, r=20, t=40, b=50),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            plot_bgcolor="rgba(0,0,0,0)",
            paper_bgcolor="rgba(0,0,0,0)",
            yaxis=dict(title="Percentage (%)", range=[0, 105])
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    with col_right:
        # Donut Chart for Risk Level Distribution
        risk_counts = df_student["risk_level"].value_counts().reset_index()
        risk_counts.columns = ["Risk Level", "Count"]
        
        fig_donut = px.pie(
            risk_counts,
            values="Count",
            names="Risk Level",
            hole=0.6,
            color="Risk Level",
            color_discrete_map={"HIGH": "#ef4444", "MEDIUM": "#f59e0b", "LOW": "#10b981"},
            title="<b>Current Risk Distribution</b>"
        )
        fig_donut.update_layout(
            height=370,
            margin=dict(l=20, r=20, t=40, b=20),
            plot_bgcolor="rgba(0,0,0,0)",
            paper_bgcolor="rgba(0,0,0,0)",
            legend=dict(orientation="h", yanchor="bottom", y=-0.1, xanchor="center", x=0.5)
        )
        st.plotly_chart(fig_donut, use_container_width=True)

# -------------------------------------------------------------
# TAB 2: LEARNING DATA INPUT
# -------------------------------------------------------------
elif menu == "➕ Log Learning Session":
    st.markdown("""
    <h1 style='font-size: 2rem; font-weight: 800; color: #0f172a;'>
        📝 Log New Learning Session
    </h1>
    <p style='color: #64748b; font-size: 0.95rem; margin-top: -8px;'>
        Enter your study and assessment data. Our Random Forest ML model will immediately compute your forgetting risk and tailored revision recommendation.
    </p>
    """, unsafe_allow_html=True)
    
    col_form, col_preview = st.columns([5, 4])
    
    with col_form:
        st.markdown("<div class='card-3d'>", unsafe_allow_html=True)
        st.subheader("📋 Session Details")
        
        with st.form("learning_input_form", clear_on_submit=False):
            # Subject & Topic
            subj_col, top_col = st.columns(2)
            with subj_col:
                subject_input = st.selectbox(
                    "Subject",
                    [
                        "Algorithms & Data Structures",
                        "Database Management Systems",
                        "Programming & Scripting",
                        "Artificial Intelligence & ML",
                        "Operating Systems",
                        "Computer Networks",
                        "Software Engineering",
                        "Other"
                    ],
                    index=0
                )
                if subject_input == "Other":
                    custom_subj = st.text_input("Enter Subject Name", "General CS")
                    subject = custom_subj
                else:
                    subject = subject_input
                    
            with top_col:
                topic_suggestions = [
                    "Recursion",
                    "SQL JOIN",
                    "Python Functions",
                    "DBMS Normalization",
                    "Data Structures",
                    "Machine Learning",
                    "Dynamic Programming",
                    "Binary Search Trees",
                    "TCP/IP Protocol",
                    "Process Scheduling"
                ]
                topic_input = st.selectbox(
                    "Topic (Select or Type Below)",
                    topic_suggestions,
                    index=0
                )
                custom_topic = st.text_input("Custom Topic Name (Optional)", "")
                final_topic = custom_topic.strip() if custom_topic.strip() else topic_input
            
            st.markdown("---")
            
            # Quantitative Metrics
            m1, m2 = st.columns(2)
            with m1:
                quiz_score = st.slider("📝 Quiz / Test Score (%)", min_value=0, max_value=100, value=75, step=1)
                revisions_count = st.slider("🔄 Number of Prior Revisions", min_value=0, max_value=10, value=1, step=1)
                mistakes_count = st.slider("❌ Number of Mistakes Made", min_value=0, max_value=15, value=2, step=1)
                
            with m2:
                days_since = st.slider("⏳ Days Since Last Revision", min_value=0, max_value=60, value=8, step=1)
                study_time = st.slider("⏱️ Study Time (Minutes)", min_value=10, max_value=240, value=60, step=5)
                st.caption("ℹ️ Tip: Fewer revisions and longer elapsed days substantially increase forgetting risk according to Ebbinghaus's model.")
                
            submit_btn = st.form_submit_button(
                "🚀 Analyze & Save to Database",
                width="stretch",
                type="primary"
            )
            
        st.markdown("</div>", unsafe_allow_html=True)
        
    with col_preview:
        # Compute live preview prediction using current inputs
        with st.spinner("Calculating ML prediction..."):
            pred_result = predict_learning_risk(
                quiz_score=float(quiz_score),
                revisions_count=int(revisions_count),
                days_since_last_revision=int(days_since),
                study_time_mins=int(study_time),
                mistakes_count=int(mistakes_count),
                topic=final_topic
            )
            
        risk_pct = pred_result["forgetting_risk_pct"]
        risk_lvl = pred_result["risk_level"]
        rec_data = pred_result["recommendation"]
        
        badge_class = "risk-badge-high" if risk_lvl == "HIGH" else ("risk-badge-medium" if risk_lvl == "MEDIUM" else "risk-badge-low")
        border_color = "#ef4444" if risk_lvl == "HIGH" else ("#f59e0b" if risk_lvl == "MEDIUM" else "#10b981")
        
        st.markdown(textwrap.dedent(f"""
        <div class='card-3d' style='border-top: 5px solid {border_color};'>
            <div style='display: flex; justify-content: space-between; align-items: center;'>
                <h3 style='margin: 0; font-size: 1.25rem; font-weight: 800; color: #0f172a;'>
                    🧠 AI Analysis Preview
                </h3>
                <span class='{badge_class}'>{risk_lvl} RISK</span>
            </div>
            <div style='margin: 16px 0; text-align: center; padding: 14px; background: #f8fafc; border-radius: 12px; border: 1px solid #e2e8f0;'>
                <div style='font-size: 0.85rem; color: #64748b; font-weight: 600; text-transform: uppercase;'>Predicted Forgetting Risk</div>
                <div style='font-size: 3rem; font-weight: 900; color: {border_color}; line-height: 1.1;'>
                    {risk_pct:.1f}%
                </div>
                <div style='font-size: 0.85rem; color: #475569; margin-top: 4px;'>
                    Retention Probability: <b>{100 - risk_pct:.1f}%</b>
                </div>
            </div>
            <div class='rec-box' style='border-left: 3px solid {border_color};'>
                <div style='font-weight: 700; font-size: 0.95rem; color: #0f172a;'>🎯 Recommended Action:</div>
                <div style='font-size: 1.05rem; font-weight: 700; color: {border_color}; margin: 4px 0;'>
                    "{rec_data['recommendation_text']}"
                </div>
                <div style='font-size: 0.82rem; color: #64748b; margin-top: 4px;'>
                    <b>Urgency:</b> {rec_data['urgency_label']} &nbsp;|&nbsp; <b>Target:</b> {rec_data['target_questions']} Practice Questions
                </div>
            </div>
            <div style='margin-top: 14px; font-size: 0.83rem; color: #475569; background: white; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px;'>
                <b>Action Plan Details:</b><br/>
                {rec_data['action_plan'].replace(chr(10), '<br/>')}
            </div>
        </div>
        """), unsafe_allow_html=True)
        
        # Mini decay curve preview
        decay_data = pred_result["decay_curve"]
        fig_mini = px.line(
            x=decay_data["days"],
            y=decay_data["forgetting_risk"],
            labels={"x": "Days from Now", "y": "Risk (%)"},
            title="<b>Projected 30-Day Risk Trajectory</b>"
        )
        fig_mini.add_vline(x=days_since, line_dash="dash", line_color="#ef4444", annotation_text="Current")
        fig_mini.update_layout(height=230, margin=dict(l=10, r=10, t=35, b=25))
        st.plotly_chart(fig_mini, use_container_width=True)

    if submit_btn:
        insert_complete_record(
            student_id=default_student_id,
            subject=subject,
            topic=final_topic,
            quiz_score=float(quiz_score),
            revisions_count=int(revisions_count),
            days_since_last_revision=int(days_since),
            study_time_mins=int(study_time),
            mistakes_count=int(mistakes_count),
            forgetting_risk_pct=risk_pct,
            risk_level=risk_lvl,
            requires_immediate_revision=1 if pred_result["requires_immediate_revision"] else 0,
            recommendation_text=rec_data["recommendation_text"],
            action_plan=rec_data["action_plan"],
            target_questions=rec_data["target_questions"],
            urgency_days=rec_data["urgency_days"]
        )
        st.success(f"🎉 Learning record for '{final_topic}' successfully analyzed and saved to database!")
        st.balloons()

# -------------------------------------------------------------
# TAB 3: AI RISK PREDICTOR & SIMULATOR
# -------------------------------------------------------------
elif menu == "🧠 AI Risk Predictor & Simulator":
    st.markdown("""
    <h1 style='font-size: 2rem; font-weight: 800; color: #0f172a;'>
        🧠 Interactive Memory Decay Simulator
    </h1>
    <p style='color: #64748b; font-size: 0.95rem; margin-top: -8px;'>
        Explore "What-If" scenarios to see how spaced repetitions, study duration, and quiz mastery combat Ebbinghaus forgetfulness.
    </p>
    """, unsafe_allow_html=True)
    
    col_sim_ctrl, col_sim_plot = st.columns([4, 6])
    
    with col_sim_ctrl:
        st.markdown("<div class='card-3d'>", unsafe_allow_html=True)
        st.subheader("⚙️ Scenario Parameters")
        
        sim_topic = st.text_input("Topic Name", value="Recursion")
        sim_score = st.slider("Quiz Mastery Score (%)", 10, 100, 54, 5)
        sim_revs = st.slider("Number of Revisions Completed", 0, 8, 1, 1)
        sim_days = st.slider("Days Elapsed Since Last Study", 0, 45, 18, 1)
        sim_study = st.slider("Study Session Duration (mins)", 15, 180, 45, 5)
        sim_mistakes = st.slider("Mistakes Logged in Quiz", 0, 15, 6, 1)
        
        st.markdown("</div>", unsafe_allow_html=True)
        
        # Calculate simulation
        sim_result = predict_learning_risk(
            quiz_score=float(sim_score),
            revisions_count=int(sim_revs),
            days_since_last_revision=int(sim_days),
            study_time_mins=int(sim_study),
            mistakes_count=int(sim_mistakes),
            topic=sim_topic
        )
        
        st.markdown(f"""
        <div class='card-3d'>
            <div style='font-size: 0.85rem; font-weight: 700; color: #64748b;'>SIMULATED RESULT:</div>
            <div style='display: flex; justify-content: space-between; align-items: center; margin-top: 6px;'>
                <div style='font-size: 1.5rem; font-weight: 800; color: #0f172a;'>{sim_topic}</div>
                <span class='{"risk-badge-high" if sim_result["risk_level"]=="HIGH" else ("risk-badge-medium" if sim_result["risk_level"]=="MEDIUM" else "risk-badge-low")}'>
                    {sim_result['risk_level']} RISK
                </span>
            </div>
            <div style='font-size: 2.2rem; font-weight: 900; color: #2563eb; margin: 6px 0;'>
                {sim_result['forgetting_risk_pct']:.1f}% Risk
            </div>
            <div style='background: #eff6ff; border-left: 3px solid #3b82f6; padding: 10px; border-radius: 6px; font-size: 0.9rem; font-weight: 600; color: #1e40af;'>
                💡 {sim_result['recommendation']['recommendation_text']}
            </div>
        </div>
        """, unsafe_allow_html=True)

    with col_sim_plot:
        # Full 30-day projection comparison: Current vs With 1 Additional Revision vs With Higher Mastery
        curve_current = sim_result["decay_curve"]
        
        # Scenario B: What if student did 1 more revision?
        curve_boost_rev = simulate_decay_curve(
            quiz_score=sim_score,
            revisions_count=sim_revs + 1,
            study_time_mins=sim_study,
            mistakes_count=sim_mistakes,
            days_horizon=30
        )
        
        # Scenario C: What if student scored 85% instead?
        curve_boost_score = simulate_decay_curve(
            quiz_score=85.0,
            revisions_count=sim_revs,
            study_time_mins=sim_study,
            mistakes_count=max(0, sim_mistakes - 3),
            days_horizon=30
        )
        
        fig_decay = go.Figure()
        
        # Current retention
        fig_decay.add_trace(go.Scatter(
            x=curve_current["days"],
            y=curve_current["retention_rate"],
            mode="lines+markers",
            name=f"Current Baseline ({sim_revs} revs, {sim_score}% score)",
            line=dict(color="#ef4444", width=3)
        ))
        
        # Boost revision
        fig_decay.add_trace(go.Scatter(
            x=curve_boost_rev["days"],
            y=curve_boost_rev["retention_rate"],
            mode="lines",
            name=f"+1 Extra Revision ({sim_revs + 1} revs)",
            line=dict(color="#3b82f6", width=2.5, dash="dash")
        ))
        
        # Boost mastery
        fig_decay.add_trace(go.Scatter(
            x=curve_boost_score["days"],
            y=curve_boost_score["retention_rate"],
            mode="lines",
            name=f"Target Mastery (85% Quiz Score)",
            line=dict(color="#10b981", width=2.5, dash="dot")
        ))
        
        # 50% Threshold line
        fig_decay.add_hline(
            y=50,
            line_dash="dot",
            line_color="#94a3b8",
            annotation_text="50% Forgetting Threshold",
            annotation_position="bottom right"
        )
        
        fig_decay.add_vline(
            x=sim_days,
            line_dash="solid",
            line_color="#0f172a",
            annotation_text=f"Day {sim_days} (Now)",
            annotation_position="top left"
        )
        
        fig_decay.update_layout(
            title=f"<b>Ebbinghaus Retention Curves for '{sim_topic}'</b>",
            xaxis_title="Days Elapsed from Initial Learning",
            yaxis_title="Estimated Memory Retention (%)",
            height=460,
            yaxis=dict(range=[0, 105]),
            margin=dict(l=20, r=20, t=50, b=40),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            plot_bgcolor="rgba(248, 250, 252, 0.5)",
            paper_bgcolor="rgba(0,0,0,0)"
        )
        
        st.plotly_chart(fig_decay, use_container_width=True)
        
        st.info("💡 **Spaced Repetition Insight:** Every spaced review flattens the forgetting slope. Notice how adding just 1 revision (dashed blue line) keeps retention above 60% far longer than the unrevised baseline!")

# -------------------------------------------------------------
# TAB 4: DEEP ANALYTICS & INSIGHTS
# -------------------------------------------------------------
elif menu == "📈 Deep Analytics & Insights":
    st.markdown("""
    <h1 style='font-size: 2rem; font-weight: 800; color: #0f172a;'>
        📈 Academic Analytics & Memory Insights
    </h1>
    <p style='color: #64748b; font-size: 0.95rem; margin-top: -8px;'>
        Multi-dimensional correlation between study habits, mistake rates, quiz outcomes, and memory decay.
    </p>
    """, unsafe_allow_html=True)
    
    df_analytics = pd.DataFrame(all_records)
    
    if len(df_analytics) == 0:
        st.warning("No records found to visualize. Please log a session or reset to sample data.")
    else:
        # Row 1: Scatter Matrix (Days Since vs Forgetting Risk, sized by Mistakes) & Subject Breakdown
        a1, a2 = st.columns([5, 4])
        
        with a1:
            fig_scatter = px.scatter(
                df_analytics,
                x="days_since_last_revision",
                y="forgetting_risk_pct",
                size="mistakes_count",
                color="risk_level",
                hover_name="topic",
                text="topic",
                color_discrete_map={"HIGH": "#ef4444", "MEDIUM": "#f59e0b", "LOW": "#10b981"},
                labels={
                    "days_since_last_revision": "Days Since Last Revision",
                    "forgetting_risk_pct": "Forgetting Risk (%)",
                    "mistakes_count": "Mistakes Count"
                },
                title="<b>Forgetting Risk vs Days Elapsed (Bubble Size = Mistakes)</b>"
            )
            fig_scatter.update_traces(textposition="top center")
            fig_scatter.update_layout(height=380, plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)")
            st.plotly_chart(fig_scatter, use_container_width=True)
            
        with a2:
            # Subject-wise Average Forgetting Risk
            subj_avg = df_analytics.groupby("subject")["forgetting_risk_pct"].mean().reset_index()
            subj_avg = subj_avg.sort_values(by="forgetting_risk_pct", ascending=True)
            
            fig_subj = px.bar(
                subj_avg,
                x="forgetting_risk_pct",
                y="subject",
                orientation="h",
                color="forgetting_risk_pct",
                color_continuous_scale=["#10b981", "#f59e0b", "#ef4444"],
                labels={"forgetting_risk_pct": "Average Forgetting Risk (%)", "subject": "Subject"},
                title="<b>Subject-Wise Average Forgetting Risk</b>"
            )
            fig_subj.update_layout(height=380, plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)")
            st.plotly_chart(fig_subj, use_container_width=True)
            
        # Row 2: Study Time vs Mistakes Matrix & Revisions Impact
        b1, b2 = st.columns(2)
        
        with b1:
            fig_rev = px.box(
                df_analytics,
                x="revisions_count",
                y="forgetting_risk_pct",
                points="all",
                color="revisions_count",
                labels={"revisions_count": "Number of Revisions", "forgetting_risk_pct": "Forgetting Risk (%)"},
                title="<b>Retention Risk Reduction Across Number of Revisions</b>"
            )
            fig_rev.update_layout(height=350, plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)", showlegend=False)
            st.plotly_chart(fig_rev, use_container_width=True)
            
        with b2:
            fig_study = px.scatter(
                df_analytics,
                x="study_time_mins",
                y="quiz_score",
                color="risk_level",
                hover_name="topic",
                size="revisions_count",
                color_discrete_map={"HIGH": "#ef4444", "MEDIUM": "#f59e0b", "LOW": "#10b981"},
                labels={"study_time_mins": "Study Duration (Minutes)", "quiz_score": "Quiz Score (%)"},
                title="<b>Study Duration vs Quiz Mastery (Bubble Size = Revisions)</b>"
            )
            fig_study.update_layout(height=350, plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)")
            st.plotly_chart(fig_study, use_container_width=True)

# -------------------------------------------------------------
# TAB 5: STUDY RECORDS DATABASE
# -------------------------------------------------------------
elif menu == "🗃️ Study Records Database":
    st.markdown("""
    <h1 style='font-size: 2rem; font-weight: 800; color: #0f172a;'>
        🗃️ SQLite Learning Records & Audit Logs
    </h1>
    <p style='color: #64748b; font-size: 0.95rem; margin-top: -8px;'>
        Direct view of records stored in <code>learning_analytics.db</code> across students, records, predictions, and recommendations.
    </p>
    """, unsafe_allow_html=True)
    
    if all_records:
        df_display = pd.DataFrame(all_records)
        
        # Display clean columns
        view_cols = [
            "record_id",
            "topic",
            "subject",
            "quiz_score",
            "revisions_count",
            "days_since_last_revision",
            "mistakes_count",
            "forgetting_risk_pct",
            "risk_level",
            "requires_immediate_revision",
            "recommendation_text"
        ]
        
        st.dataframe(
            df_display[view_cols].rename(columns={
                "record_id": "ID",
                "topic": "Topic",
                "subject": "Subject",
                "quiz_score": "Quiz Score (%)",
                "revisions_count": "Revisions",
                "days_since_last_revision": "Days Ago",
                "mistakes_count": "Mistakes",
                "forgetting_risk_pct": "Risk (%)",
                "risk_level": "Level",
                "requires_immediate_revision": "Urgent?",
                "recommendation_text": "AI Recommendation"
            }),
            use_container_width=True,
            hide_index=True
        )
        
        # Record deletion / management
        st.markdown("### 🗑️ Record Actions")
        col_del1, col_del2 = st.columns([3, 1])
        with col_del1:
            rec_to_delete = st.selectbox(
                "Select a Record to Remove",
                options=[r["record_id"] for r in all_records],
                format_func=lambda x: f"Record #{x}: {next((r['topic'] for r in all_records if r['record_id'] == x), '')}"
            )
        with col_del2:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            if st.button("Delete Selected Record", type="secondary", use_container_width=True):
                delete_record(rec_to_delete)
                st.success(f"Record #{rec_to_delete} deleted.")
                st.rerun()
                
    else:
        st.info("No records currently in database.")

# -------------------------------------------------------------
# TAB 6: PROJECT & ALGORITHM INFO (For Professor Presentation)
# -------------------------------------------------------------
elif menu == "ℹ️ Project & Algorithm Info":
    st.markdown("""
    <h1 style='font-size: 2rem; font-weight: 800; color: #0f172a;'>
        ℹ️ Project Architecture & Presentation Guide
    </h1>
    <p style='color: #64748b; font-size: 0.95rem; margin-top: -8px;'>
        Comprehensive summary of theoretical foundations, machine learning formulation, and engineering stack for academic reviews.
    </p>
    """, unsafe_allow_html=True)
    
    p1, p2 = st.columns(2)
    
    with p1:
        st.markdown("""
        <div class='card-3d'>
            <h3 style='margin-top: 0; color: #1e293b;'>1. Problem Statement</h3>
            <p style='color: #475569; font-size: 0.9rem;'>
                Students routinely suffer from the <b>Ebbinghaus forgetting curve</b>, losing up to 70% of newly learned technical knowledge within 48 to 72 hours if not systematically reviewed. Traditional review systems are static and lack personalized urgency detection.
            </p>
            <h3 style='color: #1e293b;'>2. Mathematical Formulation</h3>
            <p style='color: #475569; font-size: 0.9rem;'>
                Our retention decay model is grounded in:
                <br/>
                <code>Retention R(t) = exp(-t / S)</code>
                <br/>
                where <code>t</code> is days elapsed and <code>S</code> is the <b>memory stability index</b>, modeled as:
                <br/>
                <code>S = f(Revisions, Quiz Score, Study Duration, Mistakes)</code>
                <br/>
                <b>Forgetting Risk = 100 × (1 - R(t))</b>
            </p>
        </div>
        """, unsafe_allow_html=True)

    with p2:
        st.markdown("""
        <div class='card-3d'>
            <h3 style='margin-top: 0; color: #1e293b;'>3. Machine Learning Architecture</h3>
            <p style='color: #475569; font-size: 0.9rem;'>
                <b>Model:</b> Scikit-Learn <code>RandomForestRegressor</code> (150 estimators, max depth 12).
                <br/>
                <b>Accuracy:</b> R² Score &gt; 99.0%, MAE &approx; 2.1%.
                <br/>
                <b>Key Feature Importance:</b>
                <ul>
                    <li>Days Elapsed: ~65%</li>
                    <li>Revisions Completed: ~30%</li>
                    <li>Quiz Mastery: ~3.8%</li>
                    <li>Mistakes & Study Duration: ~1.2%</li>
                </ul>
            </p>
            <h3 style='color: #1e293b;'>4. Database & Stack</h3>
            <p style='color: #475569; font-size: 0.9rem;'>
                • <b>Database:</b> SQLite3 (Relational schema linking Students &rarr; Records &rarr; Predictions &rarr; Recommendations)<br/>
                • <b>Frontend:</b> Streamlit with custom 3D Neumorphic / Glassmorphism CSS<br/>
                • <b>Visualization:</b> Plotly interactive SVG/WebGL charts
            </p>
        </div>
        """, unsafe_allow_html=True)
