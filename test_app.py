"""
End-to-End Application & Integration Test Script
"""

import urllib.request
import json
import sqlite3
from src.predict import predict_learning_risk
from src.database import (
    get_dashboard_metrics,
    insert_complete_record,
    get_student_records,
    seed_sample_student_data
)

def run_tests():
    print("==================================================")
    print("RUNNING END-TO-END APPLICATION INTEGRATION TESTS")
    print("==================================================")

    # 1. Test HTTP Server
    print("\n[TEST 1] Verifying Streamlit Web Server at http://localhost:8501...")
    try:
        req = urllib.request.Request("http://localhost:8501")
        with urllib.request.urlopen(req, timeout=10) as resp:
            status = resp.status
            body = resp.read().decode("utf-8")
            assert status == 200, f"Expected 200, got {status}"
            assert "Streamlit" in body or "streamlit" in body or "<!DOCTYPE html>" in body
            print(f"  --> PASS: Server returned HTTP {status} with valid HTML payload ({len(body)} bytes).")
    except Exception as e:
        print(f"  --> FAIL: Could not reach web server ({e})")
        raise e

    # 2. Test Core Predictions required by user
    print("\n[TEST 2] Verifying AI Forgetting-Risk Predictions...")
    
    # 2a. Recursion
    rec_res = predict_learning_risk(
        quiz_score=54.0,
        revisions_count=1,
        days_since_last_revision=18,
        study_time_mins=45,
        mistakes_count=6,
        topic="Recursion"
    )
    print(f"  • Recursion -> Risk: {rec_res['forgetting_risk_pct']}%, Level: {rec_res['risk_level']}")
    print(f"    Rec: {rec_res['recommendation']['recommendation_text']}")
    assert rec_res["risk_level"] == "HIGH", f"Expected HIGH, got {rec_res['risk_level']}"
    assert rec_res["requires_immediate_revision"] is True
    assert "Revise Recursion today" in rec_res['recommendation']['recommendation_text']
    assert "10 questions" in rec_res['recommendation']['recommendation_text']
    print("  --> PASS: Recursion matched HIGH risk and prompt specification.")

    # 2b. SQL JOIN
    sql_res = predict_learning_risk(
        quiz_score=72.0,
        revisions_count=1,
        days_since_last_revision=10,
        study_time_mins=50,
        mistakes_count=3,
        topic="SQL JOIN"
    )
    print(f"  • SQL JOIN -> Risk: {sql_res['forgetting_risk_pct']}%, Level: {sql_res['risk_level']}")
    print(f"    Rec: {sql_res['recommendation']['recommendation_text']}")
    assert sql_res["risk_level"] == "MEDIUM", f"Expected MEDIUM, got {sql_res['risk_level']}"
    assert "Revise SQL JOIN within 2 days" in sql_res['recommendation']['recommendation_text']
    print("  --> PASS: SQL JOIN matched MEDIUM risk and prompt specification.")

    # 2c. Python Functions
    py_res = predict_learning_risk(
        quiz_score=94.0,
        revisions_count=4,
        days_since_last_revision=2,
        study_time_mins=75,
        mistakes_count=0,
        topic="Python Functions"
    )
    print(f"  • Python Functions -> Risk: {py_res['forgetting_risk_pct']}%, Level: {py_res['risk_level']}")
    print(f"    Rec: {py_res['recommendation']['recommendation_text']}")
    assert py_res["risk_level"] == "LOW", f"Expected LOW, got {py_res['risk_level']}"
    assert "Continue normal revision schedule" in py_res['recommendation']['recommendation_text']
    print("  --> PASS: Python Functions matched LOW risk and prompt specification.")

    # 3. Test Database and Dynamic Dashboard Updates
    print("\n[TEST 3] Testing Database and Live Workflow: Input -> Predict -> Persist -> Metric Update...")
    student_id = "9924037003"
    initial_metrics = get_dashboard_metrics(student_id)
    initial_count = initial_metrics["total_topics"]
    print(f"  • Initial total topics in database: {initial_count}")

    # Simulate student entering a new learning record: Graph Algorithms
    new_topic = "Graph Algorithms (Dijkstra)"
    pred_dijkstra = predict_learning_risk(
        quiz_score=60.0,
        revisions_count=0,
        days_since_last_revision=16,
        study_time_mins=55,
        mistakes_count=5,
        topic=new_topic
    )
    rec_dijkstra = pred_dijkstra["recommendation"]

    rec_id = insert_complete_record(
        student_id=student_id,
        subject="Algorithms & Data Structures",
        topic=new_topic,
        quiz_score=60.0,
        revisions_count=0,
        days_since_last_revision=16,
        study_time_mins=55,
        mistakes_count=5,
        forgetting_risk_pct=pred_dijkstra["forgetting_risk_pct"],
        risk_level=pred_dijkstra["risk_level"],
        requires_immediate_revision=1 if pred_dijkstra["requires_immediate_revision"] else 0,
        recommendation_text=rec_dijkstra["recommendation_text"],
        action_plan=rec_dijkstra["action_plan"],
        target_questions=rec_dijkstra["target_questions"],
        urgency_days=rec_dijkstra["urgency_days"]
    )
    print(f"  • Inserted new learning record #{rec_id} for '{new_topic}'.")

    # Fetch updated metrics
    updated_metrics = get_dashboard_metrics(student_id)
    print(f"  • Updated total topics in database: {updated_metrics['total_topics']}")
    print(f"  • High-risk topics: {updated_metrics['high_risk_count']}")
    print(f"  • Topics requiring revision today: {updated_metrics['urgent_revision_today_count']}")

    assert updated_metrics["total_topics"] == initial_count + 1, "Topic count should increase by 1"
    print("  --> PASS: End-to-end learning record insertion and metrics update verified!")

    print("\n==================================================")
    print("ALL TESTS PASSED SUCCESSFULLY! APPLICATION IS READY.")
    print("==================================================")

if __name__ == "__main__":
    run_tests()
