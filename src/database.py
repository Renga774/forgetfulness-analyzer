import sqlite3
import os
from datetime import datetime, timedelta

DEFAULT_DB_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "learning_analytics.db")

def get_connection(db_path=None):
    """Establishes a connection to the SQLite database."""
    path = db_path or DEFAULT_DB_PATH
    os.makedirs(os.path.dirname(path), exist_ok=True)
    conn = sqlite3.connect(path, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn

def init_db(db_path=None):
    """Initializes tables for students, learning records, predictions, and recommendations."""
    conn = get_connection(db_path)
    cursor = conn.cursor()

    # Students table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS students (
        student_id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        email TEXT,
        semester TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)

    # Learning Records table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS learning_records (
        record_id INTEGER PRIMARY KEY AUTOINCREMENT,
        student_id TEXT NOT NULL,
        subject TEXT NOT NULL,
        topic TEXT NOT NULL,
        quiz_score REAL NOT NULL,
        revisions_count INTEGER NOT NULL,
        days_since_last_revision INTEGER NOT NULL,
        study_time_mins INTEGER NOT NULL,
        mistakes_count INTEGER NOT NULL,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (student_id) REFERENCES students(student_id)
    )
    """)

    # Predictions table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS predictions (
        prediction_id INTEGER PRIMARY KEY AUTOINCREMENT,
        record_id INTEGER NOT NULL UNIQUE,
        forgetting_risk_pct REAL NOT NULL,
        risk_level TEXT NOT NULL,
        requires_immediate_revision INTEGER NOT NULL,
        predicted_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (record_id) REFERENCES learning_records(record_id) ON DELETE CASCADE
    )
    """)

    # Recommendations table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS recommendations (
        recommendation_id INTEGER PRIMARY KEY AUTOINCREMENT,
        record_id INTEGER NOT NULL UNIQUE,
        recommendation_text TEXT NOT NULL,
        action_plan TEXT NOT NULL,
        target_questions INTEGER NOT NULL,
        urgency_days INTEGER NOT NULL,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (record_id) REFERENCES learning_records(record_id) ON DELETE CASCADE
    )
    """)

    conn.commit()
    conn.close()

def add_or_get_student(student_id="9924037003", name="Renga Pandi", email="9924037003@klu.ac.in", semester="3rd Year (5th Semester)", db_path=None):
    """Ensures a student exists in the database and returns the record."""
    init_db(db_path)
    conn = get_connection(db_path)
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM students WHERE student_id = ?", (student_id,))
    student = cursor.fetchone()
    if not student:
        cursor.execute(
            "INSERT INTO students (student_id, name, email, semester) VALUES (?, ?, ?, ?)",
            (student_id, name, email, semester)
        )
        conn.commit()
        cursor.execute("SELECT * FROM students WHERE student_id = ?", (student_id,))
        student = cursor.fetchone()
    else:
        cursor.execute(
            "UPDATE students SET name = ?, email = ?, semester = ? WHERE student_id = ?",
            (name, email, semester, student_id)
        )
        conn.commit()
        cursor.execute("SELECT * FROM students WHERE student_id = ?", (student_id,))
        student = cursor.fetchone()
    conn.close()
    return dict(student)

def list_students(db_path=None):
    """Returns all students."""
    init_db(db_path)
    conn = get_connection(db_path)
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM students ORDER BY name")
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]

def insert_complete_record(
    student_id,
    subject,
    topic,
    quiz_score,
    revisions_count,
    days_since_last_revision,
    study_time_mins,
    mistakes_count,
    forgetting_risk_pct,
    risk_level,
    requires_immediate_revision,
    recommendation_text,
    action_plan,
    target_questions=10,
    urgency_days=0,
    created_at=None,
    db_path=None
):
    """Inserts a learning record along with its prediction and recommendation atomically."""
    init_db(db_path)
    conn = get_connection(db_path)
    cursor = conn.cursor()
    try:
        if created_at:
            cursor.execute("""
                INSERT INTO learning_records (
                    student_id, subject, topic, quiz_score, revisions_count,
                    days_since_last_revision, study_time_mins, mistakes_count, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                student_id, subject, topic, float(quiz_score), int(revisions_count),
                int(days_since_last_revision), int(study_time_mins), int(mistakes_count), created_at
            ))
        else:
            cursor.execute("""
                INSERT INTO learning_records (
                    student_id, subject, topic, quiz_score, revisions_count,
                    days_since_last_revision, study_time_mins, mistakes_count
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                student_id, subject, topic, float(quiz_score), int(revisions_count),
                int(days_since_last_revision), int(study_time_mins), int(mistakes_count)
            ))
        record_id = cursor.lastrowid

        cursor.execute("""
            INSERT INTO predictions (
                record_id, forgetting_risk_pct, risk_level, requires_immediate_revision
            ) VALUES (?, ?, ?, ?)
        """, (
            record_id, float(forgetting_risk_pct), str(risk_level), int(requires_immediate_revision)
        ))

        cursor.execute("""
            INSERT INTO recommendations (
                record_id, recommendation_text, action_plan, target_questions, urgency_days
            ) VALUES (?, ?, ?, ?, ?)
        """, (
            record_id, str(recommendation_text), str(action_plan), int(target_questions), int(urgency_days)
        ))

        conn.commit()
        return record_id
    finally:
        conn.close()

def get_student_records(student_id, db_path=None):
    """Fetches joined learning records, predictions, and recommendations for a given student."""
    init_db(db_path)
    conn = get_connection(db_path)
    cursor = conn.cursor()
    query = """
    SELECT 
        r.record_id,
        r.student_id,
        r.subject,
        r.topic,
        r.quiz_score,
        r.revisions_count,
        r.days_since_last_revision,
        r.study_time_mins,
        r.mistakes_count,
        r.created_at,
        p.forgetting_risk_pct,
        p.risk_level,
        p.requires_immediate_revision,
        rec.recommendation_text,
        rec.action_plan,
        rec.target_questions,
        rec.urgency_days
    FROM learning_records r
    LEFT JOIN predictions p ON r.record_id = p.record_id
    LEFT JOIN recommendations rec ON r.record_id = rec.record_id
    WHERE r.student_id = ?
    ORDER BY r.record_id DESC
    """
    cursor.execute(query, (student_id,))
    rows = cursor.fetchall()
    conn.close()
    return [dict(row) for row in rows]

def get_dashboard_metrics(student_id, db_path=None):
    """Computes summary metrics for the student dashboard."""
    records = get_student_records(student_id, db_path)
    if not records:
        return {
            "total_topics": 0,
            "overall_learning_score": 0.0,
            "avg_forgetting_risk": 0.0,
            "avg_quiz_score": 0.0,
            "high_risk_count": 0,
            "medium_risk_count": 0,
            "low_risk_count": 0,
            "urgent_revision_today_count": 0,
            "records": []
        }

    total_topics = len(records)
    avg_quiz = sum(r["quiz_score"] for r in records) / total_topics
    avg_risk = sum(r["forgetting_risk_pct"] for r in records) / total_topics

    high_risk = sum(1 for r in records if r["risk_level"] == "HIGH")
    med_risk = sum(1 for r in records if r["risk_level"] == "MEDIUM")
    low_risk = sum(1 for r in records if r["risk_level"] == "LOW")
    urgent_today = sum(1 for r in records if r["requires_immediate_revision"] == 1 or r["urgency_days"] == 0)

    # Learning score: 0.6 * avg_quiz + 0.4 * (100 - avg_risk)
    overall_score = round(max(0, min(100, 0.6 * avg_quiz + 0.4 * (100 - avg_risk))), 1)

    return {
        "total_topics": total_topics,
        "overall_learning_score": overall_score,
        "avg_forgetting_risk": round(avg_risk, 1),
        "avg_quiz_score": round(avg_quiz, 1),
        "high_risk_count": high_risk,
        "medium_risk_count": med_risk,
        "low_risk_count": low_risk,
        "urgent_revision_today_count": urgent_today,
        "records": records
    }

def delete_record(record_id, db_path=None):
    """Deletes a learning record and cascades."""
    conn = get_connection(db_path)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM recommendations WHERE record_id = ?", (record_id,))
    cursor.execute("DELETE FROM predictions WHERE record_id = ?", (record_id,))
    cursor.execute("DELETE FROM learning_records WHERE record_id = ?", (record_id,))
    conn.commit()
    conn.close()

def reset_student_data(student_id, db_path=None):
    """Deletes all learning records for a student."""
    conn = get_connection(db_path)
    cursor = conn.cursor()
    cursor.execute("""
        DELETE FROM recommendations 
        WHERE record_id IN (SELECT record_id FROM learning_records WHERE student_id = ?)
    """, (student_id,))
    cursor.execute("""
        DELETE FROM predictions 
        WHERE record_id IN (SELECT record_id FROM learning_records WHERE student_id = ?)
    """, (student_id,))
    cursor.execute("DELETE FROM learning_records WHERE student_id = ?", (student_id,))
    conn.commit()
    conn.close()

def seed_sample_student_data(student_id="9924037003", force=False, db_path=None):
    """
    Populates realistic initial data for student Renga Pandi if empty or forced.
    Uses our trained ML model & recommender to ensure full fidelity.
    """
    init_db(db_path)
    records = get_student_records(student_id, db_path)
    if records and not force:
        return len(records)
        
    if force:
        reset_student_data(student_id, db_path)
        
    add_or_get_student(
        student_id=student_id,
        name="Renga Pandi",
        email="9924037003@klu.ac.in",
        semester="3rd Year (5th Semester)",
        db_path=db_path
    )
    
    from .predict import predict_learning_risk
    
    sample_topics = [
        # 1. High-risk example explicitly requested in prompt
        {
            "subject": "Algorithms & Data Structures",
            "topic": "Recursion",
            "quiz_score": 54.0,
            "revisions_count": 1,
            "days_since_last_revision": 18,
            "study_time_mins": 45,
            "mistakes_count": 6,
        },
        # 2. Medium-risk example explicitly requested in prompt
        {
            "subject": "Database Management Systems",
            "topic": "SQL JOIN",
            "quiz_score": 72.0,
            "revisions_count": 1,
            "days_since_last_revision": 10,
            "study_time_mins": 50,
            "mistakes_count": 3,
        },
        # 3. Low-risk example explicitly requested in prompt
        {
            "subject": "Programming & Scripting",
            "topic": "Python Functions",
            "quiz_score": 94.0,
            "revisions_count": 4,
            "days_since_last_revision": 2,
            "study_time_mins": 75,
            "mistakes_count": 0,
        },
        # 4. DBMS Normalization (High-risk)
        {
            "subject": "Database Management Systems",
            "topic": "DBMS Normalization",
            "quiz_score": 58.0,
            "revisions_count": 1,
            "days_since_last_revision": 21,
            "study_time_mins": 50,
            "mistakes_count": 5,
        },
        # 5. Data Structures (Medium-risk)
        {
            "subject": "Algorithms & Data Structures",
            "topic": "Data Structures",
            "quiz_score": 76.0,
            "revisions_count": 2,
            "days_since_last_revision": 12,
            "study_time_mins": 90,
            "mistakes_count": 2,
        },
        # 6. Machine Learning (High-risk)
        {
            "subject": "Artificial Intelligence & ML",
            "topic": "Machine Learning",
            "quiz_score": 66.0,
            "revisions_count": 1,
            "days_since_last_revision": 15,
            "study_time_mins": 80,
            "mistakes_count": 4,
        },
        # 7. Dynamic Programming (High-risk)
        {
            "subject": "Algorithms & Data Structures",
            "topic": "Dynamic Programming",
            "quiz_score": 48.0,
            "revisions_count": 0,
            "days_since_last_revision": 24,
            "study_time_mins": 40,
            "mistakes_count": 7,
        },
        # 8. Computer Networks (Low-risk)
        {
            "subject": "Computer Networks",
            "topic": "TCP/IP Protocol",
            "quiz_score": 92.0,
            "revisions_count": 3,
            "days_since_last_revision": 3,
            "study_time_mins": 60,
            "mistakes_count": 1,
        }
    ]
    
    now = datetime.now()
    for idx, item in enumerate(sample_topics):
        pred_res = predict_learning_risk(
            quiz_score=item["quiz_score"],
            revisions_count=item["revisions_count"],
            days_since_last_revision=item["days_since_last_revision"],
            study_time_mins=item["study_time_mins"],
            mistakes_count=item["mistakes_count"],
            topic=item["topic"]
        )
        
        sim_created_at = (now - timedelta(days=item["days_since_last_revision"])).strftime("%Y-%m-%d %H:%M:%S")
        
        insert_complete_record(
            student_id=student_id,
            subject=item["subject"],
            topic=item["topic"],
            quiz_score=item["quiz_score"],
            revisions_count=item["revisions_count"],
            days_since_last_revision=item["days_since_last_revision"],
            study_time_mins=item["study_time_mins"],
            mistakes_count=item["mistakes_count"],
            forgetting_risk_pct=pred_res["forgetting_risk_pct"],
            risk_level=pred_res["risk_level"],
            requires_immediate_revision=1 if pred_res["requires_immediate_revision"] else 0,
            recommendation_text=pred_res["recommendation"]["recommendation_text"],
            action_plan=pred_res["recommendation"]["action_plan"],
            target_questions=pred_res["recommendation"]["target_questions"],
            urgency_days=pred_res["recommendation"]["urgency_days"],
            created_at=sim_created_at,
            db_path=db_path
        )
        
    return len(sample_topics)
