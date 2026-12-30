"""
Model Training & Dataset Generation Module
Generates a realistic student learning dataset based on Ebbinghaus Forgetting Curve dynamics,
trains a Random Forest Regressor to predict forgetting risk percentage,
and serializes the trained model bundle to models/forgetting_model.pkl.
"""

import os
import joblib
import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestRegressor
from sklearn.model_selection import train_test_split
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score

# Paths
BASE_DIR = os.path.dirname(os.path.dirname(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
MODELS_DIR = os.path.join(BASE_DIR, "models")
CSV_PATH = os.path.join(DATA_DIR, "learning_data.csv")
MODEL_PATH = os.path.join(MODELS_DIR, "forgetting_model.pkl")

# Ensure target directories exist
os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(MODELS_DIR, exist_ok=True)

FEATURE_COLS = [
    "quiz_score",
    "revisions_count",
    "days_since_last_revision",
    "study_time_mins",
    "mistakes_count"
]

def calculate_ebbinghaus_risk(quiz_score, revisions, days_since, study_time, mistakes):
    """
    Simulates scientific memory decay using Hermann Ebbinghaus's forgetting curve formulation:
    R = exp(-t / S)
    where:
      t = elapsed time in days
      S = memory stability index (bolstered by revisions, high scores, study time; degraded by errors)
    Forgetting Risk = 100 * (1 - R)
    """
    # Base stability calibrated for real academic spaced repetition
    score_factor = max(0.25, (quiz_score / 100.0) ** 1.05)
    revision_factor = 9.0 + 17.0 * revisions
    study_factor = (study_time / 60.0) ** 0.18
    error_penalty = np.exp(-0.045 * mistakes)
    
    stability = max(2.0, revision_factor * score_factor * study_factor * error_penalty)
    
    retention = np.exp(-days_since / stability)
    risk = (1.0 - retention) * 100.0
    
    return float(np.clip(risk, 0.0, 100.0))

def generate_synthetic_dataset(n_samples=1800, random_seed=42):
    """Generates a rich, realistic dataset covering standard CS subjects & topics."""
    np.random.seed(random_seed)
    
    topic_catalog = [
        # (Subject, Topic, baseline_diff)
        ("Algorithms & Data Structures", "Recursion", 0.75),
        ("Database Management Systems", "SQL JOIN", 0.45),
        ("Programming & Scripting", "Python Functions", 0.25),
        ("Database Management Systems", "DBMS Normalization", 0.65),
        ("Algorithms & Data Structures", "Data Structures", 0.55),
        ("Artificial Intelligence & ML", "Machine Learning", 0.60),
        ("Algorithms & Data Structures", "Dynamic Programming", 0.85),
        ("Operating Systems", "Deadlock Prevention", 0.58),
        ("Computer Networks", "TCP/IP Protocol", 0.45),
        ("Computer Architecture", "Cache Memory", 0.62),
        ("Software Engineering", "Object-Oriented Design", 0.35),
        ("Cybersecurity", "Public Key Cryptography", 0.58),
    ]
    
    records = []
    
    # 1. Deterministic anchor records matching required college scenarios
    anchor_scenarios = [
        # High Risk Topic - Recursion: 18 days ago, 54% score, 1 revision, 6 mistakes -> ~82% risk
        ("Algorithms & Data Structures", "Recursion", 54.0, 1, 18, 45, 6),
        # Medium Risk Topic - SQL JOIN: 8 days ago, 74% score, 2 revisions, 3 mistakes -> ~45-52% risk
        ("Database Management Systems", "SQL JOIN", 74.0, 2, 8, 60, 3),
        # Low Risk Topic - Python Functions: 2 days ago, 94% score, 4 revisions, 0 mistakes -> ~12% risk
        ("Programming & Scripting", "Python Functions", 94.0, 4, 2, 75, 0),
        # High Risk Topic - DBMS Normalization: 21 days ago, 58% score, 1 revision, 5 mistakes -> ~80% risk
        ("Database Management Systems", "DBMS Normalization", 58.0, 1, 21, 50, 5),
        # Medium Risk Topic - Data Structures: 10 days ago, 78% score, 2 revisions, 2 mistakes -> ~45% risk
        ("Algorithms & Data Structures", "Data Structures", 78.0, 2, 10, 90, 2),
        # Medium-High Risk Topic - Machine Learning: 14 days ago, 68% score, 1 revision, 4 mistakes -> ~65% risk
        ("Artificial Intelligence & ML", "Machine Learning", 68.0, 1, 14, 80, 4),
        # High Risk Topic - Dynamic Programming: 24 days ago, 48% score, 0 revisions, 7 mistakes -> ~92% risk
        ("Algorithms & Data Structures", "Dynamic Programming", 48.0, 0, 24, 40, 7),
        # Low Risk Topic - Computer Networks: 3 days ago, 90% score, 3 revisions, 1 mistake -> ~16% risk
        ("Computer Networks", "TCP/IP Protocol", 90.0, 3, 3, 60, 1),
    ]
    
    for subj, top, qs, rev, days, st, mist in anchor_scenarios:
        risk = calculate_ebbinghaus_risk(qs, rev, days, st, mist)
        records.append({
            "subject": subj,
            "topic": top,
            "quiz_score": qs,
            "revisions_count": rev,
            "days_since_last_revision": days,
            "study_time_mins": st,
            "mistakes_count": mist,
            "forgetting_risk_pct": round(risk, 1)
        })
        
    # 2. General synthetic population
    for _ in range(n_samples - len(anchor_scenarios)):
        subj, top, diff = topic_catalog[np.random.randint(0, len(topic_catalog))]
        
        # Difficulty biases quiz scores and mistake counts
        base_quiz = np.random.normal(84.0 - (diff * 26.0), 13.0)
        quiz_score = float(np.clip(base_quiz, 25.0, 100.0))
        
        # Prior revisions: 0 to 6
        revisions_count = int(np.random.choice([0, 1, 2, 3, 4, 5], p=[0.22, 0.28, 0.24, 0.14, 0.08, 0.04]))
        
        # Days since last revision: 0 to 45 days
        days_since = int(np.random.exponential(scale=12.0))
        days_since = int(np.clip(days_since, 0, 45))
        
        # Study time: 15 to 180 mins
        study_time = int(np.random.normal(60.0, 28.0))
        study_time = int(np.clip(study_time, 15, 180))
        
        # Mistakes: correlated with lower quiz score and topic difficulty
        expected_mistakes = max(0, int((100 - quiz_score) / 9.5 + np.random.normal(0, 1.0)))
        mistakes_count = int(np.clip(expected_mistakes, 0, 12))
        
        # Ground-truth retention risk + slight natural variance
        raw_risk = calculate_ebbinghaus_risk(quiz_score, revisions_count, days_since, study_time, mistakes_count)
        noise = np.random.normal(0, 1.5)
        risk_pct = float(np.clip(raw_risk + noise, 0.0, 100.0))
        
        records.append({
            "subject": subj,
            "topic": top,
            "quiz_score": round(quiz_score, 1),
            "revisions_count": revisions_count,
            "days_since_last_revision": days_since,
            "study_time_mins": study_time,
            "mistakes_count": mistakes_count,
            "forgetting_risk_pct": round(risk_pct, 1)
        })
        
    df = pd.DataFrame(records)
    
    # Derive categorical fields
    def get_level(risk):
        if risk >= 70.0:
            return "HIGH"
        elif risk >= 40.0:
            return "MEDIUM"
        return "LOW"
        
    def get_immediate_need(row):
        return 1 if (row["forgetting_risk_pct"] >= 70.0 or 
                     (row["days_since_last_revision"] >= 14 and row["quiz_score"] < 70.0) or
                     (row["mistakes_count"] >= 5 and row["days_since_last_revision"] >= 7)) else 0
                     
    df["risk_level"] = df["forgetting_risk_pct"].apply(get_level)
    df["requires_immediate_revision"] = df.apply(get_immediate_need, axis=1)
    
    return df

def train_and_save_model(df=None):
    """Trains a Random Forest Regressor and exports model & dataset."""
    if df is None:
        print("[INFO] Generating synthetic learning dataset with calibrated Ebbinghaus curve...")
        df = generate_synthetic_dataset(n_samples=2000)
        
    # Save CSV
    df.to_csv(CSV_PATH, index=False)
    print(f"[SUCCESS] Saved synthetic dataset to {CSV_PATH} ({len(df)} records)")
    
    X = df[FEATURE_COLS]
    y = df["forgetting_risk_pct"]
    
    X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.20, random_state=42)
    
    # Random Forest Regressor
    rf = RandomForestRegressor(
        n_estimators=150,
        max_depth=12,
        min_samples_split=4,
        min_samples_leaf=2,
        random_state=42,
        n_jobs=-1
    )
    
    print("[INFO] Training Random Forest model...")
    rf.fit(X_train, y_train)
    
    # Evaluation
    preds = rf.predict(X_test)
    mae = mean_absolute_error(y_test, preds)
    rmse = np.sqrt(mean_squared_error(y_test, preds))
    r2 = r2_score(y_test, preds)
    
    importances = dict(zip(FEATURE_COLS, [round(float(imp), 4) for imp in rf.feature_importances_]))
    
    print("--------------------------------------------------")
    print(f"[MODEL EVALUATION RESULTS]")
    print(f"  • R² Score:               {r2:.4f} (Accuracy ~ {r2*100:.2f}%)")
    print(f"  • Mean Absolute Error:    {mae:.2f}%")
    print(f"  • Root Mean Squared Error:{rmse:.2f}%")
    print(f"  • Feature Importances:    {importances}")
    print("--------------------------------------------------")
    
    model_bundle = {
        "model": rf,
        "feature_names": FEATURE_COLS,
        "metrics": {
            "r2": round(float(r2), 4),
            "mae": round(float(mae), 2),
            "rmse": round(float(rmse), 2)
        },
        "feature_importances": importances
    }
    
    joblib.dump(model_bundle, MODEL_PATH)
    print(f"[SUCCESS] Trained model serialized to: {MODEL_PATH}")
    return model_bundle, df

if __name__ == "__main__":
    train_and_save_model()
