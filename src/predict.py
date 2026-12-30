"""
Inference & Prediction Module
Loads the serialized Random Forest model and provides instant forgetting risk assessments,
risk classifications, immediate revision flags, and memory decay simulations.
"""

import os
import joblib
import numpy as np
import pandas as pd
from .recommendations import generate_recommendation

BASE_DIR = os.path.dirname(os.path.dirname(__file__))
MODEL_PATH = os.path.join(BASE_DIR, "models", "forgetting_model.pkl")

# Cached model bundle
_MODEL_BUNDLE = None

def get_model():
    """Loads and caches the Random Forest model bundle."""
    global _MODEL_BUNDLE
    if _MODEL_BUNDLE is not None:
        return _MODEL_BUNDLE
        
    if not os.path.exists(MODEL_PATH):
        from .train_model import train_and_save_model
        print("[INFO] Model not found on disk. Initiating training...")
        bundle, _ = train_and_save_model()
        _MODEL_BUNDLE = bundle
        return _MODEL_BUNDLE
        
    try:
        _MODEL_BUNDLE = joblib.load(MODEL_PATH)
        return _MODEL_BUNDLE
    except Exception as e:
        print(f"[WARN] Failed to load model bundle ({e}). Re-training...")
        from .train_model import train_and_save_model
        bundle, _ = train_and_save_model()
        _MODEL_BUNDLE = bundle
        return _MODEL_BUNDLE

def classify_risk_level(risk_pct):
    """Categorizes forgetting risk percentage into HIGH, MEDIUM, or LOW."""
    if risk_pct >= 70.0:
        return "HIGH"
    elif risk_pct >= 40.0:
        return "MEDIUM"
    return "LOW"

def check_immediate_revision_needed(risk_pct, days_since, quiz_score, mistakes_count):
    """Determines whether a topic demands urgent review today."""
    if risk_pct >= 70.0:
        return True
    if days_since >= 14 and quiz_score < 70.0:
        return True
    if mistakes_count >= 5 and days_since >= 7:
        return True
    return False

def simulate_decay_curve(quiz_score, revisions_count, study_time_mins, mistakes_count, days_horizon=30):
    """
    Simulates retention and forgetting risk over a 30-day horizon from the last revision day.
    Useful for interactive Plotly visualization of Hermann Ebbinghaus's forgetting curve.
    """
    bundle = get_model()
    model = bundle["model"]
    
    days_array = list(range(0, days_horizon + 1))
    records = []
    for d in days_array:
        records.append([quiz_score, revisions_count, d, study_time_mins, mistakes_count])
        
    df_sim = pd.DataFrame(records, columns=bundle["feature_names"])
    predicted_risks = model.predict(df_sim)
    predicted_risks = np.clip(predicted_risks, 0.0, 100.0)
    
    retention_rates = [round(100.0 - r, 1) for r in predicted_risks]
    risks_rounded = [round(float(r), 1) for r in predicted_risks]
    
    return {
        "days": days_array,
        "retention_rate": retention_rates,
        "forgetting_risk": risks_rounded
    }

def predict_learning_risk(
    quiz_score: float,
    revisions_count: int,
    days_since_last_revision: int,
    study_time_mins: int,
    mistakes_count: int,
    topic: str = "Topic"
):
    """
    Main prediction endpoint.
    
    Takes learning session inputs and returns:
      - forgetting_risk_pct (e.g. 82.0)
      - risk_level ("HIGH", "MEDIUM", "LOW")
      - requires_immediate_revision (bool)
      - recommendation (dict with action plan)
      - decay_curve (30-day projection)
    """
    bundle = get_model()
    model = bundle["model"]
    feature_names = bundle["feature_names"]
    
    # Input row
    input_df = pd.DataFrame([[
        float(quiz_score),
        int(revisions_count),
        int(days_since_last_revision),
        int(study_time_mins),
        int(mistakes_count)
    ]], columns=feature_names)
    
    # Model inference
    raw_risk = model.predict(input_df)[0]
    risk_pct = round(float(np.clip(raw_risk, 0.0, 100.0)), 1)
    
    risk_level = classify_risk_level(risk_pct)
    immediate_needed = check_immediate_revision_needed(
        risk_pct, days_since_last_revision, quiz_score, mistakes_count
    )
    
    # Recommendation
    recommendation = generate_recommendation(
        topic=topic,
        risk_pct=risk_pct,
        risk_level=risk_level,
        quiz_score=quiz_score,
        days_since_last=days_since_last_revision,
        mistakes_count=mistakes_count,
        revisions_count=revisions_count
    )
    
    # Decay simulation for visualization
    decay_curve = simulate_decay_curve(
        quiz_score=quiz_score,
        revisions_count=revisions_count,
        study_time_mins=study_time_mins,
        mistakes_count=mistakes_count,
        days_horizon=30
    )
    
    return {
        "topic": topic,
        "forgetting_risk_pct": risk_pct,
        "risk_level": risk_level,
        "requires_immediate_revision": immediate_needed,
        "recommendation": recommendation,
        "decay_curve": decay_curve,
        "metrics": bundle.get("metrics", {}),
        "feature_importances": bundle.get("feature_importances", {})
    }

if __name__ == "__main__":
    # Test sample prediction
    res = predict_learning_risk(
        quiz_score=54.0,
        revisions_count=1,
        days_since_last_revision=18,
        study_time_mins=45,
        mistakes_count=6,
        topic="Recursion"
    )
    print("Test Sample Prediction Result:")
    print(f"Topic: {res['topic']}")
    print(f"Forgetting Risk: {res['forgetting_risk_pct']}%")
    print(f"Risk Level: {res['risk_level']}")
    print(f"Immediate Revision Needed: {res['requires_immediate_revision']}")
    print(f"Recommendation: {res['recommendation']['recommendation_text']}")
