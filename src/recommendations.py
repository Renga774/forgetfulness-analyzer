"""
Personalized Recommendation Engine
Generates tailored revision advice, action plans, and targeted exercise recommendations
based on predicted forgetting risk, topic metrics, and learning patterns.
"""

def generate_recommendation(topic, risk_pct, risk_level, quiz_score, days_since_last, mistakes_count, revisions_count):
    """
    Produces a detailed, actionable recommendation based on student performance.
    
    Returns:
        dict: {
            "recommendation_text": str,
            "action_plan": str,
            "target_questions": int,
            "urgency_days": int,
            "urgency_label": str
        }
    """
    topic_str = topic.strip() if topic else "this topic"
    
    if risk_level == "HIGH" or risk_pct >= 70.0:
        urgency_days = 0
        urgency_label = "Immediate Action Needed (Today)"
        
        # In college CS projects, default targeted questions is 10
        target_questions = 10
        if mistakes_count >= 8:
            target_questions = 12
        elif mistakes_count <= 2 and quiz_score >= 65:
            target_questions = 8
            
        recommendation_text = f"Revise {topic_str} today and practice {target_questions} questions."
        
        reasons = []
        if days_since_last >= 7:
            reasons.append(f"{days_since_last} days since last revision")
        if quiz_score < 70:
            reasons.append(f"quiz score was {quiz_score:.0f}%")
        if mistakes_count > 0:
            reasons.append(f"{mistakes_count} mistakes recorded")
        if revisions_count <= 1:
            reasons.append(f"{revisions_count} prior revision{'s' if revisions_count != 1 else ''}")
            
        reason_str = "; ".join(reasons) if reasons else "high decay indicator"
        
        action_plan = (
            f"1. Spaced Repetition Critical: Retention has dropped ({risk_pct:.0f}% risk) due to {reason_str}.\n"
            f"2. Focused Review: Re-read core principles, edge cases, and definitions for {topic_str} (approx. 25 mins).\n"
            f"3. Active Recall: Solve {target_questions} targeted practice problems on your weak areas without looking at answers.\n"
            f"4. Error Log Analysis: Specifically review the concepts behind your {mistakes_count} logged mistakes."
        )

    elif risk_level == "MEDIUM" or risk_pct >= 40.0:
        urgency_days = 2
        urgency_label = "Revise Within 2 Days"
        target_questions = 5
        recommendation_text = f"Revise {topic_str} within 2 days."
        
        action_plan = (
            f"1. Memory Reinforcement: Moderate decay observed ({risk_pct:.0f}% risk). Scheduling a prompt review prevents transition to high risk.\n"
            f"2. Quick Concept Review: Spend 15 minutes reviewing summary notes or slides for {topic_str}.\n"
            f"3. Practice Workout: Solve {target_questions} moderate-difficulty problems to solidify understanding.\n"
            f"4. Next Evaluation: Schedule a brief self-assessment in 48 hours."
        )

    else:
        urgency_days = 7
        urgency_label = "Optimal Retention Schedule"
        target_questions = 3
        recommendation_text = "Continue normal revision schedule."
        
        action_plan = (
            f"1. Strong Retention: Solid conceptual grasp ({risk_pct:.0f}% forgetting risk). Memory stability is robust.\n"
            f"2. Maintenance Repetition: Conduct a light 10-minute recap in 5 to 7 days.\n"
            f"3. Challenge Problems: Optionally solve {target_questions} advanced problems to deepen mastery.\n"
            f"4. Focus Shift: Allocate your active study bandwidth to current high-risk topics."
        )

    return {
        "recommendation_text": recommendation_text,
        "action_plan": action_plan,
        "target_questions": target_questions,
        "urgency_days": urgency_days,
        "urgency_label": urgency_label
    }
