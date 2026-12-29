def analyze_student_performance(marks_records):

    if not marks_records:
        return None

    total_scores = []
    attendance_scores = []

    for mark in marks_records:

        if mark.internal_marks is None:
            continue

        if mark.external_marks is None:
            continue

        total = mark.internal_marks + mark.external_marks

        total_scores.append(total)

        if mark.attendance_percentage is not None:
            attendance_scores.append(
                mark.attendance_percentage
            )

    if not total_scores:
        return None

    average_marks = sum(total_scores) / len(total_scores)

    average_attendance = (
        sum(attendance_scores) / len(attendance_scores)
        if attendance_scores else 0
    )

    if average_marks >= 75 and average_attendance >= 75:
        risk = "Low Risk"

    elif average_marks >= 50 and average_attendance >= 75:
        risk = "Medium Risk"

    else:
        risk = "High Risk"

    if average_marks >= 85:
        prediction = "Excellent"

    elif average_marks >= 70:
        prediction = "Good"

    elif average_marks >= 50:
        prediction = "Average"

    else:
        prediction = "Needs Improvement"

    # Academic strengths and weaknesses
    strong_subjects = []
    weak_subjects = []

    for mark in marks_records:

        if mark.internal_marks is None or mark.external_marks is None:
            continue

        total = mark.internal_marks + mark.external_marks

        if not mark.subject:
            continue

        subject_name = mark.subject.subject_name

        if total >= 75:
            strong_subjects.append(subject_name)

        elif total < 50:
            weak_subjects.append(subject_name)

    # Personalized recommendations
    recommendations = []

    if average_marks < 50:
        recommendations.append(
            "Focus on improving overall academic performance."
        )

    elif average_marks < 70:
        recommendations.append(
            "Practice regularly to improve subject knowledge."
        )

    if average_attendance < 75:
        recommendations.append(
            "Improve attendance to at least 75%."
        )

    if weak_subjects:
        recommendations.append(
            "Give additional attention to subjects needing improvement."
        )

    if not recommendations:
        recommendations.append(
            "Maintain your current academic performance."
        )

        return {
        "average_marks": round(average_marks, 2),
        "average_attendance": round(
            average_attendance, 2
        ),
        "risk_level": risk,
        "predicted_performance": prediction,
        "strong_subjects": strong_subjects,
        "weak_subjects": weak_subjects,
        "recommendations": recommendations
    }