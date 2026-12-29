from app import app
from models import db, StudentMark, Semester, Subject


with app.app_context():

    print("\n===== DATABASE DUPLICATE CHECK =====")

    # 1. Duplicate student-subject marks
    marks = (
        db.session.query(
            StudentMark.student_id,
            StudentMark.subject_id,
            db.func.count(StudentMark.id)
        )
        .group_by(
            StudentMark.student_id,
            StudentMark.subject_id
        )
        .having(db.func.count(StudentMark.id) > 1)
        .all()
    )

    print("\nDuplicate student-subject marks:", len(marks))
    for record in marks:
        print(record)

    # 2. Duplicate semesters
    semesters = (
        db.session.query(
            Semester.academic_year,
            Semester.semester_name,
            db.func.count(Semester.id)
        )
        .group_by(
            Semester.academic_year,
            Semester.semester_name
        )
        .having(db.func.count(Semester.id) > 1)
        .all()
    )

    print("\nDuplicate semesters:", len(semesters))
    for record in semesters:
        print(record)

    # 3. Duplicate subject codes within semesters
    subjects = (
        db.session.query(
            Subject.semester_id,
            Subject.subject_code,
            db.func.count(Subject.id)
        )
        .filter(
            Subject.subject_code.isnot(None),
            Subject.subject_code != ""
        )
        .group_by(
            Subject.semester_id,
            Subject.subject_code
        )
        .having(db.func.count(Subject.id) > 1)
        .all()
    )

    print("\nDuplicate subject codes:", len(subjects))
    for record in subjects:
        print(record)

    print("\n===== CHECK COMPLETED =====")