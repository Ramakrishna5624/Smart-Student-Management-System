from flask_sqlalchemy import SQLAlchemy
from datetime import datetime

db = SQLAlchemy()


# Student Model
class Student(db.Model):

    id = db.Column(db.Integer, primary_key=True)

    name = db.Column(db.String(100), nullable=False)

    roll_number = db.Column(
        db.String(20), unique=True, nullable=False
    )

    father_name = db.Column(db.String(100))

    mother_name = db.Column(db.String(100))

    address = db.Column(db.String(200))

    contact = db.Column(db.String(15))

    class_name = db.Column(db.String(50))

    age = db.Column(db.Integer)
    email = db.Column(db.String(120), unique=True, nullable=True)
    marks = db.relationship(
    "StudentMark",
    backref="student",
    cascade="all, delete-orphan"
)

    def __repr__(self):
        return f"<Student {self.name}>"


# Semester Model
class Semester(db.Model):

    id = db.Column(db.Integer, primary_key=True)
    __table_args__ = (
    db.UniqueConstraint(
        "academic_year",
        "semester_name",
        name="unique_academic_year_semester"
    ),
)

    academic_year = db.Column(db.String(20), nullable=False)

    semester_name = db.Column(db.String(20), nullable=False)

    subjects = db.relationship(
        "Subject",
        backref="semester",
        cascade="all, delete-orphan"
    )


# Subject and Lab Model
class Subject(db.Model):

    id = db.Column(db.Integer, primary_key=True)
    __table_args__ = (
    db.UniqueConstraint(
        "semester_id",
        "subject_code",
        name="unique_semester_subject_code"
    ),
)

    subject_name = db.Column(db.String(100), nullable=False)

    subject_code = db.Column(db.String(30))

    subject_type = db.Column(db.String(20), nullable=False)

    semester_id = db.Column(
        db.Integer,
        db.ForeignKey("semester.id"),
        nullable=False
    )

    max_internal_marks = db.Column(db.Float, default=30)

    max_external_marks = db.Column(db.Float, default=70)

    marks = db.relationship(
        "StudentMark",
        backref="subject",
        cascade="all, delete-orphan"
    )


# Student Marks Model
class StudentMark(db.Model):

    id = db.Column(db.Integer, primary_key=True)
    __table_args__ = (
    db.UniqueConstraint(
        "student_id",
        "subject_id",
        name="unique_student_subject_marks"
    ),
)

    student_id = db.Column(
        db.Integer,
        db.ForeignKey("student.id"),
        nullable=False
    )

    subject_id = db.Column(
        db.Integer,
        db.ForeignKey("subject.id"),
        nullable=False
    )

    # New Mid-1 Marks
    mid1_exam_marks = db.Column(db.Float, nullable=True)

    mid1_assignment_marks = db.Column(db.Float, nullable=True)

    mid1_status = db.Column(
        db.String(20), default="not_entered"
    )

    # New Mid-2 Marks
    mid2_exam_marks = db.Column(db.Float, nullable=True)

    mid2_assignment_marks = db.Column(db.Float, nullable=True)

    mid2_status = db.Column(
        db.String(20), default="not_entered"
    )

    # Automatically calculated internal marks
    auto_internal_marks = db.Column(db.Float, nullable=True)

    # Teacher-assigned internal marks
    teacher_internal_marks = db.Column(db.Float, nullable=True)

    # Final internal marks
    internal_marks = db.Column(db.Float, default=0)

    # auto or teacher
    internal_marks_source = db.Column(
        db.String(20), default="auto"
    )

    override_reason = db.Column(db.String(300), nullable=True)

    # External and total marks
    external_marks = db.Column(db.Float, nullable=True, default=None)

    total_marks = db.Column(db.Float, nullable=True, default=None)

    attendance_percentage = db.Column(db.Float, default=0)

    # Old fields retained for compatibility
    mid1_marks = db.Column(db.Float, default=0)

    mid2_marks = db.Column(db.Float, default=0)

    assignment_marks = db.Column(db.Float, default=0)

    def __repr__(self):
        return f"<StudentMark {self.student_id}>"

class User(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    full_name = db.Column(
        db.String(100),
        nullable=False
    )

    username = db.Column(
        db.String(120),
        unique=True,
        nullable=False
    )

    email = db.Column(
        db.String(120),
        unique=True,
        nullable=False
    )

    password_hash = db.Column(
        db.String(256),
        nullable=False
    )

    role = db.Column(
        db.String(30),
        nullable=False,
        default="student"
    )

    # Connect student login to student academic record
    student_id = db.Column(
        db.Integer,
        db.ForeignKey("student.id"),
        unique=True,
        nullable=True
    )

    is_active = db.Column(
        db.Boolean,
        default=True
    )
    must_change_password = db.Column(
    db.Boolean,
    default=False,
    nullable=False
)

    created_at = db.Column(
        db.DateTime,
        default=datetime.utcnow
    )

class PasswordResetRequest(db.Model):

    id = db.Column(
        db.Integer,
        primary_key=True
    )

    user_id = db.Column(
        db.Integer,
        db.ForeignKey("user.id"),
        nullable=False
    )

    status = db.Column(
        db.String(20),
        default="pending",
        nullable=False
    )

    requested_at = db.Column(
        db.DateTime,
        default=datetime.utcnow
    )

    reviewed_at = db.Column(
        db.DateTime,
        nullable=True
    )

    reviewed_by = db.Column(
        db.Integer,
        db.ForeignKey("user.id"),
        nullable=True
    )

    def __repr__(self):
        return f"<User {self.username}>"
    
