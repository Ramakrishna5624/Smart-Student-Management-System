from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    flash,
    send_file,
    session
)

from reportlab.lib.enums import TA_CENTER

from werkzeug.security import (
    generate_password_hash,
    check_password_hash
)

from config import Config

from models import (
    db,
    Student,
    Semester,
    Subject,
    StudentMark,
    User,
    PasswordResetRequest
)

from io import BytesIO

from openpyxl import Workbook, load_workbook

from ai_prediction import analyze_student_performance

from sqlalchemy import and_, true

from functools import wraps

# ReportLab PDF Generation
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors

from reportlab.lib.styles import (
    getSampleStyleSheet,
    ParagraphStyle
)

from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle
)
app = Flask(__name__)
app.config.from_object(Config)
app.config["SECRET_KEY"] ="8d8540533450e19799023d1279e3dfbd6efe00321248962b3e0fa9cb5d4e361b"

# Login Protection Decorator
def login_required(view):

    @wraps(view)
    def wrapped_view(*args, **kwargs):

        if "user_id" not in session:
            flash("Please login to access this page.", "warning")
            return redirect(url_for("login"))

        user = db.session.get(User, session["user_id"])

        if not user or not user.is_active:
            session.clear()
            flash("Your session is invalid. Please login again.", "danger")
            return redirect(url_for("login"))

        return view(*args, **kwargs)

    return wrapped_view

# Role-Based Access Control Decorator
# Role-Based Access Control Decorator
def role_required(*allowed_roles):

    normalized_roles = {
        role.strip().lower() for role in allowed_roles
    }

    def decorator(view):

        @wraps(view)
        @login_required
        def wrapped_view(*args, **kwargs):

            user = db.session.get(User, session["user_id"])

            if (user.role or "").strip().lower() not in normalized_roles:

                flash(
                    "You do not have permission to access this page.",
                    "danger"
                )

                return redirect(url_for("dashboard"))

            return view(*args, **kwargs)

        return wrapped_view

    return decorator
db.init_app(app)

with app.app_context():
    db.create_all()


@app.route("/")
@login_required
def home():
    return redirect(url_for("dashboard"))


@app.route("/add_student", methods=["GET", "POST"])
@login_required
def add_student():

    if request.method == "POST":

        name = request.form.get("name", "").strip()

        roll_number = request.form.get(
            "roll_number", ""
        ).strip().upper()

        class_name = request.form.get(
            "class_name", ""
        ).strip()

        father_name = request.form.get(
            "father_name", ""
        ).strip()

        mother_name = request.form.get(
            "mother_name", ""
        ).strip()

        address = request.form.get(
            "address", ""
        ).strip()

        contact = request.form.get(
            "contact", ""
        ).strip()

        age_input = request.form.get(
            "age", ""
        ).strip()

        email = request.form.get(
            "email", ""
        ).strip().lower()

        # Required field validation
        if not name or not roll_number or not class_name:

            flash(
                "Name, Roll Number and Class are required.",
                "danger"
            )

            return redirect(url_for("add_student"))

        # Email validation
        if email:

            if (
                "@" not in email
                or "." not in email.split("@")[-1]
                or " " in email
            ):

                flash(
                    "Please enter a valid email address.",
                    "danger"
                )

                return redirect(url_for("add_student"))

            existing_email = Student.query.filter(
                db.func.lower(Student.email) == email
            ).first()

            if existing_email:

                flash(
                    "This email address is already registered.",
                    "danger"
                )

                return redirect(url_for("add_student"))

        # Age validation
        age = None

        if age_input:

            if not age_input.isdigit():

                flash(
                    "Age must contain numbers only.",
                    "danger"
                )

                return redirect(url_for("add_student"))

            age = int(age_input)

            if not 1 <= age <= 100:

                flash(
                    "Age must be between 1 and 100.",
                    "danger"
                )

                return redirect(url_for("add_student"))

        # Duplicate roll number check
        existing_student = Student.query.filter(
            db.func.upper(Student.roll_number) == roll_number
        ).first()

        if existing_student:

            flash(
                "This roll number already exists.",
                "danger"
            )

            return redirect(url_for("add_student"))

        # Create student
        student = Student(
            name=name,
            roll_number=roll_number,
            father_name=father_name or None,
            mother_name=mother_name or None,
            address=address or None,
            contact=contact or None,
            class_name=class_name,
            age=age,
            email=email or None
        )

        try:

            db.session.add(student)
            db.session.commit()

            flash(
                "Student registered successfully!",
                "success"
            )

            return redirect(url_for("students"))

        except Exception:

            db.session.rollback()

            app.logger.exception(
                "Error during individual student registration."
            )

            flash(
                "Unable to register student. Please try again.",
                "danger"
            )

            return redirect(url_for("add_student"))

    return render_template("add_student.html")

@app.route("/download_student_template")
@login_required
def download_student_template():

    workbook = Workbook()
    sheet = workbook.active

    sheet.title = "Student Registration"

    headers = [
        "Roll Number",
        "Student Name",
        "Father Name",
        "Mother Name",
        "Address",
        "Contact",
        "Class",
        "Age"
    ]

    sheet.append(headers)

    # Add example rows
    sheet.append([
        "24A91A0501",
        "Example Student 1",
        "Father Name",
        "Mother Name",
        "Tirupati",
        "9876543210",
        "AIML",
        20
    ])

    sheet.append([
        "24A91A0502",
        "Example Student 2",
        "Father Name",
        "Mother Name",
        "Puttur",
        "9876543211",
        "AIML",
        20
    ])

    for column in sheet.columns:

        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        sheet.column_dimensions[
            column[0].column_letter
        ].width = max_length + 4

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    output = BytesIO()

    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="student_registration_template.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@app.route("/upload_students")
@login_required
def upload_students():

    return render_template("upload_students.html")

@app.route("/students")
@login_required
def students():

    search = request.args.get("search", "").strip()

    try:

        query = Student.query

        # Search by student name or roll number
        if search:

            query = query.filter(
                db.or_(
                    Student.name.ilike(f"%{search}%"),
                    Student.roll_number.ilike(f"%{search}%")
                )
            )

        # Display latest registered students first
        all_students = query.order_by(
            Student.id.desc()
        ).all()

        return render_template(
            "students.html",
            students=all_students,
            search=search
        )

    except Exception:

        app.logger.exception("Error while loading student records.")

        flash("Unable to load student records.", "danger")

        return redirect(url_for("dashboard"))

@app.route("/edit_student/<int:student_id>", methods=["GET", "POST"])
@login_required
def edit_student(student_id):

    student = db.session.get(Student, student_id)

    if student is None:
        flash("Student not found.", "danger")
        return redirect(url_for("students"))

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        father_name = request.form.get("father_name", "").strip()
        mother_name = request.form.get("mother_name", "").strip()
        address = request.form.get("address", "").strip()
        contact = request.form.get("contact", "").strip()
        class_name = request.form.get("class_name", "").strip()
        age_input = request.form.get("age", "").strip()
        email = request.form.get("email", "").strip().lower()

        # Required fields
        if not name or not class_name:
            flash("Name and Class are required.", "danger")
            return redirect(url_for("edit_student", student_id=student.id))

        # Email validation
        if email:

            if (
                "@" not in email
                or "." not in email.split("@")[-1]
                or " " in email
            ):
                flash("Please enter a valid email address.", "danger")
                return redirect(url_for("edit_student", student_id=student.id))

            existing_email = Student.query.filter(
                db.func.lower(Student.email) == email,
                Student.id != student.id
            ).first()

            if existing_email:
                flash("This email address is already registered.", "danger")
                return redirect(url_for("edit_student", student_id=student.id))

        # Age validation
        age = None

        if age_input:

            if not age_input.isdigit():
                flash("Age must contain numbers only.", "danger")
                return redirect(url_for("edit_student", student_id=student.id))

            age = int(age_input)

            if not 1 <= age <= 100:
                flash("Age must be between 1 and 100.", "danger")
                return redirect(url_for("edit_student", student_id=student.id))

        # Update student details
        student.name = name
        student.father_name = father_name or None
        student.mother_name = mother_name or None
        student.address = address or None
        student.contact = contact or None
        student.class_name = class_name
        student.age = age
        student.email = email or None

        try:
            db.session.commit()

            flash("Student details updated successfully!", "success")
            return redirect(url_for("students"))

        except Exception:
            db.session.rollback()

            app.logger.exception("Error while updating student details.")

            flash("Unable to update student details.", "danger")
            return redirect(url_for("edit_student", student_id=student.id))

    return render_template("edit_student.html", student=student)


@app.route("/delete_student/<int:student_id>", methods=["POST"])
@login_required
def delete_student(student_id):

    student = db.session.get(Student, student_id)

    if student is None:
        flash("Student not found.", "danger")
        return redirect(url_for("students"))

    # Check whether the student has marks
    existing_marks = StudentMark.query.filter_by(
        student_id=student_id
    ).first()

    if existing_marks:
        flash(
            "Cannot delete this student because academic marks are linked to this record.",
            "warning"
        )
        return redirect(url_for("students"))

    try:
        db.session.delete(student)
        db.session.commit()

        flash("Student deleted successfully!", "success")

    except Exception:
        db.session.rollback()

        app.logger.exception("Error while deleting student.")

        flash("Unable to delete student. Please try again.", "danger")

    return redirect(url_for("students"))

@app.route("/admin_dashboard")
@login_required
@role_required("admin")
def admin_dashboard():

    total_students = Student.query.count()

    total_teachers = User.query.filter(
    User.role.in_(["class_teacher", "subject_teacher"])
).count()

    total_users = User.query.count()
    total_admins = User.query.filter_by(role="admin").count()

    total_hods = User.query.filter_by(role="hod").count()

    total_students_users = User.query.filter_by(role="student").count()

    total_teachers = User.query.filter(
    User.role.in_(["class_teacher", "subject_teacher"])
).count()

    total_semesters = Semester.query.count()

    total_subjects = Subject.query.count()

    total_classes = db.session.query(
        Student.class_name
    ).filter(
        Student.class_name.isnot(None),
        Student.class_name != ""
    ).distinct().count()

    average_age = db.session.query(
        db.func.avg(Student.age)
    ).scalar()

    average_age = round(average_age, 1) if average_age else 0

    recent_students = Student.query.order_by(
        Student.id.desc()
    ).limit(5).all()

    return render_template(
    "admin_dashboard.html",
    total_students=total_students,
    total_teachers=total_teachers,
    total_users=total_users,
    total_admins=total_admins,
    total_hods=total_hods,
    total_students_users=total_students_users,
    total_semesters=total_semesters,
    total_subjects=total_subjects,
    total_classes=total_classes,
    average_age=average_age,
    recent_students=recent_students
)

@app.route("/hod_dashboard")
@login_required
@role_required("hod")
def hod_dashboard():

    total_students = Student.query.count()

    total_teachers = User.query.filter(
        User.role.in_(["class_teacher", "subject_teacher"])
    ).count()

    total_classes = db.session.query(
        Student.class_name
    ).filter(
        Student.class_name.isnot(None),
        Student.class_name != ""
    ).distinct().count()

    total_semesters = Semester.query.count()

    total_subjects = Subject.query.count()

    return render_template(
        "hod_dashboard.html",
        total_students=total_students,
        total_teachers=total_teachers,
        total_classes=total_classes,
        total_semesters=total_semesters,
        total_subjects=total_subjects
    )

@app.route("/teacher_dashboard")
@login_required
@role_required("class_teacher", "subject_teacher")
def teacher_dashboard():

    total_students = Student.query.count()

    total_classes = db.session.query(
        Student.class_name
    ).filter(
        Student.class_name.isnot(None),
        Student.class_name != ""
    ).distinct().count()

    total_subjects = Subject.query.count()

    return render_template(
        "teacher_dashboard.html",
        total_students=total_students,
        total_classes=total_classes,
        total_subjects=total_subjects
    )

@app.route("/student_dashboard")
@login_required
@role_required("student")
def student_dashboard():

    user_id = session.get("user_id")
    user = db.session.get(User, user_id)

    if not user or not user.student_id:
        flash(
            "Your student account is not linked to a student record.",
            "warning"
        )
        return redirect(url_for("logout"))

    student = db.session.get(Student, user.student_id)

    if not student:
        flash("Student record not found.", "danger")
        return redirect(url_for("logout"))

    marks_records = StudentMark.query.filter_by(
        student_id=student.id
    ).all()
    ai_analysis = analyze_student_performance(
    marks_records
)

    semester_data = {}

    total_attendance = 0
    attendance_count = 0

    for mark in marks_records:

        subject = mark.subject

        if not subject or not subject.semester:
            continue

        semester = subject.semester

        if semester.id not in semester_data:

            semester_data[semester.id] = {
                "semester_name": semester.semester_name,
                "academic_year": semester.academic_year,
                "subjects": [],
                "total_obtained": 0,
                "total_maximum": 0,
                "completed_subjects": 0
            }

        internal = mark.internal_marks
        external = mark.external_marks

        internal = float(internal) if internal is not None else None
        external = float(external) if external is not None else None

        total = (
            internal + external
            if internal is not None and external is not None
            else None
        )

        maximum = (
            float(subject.max_internal_marks or 30)
            + float(subject.max_external_marks or 70)
        )

        if total is not None:
            semester_data[semester.id]["total_obtained"] += total
            semester_data[semester.id]["total_maximum"] += maximum
            semester_data[semester.id]["completed_subjects"] += 1

        attendance = mark.attendance_percentage

        if attendance is not None:
            total_attendance += float(attendance)
            attendance_count += 1

        semester_data[semester.id]["subjects"].append({

            "subject_name": subject.subject_name,
            "subject_code": subject.subject_code,
            "subject_type": subject.subject_type,

            "mid1_exam": mark.mid1_exam_marks,
            "mid1_assignment": mark.mid1_assignment_marks,

            "mid2_exam": mark.mid2_exam_marks,
            "mid2_assignment": mark.mid2_assignment_marks,

            "internal": internal,
            "external": external,
            "total": total,

            "attendance": attendance

        })

    # Calculate semester percentages
    for semester in semester_data.values():

        if semester["total_maximum"] > 0:

            semester["percentage"] = round(
                semester["total_obtained"]
                / semester["total_maximum"] * 100,
                2
            )

        else:
            semester["percentage"] = None

    # Overall attendance
    average_attendance = (
        round(total_attendance / attendance_count, 2)
        if attendance_count > 0
        else 0
    )

    return render_template(
        "student_dashboard.html",
        student=student,
        total_marks=len(marks_records),
        semester_data=semester_data.values(),
        average_attendance=average_attendance
    )

@app.route("/student_report_card")
@login_required
@role_required("student")
def student_report_card():

    user_id = session.get("user_id")
    user = db.session.get(User, user_id)

    if not user or not user.student_id:
        flash("Student account is not linked.", "danger")
        return redirect(url_for("logout"))

    student = db.session.get(Student, user.student_id)

    if not student:
        flash("Student record not found.", "danger")
        return redirect(url_for("logout"))

    # ==========================================
    # FETCH STUDENT MARKS
    # ==========================================

    marks_records = StudentMark.query.filter_by(
        student_id=student.id
    ).all()

    buffer = BytesIO()

    # ==========================================
    # PDF DOCUMENT SETTINGS
    # ==========================================

    PAGE_WIDTH, PAGE_HEIGHT = A4

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=35,
        leftMargin=35,
        topMargin=65,
        bottomMargin=55,
        title="Student Academic Report Card",
        author="Smart Student Management System"
    )

    styles = getSampleStyleSheet()

    elements = []

    # ==========================================
    # CUSTOM COLOURS
    # ==========================================

    NAVY = colors.HexColor("#172554")
    BLUE = colors.HexColor("#3346A8")
    LIGHT_BLUE = colors.HexColor("#EEF2FF")
    LIGHT_GREY = colors.HexColor("#F5F7FB")
    DARK_GREY = colors.HexColor("#475569")
    GREEN = colors.HexColor("#15803D")
    RED = colors.HexColor("#DC2626")
    BORDER = colors.HexColor("#DCE3EE")
    WHITE = colors.white

    # ==========================================
    # CUSTOM STYLES
    # ==========================================

    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=19,
        leading=24,
        textColor=NAVY,
        alignment=TA_CENTER,
        spaceAfter=5
    )

    subtitle_style = ParagraphStyle(
        "ReportSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        leading=13,
        textColor=DARK_GREY,
        alignment=TA_CENTER
    )

    section_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=16,
        textColor=NAVY,
        spaceBefore=12,
        spaceAfter=9
    )

    normal_style = ParagraphStyle(
        "TableNormal",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor("#263449")
    )

    bold_style = ParagraphStyle(
        "TableBold",
        parent=normal_style,
        fontName="Helvetica-Bold"
    )

    header_style = ParagraphStyle(
        "TableHeader",
        parent=normal_style,
        fontName="Helvetica-Bold",
        fontSize=8,
        leading=10,
        textColor=WHITE,
        alignment=TA_CENTER
    )

    center_style = ParagraphStyle(
        "TableCenter",
        parent=normal_style,
        alignment=TA_CENTER
    )

    pending_style = ParagraphStyle(
        "PendingStyle",
        parent=center_style,
        fontName="Helvetica-Bold",
        textColor=RED
    )

    # ==========================================
    # PDF HEADER
    # ==========================================

    def draw_page_header(canvas, document):

        canvas.saveState()

        # Top branding bar
        canvas.setFillColor(NAVY)

        canvas.rect(
            0,
            PAGE_HEIGHT - 12,
            PAGE_WIDTH,
            12,
            fill=1,
            stroke=0
        )

        # Brand name
        canvas.setFont("Helvetica-Bold", 10)

        canvas.setFillColor(NAVY)

        canvas.drawString(
            35,
            PAGE_HEIGHT - 35,
            "SMART SMS"
        )

        canvas.setFont("Helvetica", 7)

        canvas.setFillColor(DARK_GREY)

        canvas.drawRightString(
            PAGE_WIDTH - 35,
            PAGE_HEIGHT - 35,
            "STUDENT MANAGEMENT SYSTEM"
        )

        # Footer separator
        canvas.setStrokeColor(BORDER)

        canvas.line(
            35,
            38,
            PAGE_WIDTH - 35,
            38
        )

        # Footer text
        canvas.setFont("Helvetica", 7)

        canvas.setFillColor(DARK_GREY)

        canvas.drawString(
            35,
            25,
            "Generated by Smart Student Management System"
        )

        canvas.drawRightString(
            PAGE_WIDTH - 35,
            25,
            f"Page {document.page}"
        )

        canvas.restoreState()

    # ==========================================
    # REPORT TITLE
    # ==========================================

    elements.append(Spacer(1, 8))

    elements.append(
        Paragraph(
            "STUDENT ACADEMIC REPORT CARD",
            title_style
        )
    )

    elements.append(
        Paragraph(
            "Academic Performance & Attendance Statement",
            subtitle_style
        )
    )

    elements.append(Spacer(1, 20))

    # ==========================================
    # STUDENT INFORMATION
    # ==========================================

    elements.append(
        Paragraph(
            "STUDENT INFORMATION",
            section_style
        )
    )

    student_details = [

        [
            Paragraph("<b>Student Name</b>", normal_style),
            Paragraph(student.name or "-", normal_style),

            Paragraph("<b>Roll Number</b>", normal_style),
            Paragraph(student.roll_number or "-", normal_style)
        ],

        [
            Paragraph("<b>Class</b>", normal_style),
            Paragraph(student.class_name or "Not Assigned", normal_style),

            Paragraph("<b>Email</b>", normal_style),
            Paragraph(student.email or "Not Provided", normal_style)
        ]

    ]

    details_table = Table(
        student_details,
        colWidths=[85, 175, 75, 155]
    )

    details_table.setStyle(TableStyle([

        ("BACKGROUND", (0, 0), (0, -1), LIGHT_BLUE),
        ("BACKGROUND", (2, 0), (2, -1), LIGHT_BLUE),

        ("BACKGROUND", (1, 0), (1, -1), WHITE),
        ("BACKGROUND", (3, 0), (3, -1), WHITE),

        ("GRID", (0, 0), (-1, -1), 0.5, BORDER),

        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),

        ("TOPPADDING", (0, 0), (-1, -1), 11),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 11)

    ]))

    elements.append(details_table)

    elements.append(Spacer(1, 15))

    # ==========================================
    # GROUP MARKS BY SEMESTER
    # ==========================================

    semester_groups = {}

    for mark in marks_records:

        subject = mark.subject

        if not subject or not subject.semester:
            continue

        semester = subject.semester

        semester_groups.setdefault(
            semester.id,
            {
                "name": semester.semester_name,
                "year": semester.academic_year,
                "marks": []
            }
        )

        semester_groups[semester.id]["marks"].append(mark)

    # ==========================================
    # SUMMARY VARIABLES
    # ==========================================

    total_attendance = 0
    attendance_count = 0

    completed_subjects = 0
    pending_subjects = 0

    completed_totals = []

    # ==========================================
    # SEMESTER-WISE MARKS TABLE
    # ==========================================

    for semester_id, semester in semester_groups.items():

        semester_title = Paragraph(
            f"{semester['name']} - {semester['year']}",
            section_style
        )

        elements.append(semester_title)

        table_data = [

            [
                Paragraph("SUBJECT", header_style),
                Paragraph("INTERNAL", header_style),
                Paragraph("EXTERNAL", header_style),
                Paragraph("TOTAL", header_style),
                Paragraph("ATTENDANCE", header_style)
            ]

        ]

        pending_rows = []

        for mark in semester["marks"]:

            subject = mark.subject

            internal = mark.internal_marks
            external = mark.external_marks
            total = mark.total_marks

            attendance = mark.attendance_percentage

            # Subject name
            subject_cell = Paragraph(
                subject.subject_name or "-",
                normal_style
            )

            # Internal marks
            internal_cell = (
                Paragraph(str(internal), center_style)
                if internal is not None
                else Paragraph("Pending", pending_style)
            )

            # External marks
            external_cell = (
                Paragraph(str(external), center_style)
                if external is not None
                else Paragraph("Pending", pending_style)
            )

            # Total marks
            total_cell = (
                Paragraph(str(total), center_style)
                if total is not None
                else Paragraph("Pending", pending_style)
            )

            # Attendance
            attendance_cell = (
                Paragraph(
                    f"{float(attendance):.1f}%",
                    center_style
                )
                if attendance is not None
                else Paragraph("-", center_style)
            )

            table_data.append([

                subject_cell,
                internal_cell,
                external_cell,
                total_cell,
                attendance_cell

            ])

            row_number = len(table_data) - 1

            if internal is None or external is None:
                pending_rows.append(row_number)
                pending_subjects += 1

            else:
                completed_subjects += 1

            if total is not None:
                completed_totals.append(float(total))

            if attendance is not None:

                total_attendance += float(attendance)

                attendance_count += 1

        # ==========================================
        # CREATE MARKS TABLE
        # ==========================================

        marks_table = Table(
            table_data,
            colWidths=[
                205,
                70,
                70,
                70,
                75
            ],
            repeatRows=1
        )

        table_style = [

            ("BACKGROUND", (0, 0), (-1, 0), NAVY),

            ("GRID", (0, 0), (-1, -1), 0.5, BORDER),

            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

            ("ALIGN", (1, 1), (-1, -1), "CENTER"),

            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),

            ("TOPPADDING", (0, 0), (-1, -1), 9),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 9),

            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                WHITE,
                LIGHT_GREY
            ])

        ]

        # Highlight pending marks
        for row_number in pending_rows:

            table_style.append(
                (
                    "BACKGROUND",
                    (1, row_number),
                    (3, row_number),
                    colors.HexColor("#FFF1F2")
                )
            )

        marks_table.setStyle(
            TableStyle(table_style)
        )

        elements.append(marks_table)

        elements.append(Spacer(1, 14))

    # ==========================================
    # ATTENDANCE CALCULATION
    # ==========================================

    average_attendance = (

        round(
            total_attendance / attendance_count,
            2
        )

        if attendance_count > 0

        else 0

    )

    # ==========================================
    # OVERALL PERFORMANCE SUMMARY
    # ==========================================

    elements.append(
        Paragraph(
            "OVERALL PERFORMANCE SUMMARY",
            section_style
        )
    )

    average_total = (

        round(
            sum(completed_totals) / len(completed_totals),
            2
        )

        if completed_totals

        else 0

    )

    summary_data = [

        [
            Paragraph(
                "<b>Completed Subjects</b>",
                center_style
            ),

            Paragraph(
                "<b>Pending Subjects</b>",
                center_style
            ),

            Paragraph(
                "<b>Average Total Marks</b>",
                center_style
            ),

            Paragraph(
                "<b>Average Attendance</b>",
                center_style
            )
        ],

        [
            Paragraph(
                str(completed_subjects),
                center_style
            ),

            Paragraph(
                str(pending_subjects),
                center_style
            ),

            Paragraph(
                f"{average_total:.2f}",
                center_style
            ),

            Paragraph(
                f"{average_attendance:.2f}%",
                center_style
            )
        ]

    ]

    summary_table = Table(
        summary_data,
        colWidths=[131.25, 131.25, 131.25, 131.25]
    )

    summary_table.setStyle(TableStyle([

        ("BACKGROUND", (0, 0), (-1, 0), LIGHT_BLUE),

        ("BACKGROUND", (0, 1), (-1, 1), WHITE),

        ("GRID", (0, 0), (-1, -1), 0.5, BORDER),

        ("TEXTCOLOR", (0, 0), (-1, 0), NAVY),

        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),

        ("FONTSIZE", (0, 1), (-1, 1), 13),

        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

        ("TOPPADDING", (0, 0), (-1, -1), 12),

        ("BOTTOMPADDING", (0, 0), (-1, -1), 12)

    ]))

    elements.append(summary_table)

    elements.append(Spacer(1, 15))

    # ==========================================
    # IMPORTANT NOTE
    # ==========================================

    note_style = ParagraphStyle(
        "NoteStyle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8,
        leading=12,
        textColor=DARK_GREY,
        backColor=LIGHT_BLUE,
        borderPadding=9
    )

    elements.append(
        Paragraph(
            "<b>Note:</b> Pending indicates that the corresponding marks "
            "have not yet been entered. This report reflects the records "
            "currently available in Smart SMS.",
            note_style
        )
    )

    # ==========================================
    # BUILD PDF
    # ==========================================

    pdf.build(
        elements,
        onFirstPage=draw_page_header,
        onLaterPages=draw_page_header
    )

    buffer.seek(0)

    # ==========================================
    # DOWNLOAD REPORT CARD
    # ==========================================

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"{student.roll_number}_Report_Card.pdf",
        mimetype="application/pdf"
    )

@app.route("/dashboard")
@login_required
def dashboard():

    user_id = session.get("user_id")

    user = db.session.get(User, user_id)

    if not user or not user.is_active:
        session.clear()
        flash("Please log in again.", "warning")
        return redirect(url_for("login"))

    role = user.role.lower()

    # ADMIN DASHBOARD
    if role == "admin":
        return redirect(url_for("admin_dashboard"))

    # HOD DASHBOARD
    elif role == "hod":
        return redirect(url_for("hod_dashboard"))

    # CLASS TEACHER AND SUBJECT TEACHER DASHBOARD
    elif role in ["class_teacher", "subject_teacher"]:
        return redirect(url_for("teacher_dashboard"))

    # STUDENT DASHBOARD
    elif role == "student":
        return redirect(url_for("student_dashboard"))

    else:
        session.clear()
        flash(
            "Invalid user role. Please contact administrator.",
            "danger"
        )
        return redirect(url_for("login"))

    
@app.route("/semesters")
@login_required
def semesters():

    all_semesters = Semester.query.order_by(
        Semester.id.desc()
    ).all()

    return render_template(
        "semesters.html",
        semesters=all_semesters
    )

@app.route("/add_semester", methods=["POST"])
@login_required
def add_semester():

    academic_year = request.form.get(
        "academic_year", ""
    ).strip()

    semester_name = request.form.get(
        "semester_name", ""
    ).strip()

    # Required field validation
    if not academic_year or not semester_name:
        flash("Please enter all semester details.", "danger")
        return redirect(url_for("semesters"))

    # Academic year format validation (e.g. 2026-2027)
    import re

    if not re.fullmatch(r"\d{4}-\d{4}", academic_year):
        flash(
            "Enter academic year in YYYY-YYYY format (e.g. 2026-2027).",
            "danger"
        )
        return redirect(url_for("semesters"))

    start_year, end_year = map(int, academic_year.split("-"))

    if end_year != start_year + 1:
        flash("Invalid academic year.", "danger")
        return redirect(url_for("semesters"))

    # Semester name validation
    valid_semesters = [
        "1-1", "1-2",
        "2-1", "2-2",
        "3-1", "3-2",
        "4-1", "4-2"
    ]

    if semester_name not in valid_semesters:
        flash("Please select a valid semester.", "danger")
        return redirect(url_for("semesters"))

    # Duplicate semester check
    existing_semester = Semester.query.filter_by(
        academic_year=academic_year,
        semester_name=semester_name
    ).first()

    if existing_semester:
        flash("This semester already exists.", "warning")
        return redirect(url_for("semesters"))

    try:

        new_semester = Semester(
            academic_year=academic_year,
            semester_name=semester_name
        )

        db.session.add(new_semester)
        db.session.commit()

        flash("Semester added successfully!", "success")

    except Exception:

        db.session.rollback()

        app.logger.exception("Error while adding semester.")

        flash("Unable to add semester. Please try again.", "danger")

    return redirect(url_for("semesters"))

@app.route("/subjects")
@login_required
def subjects():

    all_semesters = Semester.query.order_by(
        Semester.id.desc()
    ).all()

    selected_semester_id = request.args.get(
        "semester_id",
        type=int
    )

    # Select the latest semester by default
    if not selected_semester_id and all_semesters:
        selected_semester_id = all_semesters[0].id

    # Display only subjects belonging to the selected semester
    if selected_semester_id:
        all_subjects = Subject.query.filter_by(
            semester_id=selected_semester_id
        ).order_by(Subject.subject_name).all()
    else:
        all_subjects = []

    return render_template(
        "subjects.html",
        semesters=all_semesters,
        subjects=all_subjects,
        selected_semester_id=selected_semester_id
    )

@app.route("/add_subject", methods=["POST"])
@login_required
def add_subject():

    semester_id = request.form.get("semester_id")
    subject_name = request.form.get("subject_name", "").strip()
    subject_code = request.form.get("subject_code", "").strip()
    subject_type = request.form.get("subject_type")

    try:
        max_internal = float(request.form.get("max_internal_marks"))
        max_external = float(request.form.get("max_external_marks"))
    except (ValueError, TypeError):
        return "Please enter valid maximum marks."

    semester = db.session.get(Semester, semester_id)

    if not semester:
        return "Please select a valid semester."

    if not subject_name:
        return "Subject name is required."

    if subject_type not in ["Theory", "Lab"]:
        return "Invalid subject type."

    if max_internal < 0 or max_external < 0:
        return "Marks cannot be negative."

    new_subject = Subject(
        subject_name=subject_name,
        subject_code=subject_code,
        subject_type=subject_type,
        semester_id=semester.id,
        max_internal_marks=max_internal,
        max_external_marks=max_external
    )

    db.session.add(new_subject)
    db.session.commit()

    return redirect(url_for("subjects"))

@app.route("/edit_subject/<int:subject_id>", methods=["GET", "POST"])
@login_required
def edit_subject(subject_id):

    subject = db.session.get(Subject, subject_id)

    if subject is None:
        flash("Subject not found.", "danger")
        return redirect(url_for("subjects"))

    if request.method == "POST":

        semester_id = request.form.get("semester_id", "").strip()
        subject_name = request.form.get("subject_name", "").strip()
        subject_code = request.form.get("subject_code", "").strip().upper()
        subject_type = request.form.get("subject_type", "").strip()

        try:
            max_internal = float(request.form.get("max_internal_marks", ""))
            max_external = float(request.form.get("max_external_marks", ""))
        except (ValueError, TypeError):
            flash("Please enter valid maximum marks.", "danger")
            return redirect(url_for("edit_subject", subject_id=subject.id))

        semester = db.session.get(Semester, semester_id)

        if not semester or not subject_name:
            flash("Please enter all required subject details.", "danger")
            return redirect(url_for("edit_subject", subject_id=subject.id))

        if subject_type not in ["Theory", "Lab"]:
            flash("Invalid subject type.", "danger")
            return redirect(url_for("edit_subject", subject_id=subject.id))

        if max_internal < 0 or max_external < 0:
            flash("Marks cannot be negative.", "danger")
            return redirect(url_for("edit_subject", subject_id=subject.id))

        # Prevent duplicate subject codes within the same semester
        if subject_code:
            duplicate = Subject.query.filter(
                Subject.semester_id == semester.id,
                Subject.subject_code == subject_code,
                Subject.id != subject.id
            ).first()

            if duplicate:
                flash("This subject code already exists in this semester.", "danger")
                return redirect(url_for("edit_subject", subject_id=subject.id))

        try:
            subject.semester_id = semester.id
            subject.subject_name = subject_name
            subject.subject_code = subject_code or None
            subject.subject_type = subject_type
            subject.max_internal_marks = max_internal
            subject.max_external_marks = max_external

            db.session.commit()

            flash("Subject updated successfully!", "success")
            return redirect(url_for("subjects"))

        except Exception:
            db.session.rollback()
            app.logger.exception("Error updating subject.")
            flash("Unable to update subject.", "danger")
            return redirect(url_for("edit_subject", subject_id=subject.id))

    return render_template(
        "edit_subject.html",
        subject=subject,
        semesters=Semester.query.order_by(Semester.id.desc()).all()
    )

@app.route("/marks")
@login_required
def marks():

    all_students = Student.query.order_by(
        Student.roll_number
    ).all()

    all_subjects = Subject.query.order_by(
        Subject.id.desc()
    ).all()

    return render_template(
        "marks.html",
        students=all_students,
        subjects=all_subjects
    )

@app.route("/marks_report")
@login_required
def marks_report():

    search_roll = request.args.get("roll_number", "").strip()
    selected_semester = request.args.get("semester_id", "").strip()

    # Get all registered students
    student_query = Student.query

    if search_roll:
        student_query = student_query.filter(
            Student.roll_number.ilike(f"%{search_roll}%")
        )

    students = student_query.order_by(
        Student.roll_number
    ).all()

    # Get subjects and semesters
    subject_query = db.session.query(Subject, Semester).join(
        Semester,
        Subject.semester_id == Semester.id
    )

    if selected_semester:
        subject_query = subject_query.filter(
            Semester.id == selected_semester
        )

    subjects = subject_query.order_by(
        Semester.id,
        Subject.subject_name
    ).all()

    # Retrieve existing marks
    student_ids = [student.id for student in students]
    subject_ids = [subject.id for subject, semester in subjects]

    existing_marks = StudentMark.query.filter(
        StudentMark.student_id.in_(student_ids),
        StudentMark.subject_id.in_(subject_ids)
    ).all() if student_ids and subject_ids else []

    marks_lookup = {
        (mark.student_id, mark.subject_id): mark
        for mark in existing_marks
    }

    # Create records for every student and subject
    records = []

    for subject, semester in subjects:
        for student in students:

            mark = marks_lookup.get(
                (student.id, subject.id)
            )

            records.append((
                mark,
                student,
                subject,
                semester
            ))

    semesters = Semester.query.order_by(
        Semester.academic_year,
        Semester.id
    ).all()

    # Summary statistics
    students_count = len(students)

    internal_values = [
        mark.internal_marks
        for mark, student, subject, semester in records
        if mark is not None and mark.internal_marks is not None
    ]

    external_values = [
        mark.external_marks
        for mark, student, subject, semester in records
        if mark is not None and mark.external_marks is not None
    ]

    total_values = [
        mark.total_marks
        for mark, student, subject, semester in records
        if mark is not None and mark.total_marks is not None
    ]

    average_internal = (
        round(sum(internal_values) / len(internal_values), 2)
        if internal_values else 0
    )

    average_external = (
        round(sum(external_values) / len(external_values), 2)
        if external_values else 0
    )

    average_total = (
        round(sum(total_values) / len(total_values), 2)
        if total_values else 0
    )

    pending_external = sum(
        1 for mark, student, subject, semester in records
        if mark is None or mark.external_marks is None
    )

    # Marks upload status
    total_subjects = len(subjects)

    pending_student_ids = set()

    subject_summaries = []

    for subject, semester in subjects:

        uploaded_count = 0
        pending_count = 0

    subject_marks = []

    for student in students:

        mark = marks_lookup.get(
            (student.id, subject.id)
        )

        # Check whether both internal and external marks exist
        if (
            mark is not None
            and mark.internal_marks is not None
            and mark.external_marks is not None
        ):

            uploaded_count += 1
            subject_marks.append(mark)

        else:

            pending_count += 1
            pending_student_ids.add(student.id)

    internal = [
        mark.internal_marks
        for mark in subject_marks
    ]

    external = [
        mark.external_marks
        for mark in subject_marks
    ]

    totals = [
        mark.total_marks
        for mark in subject_marks
        if mark.total_marks is not None
    ]

    subject_summaries.append({

        "subject_name": subject.subject_name,

        "subject_type": subject.subject_type,

        "max_internal": subject.max_internal_marks,

        "max_external": subject.max_external_marks,

        "students_count": students_count,

        "uploaded_count": uploaded_count,

        "pending_count": pending_count,

        "completion_percentage": (
        round(
            (uploaded_count / students_count) * 100,
            2
        )
        if students_count > 0 else 0
    ),

        "average_internal": (
            round(sum(internal) / len(internal), 2)
            if internal else None
        ),

        "average_external": (
            round(sum(external) / len(external), 2)
            if external else None
        ),

        "average_total": (
            round(sum(totals) / len(totals), 2)
            if totals else None
        )
    })

    pending_subjects = sum(
    1 for item in subject_summaries
    if item["pending_count"] > 0
)

    pending_students = len(pending_student_ids)

    pending_entries = sum(
    item["pending_count"]
    for item in subject_summaries
)

    # Send data to HTML
    return render_template(
        "marks_report.html",
        records=records,
        semesters=semesters,
        search_roll=search_roll,
        selected_semester=selected_semester,
        students_count=students_count,
        average_internal=average_internal,
        average_external=average_external,
        average_total=average_total,
        pending_external=pending_external,
        subject_summaries=subject_summaries,
        total_subjects=total_subjects,
        pending_subjects=pending_subjects,
        pending_students=pending_students,
        pending_entries=pending_entries
    )

@app.route("/export_marks")
@login_required
def export_marks():

    search_roll = request.args.get(
        "roll_number", ""
    ).strip()

    selected_semester = request.args.get(
        "semester_id", ""
    ).strip()

    # Start with ALL registered students.
    # Generate a row for every student and subject.
    query = (
        db.session.query(
            Student,
            Subject,
            Semester,
            StudentMark
        )
        .select_from(Student)
        .join(Subject, true())
        .join(
            Semester,
            Subject.semester_id == Semester.id
        )
        .outerjoin(
            StudentMark,
            and_(
                StudentMark.student_id == Student.id,
                StudentMark.subject_id == Subject.id
            )
        )
    )

    if search_roll:
        query = query.filter(
            Student.roll_number.ilike(
                f"%{search_roll}%"
            )
        )

    if selected_semester:
        query = query.filter(
            Semester.id == selected_semester
        )

    records = query.order_by(
        Student.roll_number,
        Subject.subject_name
    ).all()

    workbook = Workbook()

    # THEORY WORKSHEET
    theory_sheet = workbook.active
    theory_sheet.title = "Theory Marks"

    theory_sheet.append([
        "Roll Number",
        "Student Name",
        "Semester",
        "Subject",
        "Mid-1 /30",
        "Mid-2 /30",
        "Internal /30",
        "External /70",
        "Total /100",
        "Attendance %"
    ])

    # LAB WORKSHEET
    lab_sheet = workbook.create_sheet("Lab Marks")

    lab_sheet.append([
        "Roll Number",
        "Student Name",
        "Semester",
        "Subject",
        "Internal /30",
        "External /70",
        "Total /100",
        "Attendance %"
    ])

    for student, subject, semester, mark in records:

        semester_name = (
            f"{semester.academic_year} - "
            f"{semester.semester_name}"
        )

        # Handle students without marks records.
        if mark is None:

            mid1 = "Pending"
            mid2 = "Pending"
            internal = "Pending"
            external = "Pending"
            total = "Pending"
            attendance = "Not Entered"

        else:

            mid1 = "Pending"
            mid2 = "Pending"

            if mark.mid1_status == "completed":

                mid1 = (
                    (mark.mid1_exam_marks or 0)
                    + (mark.mid1_assignment_marks or 0)
                )

            elif mark.mid1_status == "absent":
                mid1 = "Absent"

            if mark.mid2_status == "completed":

                mid2 = (
                    (mark.mid2_exam_marks or 0)
                    + (mark.mid2_assignment_marks or 0)
                )

            elif mark.mid2_status == "absent":
                mid2 = "Absent"

            internal = (
                mark.internal_marks
                if mark.internal_marks is not None
                else "Pending"
            )

            external = (
                mark.external_marks
                if mark.external_marks is not None
                else "Pending"
            )

            total = (
                mark.total_marks
                if mark.total_marks is not None
                else "Pending"
            )

            attendance = (
                mark.attendance_percentage
                if mark.attendance_percentage is not None
                else "Not Entered"
            )

        if subject.subject_type == "Theory":

            theory_sheet.append([
                student.roll_number,
                student.name,
                semester_name,
                subject.subject_name,
                mid1,
                mid2,
                internal,
                external,
                total,
                attendance
            ])

        else:

            lab_sheet.append([
                student.roll_number,
                student.name,
                semester_name,
                subject.subject_name,
                internal,
                external,
                total,
                attendance
            ])

    # Format both worksheets
    for sheet in [theory_sheet, lab_sheet]:

        for column in sheet.columns:

            max_length = max(
                len(str(cell.value or ""))
                for cell in column
            )

            sheet.column_dimensions[
                column[0].column_letter
            ].width = max_length + 4

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

    # Generate Excel file
    output = BytesIO()

    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="student_marks_report.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )

@app.route("/upload_marks")
@login_required
def upload_marks():

    semesters = Semester.query.order_by(
        Semester.academic_year,
        Semester.id
    ).all()

    subjects = Subject.query.order_by(
        Subject.subject_name
    ).all()

    return render_template(
        "upload_marks.html",
        semesters=semesters,
        subjects=subjects
    )

@app.route("/download_marks_template")
@login_required
def download_marks_template():

    semester_id = request.args.get("semester_id")
    subject_id = request.args.get("subject_id")

    if not semester_id or not subject_id:
        return "Please select a semester and subject."

    semester = Semester.query.filter_by(
        id=semester_id
    ).first()

    subject = Subject.query.filter_by(
        id=subject_id,
        semester_id=semester_id
    ).first()

    if not semester or not subject:
        return "Invalid subject or semester."

    # Get all registered students
    students = Student.query.order_by(
        Student.roll_number
    ).all()

    # Retrieve existing marks
    existing_marks = StudentMark.query.filter_by(
        subject_id=subject.id
    ).all()

    marks_lookup = {
        mark.student_id: mark
        for mark in existing_marks
    }

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Marks Entry"

    if subject.subject_type == "Theory":

        headers = [
            "Roll Number",
            "Student Name",
            "Mid1 Status",
            "Mid1 Exam Marks",
            "Mid1 Assignment Marks",
            "Mid2 Status",
            "Mid2 Exam Marks",
            "Mid2 Assignment Marks",
            "Teacher Internal Marks",
            "Override Reason",
            "External Marks",
            "Attendance Percentage"
        ]

    else:

        headers = [
            "Roll Number",
            "Student Name",
            "Internal Marks",
            "External Marks",
            "Attendance Percentage"
        ]

    sheet.append(headers)

    # Add all students and existing marks
    for student in students:

        mark = marks_lookup.get(student.id)

        if subject.subject_type == "Theory":

            if mark:

                row = [
                    student.roll_number,
                    student.name,
                    mark.mid1_status,
                    mark.mid1_exam_marks,
                    mark.mid1_assignment_marks,
                    mark.mid2_status,
                    mark.mid2_exam_marks,
                    mark.mid2_assignment_marks,
                    mark.teacher_internal_marks,
                    mark.override_reason,
                    mark.external_marks,
                    mark.attendance_percentage
                ]

            else:

                row = [
                    student.roll_number,
                    student.name,
                    None, None, None,
                    None, None, None,
                    None, None, None, None
                ]

        else:

            if mark:

                row = [
                    student.roll_number,
                    student.name,
                    mark.internal_marks,
                    mark.external_marks,
                    mark.attendance_percentage
                ]

            else:

                row = [
                    student.roll_number,
                    student.name,
                    None,
                    None,
                    None
                ]

        sheet.append(row)

    # Adjust column widths
    for column in sheet.columns:

        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        sheet.column_dimensions[
            column[0].column_letter
        ].width = max_length + 4

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    # Generate professional filename
    raw_filename = (
        f"SmartSMS_{semester.academic_year}_"
        f"{semester.semester_name}_"
        f"{subject.subject_name}_Marks"
    )

    # Remove unsafe filename characters
    filename = "".join(
        char if char.isalnum() or char in ("-", "_")
        else "_"
        for char in raw_filename
    )

    filename += ".xlsx"

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/upload_marks_excel", methods=["POST"])
@login_required
def upload_marks_excel():

    file = request.files.get("excel_file")

    semester_id = request.form.get("semester_id")
    subject_id = request.form.get("subject_id")

    if not file or file.filename == "":
        flash("Please select an Excel file.", "danger")
        return redirect(url_for("upload_marks"))

    if not file.filename.lower().endswith(".xlsx"):
        flash("Only .xlsx Excel files are supported.", "danger")
        return redirect(url_for("upload_marks"))

    try:
        semester_id = int(semester_id)
        subject_id = int(subject_id)

    except (ValueError, TypeError):
        flash("Please select a valid semester and subject.", "danger")
        return redirect(url_for("upload_marks"))

    subject = Subject.query.filter_by(
        id=subject_id,
        semester_id=semester_id
    ).first()

    if not subject:
        flash("Invalid subject or semester.", "danger")
        return redirect(url_for("upload_marks"))

    try:
        workbook = load_workbook(
            file,
            data_only=True,
            read_only=True
        )

        sheet = workbook.active

        headers = [
            str(cell.value).strip() if cell.value is not None else ""
            for cell in sheet[1]
        ]

        if "Roll Number" not in headers:
            workbook.close()
            flash("Invalid Excel template.", "danger")
            return redirect(url_for("upload_marks"))

        header_map = {
            header: index
            for index, header in enumerate(headers)
        }

        if subject.subject_type == "Theory":

            required_headers = [
                "Mid1 Status",
                "Mid1 Exam Marks",
                "Mid1 Assignment Marks",
                "Mid2 Status",
                "Mid2 Exam Marks",
                "Mid2 Assignment Marks",
                "Teacher Internal Marks",
                "Override Reason",
                "External Marks",
                "Attendance Percentage"
            ]

        else:

            required_headers = [
                "Internal Marks",
                "External Marks",
                "Attendance Percentage"
            ]

        if not all(
            header in header_map
            for header in required_headers
        ):
            workbook.close()
            flash("Excel columns do not match the selected subject.", "danger")
            return redirect(url_for("upload_marks"))

        def get_value(row, column):

            value = row[header_map[column]]

            if value is None:
                return None

            if isinstance(value, str):
                value = value.strip()

                if value == "":
                    return None

            return value

        def get_number(value, field_name):

            if value is None:
                return None

            try:
                return float(value)

            except (ValueError, TypeError):
                raise ValueError(
                    f"{field_name} must contain a valid number."
                )

        updated_count = 0
        skipped_count = 0
        errors = []
        processed_rolls = set()

        for row_number, row in enumerate(
            sheet.iter_rows(min_row=2, values_only=True),
            start=2
        ):

            roll_number = get_value(row, "Roll Number")

            if roll_number is None:
                continue

            roll_number = str(roll_number).strip()

            if roll_number in processed_rolls:
                errors.append(
                    f"Row {row_number}: Duplicate roll number {roll_number}."
                )
                continue

            processed_rolls.add(roll_number)

            student = Student.query.filter_by(
                roll_number=roll_number
            ).first()

            if not student:
                errors.append(
                    f"Row {row_number}: Student {roll_number} not found."
                )
                continue

            if subject.subject_type == "Theory":

                mark_columns = [
                    "Mid1 Status",
                    "Mid1 Exam Marks",
                    "Mid1 Assignment Marks",
                    "Mid2 Status",
                    "Mid2 Exam Marks",
                    "Mid2 Assignment Marks",
                    "Teacher Internal Marks",
                    "Override Reason",
                    "External Marks",
                    "Attendance Percentage"
                ]

            else:

                mark_columns = [
                    "Internal Marks",
                    "External Marks",
                    "Attendance Percentage"
                ]

            if all(
                get_value(row, column) is None
                for column in mark_columns
            ):
                skipped_count += 1
                continue

            existing = StudentMark.query.filter_by(
                student_id=student.id,
                subject_id=subject.id
            ).first()

            if existing:

                mark = existing

            else:

                mark = StudentMark(
                    student_id=student.id,
                    subject_id=subject.id
                )

                db.session.add(mark)

            try:

                # Attendance
                attendance_value = get_value(
                    row, "Attendance Percentage"
                )

                if attendance_value is not None:

                    attendance = get_number(
                        attendance_value,
                        "Attendance"
                    )

                    if not 0 <= attendance <= 100:
                        raise ValueError(
                            "Attendance must be between 0 and 100."
                        )

                    mark.attendance_percentage = attendance

                # External marks
                external_value = get_value(
                    row, "External Marks"
                )

                if external_value is not None:

                    external = get_number(
                        external_value,
                        "External marks"
                    )

                    if not 0 <= external <= subject.max_external_marks:
                        raise ValueError(
                            "External marks exceed the allowed maximum."
                        )

                    mark.external_marks = external

                # Theory subject
                if subject.subject_type == "Theory":

                    mid1_status_value = get_value(row, "Mid1 Status")
                    mid2_status_value = get_value(row, "Mid2 Status")

                    mid1_exam_value = get_value(row, "Mid1 Exam Marks")
                    mid1_assignment_value = get_value(
                        row, "Mid1 Assignment Marks"
                    )

                    mid2_exam_value = get_value(row, "Mid2 Exam Marks")
                    mid2_assignment_value = get_value(
                        row, "Mid2 Assignment Marks"
                    )

                    teacher_value = get_value(
                        row, "Teacher Internal Marks"
                    )

                    reason_value = get_value(row, "Override Reason")

                    mid_data_entered = any(
                        value is not None
                        for value in [
                            mid1_status_value,
                            mid2_status_value,
                            mid1_exam_value,
                            mid1_assignment_value,
                            mid2_exam_value,
                            mid2_assignment_value,
                            teacher_value,
                            reason_value
                        ]
                    )

                    if mid_data_entered:

                        mid1_status = (
                            str(mid1_status_value).strip().lower()
                            if mid1_status_value is not None
                            else "not_entered"
                        )

                        mid2_status = (
                            str(mid2_status_value).strip().lower()
                            if mid2_status_value is not None
                            else "not_entered"
                        )

                        valid_statuses = [
                            "completed",
                            "absent",
                            "not_entered"
                        ]

                        if mid1_status not in valid_statuses:
                            raise ValueError("Invalid Mid-1 status.")

                        if mid2_status not in valid_statuses:
                            raise ValueError("Invalid Mid-2 status.")

                        mid1_exam = get_number(
                            mid1_exam_value, "Mid-1 exam marks"
                        )

                        mid1_assignment = get_number(
                            mid1_assignment_value,
                            "Mid-1 assignment marks"
                        )

                        mid2_exam = get_number(
                            mid2_exam_value, "Mid-2 exam marks"
                        )

                        mid2_assignment = get_number(
                            mid2_assignment_value,
                            "Mid-2 assignment marks"
                        )

                        if mid1_status == "completed":

                            if mid1_exam is None or not 0 <= mid1_exam <= 25:
                                raise ValueError(
                                    "Mid-1 exam marks must be between 0 and 25."
                                )

                            if (
                                mid1_assignment is None
                                or not 0 <= mid1_assignment <= 5
                            ):
                                raise ValueError(
                                    "Mid-1 assignment marks must be between 0 and 5."
                                )

                        if mid2_status == "completed":

                            if mid2_exam is None or not 0 <= mid2_exam <= 25:
                                raise ValueError(
                                    "Mid-2 exam marks must be between 0 and 25."
                                )

                            if (
                                mid2_assignment is None
                                or not 0 <= mid2_assignment <= 5
                            ):
                                raise ValueError(
                                    "Mid-2 assignment marks must be between 0 and 5."
                                )

                        if mid1_status == "completed" and mid2_status == "completed":

                            mid1_total = mid1_exam + mid1_assignment
                            mid2_total = mid2_exam + mid2_assignment

                            auto_internal = (
                                mid1_total + mid2_total
                            ) / 2

                        else:

                            auto_internal = None

                        if auto_internal is None:

                            if teacher_value is None:
                                raise ValueError(
                                    "Teacher internal marks are required "
                                    "when either mid is not completed."
                                )

                            teacher_internal = get_number(
                                teacher_value,
                                "Teacher internal marks"
                            )

                            if not 0 <= teacher_internal <= subject.max_internal_marks:
                                raise ValueError(
                                    "Teacher internal marks exceed the maximum."
                                )

                            if reason_value is None or str(reason_value).strip() == "":
                                raise ValueError(
                                    "Please provide a reason for manual internal marks."
                                )

                            mark.teacher_internal_marks = teacher_internal
                            mark.internal_marks = teacher_internal
                            mark.internal_marks_source = "teacher"
                            mark.override_reason = str(reason_value).strip()

                        else:

                            if teacher_value is not None:
                                raise ValueError(
                                    "Teacher internal marks should be blank "
                                    "when both mid exams are completed."
                                )

                            mark.teacher_internal_marks = None
                            mark.internal_marks = auto_internal
                            mark.internal_marks_source = "auto"
                            mark.override_reason = None

                        mark.mid1_exam_marks = mid1_exam
                        mark.mid1_assignment_marks = mid1_assignment
                        mark.mid1_status = mid1_status

                        mark.mid2_exam_marks = mid2_exam
                        mark.mid2_assignment_marks = mid2_assignment
                        mark.mid2_status = mid2_status

                        mark.auto_internal_marks = auto_internal

                    elif not existing:

                        raise ValueError(
                            "Internal marks are required for a new theory record."
                        )

                # Lab subject
                else:

                    internal_value = get_value(row, "Internal Marks")

                    if internal_value is not None:

                        internal = get_number(
                            internal_value,
                            "Lab internal marks"
                        )

                        if not 0 <= internal <= subject.max_internal_marks:
                            raise ValueError(
                                "Lab internal marks exceed the allowed maximum."
                            )

                        mark.internal_marks = internal

                    elif not existing:

                        raise ValueError(
                            "Lab internal marks are required."
                        )

                # Calculate total
                if mark.internal_marks is not None:

                    if mark.external_marks is not None:

                        mark.total_marks = (
                            mark.internal_marks + mark.external_marks
                        )

                    else:

                        mark.total_marks = None

                else:

                    mark.total_marks = None

                updated_count += 1

            except ValueError as error:

                errors.append(
                    f"Row {row_number} ({roll_number}): {error}"
                )

        workbook.close()

        if errors:

            db.session.rollback()

            for error in errors[:10]:
                flash(error, "danger")

            if len(errors) > 10:
                flash(
                    f"And {len(errors) - 10} more errors were found.",
                    "danger"
                )

            flash(
                "No marks were saved because the Excel file contains errors.",
                "danger"
            )

            return redirect(url_for("upload_marks"))

        db.session.commit()

        flash(
            f"Excel upload successful! {updated_count} student records processed. "
            f"{skipped_count} blank rows skipped.",
            "success"
        )

        return redirect(url_for("marks_report"))

    except Exception as error:

        db.session.rollback()

        flash(
            f"Excel upload failed: {error}",
            "danger"
        )

        return redirect(url_for("upload_marks"))

@app.route("/add_marks", methods=["POST"])
@login_required
def add_marks():

    try:
        student_id = int(request.form.get("student_id"))
        subject_id = int(request.form.get("subject_id"))

        external_raw = request.form.get("external_marks", "").strip()
        external = float(external_raw) if external_raw else None

        attendance = float(
            request.form.get("attendance_percentage", 0) or 0
        )

    except (ValueError, TypeError):
        return "Please enter valid numeric values."

    student = db.session.get(Student, student_id)
    subject = db.session.get(Subject, subject_id)

    if not student or not subject:
        return "Invalid student or subject."

    if (external is not None and external < 0) or attendance < 0:
        return "Marks cannot be negative."

    if attendance > 100:
        return "Attendance cannot exceed 100%."

    if external is not None and external > subject.max_external_marks:
        return "External marks exceed the subject maximum."

    existing_marks = StudentMark.query.filter_by(
        student_id=student_id,
        subject_id=subject_id
    ).first()

    if existing_marks:
        internal = existing_marks.internal_marks
        teacher_internal = existing_marks.teacher_internal_marks
        auto_internal = existing_marks.auto_internal_marks
        source = existing_marks.internal_marks_source
        override_reason = existing_marks.override_reason

    else:
        internal = None
        teacher_internal = None
        auto_internal = None
        source = "auto"
        override_reason = None

    if subject.subject_type == "Theory":

        mid1_status = request.form.get("mid1_status", "not_entered")
        mid2_status = request.form.get("mid2_status", "not_entered")

        mid1_exam_raw = request.form.get("mid1_exam_marks", "").strip()
        mid1_assignment_raw = request.form.get(
            "mid1_assignment_marks", ""
        ).strip()

        mid2_exam_raw = request.form.get("mid2_exam_marks", "").strip()
        mid2_assignment_raw = request.form.get(
            "mid2_assignment_marks", ""
        ).strip()

        # Detect an external-only update.
        external_only_update = (
            existing_marks is not None
            and mid1_status == "not_entered"
            and mid2_status == "not_entered"
            and not mid1_exam_raw
            and not mid1_assignment_raw
            and not mid2_exam_raw
            and not mid2_assignment_raw
            and request.form.get("internal_marks_source", "auto") == "auto"
        )

        if not external_only_update:

            if mid1_status not in ["completed", "absent", "not_entered"]:
                return "Invalid Mid-1 status."

            if mid2_status not in ["completed", "absent", "not_entered"]:
                return "Invalid Mid-2 status."

            try:
                mid1_exam = (
                    float(mid1_exam_raw)
                    if mid1_status == "completed" else None
                )

                mid1_assignment = (
                    float(mid1_assignment_raw)
                    if mid1_status == "completed" else None
                )

                mid2_exam = (
                    float(mid2_exam_raw)
                    if mid2_status == "completed" else None
                )

                mid2_assignment = (
                    float(mid2_assignment_raw)
                    if mid2_status == "completed" else None
                )

            except ValueError:
                return "Please enter valid mid examination marks."

            if mid1_status == "completed":
                if mid1_exam is None or not 0 <= mid1_exam <= 25:
                    return "Mid-1 exam marks must be between 0 and 25."

                if (
                    mid1_assignment is None
                    or not 0 <= mid1_assignment <= 5
                ):
                    return "Mid-1 assignment marks must be between 0 and 5."

            if mid2_status == "completed":
                if mid2_exam is None or not 0 <= mid2_exam <= 25:
                    return "Mid-2 exam marks must be between 0 and 25."

                if (
                    mid2_assignment is None
                    or not 0 <= mid2_assignment <= 5
                ):
                    return "Mid-2 assignment marks must be between 0 and 5."

            manual_override = (
                request.form.get("internal_marks_source") == "teacher"
            )

            if mid1_status == "completed" and mid2_status == "completed":
                mid1_total = mid1_exam + mid1_assignment
                mid2_total = mid2_exam + mid2_assignment

                auto_internal = (mid1_total + mid2_total) / 2

            else:
                auto_internal = None

            if manual_override:

                try:
                    teacher_internal = float(
                        request.form.get("teacher_internal_marks")
                    )
                except (ValueError, TypeError):
                    return "Please enter teacher-assigned internal marks."

                if not 0 <= teacher_internal <= subject.max_internal_marks:
                    return "Teacher internal marks exceed the allowed maximum."

                internal = teacher_internal
                source = "teacher"

                override_reason = request.form.get(
                    "override_reason", ""
                ).strip()

            else:

                if auto_internal is None:
                    return (
                        "A teacher must assign internal marks "
                        "when either mid exam is not completed."
                    )

                internal = auto_internal
                teacher_internal = None
                source = "auto"
                override_reason = None

            if existing_marks:
                existing_marks.mid1_exam_marks = mid1_exam
                existing_marks.mid1_assignment_marks = mid1_assignment
                existing_marks.mid1_status = mid1_status

                existing_marks.mid2_exam_marks = mid2_exam
                existing_marks.mid2_assignment_marks = mid2_assignment
                existing_marks.mid2_status = mid2_status

                existing_marks.auto_internal_marks = auto_internal
                existing_marks.teacher_internal_marks = teacher_internal
                existing_marks.internal_marks = internal
                existing_marks.internal_marks_source = source
                existing_marks.override_reason = override_reason

            else:
                new_marks = StudentMark(
                    student_id=student_id,
                    subject_id=subject_id,
                    mid1_exam_marks=mid1_exam,
                    mid1_assignment_marks=mid1_assignment,
                    mid1_status=mid1_status,
                    mid2_exam_marks=mid2_exam,
                    mid2_assignment_marks=mid2_assignment,
                    mid2_status=mid2_status,
                    auto_internal_marks=auto_internal,
                    teacher_internal_marks=teacher_internal,
                    internal_marks=internal,
                    internal_marks_source=source,
                    override_reason=override_reason
                )

                db.session.add(new_marks)

    else:

        internal_raw = request.form.get("internal_marks", "").strip()

        if internal_raw:

            try:
                internal = float(internal_raw)
            except ValueError:
                return "Please enter valid lab internal marks."

            if not 0 <= internal <= subject.max_internal_marks:
                return "Lab internal marks exceed the subject maximum."

            if existing_marks:
                existing_marks.internal_marks = internal
            else:
                new_marks = StudentMark(
                    student_id=student_id,
                    subject_id=subject_id,
                    internal_marks=internal
                )
                db.session.add(new_marks)

        elif not existing_marks:
            return "Please enter lab internal marks."

    # Preserve previously entered external marks if the field is blank.
    if existing_marks:
        if external is not None:
            existing_marks.external_marks = external

        saved_external = existing_marks.external_marks

        if saved_external is not None:
            existing_marks.total_marks = internal + saved_external
        else:
            existing_marks.total_marks = None

        existing_marks.attendance_percentage = attendance

    else:
        new_marks.external_marks = external

        if external is not None:
            new_marks.total_marks = internal + external
        else:
            new_marks.total_marks = None

        new_marks.attendance_percentage = attendance

    db.session.commit()

    flash("Student marks saved successfully!", "success")

    return redirect(url_for("marks"))

@app.route("/upload_students_excel", methods=["POST"])
@login_required
def upload_students_excel():

    file = request.files.get("student_file")

    if not file or not file.filename:
        flash("Please select an Excel file.", "warning")
        return redirect(url_for("bulk_student_registration"))

    if not file.filename.lower().endswith(".xlsx"):
        flash("Only .xlsx Excel files are allowed.", "danger")
        return redirect(url_for("bulk_student_registration"))

    workbook = None

    try:

        workbook = load_workbook(
            file,
            data_only=True,
            read_only=True
        )

        sheet = workbook.active

        headers = [
            str(cell).strip() if cell is not None else ""
            for cell in next(sheet.iter_rows(values_only=True))
        ]

        required_headers = [
            "Student Name",
            "Roll Number",
            "Father Name",
            "Mother Name",
            "Address",
            "Contact",
            "Class",
            "Age"
        ]

        missing_headers = [
            header for header in required_headers
            if header not in headers
        ]

        if missing_headers:
            flash(
                "Missing Excel columns: "
                + ", ".join(missing_headers),
                "danger"
            )
            return redirect(url_for("upload_students"))

        header_map = {
            header: index
            for index, header in enumerate(headers)
        }

        def get_value(row, column):

            value = row[header_map[column]]

            if value is None:
                return ""

            if column == "Roll Number" and isinstance(value, float):
                if value.is_integer():
                    return str(int(value))

            return str(value).strip()

        added_count = 0
        duplicate_count = 0

        processed_rolls = set()
        errors = []

        for row_number, row in enumerate(
            sheet.iter_rows(min_row=2, values_only=True),
            start=2
        ):

            name = get_value(row, "Student Name")
            roll_number = get_value(row, "Roll Number")

            # Skip completely empty rows
            if not name and not roll_number:
                continue

            if not name:
                errors.append(
                    f"Row {row_number}: Student name is required."
                )
                continue

            if not roll_number:
                errors.append(
                    f"Row {row_number}: Roll number is required."
                )
                continue

            roll_number = roll_number.upper()

            # Validate duplicate roll numbers inside Excel
            if roll_number in processed_rolls:
                duplicate_count += 1
                continue

            processed_rolls.add(roll_number)

            # Check existing database records (case-insensitive)
            existing_student = Student.query.filter(
                db.func.upper(Student.roll_number) == roll_number
            ).first()

            if existing_student:
                duplicate_count += 1
                continue

            father_name = get_value(row, "Father Name")
            mother_name = get_value(row, "Mother Name")
            address = get_value(row, "Address")
            contact = get_value(row, "Contact")
            class_name = get_value(row, "Class")
            age_value = get_value(row, "Age")

            # Validate class
            if not class_name:
                errors.append(
                    f"Row {row_number}: Class is required."
                )
                continue

            # Validate age
            try:

                age = float(age_value)

                if not age.is_integer() or not 1 <= age <= 100:
                    raise ValueError

                age = int(age)

            except (ValueError, TypeError):
                errors.append(
                    f"Row {row_number}: Age must be a whole number "
                    "between 1 and 100."
                )
                continue

            # Create student record
            student = Student(
                name=name,
                roll_number=roll_number,
                father_name=father_name or None,
                mother_name=mother_name or None,
                address=address or None,
                contact=contact or None,
                class_name=class_name,
                age=age
            )

            db.session.add(student)

            added_count += 1

        # If any validation errors exist, cancel entire upload
        if errors:

            db.session.rollback()

            error_message = "\n".join(errors[:10])

            if len(errors) > 10:
                error_message += (
                    f"\nAnd {len(errors) - 10} more errors."
                )

            flash(
                "Excel upload cancelled:\n" + error_message,
                "danger"
            )

        else:

            db.session.commit()

            flash(
                f"{added_count} students registered successfully. "
                f"{duplicate_count} duplicate records skipped.",
                "success"
            )

    except Exception:

        db.session.rollback()

        app.logger.exception(
            "Error while uploading student Excel file."
        )

        flash(
            "Unable to process the Excel file. "
            "Please check the file format and try again.",
            "danger"
        )

    finally:

        if workbook is not None:
            workbook.close()

    return redirect(url_for("upload_students"))

@app.route("/performance")
@login_required
def performance():

    students = Student.query.order_by(
        Student.roll_number
    ).all()

    student_id = request.args.get(
        "student_id",
        type=int
    )

    selected_student = None
    performance_data = []

    total_scores = []
    internal_scores = []
    external_scores = []
    attendance_scores = []

    analysis = None
    ai_analysis = None

    if student_id:

        selected_student = db.session.get(
            Student,
            student_id
        )

        if selected_student:

            marks_records = StudentMark.query.filter_by(
                student_id=selected_student.id
            ).all()
            ai_analysis = analyze_student_performance(
                marks_records
            )

            for mark in marks_records:

                subject = Subject.query.get(mark.subject_id)

                if not subject:
                    continue

                internal = mark.internal_marks
                external = mark.external_marks
                total = mark.total_marks
                attendance = mark.attendance_percentage

                performance_data.append({
                    "subject": subject.subject_name,
                    "subject_type": subject.subject_type,
                    "internal": internal,
                    "external": external,
                    "total": total,
                    "attendance": attendance
                })

                if internal is not None:
                    internal_scores.append(internal)

                if external is not None:
                    external_scores.append(external)

                if attendance is not None:
                    attendance_scores.append(attendance)

                if internal is not None and external is not None:
                    total_scores.append(internal + external)

            if total_scores:

                overall_percentage = sum(total_scores) / len(total_scores)

                if overall_percentage >= 85:
                    performance_level = "Excellent"

                elif overall_percentage >= 70:
                    performance_level = "Good"

                elif overall_percentage >= 50:
                    performance_level = "Average"

                else:
                    performance_level = "Needs Improvement"

                analysis = {
                    "overall_percentage": round(overall_percentage, 2),
                    "average_internal": round(
                        sum(internal_scores) / len(internal_scores), 2
                    ) if internal_scores else None,
                    "average_external": round(
                        sum(external_scores) / len(external_scores), 2
                    ) if external_scores else None,
                    "average_attendance": round(
                        sum(attendance_scores) / len(attendance_scores), 2
                    ) if attendance_scores else None,
                    "performance_level": performance_level,
                    "subjects_completed": len(total_scores)
                }

    return render_template(
    "performance.html",
    students=students,
    selected_student=selected_student,
    performance_data=performance_data,
    analysis=analysis,
    ai_analysis=ai_analysis
)

@app.route("/attendance_monitoring")
@login_required
def attendance_monitoring():

    semesters = Semester.query.order_by(
        Semester.academic_year,
        Semester.id
    ).all()

    semester_id = request.args.get(
        "semester_id",
        type=int
    )

    selected_risk = request.args.get("risk_level")

    selected_semester = None
    filtered_students = []

    if semester_id and selected_risk in [
        "Critical", "At Risk", "Safe", "Good"
    ]:

        selected_semester = db.session.get(
            Semester,
            semester_id
        )

        if selected_semester:

            subjects = Subject.query.filter_by(
                semester_id=semester_id
            ).all()

            subject_ids = [subject.id for subject in subjects]

            students = Student.query.order_by(
                Student.roll_number
            ).all()

            for student in students:

                if not subject_ids:
                    continue

                marks_records = StudentMark.query.filter(
                    StudentMark.student_id == student.id,
                    StudentMark.subject_id.in_(subject_ids)
                ).all()

                attendance_values = [
                    mark.attendance_percentage
                    for mark in marks_records
                    if mark.attendance_percentage is not None
                    and mark.attendance_percentage > 0
                ]

                if not attendance_values:
                    continue

                average_attendance = (
                    sum(attendance_values) / len(attendance_values)
                )

                if average_attendance < 65:
                    risk = "Critical"

                elif average_attendance < 75:
                    risk = "At Risk"

                elif average_attendance < 85:
                    risk = "Safe"

                else:
                    risk = "Good"

                if risk == selected_risk:

                    filtered_students.append({
                        "name": student.name,
                        "roll_number": student.roll_number,
                        "attendance": round(average_attendance, 2),
                        "risk": risk
                    })

    return render_template(
        "attendance_monitoring.html",
        semesters=semesters,
        selected_semester=selected_semester,
        selected_risk=selected_risk,
        filtered_students=filtered_students
    )

# User Login
@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        user = User.query.filter_by(
            username=username
        ).first()

        if user and check_password_hash(
            user.password_hash, password
        ):

            if not user.is_active:
                flash("Your account is inactive.", "danger")
                return redirect(url_for("login"))

            # Clear previous session data
            session.clear()

            # Create a fresh login session
            session["user_id"] = user.id
            session["username"] = user.username
            session["full_name"] = user.full_name
            session["role"] = user.role

            flash("Login successful!", "success")

            return redirect(url_for("dashboard"))

        flash("Invalid username or password.", "danger")

    return render_template("login.html")

# Forgot Password
@app.route("/forgot_password", methods=["GET", "POST"])
def forgot_password():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()

        if not email:
            flash("Please enter your registered email.", "warning")
            return redirect(url_for("forgot_password"))

        user = User.query.filter_by(email=email).first()

        if user and user.is_active:

            existing_request = PasswordResetRequest.query.filter_by(
                user_id=user.id,
                status="pending"
            ).first()

            if not existing_request:

                reset_request = PasswordResetRequest(
                    user_id=user.id
                )

                db.session.add(reset_request)
                db.session.commit()

        flash(
            "If your account exists, your password recovery request has been submitted for admin review.",
            "info"
        )

        return redirect(url_for("login"))

    return render_template("forgot_password.html")

# User Logout
@app.route("/logout")
@login_required
def logout():

    session.clear()

    flash("You have been logged out successfully.", "success")

    return redirect(url_for("login"))

# Admin User Management
@app.route("/admin/users")
@role_required("admin")
def admin_users():

    users = User.query.order_by(User.id.desc()).all()

    return render_template(
        "admin_users.html",
        users=users
    )

@app.route("/admin/password_requests")
@login_required
@role_required("admin")
def admin_password_requests():

    reset_requests = db.session.query(
        PasswordResetRequest,
        User
    ).join(
        User,
        PasswordResetRequest.user_id == User.id
    ).order_by(
        PasswordResetRequest.requested_at.desc()
    ).all()

    return render_template(
        "admin_password_requests.html",
        reset_requests=reset_requests
    )

@app.route("/admin/toggle_user_status/<int:user_id>", methods=["POST"])
@role_required("admin")
def toggle_user_status(user_id):

    user = db.session.get(User, user_id)

    if not user:
        flash("User not found.", "danger")
        return redirect(url_for("admin_users"))

    if user.id == session.get("user_id"):
        flash("You cannot deactivate your own account.", "danger")
        return redirect(url_for("admin_users"))

    user.is_active = not user.is_active

    try:
        db.session.commit()

        flash("User status updated successfully!", "success")

    except Exception:
        db.session.rollback()
        flash("Unable to update user status.", "danger")

    return redirect(url_for("admin_users"))

@app.route("/admin/delete_user/<int:user_id>", methods=["POST"])
@role_required("admin")
def delete_user(user_id):

    user = db.session.get(User, user_id)

    if not user:
        flash("User not found.", "danger")
        return redirect(url_for("admin_users"))

    if user.id == session.get("user_id"):
        flash("You cannot delete your own account.", "danger")
        return redirect(url_for("admin_users"))

    try:
        db.session.delete(user)
        db.session.commit()

        flash("User account deleted successfully!", "success")

    except Exception:
        db.session.rollback()
        flash("Unable to delete user account.", "danger")

    return redirect(url_for("admin_users"))

# Add New User
# Add New User
@app.route("/admin/add_user", methods=["GET", "POST"])
@role_required("admin")
def add_user():

    if request.method == "POST":

        full_name = request.form.get("full_name", "").strip()
        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        role = request.form.get("role", "").strip().lower()

        allowed_roles = [
            "admin",
            "hod",
            "class_teacher",
            "subject_teacher",
            "student"
        ]

        # Required field validation
        if not all([full_name, email, password, role]):
            flash("Please fill in all required fields.", "danger")
            return redirect(url_for("add_user"))

        if role != "student" and not username:
            flash("Username is required.", "danger")
            return redirect(url_for("add_user"))

        # Role validation
        if role not in allowed_roles:
            flash("Invalid user role.", "danger")
            return redirect(url_for("add_user"))

        # Email validation
        if (
            "@" not in email
            or "." not in email.split("@")[-1]
            or " " in email
        ):
            flash("Please enter a valid email address.", "danger")
            return redirect(url_for("add_user"))

        # Password validation
        if len(password) < 8:
            flash("Password must contain at least 8 characters.", "danger")
            return redirect(url_for("add_user"))

        student_id = None

        # Student account validation
        if role == "student":

            # Automatically use Gmail as username
            username = email

            # Find matching student record
            student = Student.query.filter(
                db.func.lower(Student.email) == email
            ).first()

            if not student:
                flash(
                    "No student record found with this email. "
                    "Register the student or update their email first.",
                    "danger"
                )
                return redirect(url_for("add_user"))

            # Check whether student already has a login
            existing_student_login = User.query.filter_by(
                student_id=student.id
            ).first()

            if existing_student_login:
                flash(
                    "This student already has a login account.",
                    "warning"
                )
                return redirect(url_for("add_user"))

            # Use the registered student name
            full_name = student.name

            student_id = student.id

        else:

            # Username validation for non-student accounts
            if len(username) < 3 or len(username) > 120:
                flash(
                    "Username must contain 3–120 characters.",
                    "danger"
                )
                return redirect(url_for("add_user"))

        # Duplicate username or email validation
        existing_user = User.query.filter(
            (db.func.lower(User.username) == username.lower()) |
            (db.func.lower(User.email) == email)
        ).first()

        if existing_user:
            flash(
                "Username or email already exists.",
                "danger"
            )
            return redirect(url_for("add_user"))

        # Create new user
        new_user = User(
            full_name=full_name,
            username=username,
            email=email,
            password_hash=generate_password_hash(password),
            role=role,
            student_id=student_id,
            is_active=True
        )

        try:
            db.session.add(new_user)
            db.session.commit()

            flash(
                "New user created successfully!",
                "success"
            )

            return redirect(url_for("admin_users"))

        except Exception:

            db.session.rollback()

            app.logger.exception("Error creating user account.")

            flash(
                "Unable to create user. Please try again.",
                "danger"
            )

            return redirect(url_for("add_user"))

    return render_template("add_user.html")

if __name__ == "__main__":
    app.run(debug=True)