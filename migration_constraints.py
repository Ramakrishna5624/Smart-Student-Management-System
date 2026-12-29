import sqlite3
import os

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB_PATH = os.path.join(BASE_DIR, "students.db")

try:
    with sqlite3.connect(DB_PATH) as connection:

        cursor = connection.cursor()

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS
            unique_student_subject_marks
            ON student_mark(student_id, subject_id)
        """)

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS
            unique_academic_year_semester
            ON semester(academic_year, semester_name)
        """)

        cursor.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS
            unique_semester_subject_code
            ON subject(semester_id, subject_code)
            WHERE subject_code IS NOT NULL
            AND subject_code != ''
        """)

    print("Database constraints applied successfully!")

except sqlite3.Error as error:
    print("Migration failed:", error)