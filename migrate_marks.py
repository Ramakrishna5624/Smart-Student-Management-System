import os
import sqlite3

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB_PATH = os.path.join(BASE_DIR, "students.db")

connection = sqlite3.connect(DB_PATH)
cursor = connection.cursor()

# Check existing columns
cursor.execute("PRAGMA table_info(student_mark)")
existing_columns = {
    column[1] for column in cursor.fetchall()
}

new_columns = {
    "mid1_exam_marks": "FLOAT",
    "mid1_assignment_marks": "FLOAT",
    "mid1_status": "VARCHAR(20) DEFAULT 'not_entered'",
    "mid2_exam_marks": "FLOAT",
    "mid2_assignment_marks": "FLOAT",
    "mid2_status": "VARCHAR(20) DEFAULT 'not_entered'",
    "auto_internal_marks": "FLOAT",
    "teacher_internal_marks": "FLOAT",
    "internal_marks_source": "VARCHAR(20) DEFAULT 'auto'",
    "override_reason": "VARCHAR(300)"
}

for column_name, column_type in new_columns.items():

    if column_name not in existing_columns:

        cursor.execute(
            f"ALTER TABLE student_mark "
            f"ADD COLUMN {column_name} {column_type}"
        )

        print(f"Added column: {column_name}")

    else:
        print(f"Already exists: {column_name}")

connection.commit()
connection.close()

print("\nDatabase migration completed successfully!")