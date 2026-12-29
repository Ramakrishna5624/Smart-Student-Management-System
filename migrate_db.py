from app import app, db
from sqlalchemy import text

with app.app_context():

    db.session.execute(text("""
        ALTER TABLE user
        ADD COLUMN must_change_password BOOLEAN NOT NULL DEFAULT 0
    """))

    db.session.commit()

    print("Database migration completed successfully!")