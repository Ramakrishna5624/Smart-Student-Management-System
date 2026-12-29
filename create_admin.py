from getpass import getpass

from app import app
from models import db, User
from werkzeug.security import generate_password_hash


with app.app_context():

    print("\n=== Create Admin Account ===")

    full_name = input("Enter Admin Full Name: ").strip()
    username = input("Enter Admin Username: ").strip()
    email = input("Enter Admin Email: ").strip()

    password = getpass("Enter Admin Password: ")
    confirm_password = getpass("Confirm Admin Password: ")

    if not full_name or not username or not email or not password:
        print("\nError: All fields are required.")

    elif password != confirm_password:
        print("\nError: Passwords do not match.")

    elif User.query.filter_by(username=username).first():
        print("\nError: Username already exists.")

    elif User.query.filter_by(email=email).first():
        print("\nError: Email already exists.")

    else:

        admin = User(
            full_name=full_name,
            username=username,
            email=email,
            password_hash=generate_password_hash(password),
            role="admin",
            is_active=True
        )

        db.session.add(admin)
        db.session.commit()

        print("\nAdmin account created successfully!")