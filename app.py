from flask import (
    Flask,
    render_template,
    request,
    redirect,
    session,
    flash,
    g,
    send_from_directory,
    send_file,
    url_for,
    jsonify
)

from pymysql import connect as mysql_connect
from config import Config
from flask import send_from_directory
from werkzeug.utils import secure_filename
from drive_service import upload_to_drive
from firebase_config import db
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime
from firebase_admin import auth

import os
import re
import zipfile
import tempfile
import pandas as pd

# ==========================
# NEW IMPORTS
# ==========================

from openpyxl import Workbook
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from io import BytesIO

app = Flask(__name__)

app.config.from_object(Config)
app.secret_key = Config.SECRET_KEY
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024
# ==========================
# Startup diagnostics:
# logs whether the Drive service account key is visible
# ==========================

import logging

logging.basicConfig(level=logging.INFO)

_drive_key_paths = [
    os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE"),
    "/etc/secrets/key.json",
    "key.json",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "key.json")
]

if not any(p and os.path.exists(p) for p in _drive_key_paths):
    logging.warning(
        "Drive service account key NOT found. Checked: %s",
        [p for p in _drive_key_paths if p]
    )
else:
    for _p in _drive_key_paths:
        if _p and os.path.exists(_p):
            logging.info("Drive service account key FOUND at: %s", _p)

# ==========================
# Upload Folder
# ==========================

UPLOAD_FOLDER = "static/uploads/certificates"

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

UPLOAD_FOLDER = "uploads/excel"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

PROFILE_FOLDER = "static/uploads/profile"
app.config["PROFILE_FOLDER"] = PROFILE_FOLDER
os.makedirs(PROFILE_FOLDER, exist_ok=True)

# ==========================
# MySQL
# ==========================


class MySQL:
    def __init__(self, app):
        self.app = app
        app.teardown_appcontext(self.close_connection)

    @property
    def connection(self):
        connection = getattr(g, "mysql_connection", None)
        if connection is None:
            config = self.app.config
            connection = mysql_connect(
                host=config["MYSQL_HOST"],
                user=config["MYSQL_USER"],
                password=config["MYSQL_PASSWORD"],
                database=config["MYSQL_DB"],
                port=config["MYSQL_PORT"],
                charset="utf8mb4",
                autocommit=False,
            )
            g.mysql_connection = connection
        return connection

    def close_connection(self, exception=None):
        connection = getattr(g, "mysql_connection", None)
        if connection is not None:
            connection.close()


mysql = MySQL(app)


DDL_MODES = {"none", "validate", "update", "create"}

TABLE_COLUMNS = {
    "users": {
        "id": "INT AUTO_INCREMENT PRIMARY KEY",
        "username": "VARCHAR(100) NOT NULL UNIQUE",
        "password": "VARCHAR(255) NOT NULL",
        "role": "VARCHAR(20) NOT NULL",
        "profile_photo": "VARCHAR(500) NULL",
        "full_name": "VARCHAR(150) NULL",
        "email": "VARCHAR(255) NULL",
        "phone": "VARCHAR(50) NULL",
    },
    "students": {
        "student_id": "INT AUTO_INCREMENT PRIMARY KEY",
        "user_id": "INT NOT NULL UNIQUE",
        "register_no": "VARCHAR(100) NOT NULL UNIQUE",
        "student_name": "VARCHAR(200) NOT NULL",
        "department": "VARCHAR(150) NOT NULL",
        "year": "VARCHAR(20) NULL",
        "batch": "VARCHAR(20) NULL",
        "section": "VARCHAR(50) NULL",
        "email": "VARCHAR(255) NULL",
        "phone": "VARCHAR(50) NULL",
        "profile_photo": "VARCHAR(500) NULL",
    },
    "certificate_categories": {
        "category_id": "INT AUTO_INCREMENT PRIMARY KEY",
        "category_name": "VARCHAR(200) NOT NULL",
    },
    "certificates": {
        "certificate_id": "INT AUTO_INCREMENT PRIMARY KEY",
        "student_id": "INT NOT NULL",
        "category_id": "INT NOT NULL",
        "certificate_title": "VARCHAR(255) NOT NULL",
        "achievement": "VARCHAR(50) NULL",
        "certificate_file": "VARCHAR(1000) NULL",
        "upload_date": "DATETIME NOT NULL",
    },
    "hods": {
        "hod_id": "INT AUTO_INCREMENT PRIMARY KEY",
        "user_id": "INT NOT NULL UNIQUE",
        "hod_name": "VARCHAR(200) NOT NULL",
        "department": "VARCHAR(150) NOT NULL",
        "email": "VARCHAR(255) NULL",
        "phone": "VARCHAR(50) NULL",
        "profile_photo": "VARCHAR(500) NULL",
    },
    "tutors": {
        "tutor_id": "INT AUTO_INCREMENT PRIMARY KEY",
        "user_id": "INT NOT NULL UNIQUE",
        "tutor_name": "VARCHAR(200) NOT NULL",
        "department": "VARCHAR(150) NOT NULL",
        "class_year": "VARCHAR(20) NULL",
        "section": "VARCHAR(50) NULL",
        "email": "VARCHAR(255) NULL",
        "phone": "VARCHAR(50) NULL",
        "profile_photo": "VARCHAR(500) NULL",
    },
}

TABLE_CONSTRAINTS = {
    "students": [
        "CONSTRAINT fk_students_user FOREIGN KEY (user_id) REFERENCES users (id)"
    ],
    "certificates": [
        "CONSTRAINT fk_certificates_student FOREIGN KEY (student_id) REFERENCES students (student_id)",
        "CONSTRAINT fk_certificates_category FOREIGN KEY (category_id) REFERENCES certificate_categories (category_id)",
    ],
    "hods": [
        "CONSTRAINT fk_hods_user FOREIGN KEY (user_id) REFERENCES users (id)"
    ],
    "tutors": [
        "CONSTRAINT fk_tutors_user FOREIGN KEY (user_id) REFERENCES users (id)"
    ],
}


def _schema_connect(database=None):
    config = app.config
    host = config["MYSQL_HOST"]
    port = config["MYSQL_PORT"]
    user = config["MYSQL_USER"]
    password = config["MYSQL_PASSWORD"]

    return mysql_connect(
        host=host,
        port=int(port),
        user=user,
        password=password,
        database=database,
        charset="utf8mb4",
        autocommit=False,
    )


def _database_exists(cursor, database):
    cursor.execute(
        "SELECT SCHEMA_NAME FROM information_schema.SCHEMATA WHERE SCHEMA_NAME = %s",
        (database,),
    )
    return cursor.fetchone() is not None


def _table_columns(cursor, table):
    cursor.execute(
        """
        SELECT COLUMN_NAME
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = %s
        """,
        (table,),
    )
    return {row[0] for row in cursor.fetchall()}


def _create_table(cursor, table):
    parts = [
        f"`{column}` {definition}"
        for column, definition in TABLE_COLUMNS[table].items()
    ]
    parts.extend(TABLE_CONSTRAINTS.get(table, []))
    cursor.execute(
        f"CREATE TABLE IF NOT EXISTS `{table}` ({', '.join(parts)}) "
        "ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci"
    )


def _seed_users(cursor):
    seed_roles = {"admin", "tutor", "hod", "student"}
    for account in app.config["SEED_USERS"]:
        if not isinstance(account, dict):
            logging.warning("Seed user skipped: entry is not an object")
            continue

        username = str(account.get("username", "")).strip()
        password = str(account.get("password", "")).strip()
        role = str(account.get("role", "")).strip().lower()
        full_name = str(account.get("full_name") or username).strip()
        email = str(account.get("email") or username).strip()
        phone = str(account.get("phone", "")).strip()

        if not username or not password or role not in seed_roles:
            logging.warning("Seed user skipped: invalid username, password or role")
            continue

        register_no = str(account.get("register_no") or username).strip()
        if role == "student":
            cursor.execute(
                "SELECT student_id FROM students WHERE register_no = %s",
                (register_no,),
            )
            if cursor.fetchone() is not None:
                logging.warning(
                    "Seed student skipped: register number %s already exists",
                    register_no,
                )
                continue

        cursor.execute("SELECT id FROM users WHERE username = %s", (username,))
        if cursor.fetchone() is not None:
            continue

        cursor.execute(
            "INSERT INTO users (username, password, role, full_name) "
            "VALUES (%s, %s, %s, %s)",
            (username, password, role, full_name),
        )
        user_id = cursor.lastrowid

        if role == "tutor":
            cursor.execute(
                "INSERT INTO tutors "
                "(user_id, tutor_name, department, class_year, section, email, phone) "
                "VALUES (%s, %s, %s, %s, %s, %s, %s)",
                (
                    user_id,
                    full_name,
                    str(account.get("department", "")).strip(),
                    str(account.get("class_year") or "All").strip(),
                    str(account.get("section") or "All").strip(),
                    email,
                    phone,
                ),
            )
        elif role == "hod":
            cursor.execute(
                "INSERT INTO hods (user_id, hod_name, department, email, phone) "
                "VALUES (%s, %s, %s, %s, %s)",
                (
                    user_id,
                    full_name,
                    str(account.get("department", "")).strip(),
                    email,
                    phone,
                ),
            )
        elif role == "student":
            cursor.execute(
                "INSERT INTO students "
                "(user_id, student_name, register_no, department, year, batch, "
                "section, email, phone) "
                "VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)",
                (
                    user_id,
                    full_name,
                    register_no,
                    str(account.get("department", "")).strip(),
                    str(account.get("year", "")).strip(),
                    str(account.get("batch", "")).strip(),
                    str(account.get("section", "")).strip(),
                    email,
                    phone,
                ),
            )

        logging.info("Seeded %s user %s", role, username)


#def bootstrap_schema():
    mode = app.config["DB_DDL_AUTO"]
    if mode not in DDL_MODES:
        raise RuntimeError(f"Unsupported DB_DDL_AUTO value: {mode}")
    if mode == "none":
        return

    database = app.config["MYSQL_DB"]
    if not re.fullmatch(r"[A-Za-z0-9_]+", database):
        raise RuntimeError("MYSQL_DB may only contain letters, numbers and underscores")

    connection = _schema_connect()
    cursor = connection.cursor()
    try:
        database_exists = _database_exists(cursor, database)
        if mode == "validate":
            if not database_exists:
                raise RuntimeError(f"Database '{database}' does not exist")
        elif not database_exists:
            cursor.execute(
                f"CREATE DATABASE `{database}` "
                "CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
            )
            connection.commit()
    finally:
        cursor.close()
        connection.close()

    connection = _schema_connect(database=database)
    cursor = connection.cursor()
    try:
        for table, columns in TABLE_COLUMNS.items():
            existing_columns = _table_columns(cursor, table)
            if mode == "validate":
                if not existing_columns:
                    raise RuntimeError(f"Table '{table}' does not exist")
                missing_columns = [
                    column for column in columns if column not in existing_columns
                ]
                if missing_columns:
                    raise RuntimeError(
                        f"Table '{table}' is missing columns: "
                        f"{', '.join(missing_columns)}"
                    )
                continue

            _create_table(cursor, table)
            existing_columns = _table_columns(cursor, table)
            for column, definition in columns.items():
                if column not in existing_columns:
                    cursor.execute(
                        f"ALTER TABLE `{table}` ADD COLUMN `{column}` {definition}"
                    )

        if mode != "validate":
            _seed_users(cursor)
            connection.commit()
    finally:
        cursor.close()
        connection.close()

    logging.info("Database schema check completed with DB_DDL_AUTO=%s", mode)


#bootstrap_schema()


@app.route("/test-db")
def test_db():

    try:
        cursor = mysql.connection.cursor()
        cursor.execute("SELECT 1")
        result = cursor.fetchone()
        cursor.close()

        return f"Database connected successfully: {result}"

    except Exception as e:
             return f"Database ERROR: {str(e)}", 500

# ==========================
# Home
# ==========================

@app.route("/")
def home():
    return render_template("auth/login.html")

# ==========================
# Login
# ==========================

@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        # Find user in Firestore
        users_ref = db.collection("users")
        user_docs = users_ref.where(
            "username", "==", username
        ).limit(1).stream()

        user_doc = next(user_docs, None)

        if user_doc:
            user_data = user_doc.to_dict()

            stored_password = user_data.get("password", "")
            password_valid = False

            # Support existing plain-text passwords and hashed passwords
            try:
                password_valid = check_password_hash(
                    stored_password, password
                )
            except (ValueError, TypeError):
                password_valid = stored_password == password

            if password_valid:

                # Upgrade old plain-text password to a secure hash
                if stored_password == password:
                    user_doc.reference.update({
                        "password": generate_password_hash(password)
                    })

                session["user_id"] = user_data.get("id", user_doc.id)
                session["username"] = user_data.get("username")
                session["role"] = user_data.get("role")
                session["profile_photo"] = user_data.get("profile_photo")

                if user_data.get("role") == "admin":
                    return redirect("/admin")

                elif user_data.get("role") == "student":
                    return redirect("/student")

                elif user_data.get("role") == "tutor":
                    return redirect("/tutor")

                elif user_data.get("role") == "hod":
                    return redirect("/hod")

        flash("Invalid Username or Password")
        return redirect("/")

    return redirect("/")

#------------------------------------------------

@app.route("/google_login", methods=["POST"])
def google_login():

    try:
        # Get Firebase ID token from frontend
        id_token = request.json.get("id_token")

        if not id_token:
            return jsonify({
                "success": False,
                "message": "Google login token missing"
            }), 400

        # Verify token using Firebase Admin SDK
        decoded_token = auth.verify_id_token(id_token)

        email = decoded_token.get("email", "").lower().strip()
        email_verified = decoded_token.get("email_verified", False)

        # Allow only verified SRIT college emails
        if not email_verified or not email.endswith("@sritcbe.ac.in"):
            return jsonify({
                "success": False,
                "message": "Only verified @sritcbe.ac.in email IDs are allowed"
            }), 403

        # Find user in Firestore using email
        users_ref = db.collection("users")

        user_docs = users_ref.where(
            "email", "==", email
        ).limit(1).stream()

        user_doc = next(user_docs, None)

        if not user_doc:
            return jsonify({
                "success": False,
                "message": "Your college email is not registered in SCMS"
            }), 403

        user_data = user_doc.to_dict()

        role = str(user_data.get("role", "")).lower().strip()

        # Admin is not allowed through Google Sign-In
        if role not in ["student", "tutor", "hod"]:
            return jsonify({
                "success": False,
                "message": "Google login is not allowed for this account"
            }), 403

        # Create Flask session
        session["user_id"] = user_data.get("id", user_doc.id)
        session["username"] = user_data.get("username")
        session["role"] = role
        session["profile_photo"] = user_data.get("profile_photo")

        # Role-based dashboard
        if role == "student":
            dashboard = "/student"

        elif role == "tutor":
            dashboard = "/tutor"

        elif role == "hod":
            dashboard = "/hod"

        return jsonify({
            "success": True,
            "redirect": dashboard
        }), 200

    except Exception as e:

        print("Google Login Error:", str(e))

        return jsonify({
            "success": False,
            "message": "Google login failed. Please try again."
        }), 401


# =====================================
# FORGOT PASSWORD - FIRESTORE
# =====================================

@app.route("/forgot_password", methods=["GET", "POST"])
def forgot_password():

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")

        # Check passwords
        if new_password != confirm_password:
            flash("New password and confirm password do not match.")
            return redirect("/forgot_password")

        # Find username in Firestore
        users_ref = db.collection("users")
        user_docs = users_ref.where(
            "username", "==", username
        ).limit(1).stream()

        user_doc = next(user_docs, None)

        if not user_doc:
            flash("Username not found.")
            return redirect("/forgot_password")

        # Update password securely
        user_doc.reference.update({
            "password": generate_password_hash(new_password)
        })

        flash("Password changed successfully. Please login.")
        return redirect("/")

    return render_template("forgot_password.html")

# ==========================
# Admin Dashboard
# ==========================


# ==========================================
# ADMIN DASHBOARD
# ==========================================


@app.route("/admin")
def admin():

    if session.get("role") != "admin":
        return redirect("/")

    try:
        # ================= FETCH STUDENTS =================

        students_docs = db.collection("students").stream()
        students_data = [doc.to_dict() for doc in students_docs]

        # ================= FETCH USERS =================

        users_docs = db.collection("users").stream()
        users_data = [doc.to_dict() for doc in users_docs]

        users_map = {
            str(u.get("id")): u
            for u in users_data
        }

        # ================= STUDENT LIST =================

        students = []
        student_options = []

        for s in students_data:

            user = users_map.get(str(s.get("user_id")), {})

            username = (
                s.get("username")
                or user.get("username")
                or ""
            )

            students.append((
                s.get("student_id"),
                s.get("register_no"),
                s.get("student_name"),
                s.get("department"),
                s.get("batch"),
                s.get("email")
            ))

            student_options.append({
                "name": s.get("student_name") or "",
                "register_no": s.get("register_no") or "",
                "student_id": s.get("student_id") or "",
                "username": username
            })

        students.sort(
            key=lambda x: str(x[2] or "").lower()
        )

        student_map = {
            str(s.get("student_id")): s
            for s in students_data
        }

        # ================= CATEGORY MAP =================

        category_docs = db.collection(
            "certificate_categories"
        ).stream()

        category_map = {}

        for doc in category_docs:

            c = doc.to_dict()

            category_map[str(
                c.get("category_id", doc.id)
            )] = c.get("category_name")

        # ================= CERTIFICATES =================

        certificates = []
        certificates_by_student = {}

        for c in db.collection("certificates").stream():

            certificate_data = c.to_dict()

            student_id = str(
                certificate_data.get("student_id")
            )

            student = student_map.get(student_id)

            if not student:
                continue

            user = users_map.get(
                str(student.get("user_id")), {}
            )

            username = (
                student.get("username")
                or user.get("username")
                or ""
            )

            category_name = category_map.get(
                str(certificate_data.get("category_id")), ""
            )

            certificate = {
                "certificate_title": certificate_data.get(
                    "certificate_title", ""
                ),
                "category": category_name,
                "achievement": certificate_data.get(
                    "achievement", ""
                ),
                "certificate_file": certificate_data.get(
                    "certificate_file", ""
                ),
                "upload_date": str(
                    certificate_data.get("upload_date") or ""
                ),
                "participation_type": certificate_data.get(
                    "participation_type"
                ) or "-",
                "student_name": student.get("student_name", ""),
                "register_no": student.get("register_no", ""),
                "username": username,
                "student_id": student.get("student_id", "")
            }

            certificates.append((
                student.get("student_name"),
                student.get("department"),
                student.get("batch"),
                certificate_data.get("certificate_title"),
                category_name,
                certificate_data.get("achievement"),
                certificate_data.get("certificate_file"),
                certificate_data.get("upload_date"),
                certificate_data.get("participation_type") or "-",
                student.get("register_no", ""),
                username,
                student.get("student_id", "")
            ))

            certificates_by_student.setdefault(
                student_id, []
            ).append(certificate)

        # ================= SORT CERTIFICATES =================

        certificates.sort(
            key=lambda x: str(x[7] or ""),
            reverse=True
        )

        for cert_list in certificates_by_student.values():
            cert_list.sort(
                key=lambda x: str(x.get("upload_date") or ""),
                reverse=True
            )

        # ================= DEPARTMENT HIERARCHY =================

        department_hierarchy = {}

        for s in students_data:

            department = str(
                s.get("department") or "Unknown Department"
            ).strip()

            batch = str(
                s.get("batch") or "Unknown Batch"
            ).strip()

            section = str(
                s.get("section") or "No Section"
            ).strip().upper()

            student_id = str(s.get("student_id", ""))

            user = users_map.get(
                str(s.get("user_id")), {}
            )

            student_info = {
                "student_id": student_id,
                "student_name": s.get("student_name") or "",
                "register_no": s.get("register_no") or "",
                "department": department,
                "batch": batch,
                "section": section,
                "email": s.get("email") or user.get("email") or "",
                "phone": s.get("phone") or user.get("phone") or "",
                "username": s.get("username") or user.get("username") or "",
                "certificates": certificates_by_student.get(
                    student_id, []
                )
            }

            department_hierarchy.setdefault(
                department, {}
            )

            department_hierarchy[department].setdefault(
                batch, {}
            )

            department_hierarchy[department][batch].setdefault(
                section, []
            )

            # Students without certificates are also included
            department_hierarchy[department][batch][section].append(
                student_info
            )

        # ================= SORT HIERARCHY =================

        for department in department_hierarchy:

            for batch in department_hierarchy[department]:

                for section in department_hierarchy[department][batch]:

                    department_hierarchy[department][batch][section].sort(
                        key=lambda x: str(
                            x.get("student_name") or ""
                        ).lower()
                    )

        departments = sorted(
            department_hierarchy.keys(),
            key=lambda x: x.lower()
        )

        # ================= DASHBOARD COUNTS =================

        total_students = len(students)
        total_certificates = len(certificates)

        # ================= RENDER =================

        return render_template(
            "admin/dashboard.html",
            total_students=total_students,
            total_certificates=total_certificates,
            students=students,
            certificates=certificates,
            student_options=student_options,

            # New dynamic explorer data
            departments=departments,
            department_hierarchy=department_hierarchy
        )

    except Exception as e:

        print("ADMIN DASHBOARD ERROR:", str(e))

        flash("Unable to load Admin Dashboard.")

        return redirect("/")



# ==========================================
# ADMIN PROFILE
# ==========================================

@app.route("/admin_profile")
def admin_profile():

    if session.get("role") != "admin":
        return redirect("/")

    try:
        user_id = str(session["user_id"])

        docs = db.collection("users").where(
            "id", "==", session["user_id"]
        ).limit(1).stream()

        admin = None

        for doc in docs:
            u = doc.to_dict()

            admin = (
                u.get("id"),
                u.get("username"),
                u.get("full_name"),
                u.get("email"),
                u.get("phone"),
                u.get("profile_photo")
            )

            break

        return render_template(
            "admin/admin_profile.html",
            admin=admin
        )

    except Exception as e:
        print("ADMIN PROFILE ERROR:", str(e))
        flash("Unable to load profile.")
        return redirect("/admin")


@app.route("/update_admin_profile", methods=["POST"])
def update_admin_profile():

    if session.get("role") != "admin":
        return redirect("/")

    full_name = request.form["full_name"]
    email = request.form["email"]
    phone = request.form["phone"]

    try:
        docs = db.collection("users").where(
            "id", "==", session["user_id"]
        ).limit(1).stream()

        user_doc = None

        for doc in docs:
            user_doc = doc.reference
            break

        if user_doc:
            user_doc.update({
                "full_name": full_name,
                "email": email,
                "phone": phone
            })

        flash("Profile Updated Successfully")

    except Exception as e:
        print("UPDATE ADMIN PROFILE ERROR:", str(e))
        flash("Unable to update profile.")

    return redirect("/admin_profile")


# ==========================================
# REPORTS
# ==========================================


# ============================================================
# ADMIN REPORT - FIRESTORE CORRECTED VERSION
# ============================================================

@app.route("/reports")
def reports():

    if session.get("role") != "admin":
        return redirect("/")

    try:
        import traceback

        # ================= FETCH FIRESTORE DATA =================

        students_data = [
            doc.to_dict() or {}
            for doc in db.collection("students").stream()
        ]

        certificates_data = [
            doc.to_dict() or {}
            for doc in db.collection("certificates").stream()
        ]

        categories_data = [
            doc.to_dict() or {}
            for doc in db.collection("certificate_categories").stream()
        ]

        # ================= STUDENT LOOKUP =================

        student_map = {
            str(s.get("student_id")): s
            for s in students_data
            if s.get("student_id") is not None
        }

        # ================= CATEGORY LOOKUP =================

        category_map = {
            str(c.get("category_id")): c.get("category_name", "")
            for c in categories_data
            if c.get("category_id") is not None
        }

        # ================= TOTAL COUNTS =================

        total_students = len(students_data)
        total_certificates = len(certificates_data)

        # ================= DEPARTMENT REPORT =================

        department_counts = {}

        for student in students_data:

            department = student.get("department") or "Unknown"

            department_counts[department] = (
                department_counts.get(department, 0) + 1
            )

        department_report = list(department_counts.items())

        # ================= BATCH REPORT =================

        batch_counts = {}

        for student in students_data:

            batch = student.get("batch") or "Unknown"
            batch = str(batch)

            batch_counts[batch] = (
                batch_counts.get(batch, 0) + 1
            )

        batch_report = list(batch_counts.items())

        # ================= CATEGORY REPORT =================

        category_counts = {}

        for certificate in certificates_data:

            category_name = category_map.get(
                str(certificate.get("category_id")),
                "Unknown"
            )

            category_counts[category_name] = (
                category_counts.get(category_name, 0) + 1
            )

        category_report = list(category_counts.items())

        # ================= CERTIFICATE DETAILS =================

        certificates = []

        for certificate in certificates_data:

            student = student_map.get(
                str(certificate.get("student_id"))
            )

            if not student:
                continue

            category_name = category_map.get(
                str(certificate.get("category_id")),
                "Unknown"
            )

            certificates.append((

                student.get("register_no", ""),       # 0
                student.get("student_name", ""),      # 1
                student.get("department", ""),        # 2
                student.get("batch") or "",           # 3 BATCH
                certificate.get("certificate_title", ""),  # 4
                category_name,                        # 5
                certificate.get("achievement", ""),   # 6
                certificate.get("participation_type") or "-"  # 7

            ))

        # ================= SORT BY REGISTER NUMBER =================

        certificates.sort(
            key=lambda row: str(row[0]),
            reverse=True
        )

        # ================= RENDER REPORT =================

        return render_template(
            "admin/report.html",
            total_students=total_students,
            total_certificates=total_certificates,
            department_report=department_report,
            batch_report=batch_report,
            category_report=category_report,
            certificates=certificates
        )

    except Exception as e:

        print("\n========== ADMIN REPORT ERROR ==========")
        print(repr(e))
        traceback.print_exc()
        print("=========================================\n")

        return "Admin Report Error: " + str(e), 500

# ==========================================================
# ADMIN EXPORT EXCEL
# ==========================================================

@app.route("/admin_export_excel")
def admin_export_excel():

    if session.get("role") != "admin":
        return redirect("/")

    try:
        from openpyxl import Workbook
        from io import BytesIO
        from datetime import datetime

        # ================= FETCH FIRESTORE DATA =================

        students_data = [
            doc.to_dict() or {}
            for doc in db.collection("students").stream()
        ]

        certificates_data = [
            doc.to_dict() or {}
            for doc in db.collection("certificates").stream()
        ]

        categories_data = [
            doc.to_dict() or {}
            for doc in db.collection("certificate_categories").stream()
        ]


        # ================= STUDENT LOOKUP =================

        student_map = {
            str(s.get("student_id")): s
            for s in students_data
            if s.get("student_id") is not None
        }


        # ================= CATEGORY LOOKUP =================

        category_map = {
            str(c.get("category_id")): c.get("category_name", "")
            for c in categories_data
            if c.get("category_id") is not None
        }


        # ================= CREATE WORKBOOK =================

        workbook = Workbook()

        sheet = workbook.active
        sheet.title = "Certificate Report"


        # ================= EXCEL HEADINGS =================

        sheet.append([
            "Register No",
            "Student Name",
            "Department",
            "Batch",
            "Certificate Title",
            "Category",
            "Achievement",
            "Certificate File",
            "Upload Date"
        ])


        # ================= INSERT CERTIFICATE DATA =================

        for cert in certificates_data:

            student = student_map.get(
                str(cert.get("student_id"))
            )

            if not student:
                continue

            category_name = category_map.get(
                str(cert.get("category_id", "")),
                "Unknown"
            )


            # ================= UPLOAD DATE =================

            upload_date = cert.get("upload_date", "")

            if isinstance(upload_date, datetime):

                if upload_date.tzinfo is not None:
                    upload_date = upload_date.replace(tzinfo=None)

                upload_date = upload_date.strftime(
                    "%d-%m-%Y %H:%M:%S"
                )

            elif upload_date:

                upload_date = str(upload_date)


            # ================= APPEND ROW =================

            sheet.append([

                student.get("register_no", ""),
                student.get("student_name", ""),
                student.get("department", ""),
                student.get("batch", ""),              # YEAR -> BATCH
                cert.get("certificate_title", ""),
                category_name,
                cert.get("achievement", ""),
                cert.get("certificate_file", ""),
                upload_date

            ])


        # ================= COLUMN WIDTH =================

        for column in sheet.columns:

            max_length = max(
                len(str(cell.value or ""))
                for cell in column
            )

            sheet.column_dimensions[
                column[0].column_letter
            ].width = min(max_length + 3, 40)


        # ================= EXCEL FORMATTING =================

        sheet.freeze_panes = "A2"


        # ================= SEND EXCEL =================

        output = BytesIO()

        workbook.save(output)

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="Admin_Certificate_Report.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )


    except Exception as e:

        print("ADMIN EXPORT EXCEL ERROR:", repr(e))

        flash("Unable to export Admin Excel report.")

        return redirect("/reports")

# ==========================================
# MANAGE HOD
# ==========================================

@app.route("/manage_hod")
def manage_hod():

    if session.get("role") != "admin":
        return redirect("/")

    try:
        hod_docs = db.collection("hods").stream()
        user_docs = db.collection("users").stream()

        users = {}

        for doc in user_docs:
            u = doc.to_dict()
            users[str(u.get("id"))] = u

        hods = []

        for doc in hod_docs:
            h = doc.to_dict()

            user = users.get(str(h.get("user_id")), {})

            hods.append((
                h.get("hod_id"),
                h.get("hod_name"),
                h.get("department"),
                h.get("email"),
                h.get("phone"),
                user.get("username")
            ))

        hods.sort(key=lambda x: str(x[1] or "").lower())

        return render_template(
            "admin/manage_hod.html",
            hods=hods
        )

    except Exception as e:
        print("MANAGE HOD ERROR:", str(e))
        flash("Unable to load HOD list.")
        return redirect("/admin")


# ==========================================
# ADD HOD
# ==========================================

@app.route("/add_hod", methods=["POST"])
def add_hod():

    if session.get("role") != "admin":
        return redirect("/")

    hod_name = request.form["hod_name"]
    department = request.form["department"]
    email = request.form["email"]
    phone = request.form["phone"]
    username = request.form["username"]
    password = request.form["password"]

    try:
        # Check username
        existing = list(
            db.collection("users").where(
                "username", "==", username
            ).limit(1).stream()
        )

        if existing:
            flash("Username already exists")
            return redirect("/manage_hod")

        # Generate IDs
        user_docs = list(db.collection("users").stream())
        hod_docs = list(db.collection("hods").stream())

        user_id = max(
            [int(d.to_dict().get("id", 0)) for d in user_docs] + [0]
        ) + 1

        hod_id = max(
            [int(d.to_dict().get("hod_id", 0)) for d in hod_docs] + [0]
        ) + 1

        # Create login user
        user_data = {
            "id": user_id,
            "username": username,
            "password": generate_password_hash(password),
            "role": "hod",
            "profile_photo": None
        }

        # Create HOD
        hod_data = {
            "hod_id": hod_id,
            "user_id": user_id,
            "hod_name": hod_name,
            "department": department,
            "email": email,
            "phone": phone
        }

        batch = db.batch()

        batch.set(
            db.collection("users").document(str(user_id)),
            user_data
        )

        batch.set(
            db.collection("hods").document(str(hod_id)),
            hod_data
        )

        batch.commit()

        flash("HOD Created Successfully")
        return redirect("/manage_hod")

    except Exception as e:
        print("ADD HOD ERROR:", str(e))
        flash("Unable to create HOD.")
        return redirect("/manage_hod")


# ==========================================
# EDIT HOD
# ==========================================

@app.route("/edit_hod/<int:hod_id>", methods=["GET", "POST"])
def edit_hod(hod_id):

    if session.get("role") != "admin":
        return redirect("/")

    try:
        hod_ref = db.collection("hods").document(str(hod_id))
        hod_doc = hod_ref.get()

        if not hod_doc.exists:
            flash("HOD not found.")
            return redirect("/manage_hod")

        hod_data = hod_doc.to_dict()
        user_id = hod_data.get("user_id")

        user_ref = db.collection("users").document(str(user_id))
        user_doc = user_ref.get()

        if not user_doc.exists:
            flash("HOD login account not found.")
            return redirect("/manage_hod")

        user_data = user_doc.to_dict()

        # POST - Update HOD
        if request.method == "POST":

            hod_name = request.form["hod_name"]
            department = request.form["department"]
            email = request.form["email"]
            phone = request.form["phone"]
            username = request.form["username"]
            password = request.form.get("password", "").strip()

            existing = list(
                db.collection("users").where(
                    "username", "==", username
                ).limit(10).stream()
            )

            for doc in existing:
                if str(doc.to_dict().get("id")) != str(user_id):
                    flash("Username already exists.")
                    return redirect(url_for("edit_hod", hod_id=hod_id))

            hod_ref.update({
                "hod_name": hod_name,
                "department": department,
                "email": email,
                "phone": phone
            })

            update_data = {
                "username": username
            }

            if password:
                update_data["password"] = generate_password_hash(password)

            user_ref.update(update_data)

            flash("HOD Updated Successfully")
            return redirect("/manage_hod")

        # GET - Show HOD
        hod = (
            hod_data.get("hod_id"),
            hod_data.get("hod_name"),
            hod_data.get("department"),
            hod_data.get("email"),
            hod_data.get("phone"),
            user_data.get("username")
        )

        return render_template(
            "admin/edit_hod.html",
            hod=hod
        )

    except Exception as e:
        print("EDIT HOD ERROR:", str(e))
        flash("Unable to edit HOD.")
        return redirect("/manage_hod")


# ==========================================
# DELETE HOD
# ==========================================

@app.route("/delete_hod/<int:hod_id>")
def delete_hod(hod_id):

    if session.get("role") != "admin":
        return redirect("/")

    try:
        hod_ref = db.collection("hods").document(str(hod_id))
        hod_doc = hod_ref.get()

        if not hod_doc.exists:
            flash("HOD not found.")
            return redirect("/manage_hod")

        hod_data = hod_doc.to_dict()
        user_id = hod_data.get("user_id")

        user_ref = db.collection("users").document(str(user_id))

        batch = db.batch()

        batch.delete(hod_ref)

        user_doc = user_ref.get()

        if user_doc.exists:
            user_data = user_doc.to_dict()

            if user_data.get("role") == "hod":
                batch.delete(user_ref)

        batch.commit()

        flash("HOD Deleted Successfully")
        return redirect("/manage_hod")

    except Exception as e:
        print("DELETE HOD ERROR:", str(e))
        flash("Unable to delete HOD.")
        return redirect("/manage_hod")


# ==========================================
# ADMIN - DOWNLOAD ALL / SEARCHED CERTIFICATES
# ==========================================

@app.route("/admin_export_zip")
@app.route("/download_all")
def admin_export_zip():

    if session.get("role") != "admin":
        return redirect("/")

    # GOOGLE DRIVE SERVICE - UNCHANGED
    try:
        from drive_service import get_drive_service
        from googleapiclient.http import MediaIoBaseDownload
        from io import BytesIO
        import re

        drive_service = get_drive_service()

    except Exception as e:
        print("GOOGLE DRIVE SERVICE ERROR:", e)

        flash(
            "Google Drive service could not be connected.",
            "danger"
        )

        return redirect("/admin")

    # SEARCH VALUE
    student_name = request.args.get("search", "").strip()

    if not student_name:
        student_name = request.args.get("student_name", "").strip()

    # FIRESTORE DATABASE
    try:
        student_docs = db.collection("students").stream()
        student_map = {}

        for doc in student_docs:
            s = doc.to_dict()
            student_map[str(s.get("student_id"))] = s

        certificate_docs = db.collection("certificates").stream()

        certificates = []

        for doc in certificate_docs:
            c = doc.to_dict()

            student = student_map.get(str(c.get("student_id")))

            if not student:
                continue

            name = student.get("student_name", "")
            drive_url = c.get("certificate_file")

            if not drive_url:
                continue

            if student_name and student_name.lower() not in str(name).lower():
                continue

            certificates.append((name, drive_url))

        certificates.sort(key=lambda x: str(x[0] or "").lower())

    except Exception as db_error:
        print("FIRESTORE DATABASE ERROR:", db_error)

        flash(
            "Unable to load certificate records.",
            "danger"
        )

        return redirect("/admin")

    if not certificates:
        flash("No certificates found.", "warning")
        return redirect("/admin")

    # CREATE TEMP ZIP
    temp_zip = tempfile.NamedTemporaryFile(
        delete=False,
        suffix=".zip"
    )

    temp_zip.close()

    added_files = 0

    try:
        with zipfile.ZipFile(
            temp_zip.name,
            "w",
            compression=zipfile.ZIP_DEFLATED
        ) as zipf:

            for row in certificates:

                student_name_db = row[0]
                drive_url = row[1]

                if not drive_url:
                    continue

                try:
                    drive_url = str(drive_url).strip()

                    drive_file_id = None

                    match = re.search(r"/file/d/([^/]+)", drive_url)

                    if match:
                        drive_file_id = match.group(1)

                    if not drive_file_id:
                        match = re.search(r"/d/([^/]+)", drive_url)

                        if match:
                            drive_file_id = match.group(1)

                    if not drive_file_id:
                        match = re.search(r"[?&]id=([^&]+)", drive_url)

                        if match:
                            drive_file_id = match.group(1)

                    if not drive_file_id:
                        print("INVALID GOOGLE DRIVE URL:", drive_url)
                        continue

                    file_info = (
                        drive_service.files()
                        .get(
                            fileId=drive_file_id,
                            fields="id,name,mimeType"
                        )
                        .execute()
                    )

                    filename = file_info.get("name", "certificate.pdf")

                    request_drive = (
                        drive_service.files()
                        .get_media(fileId=drive_file_id)
                    )

                    file_buffer = BytesIO()

                    downloader = MediaIoBaseDownload(
                        file_buffer,
                        request_drive
                    )

                    done = False

                    while not done:
                        status, done = downloader.next_chunk()

                    file_buffer.seek(0)

                    safe_student_name = re.sub(
                        r'[<>:"/\\|?*]',
                        "_",
                        str(student_name_db).strip()
                    )

                    safe_filename = re.sub(
                        r'[<>:"/\\|?*]',
                        "_",
                        str(filename).strip()
                    )

                    if not safe_student_name:
                        safe_student_name = "Unknown_Student"

                    if not safe_filename:
                        safe_filename = "certificate.pdf"

                    zip_path = os.path.join(
                        safe_student_name,
                        safe_filename
                    )

                    zipf.writestr(
                        zip_path,
                        file_buffer.getvalue()
                    )

                    added_files += 1

                    print("ZIP ADDED:", safe_student_name, safe_filename)

                except Exception as file_error:
                    print(
                        "GOOGLE DRIVE FILE ERROR:",
                        drive_url,
                        file_error
                    )
                    continue

    except Exception as zip_error:
        print("ZIP CREATION ERROR:", zip_error)

        try:
            os.remove(temp_zip.name)
        except Exception:
            pass

        flash("Unable to create certificate ZIP.", "danger")
        return redirect("/admin")

    if added_files == 0:
        try:
            os.remove(temp_zip.name)
        except Exception:
            pass

        flash(
            "Certificate files could not be downloaded from Google Drive.",
            "danger"
        )

        return redirect("/admin")

    if student_name:
        safe_zip_name = re.sub(
            r'[<>:"/\\|?*]',
            "_",
            student_name
        )

        zip_name = safe_zip_name + "_Certificates.zip"

    else:
        zip_name = "All_Certificates.zip"

    return send_file(
        temp_zip.name,
        as_attachment=True,
        download_name=zip_name,
        mimetype="application/zip"
    )

# ==========================
# Tutor Dashboard
# ==========================



# ============================================================
# FIRESTORE HELPERS - TUTOR SECTION
# ============================================================

from werkzeug.security import generate_password_hash
from datetime import datetime
from io import BytesIO
import os
import re
import tempfile
import zipfile

def tutor_all(collection):
    result = []
    for doc in db.collection(collection).stream():
        data = doc.to_dict() or {}
        data["_doc_id"] = doc.id
        result.append(data)
    return result


def tutor_find(collection, field, value):
    for data in tutor_all(collection):
        if str(data.get(field, "")) == str(value):
            return data
    return None


def tutor_ref(collection, data):
    return db.collection(collection).document(data["_doc_id"])


def tutor_next_id(collection, field):
    values = []
    for item in tutor_all(collection):
        try:
            values.append(int(item.get(field, 0)))
        except (ValueError, TypeError):
            pass
    return max(values, default=0) + 1


def tutor_same(a, b):
    return str(a or "").strip().lower() == str(b or "").strip().lower()


def tutor_date_sort(value):
    if hasattr(value, "timestamp"):
        return value.timestamp()
    if isinstance(value, datetime):
        return value.timestamp()
    try:
        return datetime.fromisoformat(str(value)).timestamp()
    except Exception:
        return 0


def tutor_get_details():
    tutor = tutor_find("tutors", "user_id", session.get("user_id"))
    if not tutor:
        return None
    return tutor


def tutor_get_students(tutor, use_year=True, use_section=False):
    department = str(tutor.get("department") or "").strip()
    class_year = str(tutor.get("class_year") or "").strip()
    section = str(tutor.get("section") or "").strip()

    students = []

    for student in tutor_all("students"):
        if not tutor_same(student.get("department"), department):
            continue

        if use_year and class_year and class_year.lower() != "all":
            if not tutor_same(student.get("year"), class_year):
                continue

        if use_section and section and section.lower() != "all":
            if not tutor_same(student.get("section"), section):
                continue

        students.append(student)

    return students


def tutor_get_certificates(students):
    student_map = {
        str(s.get("student_id")): s for s in students
    }

    categories = {
        str(c.get("category_id")): c.get("category_name", "Others")
        for c in tutor_all("certificate_categories")
    }

    records = []

    for cert in tutor_all("certificates"):
        student = student_map.get(str(cert.get("student_id")))
        if not student:
            continue

        category = categories.get(
            str(cert.get("category_id")), "Others"
        )

        records.append({
            "certificate": cert,
            "student": student,
            "category": category
        })

    records.sort(
        key=lambda x: tutor_date_sort(
            x["certificate"].get("upload_date")
        ),
        reverse=True
    )

    return records


def tutor_tuple_date(value):
    if hasattr(value, "strftime"):
        return value
    return value or ""


# ============================================================
# TUTOR DASHBOARD
# ============================================================


@app.route("/tutor")
def tutor():

    # =========================================
    # LOGIN CHECK
    # =========================================

    if session.get("role") != "tutor":
        return redirect("/")

    # =========================================
    # GET TUTOR DETAILS
    # =========================================

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor not assigned.")
        return redirect("/logout")

    tutor_name = tutor_data.get("tutor_name", "")

    department = str(
        tutor_data.get("department") or ""
    ).strip()

    # BATCH INSTEAD OF YEAR
    tutor_batch = str(
        tutor_data.get("batch")
        or tutor_data.get("class_year")
        or ""
    ).strip()

    section = str(
        tutor_data.get("section") or ""
    ).strip()

    class_year = tutor_batch

    tutor = (
        tutor_name,
        department,
        tutor_batch,
        section,
        tutor_data.get("profile_photo", "")
    )

    # =========================================
    # GET ALL STUDENTS
    # =========================================

    all_students = [
        doc.to_dict() or {}
        for doc in db.collection("students").stream()
    ]

    students_data = []

    for s in all_students:

        student_department = str(
            s.get("department") or ""
        ).strip()

        student_batch = str(
            s.get("batch")
            or s.get("class_year")
            or ""
        ).strip()

        # DEPARTMENT FILTER
        if student_department.lower() != department.lower():
            continue

        # BATCH FILTER
        if tutor_batch and student_batch.lower() != tutor_batch.lower():
            continue

        # SECTION FILTER WHEN BOTH ARE AVAILABLE
        student_section = str(
            s.get("section") or ""
        ).strip()

        if section and student_section:
            if student_section.lower() != section.lower():
                continue

        students_data.append(s)

    # =========================================
    # SORT STUDENTS ALPHABETICALLY
    # =========================================

    students_data.sort(
        key=lambda x: str(
            x.get("student_name") or ""
        ).strip().lower()
    )

    # =========================================
    # GET CERTIFICATES
    # =========================================

    cert_records = tutor_get_certificates(students_data)

    total_students = len(students_data)

    total_certificates = len(cert_records)

    # =========================================
    # STUDENT LIST
    # =========================================

    students = [
        (
            s.get("student_name", ""),
            s.get("register_no", ""),
            s.get("department", ""),
            s.get("batch", ""),
            s.get("email", "")
        )
        for s in students_data
    ]

    # =========================================
    # AUTOCOMPLETE STUDENT OPTIONS
    # FIRST SEARCH:
    # NAME + REGISTER NUMBER
    #
    # SECOND SEARCH:
    # NAME ONLY
    # =========================================

    student_options = []

    for s in students_data:

        student_name = str(
            s.get("student_name") or ""
        ).strip()

        register_no = str(
            s.get("register_no") or ""
        ).strip()

        if student_name and register_no:

            student_options.append({
                "student_name": student_name,
                "register_no": register_no
            })

    student_options.sort(
        key=lambda x: x["student_name"].lower()
    )

    # =========================================
    # CERTIFICATE TABLE
    # =========================================

    certificates = []

    for item in cert_records:

        s = item["student"]
        c = item["certificate"]

        certificates.append((

            s.get("student_name", ""),

            s.get("department", ""),

            s.get("batch", s.get("class_year", "")),

            c.get("certificate_title", ""),

            item.get("category", "Others"),

            c.get("achievement", ""),

            s.get("profile_photo", ""),

            c.get("upload_date", ""),

            c.get("certificate_file", ""),

            c.get("participation_type") or "-"

        ))

    # =========================================
    # STUDENT CHART DATA
    # REGISTER NUMBER DIRECTLY FROM STUDENT
    # =========================================

    student_chart_data = []

    for item in cert_records:

        s = item["student"]
        c = item["certificate"]

        student_chart_data.append({

            "name": s.get("student_name", ""),

            "register_no": str(
                s.get("register_no") or ""
            ).strip(),

            "department": s.get("department", ""),

            "batch": s.get(
                "batch",
                s.get("class_year", "")
            ),

            "certificate": c.get(
                "certificate_title", ""
            ),

            "category": item.get(
                "category"
            ) or "Others",

            "achievement": c.get(
                "achievement"
            ) or "Others"

        })

    # =========================================
    # CERTIFICATE COUNTS
    # =========================================

    count_map = {}

    for s in students_data:

        sid = str(s.get("student_id"))

        count_map[sid] = {

            "name": s.get("student_name", ""),

            "register": s.get("register_no", ""),

            "department": s.get("department", ""),

            "count": 0

        }

    for item in cert_records:

        sid = str(
            item["student"].get("student_id")
        )

        if sid in count_map:
            count_map[sid]["count"] += 1

    count_values = sorted(
        count_map.values(),
        key=lambda x: x["count"],
        reverse=True
    )

    student_certificate_counts = [

        (
            x["name"],
            x["register"],
            x["department"],
            x["count"]
        )

        for x in count_values
    ]

    top_students = student_certificate_counts[:10]

    # =========================================
    # CATEGORY AND ACHIEVEMENT REPORTS
    # =========================================

    category_counts = {}
    achievement_counts = {}

    student_category_counts = {}
    student_achievement_counts = {}

    for item in cert_records:

        s = item["student"]
        c = item["certificate"]

        category = item.get("category") or "Others"

        achievement = c.get("achievement") or "Others"

        student_name = s.get("student_name", "")

        # CATEGORY COUNT
        category_counts[category] = (
            category_counts.get(category, 0) + 1
        )

        # ACHIEVEMENT COUNT
        achievement_counts[achievement] = (
            achievement_counts.get(achievement, 0) + 1
        )

        # STUDENT CATEGORY COUNT
        key1 = (student_name, category)

        student_category_counts[key1] = (
            student_category_counts.get(key1, 0) + 1
        )

        # STUDENT ACHIEVEMENT COUNT
        key2 = (student_name, achievement)

        student_achievement_counts[key2] = (
            student_achievement_counts.get(key2, 0) + 1
        )

    # =========================================
    # SORT CATEGORY REPORT
    # =========================================

    category_report = sorted(
        category_counts.items(),
        key=lambda x: x[1],
        reverse=True
    )

    achievement_report = sorted(
        achievement_counts.items(),
        key=lambda x: x[1],
        reverse=True
    )

    student_category_report = [

        (name, category, count)

        for (name, category), count
        in sorted(student_category_counts.items())
    ]

    student_achievement_report = [

        (name, achievement, count)

        for (name, achievement), count
        in sorted(student_achievement_counts.items())
    ]

    # =========================================
    # DEBUG
    # =========================================

    print("===================================")
    print("TUTOR:", tutor_name)
    print("DEPARTMENT:", department)
    print("BATCH:", tutor_batch)
    print("SECTION:", section)
    print("TOTAL STUDENTS:", total_students)
    print("TOTAL CERTIFICATES:", total_certificates)
    print("STUDENT OPTIONS:", len(student_options))
    print("CHART RECORDS:", len(student_chart_data))
    print("===================================")

    # =========================================
    # RENDER TEMPLATE
    # =========================================

    return render_template(

        "tutor/dashboard.html",

        tutor=tutor,

        tutor_name=tutor_name,

        department=department,

        batch=tutor_batch,

        class_year=class_year,

        section=section,

        total_students=total_students,

        total_certificates=total_certificates,

        students=students,

        certificates=certificates,

        student_options=student_options,

        student_chart_data=student_chart_data,

        top_students=top_students,

        student_certificate_counts=student_certificate_counts,

        category_report=category_report,

        achievement_report=achievement_report,

        student_category_report=student_category_report,

        student_achievement_report=student_achievement_report

    )


# ============================================================
# TUTOR PROFILE
# ============================================================

@app.route("/tutor_profile")
def tutor_profile():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor details not found.")
        return redirect("/tutor")

    user = tutor_find("users", "id", session.get("user_id"))

    tutor = (
        tutor_data.get("tutor_id"),
        tutor_data.get("tutor_name"),
        tutor_data.get("department"),
        tutor_data.get("class_year"),
        tutor_data.get("section"),
        tutor_data.get("email"),
        tutor_data.get("phone"),
        user.get("username", "") if user else "",
        tutor_data.get("profile_photo", "")
    )

    return render_template("tutor/profile.html", tutor=tutor)


@app.route("/update_tutor_profile", methods=["POST"])
def update_tutor_profile():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor details not found.")
        return redirect("/tutor")

    name = request.form.get("name", "").strip()
    email = request.form.get("email", "").strip()
    phone = request.form.get("phone", "").strip()
    class_year = request.form.get("class_year", "").strip()
    section = request.form.get("section", "").strip()

    tutor_ref("tutors", tutor_data).update({
        "tutor_name": name,
        "class_year": class_year,
        "section": section,
        "email": email,
        "phone": phone
    })

    flash("Profile Updated Successfully")
    return redirect("/tutor_profile")


# ============================================================
# TUTOR REPORTS
# ============================================================



# ============================================================
# TUTOR REPORTS
# ============================================================


    
# ============================================================
# TUTOR REPORTS - FIRESTORE
# ============================================================



@app.route("/tutor_reports")
def tutor_reports():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        return redirect("/tutor")

    tutor_name = tutor_data.get("tutor_name", "")
    department = tutor_data.get("department", "")

    class_year = str(tutor_data.get("class_year") or "").strip()
    section = str(tutor_data.get("section") or "").strip()

    all_years = not class_year or class_year.lower() == "all"
    all_sections = not section or section.lower() == "all"

    students_data = tutor_get_students(
        tutor_data,
        use_year=not all_years,
        use_section=not all_sections
    )

    cert_records = tutor_get_certificates(students_data)

    total_students = len(students_data)
    total_certificates = len(cert_records)

    # DEPARTMENT REPORT
    department_counts = {}

    for s in students_data:
        dep = str(s.get("department") or "Not Assigned").strip()
        department_counts[dep] = department_counts.get(dep, 0) + 1

    department_report = sorted(
        department_counts.items(),
        key=lambda x: str(x[0]).lower()
    )

    # BATCH REPORT
    batch_counts = {}

    for s in students_data:
        batch = str(s.get("batch") or "").strip()

        if not batch:
            batch = "Not Assigned"

        batch_counts[batch] = batch_counts.get(batch, 0) + 1

    batch_report = sorted(
        batch_counts.items(),
        key=lambda x: (
            x[0] == "Not Assigned",
            str(x[0]).lower()
        )
    )

    # CERTIFICATE REPORT
    certificates = []

    for item in cert_records:

        s = item.get("student") or {}
        c = item.get("certificate") or {}

        batch = str(s.get("batch") or "").strip()

        if not batch:
            batch = "Not Assigned"

        certificates.append((
            s.get("register_no", ""),
            s.get("student_name", ""),
            s.get("department", ""),
            batch,
            c.get("certificate_title", ""),
            item.get("category", ""),
            c.get("achievement", ""),
            c.get("participation_type") or "-",
            c.get("certificate_file", ""),
            c.get("upload_date", "")
        ))

    # RECENT UPLOADS FIRST
    from datetime import datetime

    def report_date_key(row):

        value = row[9]

        if hasattr(value, "timestamp"):
            try:
                return value.timestamp()
            except Exception:
                return 0

        if value:
            try:
                parsed = datetime.fromisoformat(
                    str(value).replace("Z", "+00:00")
                )
                return parsed.timestamp()
            except Exception:
                return 0

        return 0

    certificates.sort(
        key=report_date_key,
        reverse=True
    )

    # TUTOR DETAILS
    tutor = (
        tutor_name,
        department,
        class_year,
        section,
        tutor_data.get("profile_photo", "")
    )

    print("TUTOR REPORT REQUEST")
    print("PARTIAL:", request.args.get("partial"))
    print("TOTAL STUDENTS:", total_students)
    print("TOTAL CERTIFICATES:", total_certificates)

    return render_template(
        "tutor/report.html",
        tutor=tutor,
        total_students=total_students,
        total_certificates=total_certificates,
        department_report=department_report,
        batch_report=batch_report,
        certificates=certificates
    )

# ============================================================
# TUTOR PDF EXPORT
# ============================================================

@app.route("/tutor_export_pdf")
def tutor_export_pdf():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor details not found.")
        return redirect("/tutor")

    tutor_name = tutor_data.get("tutor_name", "")
    department = tutor_data.get("department", "")

    class_year = tutor_data.get("class_year") or ""
    section = tutor_data.get("section") or ""

    students_data = tutor_get_students(
        tutor_data,
        use_year=True,
        use_section=True
    )

    cert_records = tutor_get_certificates(students_data)

    records = []

    for item in cert_records:

        s = item.get("student") or {}
        c = item.get("certificate") or {}

        records.append((

            s.get("register_no", ""),

            s.get("student_name", ""),

            s.get("department", ""),

            s.get("batch") or "Not Assigned",

            c.get("certificate_title", ""),

            item.get("category", ""),

            c.get("achievement", ""),

            c.get("upload_date", "")

        ))

    # CREATE PDF
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from io import BytesIO

    buffer = BytesIO()

    pdf = canvas.Canvas(buffer, pagesize=A4)

    width, height = A4

    pdf.setTitle("Tutor Certificate Report")

    pdf.setFont("Helvetica-Bold", 15)

    pdf.drawCentredString(
        width / 2,
        height - 45,
        "STUDENT CERTIFICATE MANAGEMENT SYSTEM"
    )

    pdf.setFont("Helvetica-Bold", 14)

    pdf.drawCentredString(
        width / 2,
        height - 70,
        "Tutor Certificate Report"
    )

    y = height - 110

    pdf.setFont("Helvetica", 10)

    details = [
        ("Tutor Name", tutor_name),
        ("Department", department),
        ("Class Year", class_year or "All"),
        ("Section", section or "All"),
        ("Total Certificate Records", len(records))
    ]

    for label, value in details:

        pdf.drawString(
            45,
            y,
            f"{label} : {value}"
        )

        y -= 20

    y -= 10

    headers = [
        ("Reg No", 35),
        ("Student", 105),
        ("Dept", 190),
        ("Batch", 245),
        ("Certificate", 310),
        ("Category", 405),
        ("Achievement", 485),
        ("Date", 555)
    ]

    def draw_header():

        nonlocal y

        pdf.setFont("Helvetica-Bold", 7)

        for title, x in headers:
            pdf.drawString(x, y, title)

        y -= 12

        pdf.line(35, y, width - 30, y)

        y -= 15

        pdf.setFont("Helvetica", 7)

    draw_header()

    # PDF RECORDS
    if records:

        for record in records:

            if y < 55:

                pdf.showPage()

                y = height - 50

                pdf.setFont("Helvetica-Bold", 12)

                pdf.drawString(
                    40,
                    y,
                    "Tutor Certificate Report - Continued"
                )

                y -= 30

                draw_header()

            date_value = record[7]

            if hasattr(date_value, "strftime"):
                date_value = date_value.strftime("%d-%m-%Y")
            elif date_value:
                date_value = str(date_value)

            values = [
                record[0],
                record[1],
                record[2],
                record[3],
                record[4],
                record[5],
                record[6],
                date_value
            ]

            for value, (_, x) in zip(values, headers):

                pdf.drawString(
                    x,
                    y,
                    str(value or "-")[:17]
                )

            y -= 18

    else:

        pdf.drawString(
            45,
            y,
            "No certificate records found."
        )

    pdf.setFont("Helvetica", 8)

    pdf.drawCentredString(
        width / 2,
        25,
        "© 2026 Student Certificate Management System"
    )

    pdf.save()

    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="Tutor_Certificate_Report.pdf",
        mimetype="application/pdf"
    )


# ============================================================
# TUTOR EXCEL EXPORT
# ============================================================

@app.route("/tutor_export_excel")
def tutor_export_excel():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor details not found.")
        return redirect("/tutor")

    students_data = tutor_get_students(
        tutor_data,
        use_year=True,
        use_section=True
    )

    cert_records = tutor_get_certificates(students_data)

    records = []

    for item in cert_records:

        s = item.get("student") or {}
        c = item.get("certificate") or {}

        records.append((

            s.get("register_no", ""),

            s.get("student_name", ""),

            s.get("department", ""),

            s.get("batch") or "Not Assigned",

            s.get("section", ""),

            c.get("certificate_title", ""),

            item.get("category", ""),

            c.get("achievement", ""),

            c.get("upload_date", "")

        ))

    # CREATE EXCEL
    from openpyxl import Workbook
    from io import BytesIO
    from datetime import datetime

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = "Tutor Report"

    sheet.append([
        "Register No",
        "Student Name",
        "Department",
        "Batch",
        "Section",
        "Certificate",
        "Category",
        "Achievement",
        "Upload Date"
    ])

    # INSERT RECORDS
    for row in records:

        excel_row = []

        for value in row:

            if isinstance(value, datetime):

                if value.tzinfo is not None:
                    value = value.replace(tzinfo=None)

                value = value.strftime("%d-%m-%Y %H:%M:%S")

            elif hasattr(value, "strftime"):

                value = value.strftime("%d-%m-%Y")

            elif value is None:

                value = ""

            else:

                value = str(value)

            excel_row.append(value)

        sheet.append(excel_row)

    # COLUMN WIDTH
    column_widths = {
        "A": 18,
        "B": 25,
        "C": 18,
        "D": 18,
        "E": 12,
        "F": 30,
        "G": 22,
        "H": 30,
        "I": 22
    }

    for column, width in column_widths.items():
        sheet.column_dimensions[column].width = width

    sheet.freeze_panes = "A2"

    output = BytesIO()

    workbook.save(output)

    output.seek(0)

    print("===================================")
    print("TUTOR EXCEL EXPORT")
    print("TOTAL STUDENTS:", len(students_data))
    print("TOTAL CERTIFICATES:", len(records))
    print("===================================")

    return send_file(
        output,
        as_attachment=True,
        download_name="Tutor_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )



# ============================================================
# MANAGE STUDENTS
# ============================================================


# ============================================================
# MANAGE STUDENTS
# ============================================================

@app.route("/manage_student")
def manage_student():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor not assigned.")
        return redirect("/tutor")

    # SAME TUTOR DETAILS AS DASHBOARD
    tutor_name = tutor_data.get("tutor_name", "")
    department = str(tutor_data.get("department") or "").strip()

    tutor_batch = str(
        tutor_data.get("batch")
        or tutor_data.get("class_year")
        or ""
    ).strip()

    section = str(tutor_data.get("section") or "").strip()

    tutor = (
        tutor_name,
        department,
        tutor_batch,
        section,
        tutor_data.get("profile_photo", "")
    )

    # GET STUDENTS
    students_data = tutor_get_students(
        tutor_data,
        use_year=True,
        use_section=True
    )

    users = tutor_all("users")

    user_map = {
        str(u.get("id")): u.get("username", "")
        for u in users
    }

    students_data.sort(
        key=lambda x: str(
            x.get("student_name", "")
        ).lower()
    )

    students = [
        (
            s.get("student_id"),
            s.get("student_name", ""),
            s.get("register_no", ""),
            s.get("department", ""),
            s.get("batch", ""),
            s.get("email", ""),
            s.get("phone", ""),
            user_map.get(str(s.get("user_id")), "")
        )
        for s in students_data
    ]

    return render_template(
        "tutor/manage_student.html",
        tutor=tutor,
        tutor_name=tutor_name,
        students=students,
        department=department,
        batch=tutor_batch,
        class_year=tutor_batch,
        section=section
    )

# ============================================================
# ADD STUDENT
# ============================================================

@app.route("/add_student", methods=["POST"])
def add_student():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor not assigned.")
        return redirect("/manage_student")

    student_name = request.form.get("student_name", "").strip()
    register_no = request.form.get("register_no", "").strip()
    department = request.form.get("department", "").strip()
    batch = request.form.get("batch", "").strip()
    section = request.form.get("section", "").strip().upper()
    email = request.form.get("email", "").strip()
    phone = request.form.get("phone", "").strip()
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "")

    # BATCH VALIDATION
    try:
        start_year, end_year = map(int, batch.split("-"))

        if end_year - start_year != 4 or start_year >= end_year:
            raise ValueError

    except (ValueError, AttributeError):
        flash("Please enter a valid four-year batch. Example: 2026-2030.")
        return redirect("/manage_student")

    # REQUIRED FIELD VALIDATION
    if not all([
        student_name,
        register_no,
        department,
        batch,
        section,
        email,
        phone,
        username,
        password
    ]):
        flash("Please fill in all required fields.")
        return redirect("/manage_student")

    if section not in ["A", "B", "C", "D"]:
        flash("Please select a valid section.")
        return redirect("/manage_student")

    if not tutor_same(department, tutor_data.get("department")):
        flash("You can add students only in your department.")
        return redirect("/manage_student")

    # DUPLICATE USERNAME
    if tutor_find("users", "username", username):
        flash("Username already exists.")
        return redirect("/manage_student")

    # DUPLICATE REGISTER NUMBER
    if tutor_find("students", "register_no", register_no):
        flash("Register number already exists.")
        return redirect("/manage_student")

    user_id = tutor_next_id("users", "id")
    student_id = tutor_next_id("students", "student_id")

    # CREATE USER
    db.collection("users").document(str(user_id)).set({
        "id": user_id,
        "username": username,
        "password": generate_password_hash(password),
        "role": "student",
        "full_name": student_name,
        "profile_photo": "",
        "email": email,
        "phone": phone
    })

    # CREATE STUDENT
    db.collection("students").document(str(student_id)).set({
        "student_id": student_id,
        "user_id": user_id,
        "student_name": student_name,
        "register_no": register_no,
        "department": department,
        "year": start_year,
        "batch": batch,
        "section": section,
        "email": email,
        "phone": phone,
        "profile_photo": ""
    })

    flash("Student created successfully.")
    return redirect("/manage_student")


# ============================================================
# DELETE STUDENT
# ============================================================

@app.route("/delete_student/<int:id>")
def delete_student(id):

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        return redirect("/manage_student")

    student = tutor_find("students", "student_id", id)

    if not student:
        flash("Student not found.")
        return redirect("/manage_student")

    if not tutor_same(
        student.get("department"),
        tutor_data.get("department")
    ):
        flash("You are not authorized to delete this student.")
        return redirect("/manage_student")

    db.collection("students").document(
        student["_doc_id"]
    ).delete()

    user = tutor_find("users", "id", student.get("user_id"))

    if user:
        tutor_ref("users", user).delete()

    flash("Student deleted successfully.")
    return redirect("/manage_student")


# ============================================================
# EDIT STUDENT
# ============================================================

@app.route("/edit_student/<int:id>")
def edit_student(id):

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        return redirect("/manage_student")

    student = tutor_find("students", "student_id", id)

    if not student:
        flash("Student not found.")
        return redirect("/manage_student")

    if not tutor_same(
        student.get("department"),
        tutor_data.get("department")
    ):
        flash("Unauthorized access.")
        return redirect("/manage_student")

    user = tutor_find("users", "id", student.get("user_id"))

    student_tuple = (
        student.get("student_id"),
        student.get("student_name", ""),
        student.get("register_no", ""),
        student.get("department", ""),
        student.get("batch", ""),
        student.get("email", ""),
        student.get("phone", ""),
        user.get("username", "") if user else "",
        student.get("section", "")
    )

    return render_template(
        "tutor/edit_student.html",
        student=student_tuple
    )


# ============================================================
# UPDATE STUDENT
# ============================================================

@app.route("/update_student/<int:id>", methods=["POST"])
def update_student(id):

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        return redirect("/manage_student")

    student = tutor_find("students", "student_id", id)

    if not student:
        flash("Student not found.")
        return redirect("/manage_student")

    if not tutor_same(
        student.get("department"),
        tutor_data.get("department")
    ):
        flash("Unauthorized access.")
        return redirect("/manage_student")

    student_name = request.form.get("student_name", "").strip()
    register_no = request.form.get("register_no", "").strip()
    department = request.form.get("department", "").strip()
    batch = request.form.get("batch", "").strip()
    section = request.form.get("section", "").strip().upper()
    email = request.form.get("email", "").strip()
    phone = request.form.get("phone", "").strip()
    username = request.form.get("username", "").strip()

    # BATCH VALIDATION
    try:
        start_year, end_year = map(int, batch.split("-"))

        if end_year - start_year != 4 or start_year >= end_year:
            raise ValueError

    except (ValueError, AttributeError):
        flash("Please enter a valid four-year batch.")
        return redirect(f"/edit_student/{id}")

    if not all([
        student_name,
        register_no,
        department,
        batch,
        section,
        email,
        phone,
        username
    ]):
        flash("Please fill in all required fields.")
        return redirect(f"/edit_student/{id}")

    if section not in ["A", "B", "C", "D"]:
        flash("Please select a valid section.")
        return redirect(f"/edit_student/{id}")

    if not tutor_same(department, tutor_data.get("department")):
        flash("You can update students only in your department.")
        return redirect(f"/edit_student/{id}")

    # DUPLICATE REGISTER NUMBER
    duplicate_reg = tutor_find("students", "register_no", register_no)

    if duplicate_reg and str(duplicate_reg.get("student_id")) != str(id):
        flash("Register number already exists.")
        return redirect(f"/edit_student/{id}")

    user = tutor_find("users", "id", student.get("user_id"))

    # DUPLICATE USERNAME
    duplicate_user = tutor_find("users", "username", username)

    if duplicate_user and (
        str(duplicate_user.get("id")) != str(student.get("user_id"))
    ):
        flash("Username already exists.")
        return redirect(f"/edit_student/{id}")

    # UPDATE STUDENT FIRESTORE DOCUMENT
    tutor_ref("students", student).update({
        "student_name": student_name,
        "register_no": register_no,
        "department": department,
        "year": start_year,
        "batch": batch,
        "section": section,
        "email": email,
        "phone": phone
    })

    # UPDATE USER DOCUMENT
    if user:
        tutor_ref("users", user).update({
            "username": username,
            "full_name": student_name,
            "email": email,
            "phone": phone
        })

    flash("Student updated successfully.")
    return redirect("/manage_student")

# ============================================================
# DOWNLOAD ALL TUTOR CERTIFICATES - GOOGLE DRIVE ZIP
# ============================================================


@app.route("/download_all_tutor")
def download_all_tutor():

    # =====================================================
    # LOGIN CHECK
    # =====================================================

    if session.get("role") != "tutor":
        return redirect("/")

    # Selected student name from dropdown
    search = request.args.get("student", "").strip()

    # =====================================================
    # TUTOR DETAILS
    # =====================================================

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor details not found.")
        return redirect("/tutor")

    # =====================================================
    # GET TUTOR STUDENTS
    # =====================================================

    students_data = tutor_get_students(
        tutor_data,
        use_year=True,
        use_section=False
    )

    # =====================================================
    # FILTER SELECTED STUDENT
    # =====================================================

    if search:

        students_data = [
            s for s in students_data
            if str(s.get("student_name", "")).strip().lower()
            == search.lower()
        ]

    # =====================================================
    # GET CERTIFICATES
    # =====================================================

    cert_records = tutor_get_certificates(students_data)

    files = []

    for item in cert_records:

        c = item["certificate"]
        s = item["student"]

        certificate_url = c.get("certificate_file", "")

        if certificate_url:

            files.append((
                s.get("student_name", "Student"),
                s.get("register_no", ""),
                c.get("certificate_title", "Certificate"),
                certificate_url
            ))

    if not files:
        flash("No certificates found.")
        return redirect("/tutor")

    # =====================================================
    # GOOGLE DRIVE DOWNLOAD
    # =====================================================

    from googleapiclient.http import MediaIoBaseDownload
    from drive_service import get_drive_service

    service = get_drive_service()

    temp = tempfile.NamedTemporaryFile(
        delete=False,
        suffix=".zip"
    )

    zip_path = temp.name
    temp.close()

    added_files = 0

    with zipfile.ZipFile(
        zip_path,
        "w",
        compression=zipfile.ZIP_DEFLATED
    ) as zipf:

        for student_name, register_no, title, url in files:

            try:

                # Extract Google Drive file ID
                match = re.search(r"/file/d/([^/]+)", url)

                if not match:
                    match = re.search(r"/d/([^/?]+)", url)

                if not match:
                    match = re.search(r"[?&]id=([^&]+)", url)

                if not match:
                    continue

                file_id = match.group(1)

                # Get Drive file information
                info = service.files().get(
                    fileId=file_id,
                    fields="id,name,mimeType"
                ).execute()

                original_name = info.get(
                    "name",
                    "certificate.pdf"
                )

                # Download from Google Drive
                request_drive = service.files().get_media(
                    fileId=file_id
                )

                stream = BytesIO()

                downloader = MediaIoBaseDownload(
                    stream,
                    request_drive
                )

                done = False

                while not done:
                    status, done = downloader.next_chunk()

                stream.seek(0)

                # Safe folder and file names
                safe_student = re.sub(
                    r'[<>:"/\\|?*]',
                    "_",
                    str(student_name)
                ).strip() or "Student"

                safe_register = re.sub(
                    r'[<>:"/\\|?*]',
                    "_",
                    str(register_no)
                ).strip()

                safe_filename = re.sub(
                    r'[<>:"/\\|?*]',
                    "_",
                    str(original_name)
                ).strip() or "certificate.pdf"

                folder = safe_student

                if safe_register:
                    folder += "_" + safe_register

                # Add certificate to ZIP
                zipf.writestr(
                    folder + "/" + safe_filename,
                    stream.read()
                )

                added_files += 1

            except Exception as e:

                print(
                    "SKIPPED DRIVE FILE:",
                    str(e)
                )

                continue

    # =====================================================
    # CHECK DOWNLOADED FILES
    # =====================================================

    if added_files == 0:

        try:
            os.remove(zip_path)
        except Exception:
            pass

        flash(
            "Google Drive certificates could not be downloaded."
        )

        return redirect("/tutor")

    # =====================================================
    # ZIP DOWNLOAD NAME
    # =====================================================

    if search:

        safe_search = re.sub(
            r'[<>:"/\\|?*]',
            "_",
            search
        ).strip()

        download_name = safe_search + "_Certificates.zip"

    else:

        download_name = "Tutor_Certificates.zip"

    # =====================================================
    # SEND ZIP FILE
    # =====================================================

    return send_file(
        zip_path,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/zip"
    )


# ============================================================
# TUTOR CERTIFICATE SEARCH
# ============================================================

@app.route("/search_certificate_tutor")
def search_certificate_tutor():

    if session.get("role") != "tutor":
        return ""

    search = request.args.get("search", "").strip()

    tutor_data = tutor_get_details()

    if not tutor_data:
        return ""

    # Original search uses year + section.
    students_data = tutor_get_students(
        tutor_data,
        use_year=True,
        use_section=True
    )

    cert_records = tutor_get_certificates(students_data)

    html = ""

    for item in cert_records:
        s = item["student"]
        c = item["certificate"]

        student_name = str(s.get("student_name", ""))
        certificate_title = str(c.get("certificate_title", ""))

        if search.lower() not in student_name.lower() and (
            search.lower() not in certificate_title.lower()
        ):
            continue

        achievement = c.get("achievement", "")

        if achievement == "Winner":
            badge = '<span class="badge bg-success">🏆 Winner</span>'
        elif achievement == "Runner":
            badge = '<span class="badge bg-warning text-dark">🥈 Runner</span>'
        elif achievement == "Participated":
            badge = '<span class="badge bg-primary">🎖 Participated</span>'
        else:
            badge = '<span class="badge bg-secondary">📜 Others</span>'

        upload_date = c.get("upload_date", "")

        html += f"""
        <tr>
            <td>{student_name}</td>
            <td>{s.get("department", "")}</td>
            <td>{s.get("year", "")}</td>
            <td>{certificate_title}</td>
            <td>{item["category"]}</td>
            <td>{badge}</td>
            <td>{upload_date}</td>
            <td>
                <a href="/view/{c.get("certificate_file", "")}"
                   class="btn btn-primary btn-sm">View</a>
            </td>
            <td>
                <a href="/download/{c.get("certificate_file", "")}"
                   class="btn btn-success btn-sm">Download</a>
            </td>
            <td>
                <form method="POST"
                      action="/delete_certificate/{c.get("certificate_file", "")}"
                      onsubmit="return confirm('Delete this certificate?')">
                    <button type="submit"
                            class="btn btn-danger btn-sm">
                        Delete
                    </button>
                </form>
            </td>
        </tr>
        """

    return html


# ============================================================
# UPLOAD TUTOR PROFILE PHOTO
# ============================================================

@app.route("/upload_tutor_photo", methods=["POST"])
def upload_tutor_photo():

    if session.get("role") != "tutor":
        return redirect("/")

    file = request.files.get("profile_photo")

    if not file or file.filename == "":
        flash("Please select a photo")
        return redirect("/tutor_profile")

    filename = secure_filename(file.filename)

    file.save(
        os.path.join(app.config["PROFILE_FOLDER"], filename)
    )

    tutor_data = tutor_get_details()

    if tutor_data:
        tutor_ref("tutors", tutor_data).update({
            "profile_photo": filename
        })

    user = tutor_find("users", "id", session.get("user_id"))

    if user:
        tutor_ref("users", user).update({
            "profile_photo": filename
        })

    flash("Profile Photo Updated Successfully")
    return redirect("/tutor_profile")


# ============================================================
# CERTIFICATE CATEGORIES
# ============================================================


@app.route("/certificate_categories")
def certificate_categories():

    if session.get("role") != "tutor":
        return redirect("/")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor not assigned.")
        return redirect("/tutor")

    students_data = tutor_get_students(
        tutor_data,
        use_year=True,
        use_section=True
    )

    student_ids = {
        str(s.get("student_id")) for s in students_data
    }

    counts = {}

    for cert in tutor_all("certificates"):
        sid = str(cert.get("student_id"))

        if sid in student_ids:
            cid = str(cert.get("category_id"))
            counts[cid] = counts.get(cid, 0) + 1

    categories = []

    for category in tutor_all("certificate_categories"):
        cid = str(category.get("category_id"))

        categories.append((
            category.get("category_id"),
            category.get("category_name", ""),
            counts.get(cid, 0)
        ))

    categories.sort(key=lambda x: str(x[1]).lower())

    return render_template(
        "tutor/certificate_categories.html",
        categories=categories
    )

# ============================================================
# IMPORT STUDENTS FROM EXCEL
# ============================================================


@app.route("/upload_students", methods=["POST"])
def upload_students():

    if session.get("role") != "tutor":
        return redirect("/")

    file = request.files.get("excel_file")

    if not file or file.filename == "":
        flash("Please select an Excel file")
        return redirect("/manage_student")

    if not file.filename.lower().endswith(".xlsx"):
        flash("Please upload only .xlsx file")
        return redirect("/manage_student")

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor not assigned.")
        return redirect("/manage_student")

    filename = secure_filename(file.filename)
    filepath = os.path.join(UPLOAD_FOLDER, filename)
    file.save(filepath)

    try:
        df = pd.read_excel(
            filepath,
            sheet_name="studentss",
            engine="openpyxl"
        )

        # Required Excel columns
        required_columns = [
            "Username",
            "Password",
            "Register Number",
            "Student Name",
            "Department",
            "Section",
            "Email Address",
            "Phone Number"
        ]

        missing = [
            col for col in required_columns
            if col not in df.columns
        ]

        # Support Batch column, or old Year column
        if "Batch" in df.columns:
            batch_column = "Batch"
        elif "Year" in df.columns:
            batch_column = "Year"
        else:
            missing.append("Batch")

        if missing:
            flash("Excel columns missing: " + ", ".join(missing))
            return redirect("/manage_student")

        imported = 0
        skipped = 0

        for _, row in df.iterrows():

            def clean_value(value):
                if pd.isna(value):
                    return ""
                return str(value).strip()

            username = clean_value(row["Username"])
            password = clean_value(row["Password"])
            register_no = clean_value(row["Register Number"])
            student_name = clean_value(row["Student Name"])
            department = clean_value(row["Department"])
            section = clean_value(row["Section"]).upper()
            email = clean_value(row["Email Address"])
            phone = clean_value(row["Phone Number"])
            batch = clean_value(row[batch_column])

            # Skip incomplete rows
            if not all([
                username,
                password,
                register_no,
                student_name,
                department,
                batch,
                section,
                email,
                phone
            ]):
                skipped += 1
                continue

            # Validate batch format
            try:
                start_year, end_year = map(int, batch.split("-"))

                if (
                    len(batch.split("-")) != 2
                    or end_year - start_year != 4
                ):
                    skipped += 1
                    continue

            except (ValueError, TypeError):
                skipped += 1
                continue

            # Validate section
            if section not in ["A", "B", "C", "D"]:
                skipped += 1
                continue

            # Tutor department validation
            if not tutor_same(
                department,
                tutor_data.get("department")
            ):
                skipped += 1
                continue

            # Duplicate register number check
            existing_student = tutor_find(
                "students",
                "register_no",
                register_no
            )

            if existing_student:
                skipped += 1
                continue

            # Duplicate username check
            user = tutor_find(
                "users",
                "username",
                username
            )

            if user:
                skipped += 1
                continue

            # Create user
            user_id = tutor_next_id("users", "id")

            db.collection("users").document(
                str(user_id)
            ).set({
                "id": user_id,
                "username": username,
                "password": generate_password_hash(password),
                "role": "student",
                "full_name": student_name,
                "profile_photo": "",
                "email": email,
                "phone": phone
            })

            # Create student
            student_id = tutor_next_id(
                "students",
                "student_id"
            )

            db.collection("students").document(
                str(student_id)
            ).set({
                "student_id": student_id,
                "user_id": user_id,
                "register_no": register_no,
                "student_name": student_name,
                "department": department,

                # Batch and Section
                "batch": batch,
                "year": start_year,
                "section": section,

                "email": email,
                "phone": phone,
                "profile_photo": ""
            })

            imported += 1

        flash(
            f"Import completed! Imported: {imported}, Skipped: {skipped}"
        )

    except Exception as e:
        print("UPLOAD STUDENTS ERROR:", str(e))
        flash("Unable to import students. Check Excel file format.")

    return redirect("/manage_student")
# ============================================================
# DOWNLOAD SAMPLE EXCEL - NO DATABASE
# ============================================================

@app.route("/download_sample_excel")
def download_sample_excel():

    sample_path = os.path.join(
        app.root_path, "static", "sample"
    )

    return send_from_directory(
        sample_path,
        "sample_certificate.xlsx",
        as_attachment=True
    )
# ============================================================
# EXPORT ZIP - LOCAL CERTIFICATE FILES
# ============================================================

@app.route("/export_zip")
def export_zip():

    if session.get("role") != "tutor":
        return redirect("/")

    student_name = request.args.get(
        "student_name", ""
    ).strip()

    tutor_data = tutor_get_details()

    if not tutor_data:
        flash("Tutor not assigned.")
        return redirect("/tutor")

    students_data = tutor_get_students(
        tutor_data,
        use_year=True,
        use_section=True
    )

    if student_name:
        students_data = [
            s for s in students_data
            if student_name.lower() in str(
                s.get("student_name", "")
            ).lower()
        ]

    cert_records = tutor_get_certificates(students_data)

    cert_folder = os.path.join(
        app.root_path,
        "static",
        "uploads",
        "certificates"
    )

    temp_zip = tempfile.NamedTemporaryFile(
        delete=False, suffix=".zip"
    )

    zip_path = temp_zip.name
    temp_zip.close()

    added_files = 0

    with zipfile.ZipFile(
        zip_path, "w", zipfile.ZIP_DEFLATED
    ) as zipf:

        for item in cert_records:
            certificate_file = item["certificate"].get(
                "certificate_file"
            )

            if not certificate_file:
                continue

            # This ZIP route handles local files only.
            if certificate_file.startswith("http://") or (
                certificate_file.startswith("https://")
            ):
                continue

            safe_file = os.path.basename(certificate_file)
            file_path = os.path.join(cert_folder, safe_file)

            if os.path.isfile(file_path):
                zipf.write(
                    file_path,
                    arcname=safe_file
                )
                added_files += 1

    if added_files == 0:
        try:
            os.remove(zip_path)
        except Exception:
            pass

        flash("Certificate files not found.")
        return redirect("/tutor")

    zip_name = (
        student_name.replace(" ", "_") + "_Certificates.zip"
        if student_name else "Certificates.zip"
    )

    return send_file(
        zip_path,
        as_attachment=True,
        download_name=zip_name,
        mimetype="application/zip"
    )


# ============================================================
# DELETE CERTIFICATE - STUDENT / TUTOR
# ============================================================

@app.route(
    "/delete_certificate/<path:filename>",
    methods=["POST"]
)
def delete_certificate(filename):

    role = session.get("role")

    if role not in ["student", "tutor"]:
        flash("Unauthorized access.")
        return redirect("/")

    try:
        certificate = None

        for cert in tutor_all("certificates"):
            if str(cert.get("certificate_file", "")) == str(filename):
                certificate = cert
                break

        if not certificate:
            flash("Certificate not found.")
            return redirect(
                "/student" if role == "student" else "/tutor"
            )

        student = tutor_find(
            "students",
            "student_id",
            certificate.get("student_id")
        )

        if not student:
            flash("Student record not found.")
            return redirect("/tutor")

        # Student can delete only their own certificate.
        if role == "student":
            if str(student.get("user_id")) != str(
                session.get("user_id")
            ):
                flash("Unauthorized access.")
                return redirect("/student")

        # Tutor must belong to the student's department/year/section.
        if role == "tutor":
            tutor_data = tutor_get_details()

            if not tutor_data:
                flash("Tutor not found.")
                return redirect("/tutor")

            if not tutor_same(
                tutor_data.get("department"),
                student.get("department")
            ):
                flash("You are not authorized to delete this certificate.")
                return redirect("/tutor")

            tutor_year = tutor_data.get("class_year")
            student_year = student.get("year")

            if tutor_year and str(tutor_year).lower() != "all":
                if not tutor_same(tutor_year, student_year):
                    flash("You are not authorized to delete this certificate.")
                    return redirect("/tutor")

            tutor_section = tutor_data.get("section")

            if tutor_section and str(tutor_section).lower() != "all":
                if not tutor_same(
                    tutor_section, student.get("section")
                ):
                    flash("You are not authorized to delete this certificate.")
                    return redirect("/tutor")

        # Delete Google Drive file when the certificate URL is a Drive link.
        certificate_file = certificate.get("certificate_file", "")

        if certificate_file.startswith("http://") or (
            certificate_file.startswith("https://")
        ):
            if "drive.google.com" in certificate_file or (
                "drive.usercontent.google.com" in certificate_file
            ):
                match = re.search(
                    r"/file/d/([^/]+)", certificate_file
                )

                if not match:
                    match = re.search(
                        r"[?&]id=([^&]+)", certificate_file
                    )

                if match:
                    file_id = match.group(1)

                    try:
                        from drive_service import get_drive_service
                        service = get_drive_service()

                        service.files().delete(
                            fileId=file_id
                        ).execute()

                    except Exception as e:
                        print("GOOGLE DRIVE DELETE ERROR:", str(e))
                        flash(
                            "Unable to delete certificate from Google Drive."
                        )
                        return redirect(
                            "/student" if role == "student" else "/tutor"
                        )

        tutor_ref("certificates", certificate).delete()

        flash("Certificate deleted successfully.")

        return redirect(
            "/student" if role == "student" else "/tutor"
        )

    except Exception as e:
        print("DELETE CERTIFICATE ERROR:", str(e))
        flash("Unable to delete certificate.")

        return redirect(
            "/student" if role == "student" else "/tutor"
        )


# ==========================
# HOD Dashboard
# ==========================


# ============================================================
# HOD SECTION - FIRESTORE VERSION
# ============================================================

from werkzeug.security import generate_password_hash
from datetime import datetime
from io import BytesIO
import os
import tempfile
import zipfile
import re


# ============================================================
# FIRESTORE HELPER FUNCTIONS
# ============================================================

def fs_rows(collection_name):
    return [
        doc.to_dict()
        for doc in db.collection(collection_name).stream()
    ]


def fs_same(value1, value2):
    return str(value1) == str(value2)


def fs_find_by_field(collection_name, field, value):
    docs = db.collection(collection_name).stream()

    for doc in docs:
        data = doc.to_dict()

        if fs_same(data.get(field), value):
            return doc

    return None


def fs_find_user(user_id):
    docs = db.collection("users").stream()

    for doc in docs:
        data = doc.to_dict()

        if fs_same(data.get("id"), user_id) or fs_same(doc.id, user_id):
            return doc

    return None


def fs_find_hod(user_id):
    docs = db.collection("hods").stream()

    for doc in docs:
        data = doc.to_dict()

        if fs_same(data.get("user_id"), user_id):
            return doc

    return None


def fs_find_hod_department(user_id):
    hod_doc = fs_find_hod(user_id)

    if not hod_doc:
        return None

    return hod_doc.to_dict().get("department")


def fs_next_id(collection_name, field_name):
    highest_id = 0

    for doc in db.collection(collection_name).stream():
        value = doc.to_dict().get(field_name, 0)

        try:
            highest_id = max(highest_id, int(value))
        except (ValueError, TypeError):
            continue

    return highest_id + 1


def fs_date_sort(value):
    if isinstance(value, datetime):
        return value.timestamp()

    if hasattr(value, "timestamp"):
        try:
            return value.timestamp()
        except Exception:
            pass

    if value is None:
        return 0

    try:
        return datetime.fromisoformat(str(value)).timestamp()
    except Exception:
        return str(value)


def fs_get_category_name(category_id):
    category_doc = fs_find_by_field(
        "certificate_categories",
        "category_id",
        category_id
    )

    if not category_doc:
        return ""

    return category_doc.to_dict().get("category_name", "")


def fs_get_student(student_id):
    student_doc = fs_find_by_field(
        "students",
        "student_id",
        student_id
    )

    if not student_doc:
        return None

    return student_doc.to_dict()


def fs_get_hod_profile_data(user_id):
    hod_doc = fs_find_hod(user_id)
    user_doc = fs_find_user(user_id)

    if not hod_doc or not user_doc:
        return None, None, None

    return (
        hod_doc,
        hod_doc.to_dict(),
        user_doc.to_dict()
    )


def fs_department_certificates(department):
    result = []

    for certificate in fs_rows("certificates"):

        student = fs_get_student(
            certificate.get("student_id")
        )

        if not student:
            continue

        if not fs_same(
            student.get("department"),
            department
        ):
            continue

        category_name = fs_get_category_name(
            certificate.get("category_id")
        )

        result.append((certificate, student, category_name))

    return result


# ============================================================
# HOD DASHBOARD
# ============================================================


@app.route("/hod")
def hod():

    if session.get("role") != "hod":
        return redirect("/")

    user_id = session.get("user_id")

    hod_doc, hod_data, user_data = fs_get_hod_profile_data(user_id)

    if not hod_data:
        flash("HOD not found")
        return redirect("/")

    department = str(hod_data.get("department") or "").strip()

    hod = (
        hod_data.get("hod_name"),
        department,
        user_data.get("profile_photo", "")
    )

    # ================= DEPARTMENT STUDENTS =================

    students_data = [
        student for student in fs_rows("students")
        if fs_same(student.get("department"), department)
    ]

    # ================= DEPARTMENT TUTORS =================

    tutors_data = [
        tutor for tutor in fs_rows("tutors")
        if fs_same(tutor.get("department"), department)
    ]

    # ================= DEPARTMENT CERTIFICATES =================

    certificate_data = fs_department_certificates(department)

    # ================= TOTAL COUNTS =================

    total_students = len(students_data)
    total_tutors = len(tutors_data)
    total_certificates = len(certificate_data)

    # ================= STUDENT DETAILS =================

    students = []

    for student in students_data:

        student_id = student.get("student_id")

        student_certificates = [
            certificate
            for certificate, cert_student, category_name in certificate_data
            if fs_same(cert_student.get("student_id"), student_id)
        ]

        first_certificate = (
            student_certificates[0]
            if student_certificates
            else {}
        )

        students.append((
            student.get("student_id"),
            student.get("register_no", ""),
            student.get("student_name", ""),
            student.get("department", ""),
            student.get("batch") or "-",
            student.get("email", ""),
            student.get("profile_photo", ""),
            first_certificate.get("certificate_file", "")
        ))

    students.sort(
        key=lambda x: str(x[2] or "").lower()
    )

    # ================= TUTOR DETAILS =================

    tutors = [
        (
            tutor.get("tutor_name", ""),
            tutor.get("department", ""),
            tutor.get("class_year", ""),
            tutor.get("section", ""),
            tutor.get("email", ""),
            tutor.get("profile_photo", "")
        )
        for tutor in tutors_data
    ]

    tutors.sort(
        key=lambda x: str(x[0] or "").lower()
    )

    # ================= ALL CERTIFICATE DETAILS =================

    certificates = []

    for certificate, student, category_name in certificate_data:

        certificates.append((
            student.get("student_name", ""),
            student.get("department", ""),
            student.get("batch") or "-",
            certificate.get("certificate_title", ""),
            category_name or "Unknown",
            certificate.get("certificate_file", ""),
            str(certificate.get("upload_date") or ""),
            certificate.get("participation_type") or "-",
            certificate.get("achievement") or "-",
            student.get("register_no", ""),
            student.get("section") or "-"
        ))

    certificates.sort(
        key=lambda x: fs_date_sort(x[6]),
        reverse=True
    )

    # ================= BATCH → SECTION → STUDENT → CERTIFICATES =================

    batch_groups = {}

    for student in students_data:

        batch = str(student.get("batch") or "Unknown Batch").strip()
        section = str(student.get("section") or "No Section").strip()

        student_id = student.get("student_id")

        # Find this student's certificates
        student_certificate_list = []

        for certificate, cert_student, category_name in certificate_data:

            if fs_same(cert_student.get("student_id"), student_id):

                student_certificate_list.append({
                    "certificate_title": certificate.get("certificate_title", ""),
                    "category": category_name or "Unknown",
                    "participation_type": certificate.get("participation_type") or "-",
                    "achievement": certificate.get("achievement") or "-",
                    "upload_date": str(certificate.get("upload_date") or ""),
                    "certificate_file": certificate.get("certificate_file", ""),
                    "student_name": student.get("student_name", ""),
                    "register_no": student.get("register_no", ""),
                    "department": student.get("department", ""),
                    "batch": batch,
                    "section": section
                })

        # Sort student's certificates by date
        student_certificate_list.sort(
            key=lambda x: fs_date_sort(x["upload_date"]),
            reverse=True
        )

        student_info = {
            "student_id": student_id,
            "student_name": student.get("student_name", ""),
            "register_no": student.get("register_no", ""),
            "department": student.get("department", ""),
            "batch": batch,
            "section": section,
            "email": student.get("email", ""),
            "profile_photo": student.get("profile_photo", ""),
            "total_certificates": len(student_certificate_list),
            "certificates": student_certificate_list
        }

        if batch not in batch_groups:
            batch_groups[batch] = {}

        if section not in batch_groups[batch]:
            batch_groups[batch][section] = []

        batch_groups[batch][section].append(student_info)

    # ================= SORT BATCHES AND SECTIONS =================

    batch_hierarchy = []

    for batch_name in sorted(batch_groups.keys(), key=lambda x: x.lower()):

        section_list = []

        for section_name in sorted(
            batch_groups[batch_name].keys(),
            key=lambda x: x.lower()
        ):

            section_students = sorted(
                batch_groups[batch_name][section_name],
                key=lambda x: str(x["student_name"] or "").lower()
            )

            section_list.append({
                "section": section_name,
                "total_students": len(section_students),
                "students": section_students
            })

        batch_hierarchy.append({
            "batch": batch_name,
            "total_sections": len(section_list),
            "total_students": sum(
                section["total_students"] for section in section_list
            ),
            "sections": section_list
        })

    # ================= RENDER DASHBOARD =================

    return render_template(
        "hod/dashboard.html",
        hod=hod,
        total_students=total_students,
        total_tutors=total_tutors,
        total_certificates=total_certificates,
        students=students,
        tutors=tutors,
        certificates=certificates,
        batch_hierarchy=batch_hierarchy
    )

#==============================================================

# =========================================================
# GET GOOGLE DRIVE FILE ID
# =========================================================

def hod_get_drive_file_info(file_value):

    if isinstance(file_value, dict):

        file_id = file_value.get("id", "")
        file_url = file_value.get("url", "")
        file_name = file_value.get("name", "certificate")

    else:

        file_value = str(file_value or "").strip()

        file_id = ""
        file_url = file_value
        file_name = "certificate"

        if "drive.google.com" in file_value:

            match = re.search(
                r"/d/([a-zA-Z0-9_-]+)",
                file_value
            )

            if match:
                file_id = match.group(1)

            if not file_id:
                match = re.search(
                    r"[?&]id=([a-zA-Z0-9_-]+)",
                    file_value
                )

                if match:
                    file_id = match.group(1)

        else:
            file_id = file_value

    return file_id, file_url, file_name


# =========================================================
# HOD VIEW STUDENT CERTIFICATES
# =========================================================


@app.route("/hod_student_certificates/<register_no>")
def hod_student_certificates(register_no):

    if session.get("role") != "hod":
        return redirect("/")

    user_id = session.get("user_id")

    hod_doc, hod_data, user_data = fs_get_hod_profile_data(user_id)

    if not hod_data:
        flash("HOD not found")
        return redirect("/")

    department = hod_data.get("department")

    # Find student
    student_doc = fs_find_by_field(
        "students",
        "register_no",
        register_no
    )

    if not student_doc:
        flash("Student not found")
        return redirect("/hod")

    student = student_doc.to_dict()

    # Department security
    if not fs_same(student.get("department"), department):
        flash("Unauthorized access")
        return redirect("/hod")

    student_id = student.get("student_id")

    # Get student's certificates
    department_certificates = fs_department_certificates(department)

    for certificate, cert_student, category_name in department_certificates:

        if fs_same(cert_student.get("student_id"), student_id):

            file_value = certificate.get("certificate_file")

            if isinstance(file_value, dict):
                file_value = (
                    file_value.get("id")
                    or file_value.get("url")
                )

            if file_value:
                return redirect(
                    url_for("view", filename=file_value)
                )

    flash("No certificates found for this student.")
    return redirect("/hod")

# =========================================================
# HOD DOWNLOAD ONE STUDENT CERTIFICATES AS ZIP
# =========================================================


@app.route("/hod_download_student_certificates/<register_no>")
def hod_download_student_certificates(register_no):

    if session.get("role") != "hod":
        return redirect("/")

    user_id = session.get("user_id")
    hod_doc, hod_data, user_data = fs_get_hod_profile_data(user_id)

    if not hod_data:
        flash("HOD not found")
        return redirect("/")

    department = hod_data.get("department")

    student_doc = fs_find_by_field(
        "students",
        "register_no",
        register_no
    )

    if not student_doc:
        flash("Student not found")
        return redirect("/hod")

    student = student_doc.to_dict()

    # Department security check
    if not fs_same(student.get("department"), department):
        flash("You are not authorized to download these certificates.")
        return redirect("/hod")

    student_id = student.get("student_id")

    # Get only this student's certificates
    department_certificates = fs_department_certificates(department)

    student_certificates = []

    for certificate, cert_student, category_name in department_certificates:
        if fs_same(cert_student.get("student_id"), student_id):
            student_certificates.append(certificate)

    if not student_certificates:
        flash("No certificates found for this student.")
        return redirect("/hod")

    try:
        service = get_drive_service()
        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(
            zip_buffer,
            "w",
            zipfile.ZIP_DEFLATED
        ) as zip_file:

            downloaded_count = 0

            for index, certificate in enumerate(student_certificates, start=1):

                file_value = certificate.get("certificate_file")

                file_id, file_url, file_name = hod_get_drive_file_info(
                    file_value
                )

                if not file_id:
                    print("HOD DOWNLOAD: Drive file ID missing:", file_value)
                    continue

                request = service.files().get_media(fileId=file_id)

                file_buffer = io.BytesIO()

                downloader = MediaIoBaseDownload(
                    file_buffer,
                    request
                )

                done = False

                while not done:
                    status, done = downloader.next_chunk()

                file_buffer.seek(0)

                safe_name = re.sub(
                    r'[\\/*?:"<>|]',
                    "_",
                    str(file_name or "certificate")
                )

                if safe_name == "certificate":
                    safe_name = (
                        certificate.get("certificate_title")
                        or f"certificate_{index}"
                    )

                safe_name = re.sub(
                    r'[\\/*?:"<>|]',
                    "_",
                    str(safe_name)
                )

                if not safe_name.lower().endswith(
                    (".pdf", ".jpg", ".jpeg", ".png")
                ):
                    safe_name += ".pdf"

                zip_file.writestr(
                    f"{index}_{safe_name}",
                    file_buffer.getvalue()
                )

                downloaded_count += 1

        if downloaded_count == 0:
            flash("No downloadable Google Drive files found. Check Drive file IDs.")
            return redirect("/hod")

        zip_buffer.seek(0)

        safe_register = re.sub(
            r'[^a-zA-Z0-9_-]',
            "_",
            str(register_no)
        )

        return send_file(
            zip_buffer,
            mimetype="application/zip",
            as_attachment=True,
            download_name=f"{safe_register}_certificates.zip"
        )

    except Exception as e:
        print("HOD CERTIFICATE DOWNLOAD ERROR:", str(e))
        flash("Download failed. Please check the server logs.")
        return redirect("/hod")


# ============================================================
# HOD PROFILE
# ============================================================

@app.route("/hod_profile")
def hod_profile():

    if session.get("role") != "hod":
        return redirect("/")

    hod_doc, hod_data, user_data = fs_get_hod_profile_data(
        session.get("user_id")
    )

    hod = None

    if hod_data and user_data:
        hod = (
            hod_data.get("hod_id"),
            hod_data.get("hod_name"),
            hod_data.get("department"),
            hod_data.get("email"),
            hod_data.get("phone"),
            user_data.get("username"),
            user_data.get("profile_photo")
        )

    return render_template(
        "hod/profile.html",
        hod=hod
    )


# ============================================================
# UPDATE HOD PROFILE
# ============================================================

@app.route("/update_hod_profile", methods=["POST"])
def update_hod_profile():

    if session.get("role") != "hod":
        return redirect("/")

    user_id = session.get("user_id")

    name = request.form["name"]
    email = request.form["email"]
    phone = request.form["phone"]

    profile_photo = None

    upload_folder = os.path.join(
        "static",
        "uploads",
        "profile"
    )

    os.makedirs(upload_folder, exist_ok=True)

    if "profile_photo" in request.files:

        file = request.files["profile_photo"]

        if file.filename != "":
            filename = secure_filename(file.filename)

            file.save(
                os.path.join(upload_folder, filename)
            )

            profile_photo = filename

    hod_doc = fs_find_hod(user_id)

    if hod_doc:
        hod_doc.reference.update({
            "hod_name": name,
            "email": email,
            "phone": phone
        })

    if profile_photo:

        user_doc = fs_find_user(user_id)

        if user_doc:
            user_doc.reference.update({
                "profile_photo": profile_photo
            })

        if hod_doc:
            hod_doc.reference.update({
                "profile_photo": profile_photo
            })

    flash("Profile Updated Successfully")

    return redirect("/hod_profile")


# ============================================================
# HOD REPORTS
# ============================================================


# ============================================================
# HOD REPORTS
# ============================================================


# ============================================================
# HOD REPORTS - FIRESTORE (BATCH WISE)
# ============================================================


@app.route("/hod_reports")
def hod_reports():

    if session.get("role") != "hod":
        return redirect("/")

    user_id = session.get("user_id")

    hod_doc, hod_data, user_data = fs_get_hod_profile_data(user_id)

    if not hod_data:
        flash("HOD not assigned.")
        return redirect("/hod")

    department = hod_data.get("department")

    hod = (
        hod_data.get("hod_name"),
        department,
        user_data.get("profile_photo", "")
    )

    # =========================================
    # GET STUDENTS FROM FIRESTORE
    # =========================================

    students_data = [
        student for student in fs_rows("students")
        if fs_same(student.get("department"), department)
    ]

    # =========================================
    # GET CERTIFICATES
    # =========================================

    certificate_data = fs_department_certificates(department)

    total_students = len(students_data)
    total_certificates = len(certificate_data)

    # =========================================
    # DEPARTMENT REPORT
    # =========================================

    department_report = []

    if students_data:
        department_report.append((
            department,
            total_students
        ))

    # =========================================
    # BATCH REPORT
    # =========================================

    batch_counts = {}

    for student in students_data:

        batch = str(student.get("batch") or "").strip()

        if not batch:
            batch = "Not Assigned"

        batch_counts[batch] = (
            batch_counts.get(batch, 0) + 1
        )

    batch_report = [
        (batch, count)
        for batch, count in batch_counts.items()
    ]

    batch_report.sort(
        key=lambda x: (
            x[0] == "Not Assigned",
            str(x[0]).lower()
        )
    )

    # =========================================
    # CATEGORY REPORT
    # =========================================

    category_counts = {}

    for certificate, student, category_name in certificate_data:

        category_name = category_name or "Unknown"

        category_counts[category_name] = (
            category_counts.get(category_name, 0) + 1
        )

    category_report = [
        (category, count)
        for category, count in category_counts.items()
    ]

    category_report.sort(
        key=lambda x: str(x[0]).lower()
    )

    # =========================================
    # CERTIFICATE REPORT
    #
    # 0 Register No
    # 1 Student Name
    # 2 Department
    # 3 Batch
    # 4 Certificate
    # 5 Category
    # 6 Achievement
    # 7 Certificate File
    # 8 Upload Date
    # 9 Participation Type
    # =========================================

    certificates = []

    for certificate, student, category_name in certificate_data:

        batch = str(student.get("batch") or "").strip()

        if not batch:
            batch = "Not Assigned"

        certificates.append((

            student.get("register_no", ""),

            student.get("student_name", ""),

            student.get("department", ""),

            batch,

            certificate.get("certificate_title", ""),

            category_name,

            certificate.get("achievement", ""),

            certificate.get("certificate_file", ""),

            certificate.get("upload_date", ""),

            certificate.get("participation_type") or "-"

        ))

    # =========================================
    # SORT BY UPLOAD DATE
    # =========================================

    certificates.sort(
        key=lambda x: fs_date_sort(x[8]),
        reverse=True
    )

    print("====================================")
    print("HOD REPORT")
    print("DEPARTMENT:", department)
    print("TOTAL STUDENTS:", total_students)
    print("TOTAL CERTIFICATES:", total_certificates)
    print("BATCH REPORT:", batch_report)
    print("====================================")

    return render_template(
        "hod/report.html",
        hod=hod,
        department=department,
        total_students=total_students,
        total_certificates=total_certificates,
        department_report=department_report,
        batch_report=batch_report,
        category_report=category_report,
        certificates=certificates
    )

# ============================================================
# HOD EXPORT PDF - BATCH WISE
# ============================================================

@app.route("/hod_export_pdf")
def hod_export_pdf():

    if session.get("role") != "hod":
        return redirect("/")

    department = fs_find_hod_department(
        session.get("user_id")
    )

    if not department:
        flash("HOD not assigned.")
        return redirect("/hod")

    certificate_data = fs_department_certificates(department)

    records = []

    for certificate, student, category_name in certificate_data:

        records.append((

            student.get("register_no", ""),

            student.get("student_name", ""),

            student.get("department", ""),

            student.get("batch") or "Not Assigned",

            certificate.get("certificate_title", ""),

            category_name,

            certificate.get("achievement", ""),

            certificate.get("upload_date", "")

        ))

    records.sort(
        key=lambda x: str(x[1] or "").lower()
    )

    buffer = BytesIO()

    pdf = canvas.Canvas(
        buffer,
        pagesize=letter
    )

    width, height = letter

    y = height - 40

    pdf.setTitle("HOD Certificate Report")

    pdf.setFont("Helvetica-Bold", 16)

    pdf.drawCentredString(
        width / 2,
        y,
        "HOD Certificate Report"
    )

    y -= 30

    pdf.setFont("Helvetica", 10)

    pdf.drawString(
        30,
        y,
        f"Department: {department}"
    )

    y -= 25

    # =========================================
    # PDF TABLE HEADER
    # =========================================

    def draw_hod_pdf_header():

        nonlocal y

        pdf.setFont("Helvetica-Bold", 8)

        pdf.drawString(20, y, "Reg No")
        pdf.drawString(90, y, "Student")
        pdf.drawString(175, y, "Dept")
        pdf.drawString(225, y, "Batch")
        pdf.drawString(290, y, "Certificate")
        pdf.drawString(430, y, "Category")
        pdf.drawString(515, y, "Date")

        y -= 18

        pdf.line(20, y, width - 20, y)

        y -= 15

        pdf.setFont("Helvetica", 8)

    draw_hod_pdf_header()

    # =========================================
    # PDF RECORDS
    # =========================================

    for row in records:

        if y < 45:

            pdf.showPage()

            y = height - 40

            draw_hod_pdf_header()

        date_value = row[7]

        if hasattr(date_value, "strftime"):
            date_value = date_value.strftime("%d-%m-%Y")

        else:
            date_value = str(date_value or "")

        pdf.drawString(20, y, str(row[0] or "")[:12])
        pdf.drawString(90, y, str(row[1] or "")[:15])
        pdf.drawString(175, y, str(row[2] or "")[:8])
        pdf.drawString(225, y, str(row[3] or "")[:12])
        pdf.drawString(290, y, str(row[4] or "")[:22])
        pdf.drawString(430, y, str(row[5] or "")[:12])
        pdf.drawString(515, y, date_value[:12])

        y -= 18

    if not records:
        pdf.drawString(30, y, "No certificate records found.")

    pdf.save()

    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="HOD_Report.pdf",
        mimetype="application/pdf"
    )


# ============================================================
# HOD EXPORT EXCEL - BATCH WISE
# ============================================================

@app.route("/hod_export_excel")
def hod_export_excel():

    if session.get("role") != "hod":
        return redirect("/")

    department = fs_find_hod_department(
        session.get("user_id")
    )

    if not department:
        flash("HOD not assigned.")
        return redirect("/hod")

    # =========================================
    # GET CERTIFICATES
    # =========================================

    certificate_data = fs_department_certificates(department)

    records = []

    for certificate, student, category_name in certificate_data:

        records.append((

            student.get("register_no", ""),

            student.get("student_name", ""),

            student.get("department", ""),

            student.get("batch") or "Not Assigned",

            certificate.get("certificate_title", ""),

            category_name,

            certificate.get("achievement", ""),

            certificate.get("upload_date", "")

        ))

    records.sort(
        key=lambda x: str(x[1] or "").lower()
    )

    # =========================================
    # CREATE EXCEL
    # =========================================

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = "HOD Report"

    sheet.append([
        "Register No",
        "Student Name",
        "Department",
        "Batch",
        "Certificate",
        "Category",
        "Achievement",
        "Upload Date"
    ])

    # =========================================
    # INSERT DATA - TIMEZONE SAFE
    # =========================================

    for row in records:

        clean_row = []

        for value in row:

            if hasattr(value, "tzinfo") and hasattr(value, "strftime"):

                if value.tzinfo is not None:
                    value = value.replace(tzinfo=None)

                value = value.strftime("%d-%m-%Y %H:%M:%S")

            elif hasattr(value, "strftime"):

                value = value.strftime("%d-%m-%Y")

            elif value is None:

                value = ""

            else:

                value = str(value)

            clean_row.append(value)

        sheet.append(clean_row)

    # =========================================
    # COLUMN WIDTH
    # =========================================

    column_widths = {
        "A": 18,
        "B": 25,
        "C": 18,
        "D": 18,
        "E": 30,
        "F": 22,
        "G": 22,
        "H": 22
    }

    for column, width in column_widths.items():
        sheet.column_dimensions[column].width = width

    sheet.freeze_panes = "A2"

    # =========================================
    # GENERATE EXCEL
    # =========================================

    output = BytesIO()

    workbook.save(output)

    output.seek(0)

    print("===================================")
    print("HOD EXCEL EXPORT")
    print("DEPARTMENT:", department)
    print("TOTAL RECORDS:", len(records))
    print("===================================")

    return send_file(
        output,
        as_attachment=True,
        download_name="HOD_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )



# ============================================================
# MANAGE TUTORS
# ============================================================


# ============================================================
# MANAGE TUTOR
# ============================================================

# ============================================================
# HOD - MANAGE TUTORS
# ============================================================

# ============================================================
# BATCH HELPER
# ============================================================

def normalize_tutor_batch(batch_value):

    batch_value = str(batch_value or "").strip()

    valid_batches = [
        "2025-2029",
        "2026-2030",
        "2027-2031",
        "2028-2032",
        "2029-2033"
    ]

    if batch_value in valid_batches:
        return batch_value

    # Old single-year data support
    old_batch_mapping = {
        "2025": "2025-2029",
        "2026": "2026-2030",
        "2027": "2027-2031",
        "2028": "2028-2032",
        "2029": "2029-2033"
    }

    return old_batch_mapping.get(batch_value, batch_value)


# ============================================================
# MANAGE TUTOR
# ============================================================

@app.route("/manage_tutor")
def manage_tutor():

    if session.get("role") != "hod":
        return redirect("/")

    department = fs_find_hod_department(
        session.get("user_id")
    )

    if not department:
        flash("HOD not found")
        return redirect("/logout")

    tutors = []

    for tutor in fs_rows("tutors"):

        if not fs_same(
            tutor.get("department"),
            department
        ):
            continue

        user_doc = fs_find_user(
            tutor.get("user_id")
        )

        if not user_doc:
            continue

        user = user_doc.to_dict()

        # Old class_year data support
        batch_value = tutor.get("batch")

        if not batch_value:
            batch_value = tutor.get("class_year", "")

        batch_value = normalize_tutor_batch(
            batch_value
        )

        tutors.append((
            tutor.get("tutor_id"),
            tutor.get("tutor_name"),
            tutor.get("department"),
            batch_value,
            tutor.get("section"),
            tutor.get("email"),
            user.get("username")
        ))

    tutors.sort(
        key=lambda x: str(x[1] or "").lower()
    )

    return render_template(
        "hod/manage_tutor.html",
        tutors=tutors,
        department=department
    )


# ============================================================
# ADD TUTOR
# ============================================================

@app.route("/add_tutor", methods=["POST"])
def add_tutor():

    if session.get("role") != "hod":
        return redirect("/")

    try:

        app.logger.info(
            "ADD TUTOR FORM KEYS: %s",
            list(request.form.keys())
        )

        tutor_name = request.form.get(
            "tutor_name", ""
        ).strip()

        department = request.form.get(
            "department", ""
        ).strip()

        batch_value = request.form.get(
            "batch", ""
        ).strip()

        batch_value = normalize_tutor_batch(
            batch_value
        )

        section = request.form.get(
            "section", ""
        ).strip()

        email = request.form.get(
            "email", ""
        ).strip()

        username = request.form.get(
            "username", ""
        ).strip()

        password = request.form.get(
            "password", ""
        )

        # ==========================================
        # VALIDATION
        # ==========================================

        valid_batches = [
            "2025-2029",
            "2026-2030",
            "2027-2031",
            "2028-2032",
            "2029-2033"
        ]

        if not tutor_name:
            flash("Tutor Name is required.")
            return redirect("/manage_tutor")

        if not department:
            flash("Department is required.")
            return redirect("/manage_tutor")

        if batch_value not in valid_batches:
            flash("Please select a valid Batch.")
            return redirect("/manage_tutor")

        if not section:
            flash("Please select Section.")
            return redirect("/manage_tutor")

        if not email:
            flash("Email is required.")
            return redirect("/manage_tutor")

        if not username:
            flash("Username is required.")
            return redirect("/manage_tutor")

        if not password.strip():
            flash("Password is required.")
            return redirect("/manage_tutor")

        # ==========================================
        # HOD DEPARTMENT CHECK
        # ==========================================

        hod_department = fs_find_hod_department(
            session.get("user_id")
        )

        if not hod_department:
            flash("HOD not found.")
            return redirect("/logout")

        if not fs_same(
            department,
            hod_department
        ):
            flash(
                "You can only add tutors in your department."
            )
            return redirect("/manage_tutor")

        # ==========================================
        # USERNAME CHECK
        # ==========================================

        existing_user = fs_find_by_field(
            "users",
            "username",
            username
        )

        if existing_user:
            flash("Username already exists.")
            return redirect("/manage_tutor")

        # ==========================================
        # GENERATE IDS
        # ==========================================

        user_id = fs_next_id(
            "users",
            "id"
        )

        tutor_id = fs_next_id(
            "tutors",
            "tutor_id"
        )

        # ==========================================
        # USER DATA
        # ==========================================

        user_data = {
            "id": user_id,
            "username": username,
            "password": generate_password_hash(password),
            "role": "tutor",
            "profile_photo": "",
            "full_name": tutor_name,
            "email": email,
            "phone": ""
        }

        # ==========================================
        # TUTOR DATA
        # ==========================================

        tutor_data = {
            "tutor_id": tutor_id,
            "user_id": user_id,
            "tutor_name": tutor_name,
            "department": department,
            "batch": batch_value,
            "section": section,
            "email": email,
            "profile_photo": ""
        }

        # ==========================================
        # FIRESTORE BATCH SAVE
        # ==========================================

        firestore_batch = db.batch()

        user_ref = db.collection(
            "users"
        ).document(str(user_id))

        tutor_ref = db.collection(
            "tutors"
        ).document(str(tutor_id))

        firestore_batch.set(
            user_ref,
            user_data
        )

        firestore_batch.set(
            tutor_ref,
            tutor_data
        )

        firestore_batch.commit()

        flash("Tutor Created Successfully.")

        return redirect("/manage_tutor")

    except Exception:

        app.logger.exception(
            "ADD TUTOR ERROR"
        )

        flash(
            "Unable to create tutor. Please check logs."
        )

        return redirect("/manage_tutor")


# ============================================================
# EDIT TUTOR
# ============================================================

@app.route(
    "/edit_tutor/<int:tutor_id>",
    methods=["GET", "POST"]
)
def edit_tutor(tutor_id):

    if session.get("role") != "hod":
        return redirect("/")

    tutor_doc = fs_find_by_field(
        "tutors",
        "tutor_id",
        tutor_id
    )

    if not tutor_doc:
        flash("Tutor not found")
        return redirect("/manage_tutor")

    tutor_data = tutor_doc.to_dict()

    hod_department = fs_find_hod_department(
        session.get("user_id")
    )

    if not fs_same(
        tutor_data.get("department"),
        hod_department
    ):
        flash("Tutor not found")
        return redirect("/manage_tutor")

    user_doc = fs_find_user(
        tutor_data.get("user_id")
    )

    if not user_doc:
        flash("Tutor login account not found")
        return redirect("/manage_tutor")

    user_data = user_doc.to_dict()

    # ==========================================
    # POST
    # ==========================================

    if request.method == "POST":

        tutor_name = request.form.get(
            "tutor_name", ""
        ).strip()

        department = request.form.get(
            "department", ""
        ).strip()

        batch_value = request.form.get(
            "batch", ""
        ).strip()

        batch_value = normalize_tutor_batch(
            batch_value
        )

        section = request.form.get(
            "section", ""
        ).strip()

        email = request.form.get(
            "email", ""
        ).strip()

        username = request.form.get(
            "username", ""
        ).strip()

        password = request.form.get(
            "password", ""
        )

        # ==========================================
        # VALIDATION
        # ==========================================

        valid_batches = [
            "2025-2029",
            "2026-2030",
            "2027-2031",
            "2028-2032",
            "2029-2033"
        ]

        if not tutor_name:
            flash("Tutor Name is required.")
            return redirect(
                "/edit_tutor/" + str(tutor_id)
            )

        if batch_value not in valid_batches:
            flash("Please select a valid Batch.")
            return redirect(
                "/edit_tutor/" + str(tutor_id)
            )

        if not section:
            flash("Please select Section.")
            return redirect(
                "/edit_tutor/" + str(tutor_id)
            )

        if not email or not username:
            flash("Email and Username are required.")
            return redirect(
                "/edit_tutor/" + str(tutor_id)
            )

        if not fs_same(
            department,
            hod_department
        ):
            flash(
                "You can only manage tutors in your department."
            )
            return redirect("/manage_tutor")

        # ==========================================
        # USERNAME CHECK
        # ==========================================

        existing_username = fs_find_by_field(
            "users",
            "username",
            username
        )

        if (
            existing_username
            and existing_username.id != user_doc.id
        ):
            flash("Username already exists")
            return redirect(
                "/edit_tutor/" + str(tutor_id)
            )

        # ==========================================
        # UPDATE TUTOR DATA
        # ==========================================

        tutor_doc.reference.update({

            "tutor_name": tutor_name,
            "department": department,
            "batch": batch_value,
            "section": section,
            "email": email

        })

        # ==========================================
        # UPDATE USER DATA
        # ==========================================

        user_updates = {
            "username": username,
            "full_name": tutor_name,
            "email": email
        }

        if password.strip():

            user_updates["password"] = (
                generate_password_hash(password)
            )

        user_doc.reference.update(
            user_updates
        )

        flash("Tutor Updated Successfully")

        return redirect("/manage_tutor")

    # ==========================================
    # OLD DATA SUPPORT
    # ==========================================

    batch_value = tutor_data.get("batch")

    if not batch_value:
        batch_value = tutor_data.get("class_year", "")

    batch_value = normalize_tutor_batch(
        batch_value
    )

    tutor = (
        tutor_data.get("tutor_name"),
        tutor_data.get("department"),
        str(batch_value),
        tutor_data.get("section"),
        tutor_data.get("email"),
        user_data.get("username")
    )

    return render_template(
        "hod/edit_tutor.html",
        tutor=tutor,
        tutor_id=tutor_id
    )


# ============================================================
# DELETE TUTOR
# ============================================================

@app.route(
    "/delete_tutor/<int:tutor_id>"
)
def delete_tutor(tutor_id):

    if session.get("role") != "hod":
        return redirect("/")

    try:

        hod_department = fs_find_hod_department(
            session.get("user_id")
        )

        if not hod_department:
            flash("HOD not found")
            return redirect("/logout")

        tutor_doc = fs_find_by_field(
            "tutors",
            "tutor_id",
            tutor_id
        )

        if not tutor_doc:
            flash("Tutor not found.")
            return redirect("/manage_tutor")

        tutor_data = tutor_doc.to_dict()

        if not fs_same(
            tutor_data.get("department"),
            hod_department
        ):
            flash("Tutor not found.")
            return redirect("/manage_tutor")

        user_doc = fs_find_user(
            tutor_data.get("user_id")
        )

        firestore_batch = db.batch()

        firestore_batch.delete(
            tutor_doc.reference
        )

        if user_doc:

            user_data = user_doc.to_dict()

            if user_data.get("role") == "tutor":

                firestore_batch.delete(
                    user_doc.reference
                )

        firestore_batch.commit()

        flash("Tutor deleted successfully.")

        return redirect("/manage_tutor")

    except Exception:

        app.logger.exception(
            "DELETE TUTOR ERROR: %s",
            tutor_id
        )

        flash("Unable to delete tutor.")

        return redirect("/manage_tutor")

# ============================================================
# SEARCH CERTIFICATE
# ============================================================

@app.route("/search_certificate")
def search_certificate():

    if session.get("role") != "hod":
        return ""

    search = request.args.get("search", "").strip().lower()

    department = fs_find_hod_department(
        session.get("user_id")
    )

    if not department:
        return ""

    certificate_data = fs_department_certificates(department)

    data = []

    for certificate, student, category_name in certificate_data:

        student_name = str(
            student.get("student_name") or ""
        ).lower()

        certificate_title = str(
            certificate.get("certificate_title") or ""
        ).lower()

        if search and (
            search not in student_name
            and search not in certificate_title
        ):
            continue

        data.append((
            student.get("register_no"),
            student.get("student_name"),
            certificate.get("certificate_title"),
            category_name,
            certificate.get("upload_date"),
            certificate.get("certificate_file")
        ))

    data.sort(key=lambda x: str(x[1] or "").lower())

    html = ""

    for row in data:
        html += f"""
        <tr>
            <td>{row[0] or ''}</td>
            <td>{row[1] or ''}</td>
            <td>{row[2] or ''}</td>
            <td>{row[3] or ''}</td>
            <td>{row[4] or ''}</td>
            <td>
                <a href="/view/{row[5] or ''}" class="btn btn-success">
                    View
                </a>
            </td>
        </tr>
        """

    return html


# ============================================================
# GOOGLE DRIVE VIEW ROUTE
# KEEP THIS ROUTE AS IN YOUR ORIGINAL CODE
# ============================================================

@app.route("/view/<path:filename>")
def view(filename):

    if "role" not in session:
        return redirect("/")

    if (
        filename.startswith("http://")
        or filename.startswith("https://")
    ):

        if (
            "drive.google.com" in filename
            or "drive.usercontent.google.com" in filename
        ):

            import re
            from io import BytesIO
            from googleapiclient.http import MediaIoBaseDownload

            file_id = None

            match = re.search(
                r"/file/d/([^/]+)",
                filename
            )

            if match:
                file_id = match.group(1)

            if not file_id:

                match = re.search(
                    r"[?&]id=([^&]+)",
                    filename
                )

                if match:
                    file_id = match.group(1)

            if file_id:

                try:

                    from drive_service import get_drive_service

                    service = get_drive_service()

                    print("================================")
                    print("GOOGLE DRIVE VIEW")
                    print("File ID :", file_id)
                    print("URL     :", filename)
                    print("================================")

                    file_info = service.files().get(
                        fileId=file_id,
                        fields="id,name,mimeType"
                    ).execute()

                    original_name = file_info.get(
                        "name",
                        "certificate"
                    )

                    mime_type = file_info.get(
                        "mimeType",
                        "application/octet-stream"
                    )

                    request = service.files().get_media(
                        fileId=file_id
                    )

                    file_stream = BytesIO()

                    downloader = MediaIoBaseDownload(
                        file_stream,
                        request
                    )

                    done = False

                    while not done:
                        status, done = downloader.next_chunk()

                    file_stream.seek(0)

                    return send_file(
                        file_stream,
                        as_attachment=False,
                        download_name=original_name,
                        mimetype=mime_type
                    )

                except Exception as e:

                    print("================================")
                    print("GOOGLE DRIVE VIEW ERROR")
                    print("File URL :", filename)
                    print("Error    :", str(e))
                    print("================================")

                    return f"Unable to view certificate: {str(e)}", 500

    return send_from_directory(
        "static/uploads/certificates",
        filename
    )


# ============================================================
# GOOGLE DRIVE DOWNLOAD ROUTE
# KEEP THIS ROUTE AS IN YOUR ORIGINAL CODE
# ============================================================

@app.route("/download/<path:filename>")
def download(filename):

    if "role" not in session:
        return redirect("/")

    if (
        filename.startswith("http://")
        or filename.startswith("https://")
    ):

        if (
            "drive.google.com" in filename
            or "drive.usercontent.google.com" in filename
        ):

            import re

            file_id = None

            match = re.search(
                r"/file/d/([^/]+)",
                filename
            )

            if match:
                file_id = match.group(1)

            if not file_id:

                match = re.search(
                    r"[?&]id=([^&]+)",
                    filename
                )

                if match:
                    file_id = match.group(1)

            if file_id:

                try:

                    from drive_service import get_drive_service

                    from googleapiclient.http import MediaIoBaseDownload

                    from io import BytesIO
                    from flask import send_file

                    service = get_drive_service()

                    print("================================")
                    print("GOOGLE DRIVE DOWNLOAD")
                    print("File ID :", file_id)
                    print("URL     :", filename)
                    print("================================")

                    file_info = service.files().get(
                        fileId=file_id,
                        fields="id,name,mimeType"
                    ).execute()

                    original_name = file_info.get(
                        "name",
                        "certificate"
                    )

                    mime_type = file_info.get(
                        "mimeType",
                        "application/octet-stream"
                    )

                    print("File Name :", original_name)
                    print("MIME Type :", mime_type)

                    request = service.files().get_media(
                        fileId=file_id
                    )

                    file_stream = BytesIO()

                    downloader = MediaIoBaseDownload(
                        file_stream,
                        request
                    )

                    done = False

                    while not done:

                        status, done = downloader.next_chunk()

                        if status:
                            print(
                                "Download Progress :",
                                int(status.progress() * 100),
                                "%"
                            )

                    file_stream.seek(0)

                    return send_file(
                        file_stream,
                        as_attachment=True,
                        download_name=original_name,
                        mimetype=mime_type
                    )

                except Exception as e:

                    print("================================")
                    print("GOOGLE DRIVE DOWNLOAD ERROR")
                    print("File URL :", filename)
                    print("Error    :", str(e))
                    print("================================")

                    return f"""
                    <!DOCTYPE html>
                    <html>
                    <head>
                        <title>Download Error</title>
                    </head>
                    <body>
                        <h2>Google Drive Download Failed</h2>
                        <p><b>File ID:</b> {file_id}</p>
                        <p><b>Error:</b> {str(e)}</p>
                    </body>
                    </html>
                    """, 500

            else:

                return """
                <h3>Google Drive File ID Not Found</h3>
                <p>
                    The Google Drive URL does not contain
                    a valid file ID.
                </p>
                """, 400

        return redirect(filename)

    folder = os.path.join(
        app.root_path,
        "static",
        "uploads",
        "certificates"
    )

    filename = os.path.basename(filename)

    filepath = os.path.join(
        folder,
        filename
    )

    print("================================")
    print("LOCAL DOWNLOAD ROUTE")
    print("Folder   :", folder)
    print("Filename :", filename)
    print("Full Path:", filepath)
    print("Exists   :", os.path.isfile(filepath))
    print("================================")

    if not os.path.isfile(filepath):

        return f"""
        <h3>Certificate File Not Found</h3>
        <p>Filename: {filename}</p>
        <p>Path: {filepath}</p>
        """, 404

    return send_from_directory(
        folder,
        filename,
        as_attachment=True
    )


# ============================================================
# UPLOAD HOD PROFILE PHOTO
# ============================================================

@app.route("/upload_hod_photo", methods=["POST"])
def upload_hod_photo():

    if session.get("role") != "hod":
        return redirect("/")

    file = request.files["profile_photo"]

    if file and file.filename != "":

        filename = secure_filename(file.filename)

        path = os.path.join(
            app.config["UPLOAD_FOLDER_PROFILE"],
            filename
        )

        os.makedirs(
            app.config["UPLOAD_FOLDER_PROFILE"],
            exist_ok=True
        )

        file.save(path)

        user_doc = fs_find_user(
            session.get("user_id")
        )

        hod_doc = fs_find_hod(
            session.get("user_id")
        )

        if user_doc:
            user_doc.reference.update({
                "profile_photo": filename
            })

        if hod_doc:
            hod_doc.reference.update({
                "profile_photo": filename
            })

        flash("Profile photo uploaded successfully!")

    return redirect("/hod_profile")


# ============================================================
# HOD EXPORT ZIP
# ============================================================

@app.route("/hod_export_zip")
def hod_export_zip():

    if session.get("role") != "hod":
        return redirect("/")

    department = fs_find_hod_department(
        session.get("user_id")
    )

    if not department:
        flash("HOD not found")
        return redirect("/")

    search_text = request.args.get(
        "search",
        ""
    ).strip().lower()

    certificate_data = fs_department_certificates(department)

    certificates = []

    for certificate, student, category_name in certificate_data:

        if search_text:

            searchable_values = [
                student.get("student_name"),
                student.get("register_no"),
                student.get("department"),
                certificate.get("certificate_title"),
                category_name
            ]

            searchable_text = " ".join(
                str(value or "").lower()
                for value in searchable_values
            )

            if search_text not in searchable_text:
                continue

        certificates.append((
            student.get("student_name"),
            student.get("register_no"),
            student.get("department"),
            student.get("year"),
            certificate.get("certificate_title"),
            category_name,
            certificate.get("certificate_file"),
            certificate.get("upload_date")
        ))

    certificates.sort(
        key=lambda x: fs_date_sort(x[7]),
        reverse=True
    )

    if not certificates:
        flash("No certificates found.")
        return redirect("/hod_reports")

    cert_folder = os.path.join(
        app.root_path,
        "static",
        "uploads",
        "certificates"
    )

    temp_zip = tempfile.NamedTemporaryFile(
        delete=False,
        suffix=".zip"
    )

    zip_path = temp_zip.name
    temp_zip.close()

    added_files = 0
    used_names = set()

    with zipfile.ZipFile(
        zip_path,
        "w",
        zipfile.ZIP_DEFLATED
    ) as zipf:

        for certificate in certificates:

            filename = certificate[6]

            if not filename:
                continue

            # This ZIP route preserves the original local-file
            # behavior. Google Drive files are not downloaded here.
            filename = os.path.basename(str(filename))

            file_path = os.path.join(
                cert_folder,
                filename
            )

            if not os.path.isfile(file_path):
                continue

            zip_filename = filename

            if zip_filename in used_names:

                name, extension = os.path.splitext(filename)
                counter = 2

                while zip_filename in used_names:

                    zip_filename = (
                        f"{name}_{counter}{extension}"
                    )

                    counter += 1

            used_names.add(zip_filename)

            zipf.write(
                file_path,
                arcname=zip_filename
            )

            added_files += 1

    if added_files == 0:

        if os.path.exists(zip_path):
            os.remove(zip_path)

        flash("Certificate files not found.")
        return redirect("/hod_reports")

    if search_text:

        safe_search = "".join(
            c for c in search_text
            if c.isalnum() or c in (" ", "_", "-")
        ).strip()

        if not safe_search:
            safe_search = "Search"

        download_name = safe_search + "_Certificates.zip"

    else:

        safe_department = "".join(
            c for c in str(department)
            if c.isalnum() or c in (" ", "_", "-")
        ).strip()

        download_name = (
            "HOD_" +
            safe_department +
            "_Certificates.zip"
        )

    return send_file(
        zip_path,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/zip"
    )

# ============================================================
# END OF HOD SECTION
# ============================================================

# ==========================
# Student Dashboard
# ==========================


# =========================================================
# FIRESTORE HELPER FUNCTIONS
# =========================================================

def st_docs(collection):
    return [
        (doc.id, doc.reference, doc.to_dict())
        for doc in db.collection(collection).stream()
    ]


def st_same(a, b):
    return str(a).strip() == str(b).strip()


def st_find(collection, field, value):
    for doc_id, ref, data in st_docs(collection):
        if st_same(data.get(field), value):
            return doc_id, ref, data
    return None


def st_next_id(collection, field):
    values = []

    for _, _, data in st_docs(collection):
        try:
            values.append(int(data.get(field, 0)))
        except (TypeError, ValueError):
            pass

    return max(values, default=0) + 1


def st_date_key(value):
    if isinstance(value, datetime):
        return value.timestamp()
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time()).timestamp()
    if isinstance(value, str):
        try:
            return datetime.fromisoformat(value).timestamp()
        except ValueError:
            return 0
    return 0


def st_get_student(student_id):
    return st_find("students", "student_id", student_id)


def st_get_category(category_id):
    result = st_find("certificate_categories", "category_id", category_id)
    return result[2].get("category_name", "") if result else ""


def st_get_user(user_id):
    return st_find("users", "id", user_id)


def st_get_tutor(user_id):
    return st_find("tutors", "user_id", user_id)


def st_get_hod(user_id):
    return st_find("hods", "user_id", user_id)


def st_certificate_student(cert_data):
    return st_get_student(cert_data.get("student_id"))


def st_all_certificates():
    result = []

    for doc_id, ref, data in st_docs("certificates"):
        student_result = st_certificate_student(data)

        if not student_result:
            continue

        student = student_result[2]
        category_name = st_get_category(data.get("category_id"))

        result.append({
            "doc_id": doc_id,
            "ref": ref,
            "certificate": data,
            "student": student,
            "category_name": category_name
        })

    return result


def st_make_leaderboard(students):
    result = []

    for student in students:
        student_id = student.get("student_id")

        count = sum(
            1 for _, _, cert in st_docs("certificates")
            if st_same(cert.get("student_id"), student_id)
        )

        result.append({
            "student_id": student_id,
            "student_name": student.get("student_name", ""),
            "register_no": student.get("register_no", ""),
            "department": student.get("department", ""),
            "year": student.get("year", ""),
            "total_certificates": count
        })

    result.sort(
        key=lambda x: (
            -x["total_certificates"],
            str(x["student_name"]).lower()
        )
    )

    leaderboard_data = []

    for rank, student in enumerate(result, start=1):
        leaderboard_data.append({
            "rank": rank,
            "student_id": student["student_id"],
            "student_name": student["student_name"],
            "register_no": student["register_no"],
            "department": student["department"],
            "year": student["year"],
            "total_certificates": student["total_certificates"],
            "total_points": student["total_certificates"] * 10
        })

    return leaderboard_data


# =========================================================
# STUDENT DASHBOARD
# =========================================================


@app.route("/student")
def student():

    if session.get("role") != "student":
        return redirect("/")

    result = st_find("students", "user_id", session["user_id"])

    student_data = None

    if result:
        s = result[2]

        student_data = (
            s.get("student_id"),
            s.get("user_id"),
            s.get("register_no"),
            s.get("student_name"),
            s.get("department"),
            s.get("year"),
            s.get("email"),
            s.get("phone"),
            s.get("profile_photo")
        )

    categories = []

    for _, _, data in st_docs("certificate_categories"):

        categories.append((
            data.get("category_id"),
            data.get("category_name")
        ))

    categories.sort(key=lambda x: str(x[1]).lower())

    certificates = []

    if student_data:

        student_id = student_data[0]

        for _, _, cert in st_docs("certificates"):

            if not st_same(cert.get("student_id"), student_id):
                continue

            certificates.append((

                cert.get("certificate_title"),

                st_get_category(cert.get("category_id")),

                cert.get("upload_date"),

                cert.get("achievement"),

                cert.get("certificate_file"),

                # NEW: PARTICIPATION TYPE
                cert.get("participation_type", "-")

            ))

        certificates.sort(
            key=lambda x: st_date_key(x[2]),
            reverse=True
        )

    return render_template(
        "student/dashboard.html",
        student=student_data,
        certificates=certificates,
        categories=categories
    )



# =========================================================
# LEADERBOARD
# =========================================================




@app.route("/leaderboard")
def leaderboard():

    role = session.get("role")

    # Check user role
    if role not in ["admin", "hod", "tutor"]:
        return redirect("/")

    # Get all students
    all_students = [
        data for _, _, data in st_docs("students")
    ]

    departments = []
    selected_students = []
    tutor = None

    # ADMIN
    if role == "admin":

        selected_students = all_students

        departments = sorted(set(
            s.get("department")
            for s in all_students
            if s.get("department")
        ))

    # HOD
    elif role == "hod":

        hod_result = st_get_hod(session["user_id"])

        if not hod_result:
            flash("HOD details not found.")
            return redirect("/")

        department = hod_result[2].get("department")

        selected_students = [
            s for s in all_students
            if st_same(s.get("department"), department)
        ]

        departments = [department] if department else []

    # TUTOR
    elif role == "tutor":

        tutor_result = st_get_tutor(session["user_id"])

        if not tutor_result:
            flash("Tutor not assigned.")
            return redirect("/tutor")

        tutor = tutor_result[2]

        department = tutor.get("department")
        class_year = tutor.get("class_year")
        section = tutor.get("section")

        for student in all_students:

            if not st_same(student.get("department"), department):
                continue

            if class_year and not st_same(student.get("year"), class_year):
                continue

            if section and not st_same(student.get("section"), section):
                continue

            selected_students.append(student)

        departments = [department] if department else []

    # Prepare leaderboard data
    leaderboard_data = st_make_leaderboard(selected_students)

    # Select template
    if role == "admin":

        template = "admin/leaderboard.html"

    elif role == "hod":

        template = "hod/leaderboard.html"

    else:

        template = "tutor/leaderboard.html"

    # TUTOR AJAX REQUEST
    if role == "tutor" and request.args.get("partial") == "1":

        return render_template(
            "tutor/leaderboard.html",
            students=leaderboard_data,
            departments=departments,
            tutor=tutor,
            active_page="leaderboard"
        )

    # TUTOR NORMAL REQUEST
    if role == "tutor":

        return redirect("/tutor")

    # ADMIN AND HOD
    return render_template(
        template,
        students=leaderboard_data,
        departments=departments,
        tutor=tutor,
        active_page="leaderboard"
    )


# =========================================================
# STUDENT PROFILE
# =========================================================

@app.route("/student_profile")
def student_profile():

    if session.get("role") != "student":
        return redirect("/")

    result = st_find("students", "user_id", session["user_id"])

    student_data = None

    if result:
        s = result[2]

        student_data = (
            s.get("student_id"),
            s.get("register_no"),
            s.get("student_name"),
            s.get("department"),
            s.get("year"),
            s.get("email"),
            s.get("phone"),
            s.get("profile_photo")
        )

    return render_template(
        "student/profile.html",
        student=student_data
    )


# =========================================================
# UPDATE STUDENT PROFILE
# =========================================================


                
# =========================================================
# UPLOAD CERTIFICATE
# =========================================================

@app.route("/upload_certificate", methods=["POST"])
def upload_certificate():

    if session.get("role") != "student":
        return redirect("/")

    filepath = None

    try:

        # ==================================
        # STUDENT VALIDATION
        # ==================================

        student_result = st_find(
            "students",
            "user_id",
            session["user_id"]
        )

        if not student_result:
            flash("Student not found")
            return redirect("/student")

        student_id = student_result[2].get("student_id")

        if not student_id:
            flash("Invalid student details")
            return redirect("/student")

        # ==================================
        # FORM DATA
        # ==================================

        category_id = request.form.get(
            "category_id", ""
        ).strip()

        certificate_title = request.form.get(
            "certificate_title", ""
        ).strip()

        achievement = request.form.get(
            "achievement", ""
        ).strip()

        participation_type = request.form.get(
            "participation_type", ""
        ).strip()

        # ==================================
        # CERTIFICATE TITLE VALIDATION
        # ==================================

        if not certificate_title:
            flash("Please enter certificate name")
            return redirect("/student")

        # ==================================
        # ACHIEVEMENT VALIDATION
        # ==================================

        if achievement == "Others":

            achievement = request.form.get(
                "other_achievement", ""
            ).strip()

            if not achievement:
                flash("Please specify your achievement")
                return redirect("/student")

            if len(achievement) > 200:
                flash("Achievement must not exceed 200 characters")
                return redirect("/student")

        elif achievement not in [
            "Winner",
            "Runner",
            "Participated"
        ]:

            flash("Please select a valid achievement")
            return redirect("/student")

        # ==================================
        # PARTICIPATION TYPE VALIDATION
        # ==================================

        if participation_type not in [
            "Internal",
            "External",
            "Course"
        ]:

            flash("Please select a valid participation type")
            return redirect("/student")

        # ==================================
        # FILE VALIDATION
        # ==================================

        file = request.files.get("certificate_file")

        if not file or file.filename == "":
            flash("Please select a certificate")
            return redirect("/student")

        # ==================================
        # MAXIMUM FILE SIZE: 5 MB
        # ==================================

        MAX_FILE_SIZE = 5 * 1024 * 1024

        file.stream.seek(0, os.SEEK_END)

        file_size = file.stream.tell()

        file.stream.seek(0)

        if file_size > MAX_FILE_SIZE:

            flash("Certificate file size must not exceed 5 MB")

            return redirect("/student")

        if file_size == 0:

            flash("The selected certificate file is empty")

            return redirect("/student")

        # ==================================
        # FILE FORMAT VALIDATION
        # ==================================

        filename = secure_filename(file.filename)

        if not filename:

            flash("Invalid certificate filename")

            return redirect("/student")

        allowed_extensions = {
            ".pdf",
            ".jpg",
            ".jpeg",
            ".png"
        }

        extension = os.path.splitext(filename)[1].lower()

        if extension not in allowed_extensions:

            flash("Only PDF, JPG, JPEG and PNG files are allowed")

            return redirect("/student")

        # ==================================
        # CATEGORY VALIDATION
        # ==================================

        category_result = st_find(
            "certificate_categories",
            "category_id",
            category_id
        )

        if not category_result:

            flash("Invalid certificate category")

            return redirect("/student")

        # ==================================
        # SAVE TEMPORARILY
        # ==================================

        upload_folder = os.path.join(
            "uploads",
            "certificates"
        )

        os.makedirs(upload_folder, exist_ok=True)

        import uuid

        temp_name = str(uuid.uuid4()) + "_" + filename

        filepath = os.path.join(
            upload_folder,
            temp_name
        )

        file.save(filepath)

        app.logger.info(
            "Certificate saved locally: %s",
            filepath
        )

        # ==================================
        # GOOGLE DRIVE UPLOAD
        # ==================================

        drive_result = upload_to_drive(
            filepath,
            filename
        )

        app.logger.info(
            "Google Drive upload result: %s",
            drive_result
        )

        if not isinstance(drive_result, dict):

            raise Exception(
                "Invalid Google Drive upload response"
            )

        certificate_file = drive_result.get("url")

        if not certificate_file:

            raise Exception(
                "Google Drive URL was not returned"
            )

        # ==================================
        # FIRESTORE SAVE
        # ==================================

        certificate_id = st_next_id(
            "certificates",
            "certificate_id"
        )

        certificate_data = {

            "certificate_id": certificate_id,

            "student_id": student_id,

            "category_id": int(category_id),

            "certificate_title": certificate_title,

            "participation_type": participation_type,

            "achievement": achievement,

            "certificate_file": certificate_file,

            "upload_date": datetime.now()

        }

        db.collection("certificates").document(
            str(certificate_id)
        ).set(certificate_data)

        app.logger.info(
            "Certificate saved successfully. ID: %s",
            certificate_id
        )

        flash("Certificate Uploaded Successfully")

        return redirect("/student")

    except Exception as e:

        app.logger.exception(
            "CERTIFICATE UPLOAD FAILED"
        )

        flash(
            "Certificate upload failed. Please try again."
        )

        return redirect("/student")

    finally:

        # ==================================
        # DELETE TEMPORARY FILE
        # ==================================

        if filepath and os.path.exists(filepath):

            try:

                os.remove(filepath)

            except Exception as e:

                app.logger.warning(
                    "Temporary file delete failed: %s",
                    e
                )




# =========================================================
# HOD DOWNLOAD ALL CERTIFICATES
# =========================================================

@app.route("/download_all")
def download_all():

    if session.get("role") != "hod":
        return redirect("/")

    search = request.args.get("student", "").strip()

    hod_result = st_get_hod(session["user_id"])

    if not hod_result:
        flash("HOD not found")
        return redirect("/hod")

    department = hod_result[2].get("department")

    files = []

    for item in st_all_certificates():

        student_data = item["student"]
        cert = item["certificate"]

        if not st_same(student_data.get("department"), department):
            continue

        if search and search.lower() not in str(
            student_data.get("student_name", "")
        ).lower():
            continue

        certificate_file = cert.get("certificate_file")

        if certificate_file:
            files.append(certificate_file)

    temp = tempfile.NamedTemporaryFile(
        delete=False,
        suffix=".zip"
    )
    temp.close()

    try:

        with zipfile.ZipFile(temp.name, "w") as zipf:

            for certificate_file in files:

                # Original route uses local files.
                filepath = os.path.join(
                    app.config["UPLOAD_FOLDER"],
                    certificate_file
                )

                if os.path.isfile(filepath):
                    zipf.write(
                        filepath,
                        arcname=os.path.basename(filepath)
                    )

        return send_file(
            temp.name,
            as_attachment=True,
            download_name="Certificates.zip"
        )

    except Exception:
        if os.path.exists(temp.name):
            os.remove(temp.name)
        raise


# =========================================================
# ADMIN EXPORT EXCEL
# =========================================================

@app.route("/export_excel")
def export_excel():

    if session.get("role") != "admin":
        return redirect("/")

    records = []

    for item in st_all_certificates():

        s = item["student"]
        c = item["certificate"]

        records.append((
            s.get("register_no"),
            s.get("student_name"),
            s.get("department"),
            s.get("year"),
            c.get("certificate_title"),
            item["category_name"],
            c.get("upload_date")
        ))

    records.sort(
        key=lambda x: str(x[1] or "").lower()
    )

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Certificate Report"

    sheet.append([
        "Register No",
        "Student Name",
        "Department",
        "Year",
        "Certificate",
        "Category",
        "Upload Date"
    ])

    for row in records:
        sheet.append(row)

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Certificate_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# =========================================================
# ADMIN EXPORT PDF
# =========================================================

@app.route("/export_pdf")
def export_pdf():

    if session.get("role") != "admin":
        return redirect("/")

    records = []

    for item in st_all_certificates():

        s = item["student"]
        c = item["certificate"]

        records.append((
            s.get("register_no"),
            s.get("student_name"),
            s.get("department"),
            s.get("year"),
            c.get("certificate_title"),
            item["category_name"],
            c.get("upload_date")
        ))

    records.sort(
        key=lambda x: str(x[1] or "").lower()
    )

    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=letter)

    width, height = letter
    y = height - 40

    pdf.setTitle("Certificate Report")
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(190, y, "Certificate Report")

    y -= 30

    pdf.setFont("Helvetica-Bold", 10)

    pdf.drawString(20, y, "Reg No")
    pdf.drawString(85, y, "Student")
    pdf.drawString(180, y, "Dept")
    pdf.drawString(240, y, "Year")
    pdf.drawString(290, y, "Certificate")
    pdf.drawString(430, y, "Category")
    pdf.drawString(510, y, "Date")

    y -= 20
    pdf.setFont("Helvetica", 9)

    for row in records:

        if y < 40:
            pdf.showPage()
            y = height - 40
            pdf.setFont("Helvetica", 9)

        upload_date = row[6]

        if hasattr(upload_date, "strftime"):
            upload_date = upload_date.strftime("%Y-%m-%d")

        pdf.drawString(20, y, str(row[0] or "")[:10])
        pdf.drawString(85, y, str(row[1] or "")[:14])
        pdf.drawString(180, y, str(row[2] or "")[:8])
        pdf.drawString(240, y, str(row[3] or "")[:6])
        pdf.drawString(290, y, str(row[4] or "")[:20])
        pdf.drawString(430, y, str(row[5] or "")[:12])
        pdf.drawString(510, y, str(upload_date or "")[:12])

        y -= 18

    pdf.save()
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="Certificate_Report.pdf",
        mimetype="application/pdf"
    )


# =========================================================
# UPLOAD STUDENT PROFILE PHOTO
# =========================================================

@app.route("/upload_student_photo", methods=["POST"])
def upload_student_photo():

    if session.get("role") != "student":
        return redirect("/")

    file = request.files.get("profile_photo")

    if not file or file.filename == "":
        flash("Please select a photo")
        return redirect("/student")

    filename = secure_filename(file.filename)

    if not filename:
        flash("Invalid photo filename")
        return redirect("/student")

    result = st_find(
        "students",
        "user_id",
        session["user_id"]
    )

    if not result:
        flash("Student not found")
        return redirect("/student")

    try:

        os.makedirs(
            app.config["PROFILE_FOLDER"],
            exist_ok=True
        )

        filepath = os.path.join(
            app.config["PROFILE_FOLDER"],
            filename
        )

        file.save(filepath)

        _, student_ref, student_data = result

        student_ref.update({
            "profile_photo": filename
        })

        # Also update user profile photo.
        user_result = st_get_user(session["user_id"])

        if user_result:
            user_result[1].update({
                "profile_photo": filename
            })

        flash("Profile Photo Updated Successfully")

    except Exception as e:

        app.logger.exception("STUDENT PHOTO UPLOAD FAILED")
        flash("Unable to update profile photo.")

    return redirect("/student")


# ==========================
# Logout
# ==========================

@app.route("/logout")
def logout():

    session.clear()

    flash("Logged out successfully.")

    return redirect("/")


# ==========================
# Run
# ==========================

if __name__ == "__main__":

    app.run(
        debug=True,
        host="0.0.0.0",
        port=5000
    )

    #---------------
