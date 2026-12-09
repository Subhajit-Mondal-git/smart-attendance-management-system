
import os
import io
import sqlite3
import click
import math
import secrets
import json
import urllib.request
import urllib.error

from db_adapter import (
    get_database_connection,
    is_integrity_error,
    DATABASE_INTEGRITY_ERRORS,
    DATABASE_ERRORS
)
from datetime import timedelta, timezone
from dotenv import load_dotenv
from flask_mail import Mail, Message
from functools import wraps
from datetime import date, datetime
from xml.sax.saxutils import escape
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, g, send_file
)

from werkzeug.security import (
    generate_password_hash,
    check_password_hash
)

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle
)


# ==================================================
# 1. FLASK CONFIGURATION
# ==================================================

# Load environment variables
load_dotenv()

# Super Admin email from .env
SUPER_ADMIN_EMAIL = os.getenv(
    "SUPER_ADMIN_EMAIL", ""
).strip().lower()

# Create Flask application
app = Flask(__name__, instance_relative_config=True)

# Flask configuration
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY")

if not app.config["SECRET_KEY"]:
    raise RuntimeError("SECRET_KEY is missing from the .env file")
app.config["DATABASE"] = os.path.join(
    app.instance_path, "attendance.db"
)

# PostgreSQL connection URL (used when deployed online)
app.config["DATABASE_URL"] = os.getenv(
    "DATABASE_URL", ""
).strip()

os.makedirs(app.instance_path, exist_ok=True)

# Gmail SMTP configuration
app.config["MAIL_SERVER"] = os.getenv("MAIL_SERVER")
app.config["MAIL_PORT"] = int(os.getenv("MAIL_PORT", 587))
app.config["MAIL_USE_TLS"] = (
    os.getenv("MAIL_USE_TLS", "True").lower() == "true"
)
app.config["MAIL_USERNAME"] = os.getenv("MAIL_USERNAME")
app.config["MAIL_PASSWORD"] = os.getenv("MAIL_PASSWORD")
app.config["MAIL_DEFAULT_SENDER"] = os.getenv("MAIL_USERNAME")

# Initialize Flask-Mail
mail = Mail(app)


# ==================================================
# 2. DATABASE FUNCTIONS
# ==================================================

def get_db():
    if "db" not in g:
        g.db = get_database_connection(
            app.config["DATABASE_URL"],
            app.config["DATABASE"]
        )

    return g.db


@app.teardown_appcontext
def close_db(error=None):

    db = g.pop("db", None)

    if db is not None:
        db.close()



def init_db():

    with sqlite3.connect(app.config["DATABASE"]) as db:

        db.execute("PRAGMA foreign_keys = ON")

        # 1. Create users table first
        db.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                roll_number TEXT UNIQUE,
                email TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,
                role TEXT NOT NULL
                    CHECK(role IN ('student', 'teacher')),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # Add is_active column if it does not exist
        columns = [
            row[1]
            for row in db.execute(
                "PRAGMA table_info(users)"
            ).fetchall()
        ]

        if "is_active" not in columns:
            db.execute("""
                ALTER TABLE users
                ADD COLUMN is_active INTEGER DEFAULT 1
            """)

                # 2. Create OTP verification table
        db.execute("""
            CREATE TABLE IF NOT EXISTS email_otps (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                purpose TEXT NOT NULL
                    CHECK(purpose IN (
                        'registration',
                        'password_reset',
                        'super_admin_setup'
                    )),
                otp_hash TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                attempts INTEGER DEFAULT 0,
                last_sent_at TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                used_at TEXT
            )
        """)

        # Upgrade existing OTP table to support Super Admin setup.
        otp_schema = db.execute("""
            SELECT sql
            FROM sqlite_master
            WHERE type = 'table' AND name = 'email_otps'
        """).fetchone()[0]

        if "'super_admin_setup'" not in otp_schema:

            db.execute("""
                CREATE TABLE email_otps_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    email TEXT NOT NULL,
                    purpose TEXT NOT NULL
                        CHECK(purpose IN (
                            'registration',
                            'password_reset',
                            'super_admin_setup'
                        )),
                    otp_hash TEXT NOT NULL,
                    expires_at TEXT NOT NULL,
                    attempts INTEGER DEFAULT 0,
                    last_sent_at TEXT NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    used_at TEXT
                )
            """)

            db.execute("""
                INSERT INTO email_otps_new (
                    id, email, purpose, otp_hash,
                    expires_at, attempts, last_sent_at,
                    created_at, used_at
                )
                SELECT
                    id, email, purpose, otp_hash,
                    expires_at, attempts, last_sent_at,
                    created_at, used_at
                FROM email_otps
            """)

            db.execute("DROP TABLE email_otps")
            db.execute("ALTER TABLE email_otps_new RENAME TO email_otps")

            print("OTP table migration completed successfully.")

        # Index for faster OTP lookup
        db.execute("""
            CREATE INDEX IF NOT EXISTS idx_email_otps_lookup
            ON email_otps(email, purpose)
        """)

                # Pending student registrations
        db.execute("""
            CREATE TABLE IF NOT EXISTS pending_registrations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                roll_number TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        db.execute("""
            CREATE TABLE IF NOT EXISTS pending_super_admin (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # 3. Add subject column if it does not exist
        columns = [
            row[1]
            for row in db.execute(
                "PRAGMA table_info(users)"
            ).fetchall()
        ]

        if "subject" not in columns:
            db.execute("""
                ALTER TABLE users
                ADD COLUMN subject TEXT DEFAULT 'Not assigned'
            """)


        # Add Admin permission column if it does not exist
        columns = [
            row[1]
            for row in db.execute(
                "PRAGMA table_info(users)"
            ).fetchall()
        ]

        if "is_admin" not in columns:
            db.execute("""
                ALTER TABLE users
                ADD COLUMN is_admin INTEGER NOT NULL DEFAULT 0
            """)

        print("Admin permission column checked successfully.")


        # 4. Create subjects table
        db.execute("""
            CREATE TABLE IF NOT EXISTS subjects (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                teacher_id INTEGER NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,

                UNIQUE(name, teacher_id),

                FOREIGN KEY(teacher_id)
                    REFERENCES users(id)
            )
        """)

        # 5. Create student-subject enrollment table
        db.execute("""
            CREATE TABLE IF NOT EXISTS student_subjects (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id INTEGER NOT NULL,
                subject_id INTEGER NOT NULL,
                enrolled_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,

                UNIQUE(student_id, subject_id),

                FOREIGN KEY(student_id)
                    REFERENCES users(id),

                FOREIGN KEY(subject_id)
                    REFERENCES subjects(id)
            )
        """)

        # 6. Create attendance table if it does not exist
        db.execute("""
            CREATE TABLE IF NOT EXISTS attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id INTEGER NOT NULL,
                subject_id INTEGER NOT NULL,
                attendance_date TEXT NOT NULL,
                status TEXT NOT NULL
                    CHECK(status IN ('Present', 'Absent')),
                marked_by INTEGER NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,

                UNIQUE(student_id, subject_id, attendance_date),

                FOREIGN KEY(student_id)
                    REFERENCES users(id),

                FOREIGN KEY(subject_id)
                    REFERENCES subjects(id),

                FOREIGN KEY(marked_by)
                    REFERENCES users(id)
            )
        """)

        # 7. Create subjects from existing teacher profiles
        db.execute("""
            INSERT OR IGNORE INTO subjects (name, teacher_id)
            SELECT TRIM(subject), id
            FROM users
            WHERE role = 'teacher'
              AND subject IS NOT NULL
              AND TRIM(subject) != ''
              AND TRIM(subject) != 'Not assigned'
        """)

        # 8. Check whether old attendance table needs migration
        attendance_columns = [
            row[1]
            for row in db.execute(
                "PRAGMA table_info(attendance)"
            ).fetchall()
        ]

        if "subject_id" not in attendance_columns:

            # Create a new attendance table
            db.execute("""
                CREATE TABLE attendance_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER NOT NULL,
                    subject_id INTEGER NOT NULL,
                    attendance_date TEXT NOT NULL,
                    status TEXT NOT NULL
                        CHECK(status IN ('Present', 'Absent')),
                    marked_by INTEGER NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,

                    UNIQUE(student_id, subject_id, attendance_date),

                    FOREIGN KEY(student_id)
                        REFERENCES users(id),

                    FOREIGN KEY(subject_id)
                        REFERENCES subjects(id),

                    FOREIGN KEY(marked_by)
                        REFERENCES users(id)
                )
            """)

            # Copy existing records and identify their subjects
            db.execute("""
                INSERT INTO attendance_new (
                    id,
                    student_id,
                    subject_id,
                    attendance_date,
                    status,
                    marked_by,
                    created_at
                )
                SELECT
                    a.id,
                    a.student_id,
                    s.id,
                    a.attendance_date,
                    a.status,
                    a.marked_by,
                    a.created_at
                FROM attendance a
                JOIN users t
                    ON t.id = a.marked_by
                JOIN subjects s
                    ON s.teacher_id = t.id
                   AND s.name = TRIM(t.subject)
            """)

            # Verify every old record was copied
            old_count = db.execute(
                "SELECT COUNT(*) FROM attendance"
            ).fetchone()[0]

            new_count = db.execute(
                "SELECT COUNT(*) FROM attendance_new"
            ).fetchone()[0]

            if old_count != new_count:
                raise RuntimeError(
                    "Attendance migration stopped: "
                    "not all old records could be assigned "
                    "to a subject. Original records preserved."
                )

            # Enroll students in subjects found in their history
            db.execute("""
                INSERT OR IGNORE INTO student_subjects (
                    student_id,
                    subject_id
                )
                SELECT DISTINCT student_id, subject_id
                FROM attendance_new
            """)

            # Replace old attendance table
            db.execute("DROP TABLE attendance")

            db.execute("""
                ALTER TABLE attendance_new
                RENAME TO attendance
            """)

        # 8. Ensure existing attendance has corresponding enrollments
        db.execute("""
            INSERT OR IGNORE INTO student_subjects (
                student_id,
                subject_id
            )
            SELECT DISTINCT student_id, subject_id
            FROM attendance
        """)



def migrate_users_role_constraint():

    db = sqlite3.connect(app.config["DATABASE"])

    try:
        db.execute("PRAGMA foreign_keys = OFF")

        schema_row = db.execute("""
            SELECT sql
            FROM sqlite_master
            WHERE type = 'table' AND name = 'users'
        """).fetchone()

        if not schema_row:
            raise RuntimeError("Users table was not found.")

        schema = schema_row[0]

        if "'admin'" in schema and "'super_admin'" in schema:
            print("User role migration already completed.")
            return

        db.execute("BEGIN IMMEDIATE")

        db.execute("""
            CREATE TABLE users_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                roll_number TEXT UNIQUE,
                email TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,
                role TEXT NOT NULL CHECK(
                    role IN (
                        'student',
                        'teacher',
                        'admin',
                        'super_admin'
                    )
                ),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                subject TEXT DEFAULT 'Not assigned'
            )
        """)

        db.execute("""
            INSERT INTO users_new (
                id, name, roll_number, email,
                password, role, created_at, subject
            )
            SELECT
                id, name, roll_number, email,
                password, role, created_at, subject
            FROM users
        """)

        db.execute("DROP TABLE users")
        db.execute("ALTER TABLE users_new RENAME TO users")

        errors = db.execute(
            "PRAGMA foreign_key_check"
        ).fetchall()

        if errors:
            raise RuntimeError(
                f"Foreign-key check failed: {errors}"
            )

        db.commit()

        print("User role migration completed successfully.")

    except Exception:
        if db.in_transaction:
            db.rollback()
        raise

    finally:
        db.close()


def init_postgres_db():

    db = get_database_connection(
        app.config["DATABASE_URL"],
        app.config["DATABASE"]
    )

    try:
        # 1. Users
        db.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id BIGSERIAL PRIMARY KEY,
                name TEXT NOT NULL,
                roll_number TEXT UNIQUE,
                email TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,
                role TEXT NOT NULL CHECK (
                    role IN (
                        'student', 'teacher',
                        'admin', 'super_admin'
                    )
                ),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                subject TEXT DEFAULT 'Not assigned',
                is_admin INTEGER NOT NULL DEFAULT 0,
                is_active INTEGER DEFAULT 1
            )
        """)

        # 2. Email OTPs
        db.execute("""
            CREATE TABLE IF NOT EXISTS email_otps (
                id BIGSERIAL PRIMARY KEY,
                email TEXT NOT NULL,
                purpose TEXT NOT NULL CHECK (
                    purpose IN (
                        'registration',
                        'password_reset',
                        'super_admin_setup'
                    )
                ),
                otp_hash TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                attempts INTEGER DEFAULT 0,
                last_sent_at TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                used_at TEXT
            )
        """)

        db.execute("""
            CREATE INDEX IF NOT EXISTS idx_email_otps_lookup
            ON email_otps(email, purpose)
        """)

        # 3. Pending registrations
        db.execute("""
            CREATE TABLE IF NOT EXISTS pending_registrations (
                id BIGSERIAL PRIMARY KEY,
                name TEXT NOT NULL,
                roll_number TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # 4. Pending super admins
        db.execute("""
            CREATE TABLE IF NOT EXISTS pending_super_admin (
                id BIGSERIAL PRIMARY KEY,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # 5. Subjects
        db.execute("""
            CREATE TABLE IF NOT EXISTS subjects (
                id BIGSERIAL PRIMARY KEY,
                name TEXT NOT NULL,
                teacher_id BIGINT NOT NULL REFERENCES users(id),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(name, teacher_id)
            )
        """)

        # 6. Student-subject enrollment
        db.execute("""
            CREATE TABLE IF NOT EXISTS student_subjects (
                id BIGSERIAL PRIMARY KEY,
                student_id BIGINT NOT NULL REFERENCES users(id),
                subject_id BIGINT NOT NULL REFERENCES subjects(id),
                enrolled_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(student_id, subject_id)
            )
        """)

        # 7. Attendance
        db.execute("""
            CREATE TABLE IF NOT EXISTS attendance (
                id BIGSERIAL PRIMARY KEY,
                student_id BIGINT NOT NULL REFERENCES users(id),
                subject_id BIGINT NOT NULL REFERENCES subjects(id),
                attendance_date TEXT NOT NULL,
                status TEXT NOT NULL CHECK (
                    status IN ('Present', 'Absent')
                ),
                marked_by BIGINT NOT NULL REFERENCES users(id),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(student_id, subject_id, attendance_date)
            )
        """)

        # Create subjects from existing teacher profiles
        db.execute("""
            INSERT INTO subjects (name, teacher_id)
            SELECT TRIM(subject), id
            FROM users
            WHERE role = 'teacher'
              AND subject IS NOT NULL
              AND TRIM(subject) != ''
              AND TRIM(subject) != 'Not assigned'
            ON CONFLICT (name, teacher_id) DO NOTHING
        """)

        db.commit()
        print("PostgreSQL database initialized successfully.")

    except Exception:
        db.rollback()
        raise

    finally:
        db.close()


# Initialize the correct database for the environment.
if app.config.get("DATABASE_URL"):
    init_postgres_db()
else:
    init_db()
    migrate_users_role_constraint()


def generate_and_send_otp(email, purpose):

    now = datetime.now(timezone.utc)

    db = get_db()

    # Check resend cooldown
    previous = db.execute("""
        SELECT last_sent_at
        FROM email_otps
        WHERE email = ? AND purpose = ?
        ORDER BY id DESC
        LIMIT 1
    """, (email, purpose)).fetchone()

    if previous:
        last_sent = datetime.fromisoformat(
            previous["last_sent_at"]
        )

        if (now - last_sent).total_seconds() < 60:
            return False, "Please wait 60 seconds before requesting another OTP."

    # Generate a secure 6-digit OTP
    otp = f"{secrets.randbelow(1000000):06d}"

    otp_hash = generate_password_hash(otp)

    expires_at = (now + timedelta(minutes=5)).isoformat()

    # Remove previous OTP records
    db.execute("""
        DELETE FROM email_otps
        WHERE email = ? AND purpose = ?
    """, (email, purpose))

    # Store hashed OTP
    db.execute("""
        INSERT INTO email_otps (
            email, purpose, otp_hash,
            expires_at, attempts, last_sent_at
        )
        VALUES (?, ?, ?, ?, 0, ?)
    """, (
        email,
        purpose,
        otp_hash,
        expires_at,
        now.isoformat()
    ))

    db.commit()

    
    # Send OTP email using Brevo API
    try:
        api_key = os.environ.get("BREVO_API_KEY")

        sender_email = (
            app.config.get("MAIL_DEFAULT_SENDER")
            or app.config.get("MAIL_USERNAME")
        )

        if isinstance(sender_email, tuple):
            sender_email = sender_email[1]

        if not api_key or not sender_email:
            raise ValueError("Brevo API key or sender email is missing.")

        payload = {
            "sender": {
                "name": "Smart Attendance",
                "email": sender_email
            },
            "to": [
                {"email": email}
            ],
            "subject": "Smart Attendance - Email Verification",
            "textContent": (
                f"Your Smart Attendance OTP is: {otp}\n\n"
                "This OTP expires in 5 minutes.\n"
                "Do not share this code with anyone."
            )
        }

        request = urllib.request.Request(
            "https://api.brevo.com/v3/smtp/email",
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "accept": "application/json",
                "api-key": api_key,
                "content-type": "application/json"
            },
            method="POST"
        )

        with urllib.request.urlopen(request, timeout=20) as response:
            app.logger.info(
                "Brevo email API response: %s",
                response.status
            )

        return True, "OTP sent successfully."

    except Exception:
        try:
            db.execute("""
                DELETE FROM email_otps
                WHERE email = ? AND purpose = ?
            """, (email, purpose))

            db.commit()

        except Exception:
            db.rollback()
            app.logger.exception("Failed to clean up OTP record")

        app.logger.exception("Brevo OTP email sending failed")

        return False, "Unable to send OTP. Please try again later."


    except Exception:
        try:
            db.execute("""
                DELETE FROM email_otps
                WHERE email = ? AND purpose = ?
            """, (email, purpose))

            db.commit()

        except Exception:
            db.rollback()
            app.logger.exception("Failed to clean up OTP record")

        app.logger.exception("OTP email sending failed")

        return False, "Unable to send OTP. Please try again later."



def verify_email_otp(email, purpose, entered_otp):

    now = datetime.now(timezone.utc)

    db = get_db()

    record = db.execute("""
        SELECT *
        FROM email_otps
        WHERE email = ? AND purpose = ?
          AND used_at IS NULL
        ORDER BY id DESC
        LIMIT 1
    """, (email, purpose)).fetchone()

    if not record:
        return False, "Invalid or expired OTP."

    # Check expiry
    expires_at = datetime.fromisoformat(
        record["expires_at"]
    )

    if now >= expires_at:
        db.execute("""
            UPDATE email_otps
            SET used_at = ?
            WHERE id = ?
        """, (now.isoformat(), record["id"]))

        db.commit()

        return False, "OTP has expired."

    # Limit attempts
    if record["attempts"] >= 5:
        return False, "Too many incorrect attempts. Request a new OTP."

    # Check entered OTP
    if not check_password_hash(
        record["otp_hash"], entered_otp
    ):

        new_attempts = record["attempts"] + 1

        db.execute("""
            UPDATE email_otps
            SET attempts = ?,
                used_at = CASE
                    WHEN ? >= 5 THEN ?
                    ELSE used_at
                END
            WHERE id = ?
        """, (
            new_attempts,
            new_attempts,
            now.isoformat(),
            record["id"]
        ))

        db.commit()

        return False, "Incorrect OTP."

    # Mark OTP as used
    db.execute("""
        UPDATE email_otps
        SET used_at = ?
        WHERE id = ?
    """, (now.isoformat(), record["id"]))

    db.commit()

    return True, "Email verified successfully."



# ==================================================
# OVERALL ATTENDANCE CALCULATION
# ==================================================



def get_student_attendance_summary(student_id, subject_id=None, month=None):

    db = get_db()

    query = """
        SELECT
            COUNT(*) AS total_days,

            COALESCE(SUM(
                CASE
                    WHEN status = 'Present' THEN 1
                    ELSE 0
                END
            ), 0) AS present_days,

            COALESCE(SUM(
                CASE
                    WHEN status = 'Absent' THEN 1
                    ELSE 0
                END
            ), 0) AS absent_days

        FROM attendance
        WHERE student_id = ?
    """

    params = [student_id]

    if subject_id is not None:
        query += " AND subject_id = ?"
        params.append(subject_id)

    if month is not None:
        query += " AND substr(attendance_date, 1, 7) = ?"
        params.append(month)

    result = db.execute(query, params).fetchone()

    total_days = result["total_days"]
    present_days = result["present_days"]
    absent_days = result["absent_days"]

    percentage = (
        round((present_days / total_days) * 100, 2)
        if total_days > 0 else 0
    )

    if total_days == 0:
        eligibility = "Not Evaluated"
    elif percentage < 75:
        eligibility = "Not Eligible"
    else:
        eligibility = "Eligible"

    return {
        "total_days": total_days,
        "present_days": present_days,
        "absent_days": absent_days,
        "percentage": percentage,
        "eligibility": eligibility
    }




def get_student_subject_summaries(student_id):

    db = get_db()

    results = db.execute("""
        SELECT
            s.id AS subject_id,
            s.name AS subject_name,

            COUNT(a.id) AS total_days,

            COALESCE(SUM(
                CASE
                    WHEN a.status = 'Present' THEN 1
                    ELSE 0
                END
            ), 0) AS present_days,

            COALESCE(SUM(
                CASE
                    WHEN a.status = 'Absent' THEN 1
                    ELSE 0
                END
            ), 0) AS absent_days

        FROM attendance a

        JOIN subjects s
            ON s.id = a.subject_id

        WHERE a.student_id = ?

        GROUP BY s.id, s.name

        ORDER BY s.name ASC

    """, (student_id,)).fetchall()

    subject_summaries = []

    for result in results:

        total = result["total_days"]
        present = result["present_days"]
        absent = result["absent_days"]

        percentage = (
            round((present / total) * 100, 2)
            if total > 0 else 0
        )

        if total == 0:
            eligibility = "Not Evaluated"

        elif percentage < 75:
            eligibility = "Not Eligible"

        else:
            eligibility = "Eligible"

        attendance_goal = {
            "status": "Not Evaluated",
            "classes_needed": 0,
            "classes_can_miss": 0
        }

        if total > 0:

            if percentage < 75:

                attendance_goal["status"] = "Below 75%"

                attendance_goal["classes_needed"] = math.ceil(
                    (0.75 * total - present) / 0.25
                )

            else:

                attendance_goal["status"] = "Above 75%"

                attendance_goal["classes_can_miss"] = max(
                    0,
                    math.floor(
                        present / 0.75 - total + 0.0000001
                    )
                )

        subject_summaries.append({
            "subject_id": result["subject_id"],
            "subject_name": result["subject_name"],
            "total_days": total,
            "present_days": present,
            "absent_days": absent,
            "percentage": percentage,
            "eligibility": eligibility,
            "attendance_goal": attendance_goal
        })

    return subject_summaries


# ==================================================
# 3. LOGIN AND ROLE PROTECTION
# ==================================================

def login_required(view):

    @wraps(view)
    def wrapped_view(**kwargs):

        if "user_id" not in session:
            flash("Please login first.", "error")
            return redirect(url_for("login"))

        return view(**kwargs)

    return wrapped_view




def role_required(required_role):

    def decorator(view):

        @wraps(view)
        @login_required
        def wrapped_view(**kwargs):

            user_role = session.get("role")
            is_admin = session.get("is_admin", False)

            allowed = False

            if required_role == "student":
                allowed = user_role == "student"

            elif required_role == "teacher":
                allowed = user_role in ("teacher", "super_admin")

            elif required_role == "admin":
                allowed = (
                    user_role == "super_admin"
                    or bool(is_admin)
                )

            elif required_role == "super_admin":
                allowed = user_role == "super_admin"

            if not allowed:

                flash(
                    "You are not authorized to access this page.",
                    "error"
                )

                return redirect(url_for("dashboard"))

            return view(**kwargs)

        return wrapped_view

    return decorator


# ==================================================
# 4. PDF GENERATION FUNCTION
# ==================================================

def create_pdf_buffer(
    title,
    subtitle,
    table_data,
    page_size=A4
):

    buffer = io.BytesIO()

    document = SimpleDocTemplate(
        buffer,
        pagesize=page_size,
        rightMargin=15 * mm,
        leftMargin=15 * mm,
        topMargin=18 * mm,
        bottomMargin=18 * mm
    )

    styles = getSampleStyleSheet()

    elements = []

    elements.append(
        Paragraph(escape(str(title)), styles["Title"])
    )

    elements.append(Spacer(1, 8))

    elements.append(
        Paragraph(escape(str(subtitle)), styles["Normal"])
    )

    elements.append(Spacer(1, 18))

    table = Table(
        table_data,
        repeatRows=1,
        hAlign="LEFT"
    )

    table.setStyle(TableStyle([

        ("BACKGROUND", (0, 0), (-1, 0),
         colors.HexColor("#172554")),

        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),

        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),

        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),

        ("FONTSIZE", (0, 0), (-1, -1), 9),

        ("BOTTOMPADDING", (0, 0), (-1, -1), 9),

        ("TOPPADDING", (0, 0), (-1, -1), 9),

        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),

        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#f1f5f9")])

    ]))

    elements.append(table)

    document.build(elements)

    buffer.seek(0)

    return buffer


# ==================================================
# 5. INDIVIDUAL STUDENT PDF DOWNLOAD
# ==================================================

@app.route("/download-student-pdf/<int:student_id>")
@role_required("teacher")
def download_student_pdf(student_id):

    db = get_db()

    selected_month = request.args.get(
        "month"
    ) or date.today().strftime("%Y-%m")

    try:
        datetime.strptime(selected_month, "%Y-%m")

    except ValueError:

        flash("Invalid month selected.", "error")

        return redirect(url_for("attendance_reports"))

    student = db.execute("""
        SELECT id, name, roll_number, email
        FROM users
        WHERE id = ? AND role = 'student'
    """, (student_id,)).fetchone()

    if student is None:

        flash("Student not found.", "error")

        return redirect(url_for("attendance_reports"))

    records = db.execute("""
        SELECT attendance_date, status
        FROM attendance
        WHERE student_id = ?
        AND substr(attendance_date, 1, 7) = ?
        ORDER BY attendance_date ASC
    """, (student_id, selected_month)).fetchall()

    total_days = len(records)

    present_days = sum(
        record["status"] == "Present"
        for record in records
    )

    absent_days = sum(
        record["status"] == "Absent"
        for record in records
    )

    percentage = (
        round((present_days / total_days) * 100, 2)
        if total_days > 0 else 0
    )

    table_data = [
        ["Student Details", "Information"],

        ["Student Name", student["name"]],

        ["Roll Number", student["roll_number"]],

        ["Email", student["email"]],

        ["Report Month", selected_month],

        ["Total Days", str(total_days)],

        ["Present Days", str(present_days)],

        ["Absent Days", str(absent_days)],

        ["Attendance Percentage", f"{percentage}%"]
    ]

    table_data.append(["Attendance Date", "Status"])

    for record in records:

        table_data.append([
            record["attendance_date"],
            record["status"]
        ])

    if not records:

        table_data.append([
            "No attendance records",
            "-"
        ])

    pdf_buffer = create_pdf_buffer(
        "Individual Student Attendance Report",
        f"Generated on: {date.today().isoformat()}",
        table_data
    )

    filename = (
        f"attendance_{student['roll_number']}_{selected_month}.pdf"
    )

    return send_file(
        pdf_buffer,
        mimetype="application/pdf",
        as_attachment=True,
        download_name=filename
    )



def style_excel_sheet(ws, header_row=1):
    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        bold=True,
        color="FFFFFF",
        size=11
    )

    thin_border = Border(
        bottom=Side(style="thin", color="D9E2F3")
    )

    # Format header cells
    for cell in ws[header_row]:
        if isinstance(cell, MergedCell):
            continue

        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # Format all worksheet cells
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue

            cell.border = thin_border
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True
            )

    # Automatically adjust column widths
    for column_index, column_cells in enumerate(
        ws.iter_cols(), start=1
    ):
        max_length = 0

        for cell in column_cells:
            if isinstance(cell, MergedCell):
                continue

            if cell.value is not None:
                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        column_letter = get_column_letter(column_index)

        ws.column_dimensions[column_letter].width = min(
            max(max_length + 3, 12),
            35
        )

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False



def excel_file_response(workbook, filename):
    """Save a workbook in memory and send it as an Excel download."""

    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        as_attachment=True,
        download_name=filename
    )


# ==================================================
# 6. MONTHLY ATTENDANCE PDF DOWNLOAD
# ==================================================


@app.route("/download-monthly-pdf")
@role_required("teacher")
def download_monthly_pdf():

    db = get_db()

    selected_month = request.args.get(
        "month"
    ) or date.today().strftime("%Y-%m")

    try:
        datetime.strptime(selected_month, "%Y-%m")
    except ValueError:
        flash("Invalid month selected.", "error")
        return redirect(url_for("monthly_attendance"))

    user_role = session.get("role")
    is_admin = session.get("is_admin", False)
    teacher_id = session.get("user_id")

    selected_subject_id = request.args.get(
        "subject_id", type=int
    )

    # Admin and Super Admin can access all subjects.
    if user_role == "super_admin" or is_admin:

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            ORDER BY name ASC
        """).fetchall()

    else:

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            WHERE teacher_id = ?
            ORDER BY name ASC
        """, (teacher_id,)).fetchall()

    valid_subject_ids = {
        subject["id"] for subject in subjects
    }

    # Validate requested subject.
    if (
        selected_subject_id is not None
        and selected_subject_id not in valid_subject_ids
    ):
        flash("Invalid subject selected.", "error")
        return redirect(url_for("monthly_attendance"))

    # Build subject filter.
    subject_filter = ""
    params = [selected_month]

    if selected_subject_id is not None:
        subject_filter = "AND s.id = ?"
        params.append(selected_subject_id)

    elif not subjects:
        subject_filter = "AND 1 = 0"

    elif user_role != "super_admin" and not is_admin:
        subject_filter = "AND s.teacher_id = ?"
        params.append(teacher_id)

    students = db.execute(f"""
        SELECT
            u.name,
            u.roll_number,
            s.name AS subject_name,

            COUNT(a.attendance_date) AS total_days,

            COALESCE(SUM(
                CASE WHEN a.status = 'Present'
                THEN 1 ELSE 0 END
            ), 0) AS present_days,

            COALESCE(SUM(
                CASE WHEN a.status = 'Absent'
                THEN 1 ELSE 0 END
            ), 0) AS absent_days

        FROM student_subjects ss

        JOIN users u
            ON u.id = ss.student_id

        JOIN subjects s
            ON s.id = ss.subject_id

        LEFT JOIN attendance a
            ON a.student_id = u.id
            AND a.subject_id = s.id
            AND substr(a.attendance_date, 1, 7) = ?

        WHERE u.role = 'student'
        {subject_filter}

        GROUP BY
            u.id,
            u.name,
            u.roll_number,
            s.id,
            s.name

        ORDER BY
            s.name ASC,
            u.roll_number ASC

    """, params).fetchall()

    table_data = [[
        "Roll Number",
        "Student Name",
        "Subject",
        "Total Days",
        "Present",
        "Absent",
        "Percentage",
        "Status"
    ]]

    for student in students:

        total = student["total_days"]
        present = student["present_days"]
        absent = student["absent_days"]

        percentage = (
            round((present / total) * 100, 2)
            if total > 0 else 0
        )

        if total == 0:
            status = "Not Evaluated"
        elif percentage < 75:
            status = "Not Eligible"
        else:
            status = "Eligible"

        table_data.append([
            student["roll_number"],
            student["name"],
            student["subject_name"],
            str(total),
            str(present),
            str(absent),
            f"{percentage}%",
            status
        ])

    if not students:
        table_data.append([
            "-", "No enrolled students", "-", "0",
            "0", "0", "0%", "No Records"
        ])

    pdf_buffer = create_pdf_buffer(
        "Subject-wise Monthly Attendance Report",
        f"Report Month: {selected_month}",
        table_data,
        page_size=landscape(A4)
    )

    filename = f"monthly_attendance_{selected_month}.pdf"

    return send_file(
        pdf_buffer,
        mimetype="application/pdf",
        as_attachment=True,
        download_name=filename
    )


@app.route("/download-student-excel/<int:student_id>")
@role_required("teacher")
def download_student_excel(student_id):

    db = get_db()

    selected_month = request.args.get(
        "month"
    ) or date.today().strftime("%Y-%m")

    try:
        datetime.strptime(selected_month, "%Y-%m")
    except ValueError:
        flash("Invalid month selected.", "error")
        return redirect(url_for("attendance_reports"))

    user_role = session.get("role")
    is_admin = session.get("is_admin", False)
    teacher_id = session.get("user_id")

    selected_subject_id = request.args.get(
        "subject_id", type=int
    )

    student = db.execute("""
        SELECT id, name, roll_number, email
        FROM users
        WHERE id = ? AND role = 'student'
    """, (student_id,)).fetchone()

    if student is None:
        flash("Student not found.", "error")
        return redirect(url_for("attendance_reports"))

    # Get subjects in which this student is enrolled.
    if user_role == "super_admin" or is_admin:

        subjects = db.execute("""
            SELECT s.id, s.name
            FROM student_subjects ss
            JOIN subjects s ON s.id = ss.subject_id
            WHERE ss.student_id = ?
            ORDER BY s.name ASC
        """, (student_id,)).fetchall()

    else:

        subjects = db.execute("""
            SELECT s.id, s.name
            FROM student_subjects ss
            JOIN subjects s ON s.id = ss.subject_id
            WHERE ss.student_id = ?
            AND s.teacher_id = ?
            ORDER BY s.name ASC
        """, (student_id, teacher_id)).fetchall()

    valid_subject_ids = {
        subject["id"] for subject in subjects
    }

    if not subjects:
        flash(
            "You do not have permission to export this student's attendance.",
            "error"
        )
        return redirect(url_for("attendance_reports"))

    # Validate selected subject, if supplied.
    if (
        selected_subject_id is not None
        and selected_subject_id not in valid_subject_ids
    ):
        flash("Invalid subject selected.", "error")
        return redirect(url_for("attendance_reports"))

    if selected_subject_id is not None:
        subjects = [
            subject for subject in subjects
            if subject["id"] == selected_subject_id
        ]

    workbook = Workbook()

    # Sheet 1: Subject-wise Summary
    ws = workbook.active
    ws.title = "Subject Summary"

    ws.merge_cells("A1:F1")
    ws["A1"] = "Individual Student Attendance Report"
    ws["A1"].font = Font(
        bold=True,
        size=16,
        color="172554"
    )

    ws.append([])
    ws.append([
        "Student Name",
        "Roll Number",
        "Subject",
        "Total Days",
        "Present",
        "Absent",
        "Percentage",
        "Eligibility"
    ])

    for subject in subjects:

        summary = get_student_attendance_summary(
            student_id,
            subject["id"],
            selected_month
        )

        ws.append([
            student["name"],
            student["roll_number"],
            subject["name"],
            summary["total_days"],
            summary["present_days"],
            summary["absent_days"],
            f'{summary["percentage"]}%',
            summary["eligibility"]
        ])

    style_excel_sheet(ws, header_row=3)

    # Sheet 2: Daily Attendance
    daily_ws = workbook.create_sheet("Daily Attendance")

    daily_ws.append([
        "Attendance Date",
        "Subject",
        "Status"
    ])

    records = db.execute("""
        SELECT
            a.attendance_date,
            s.name AS subject_name,
            a.status

        FROM attendance a

        JOIN subjects s
            ON s.id = a.subject_id

        WHERE a.student_id = ?
        AND substr(a.attendance_date, 1, 7) = ?

        AND a.subject_id IN (
            SELECT ss.subject_id
            FROM student_subjects ss
            WHERE ss.student_id = ?
        )

        ORDER BY
            a.attendance_date ASC,
            s.name ASC

    """, (
        student_id,
        selected_month,
        student_id
    )).fetchall()

    # Keep only the subjects the current user is authorized to access.
    allowed_subject_ids = {
        subject["id"] for subject in subjects
    }

    daily_records = db.execute("""
        SELECT
            a.attendance_date,
            s.id AS subject_id,
            s.name AS subject_name,
            a.status

        FROM attendance a

        JOIN subjects s
            ON s.id = a.subject_id

        WHERE a.student_id = ?
        AND substr(a.attendance_date, 1, 7) = ?

        ORDER BY a.attendance_date ASC, s.name ASC

    """, (student_id, selected_month)).fetchall()

    filtered_records = [
        record for record in daily_records
        if record["subject_id"] in allowed_subject_ids
    ]

    if filtered_records:
        for record in filtered_records:
            daily_ws.append([
                record["attendance_date"],
                record["subject_name"],
                record["status"]
            ])
    else:
        daily_ws.append([
            "No attendance records", "-", "-"
        ])

    style_excel_sheet(daily_ws)

    filename = (
        f"attendance_{student['roll_number']}_{selected_month}.xlsx"
    )

    return excel_file_response(workbook, filename)


@app.route("/download-monthly-excel")
@role_required("teacher")
def download_monthly_excel():

    db = get_db()

    selected_month = request.args.get(
        "month"
    ) or date.today().strftime("%Y-%m")

    try:
        datetime.strptime(selected_month, "%Y-%m")
    except ValueError:
        flash("Invalid month selected.", "error")
        return redirect(url_for("monthly_attendance"))

    user_role = session.get("role")
    is_admin = session.get("is_admin", False)
    teacher_id = session.get("user_id")

    selected_subject_id = request.args.get(
        "subject_id", type=int
    )

    # Load subjects according to user permissions.
    if user_role == "super_admin" or is_admin:

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            ORDER BY name ASC
        """).fetchall()

    else:

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            WHERE teacher_id = ?
            ORDER BY name ASC
        """, (teacher_id,)).fetchall()

    valid_subject_ids = {
        subject["id"] for subject in subjects
    }

    # Validate selected subject.
    if (
        selected_subject_id is not None
        and selected_subject_id not in valid_subject_ids
    ):
        flash("Invalid subject selected.", "error")
        return redirect(url_for("monthly_attendance"))

    subject_filter = ""
    params = [selected_month]

    if selected_subject_id is not None:

        subject_filter = "AND s.id = ?"
        params.append(selected_subject_id)

    elif not subjects:

        subject_filter = "AND 1 = 0"

    elif user_role != "super_admin" and not is_admin:

        subject_filter = "AND s.teacher_id = ?"
        params.append(teacher_id)

    students = db.execute(f"""
        SELECT
            u.name,
            u.roll_number,
            s.name AS subject_name,

            COUNT(a.attendance_date) AS total_days,

            COALESCE(SUM(
                CASE WHEN a.status = 'Present'
                THEN 1 ELSE 0 END
            ), 0) AS present_days,

            COALESCE(SUM(
                CASE WHEN a.status = 'Absent'
                THEN 1 ELSE 0 END
            ), 0) AS absent_days

        FROM student_subjects ss

        JOIN users u
            ON u.id = ss.student_id

        JOIN subjects s
            ON s.id = ss.subject_id

        LEFT JOIN attendance a
            ON a.student_id = u.id
            AND a.subject_id = s.id
            AND substr(a.attendance_date, 1, 7) = ?

        WHERE u.role = 'student'
        {subject_filter}

        GROUP BY
            u.id,
            u.name,
            u.roll_number,
            s.id,
            s.name

        ORDER BY
            s.name ASC,
            u.roll_number ASC

    """, params).fetchall()

    workbook = Workbook()
    ws = workbook.active
    ws.title = "Monthly Attendance"

    ws.merge_cells("A1:H1")
    ws["A1"] = "Subject-wise Monthly Attendance Report"
    ws["A1"].font = Font(
        bold=True,
        size=16,
        color="172554"
    )

    ws["A2"] = "Report Month"
    ws["B2"] = selected_month

    ws.append([])

    ws.append([
        "Roll Number",
        "Student Name",
        "Subject",
        "Total Days",
        "Present",
        "Absent",
        "Percentage",
        "Eligibility"
    ])

    for student in students:

        total = student["total_days"]
        present = student["present_days"]
        absent = student["absent_days"]

        percentage = (
            round((present / total) * 100, 2)
            if total > 0 else 0
        )

        if total == 0:
            status = "Not Evaluated"
        elif percentage < 75:
            status = "Not Eligible"
        else:
            status = "Eligible"

        ws.append([
            student["roll_number"],
            student["name"],
            student["subject_name"],
            total,
            present,
            absent,
            f"{percentage}%",
            status
        ])

    if not students:
        ws.append([
            "-", "No enrolled students", "-", 0,
            0, 0, "0%", "No Records"
        ])

    style_excel_sheet(ws, header_row=4)

    filename = f"monthly_attendance_{selected_month}.xlsx"

    return excel_file_response(workbook, filename)


# ==================================================
# 7. HOME
# ==================================================

@app.route("/")
def home():

    if "user_id" in session:
        return redirect(url_for("dashboard"))

    return redirect(url_for("login"))


# ==================================================
# 8. LOGIN
# ==================================================

@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        email = request.form.get(
            "email", ""
        ).strip().lower()

        password = request.form.get("password", "")



        login_role = request.form.get("role", "")

        db = get_db()

        user = db.execute(
            "SELECT * FROM users WHERE email = ?",
            (email,)
        ).fetchone()


        role_matches = False

        if user:

            if login_role == "admin":
                role_matches = (
                    user["role"] == "teacher"
                    and user["is_admin"] == 1
                )

            elif login_role == "super_admin":
                role_matches = user["role"] == "super_admin"

            else:
                role_matches = user["role"] == login_role


        if (
            user
            and user["is_active"] == 1
            and role_matches
            and check_password_hash(user["password"], password)
        ):


            session.clear()

            session["user_id"] = user["id"]
            session["name"] = user["name"]
            session["role"] = user["role"]
            session["is_admin"] = (
                user["role"] == "super_admin"
                or (
                    user["role"] == "teacher"
                    and user["is_admin"] == 1
                )
            )

            flash("Login successful!", "success")

            return redirect(url_for("dashboard"))

        flash(
            "Invalid email, password, or account type.",
            "error"
        )

    return render_template("login.html")




# ==================================================
# 9. STUDENT REGISTRATION
# ==================================================


# ==================================================
# 9. STUDENT REGISTRATION WITH EMAIL OTP
# ==================================================

@app.route("/setup-super-admin", methods=["GET", "POST"])
def setup_super_admin():
    if not SUPER_ADMIN_EMAIL:
        return "Super Admin email is not configured.", 500

    db = get_db()

    # Allow setup only once.
    existing_admin = db.execute("""
        SELECT id FROM users
        WHERE role = 'super_admin'
        LIMIT 1
    """).fetchone()

    if existing_admin:
        return "Super Admin setup has already been completed.", 403

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if email != SUPER_ADMIN_EMAIL:
            flash("This email is not authorized for Super Admin setup.", "error")
            return redirect(url_for("setup_super_admin"))

        if not name or not password or not confirm_password:
            flash("Please fill in all fields.", "error")
            return redirect(url_for("setup_super_admin"))

        if len(password) < 8:
            flash("Password must contain at least 8 characters.", "error")
            return redirect(url_for("setup_super_admin"))

        if password != confirm_password:
            flash("Passwords do not match.", "error")
            return redirect(url_for("setup_super_admin"))

        existing_user = db.execute("""
            SELECT id FROM users WHERE email = ?
        """, (email,)).fetchone()

        if existing_user:
            flash("An account already exists with this email.", "error")
            return redirect(url_for("setup_super_admin"))

        db.execute("""
            DELETE FROM pending_super_admin
        """)

        db.execute("""
            INSERT INTO pending_super_admin (name, email, password)
            VALUES (?, ?, ?)
        """, (
            name,
            email,
            generate_password_hash(password)
        ))
        db.commit()

        success, message = generate_and_send_otp(email, "super_admin_setup")

        if not success:
            db.execute("""
                DELETE FROM pending_super_admin WHERE email = ?
            """, (email,))
            db.commit()
            flash(message, "error")
            return redirect(url_for("setup_super_admin"))

        session["super_admin_setup_email"] = email

        flash("OTP sent to your authorized email address.", "success")
        return redirect(url_for("verify_super_admin"))

    return render_template("setup_super_admin.html")

@app.route("/verify-super-admin", methods=["GET", "POST"])
def verify_super_admin():
    email = session.get("super_admin_setup_email")

    if not email or email != SUPER_ADMIN_EMAIL:
        flash("Please start Super Admin setup again.", "error")
        return redirect(url_for("setup_super_admin"))

    db = get_db()

    pending = db.execute("""
        SELECT * FROM pending_super_admin
        WHERE email = ?
    """, (email,)).fetchone()

    if not pending:
        session.pop("super_admin_setup_email", None)
        flash("Registration details not found. Please try again.", "error")
        return redirect(url_for("setup_super_admin"))

    if request.method == "POST":
        otp = request.form.get("otp", "").strip()

        if not otp.isdigit() or len(otp) != 6:
            flash("Enter a valid 6-digit OTP.", "error")
            return redirect(url_for("verify_super_admin"))

        valid, message = verify_email_otp(
            email, "super_admin_setup", otp
        )

        if not valid:
            flash(message, "error")
            return redirect(url_for("verify_super_admin"))

        existing_admin = db.execute("""
            SELECT id FROM users
            WHERE role = 'super_admin'
            LIMIT 1
        """).fetchone()

        existing_user = db.execute("""
            SELECT id FROM users WHERE email = ?
        """, (email,)).fetchone()

        if existing_admin or existing_user:
            flash("Super Admin setup is no longer available.", "error")
            return redirect(url_for("login"))

        db.execute("""
            INSERT INTO users (name, email, password, role)
            VALUES (?, ?, ?, 'super_admin')
        """, (
            pending["name"],
            email,
            pending["password"]
        ))

        db.execute("""
            DELETE FROM pending_super_admin
            WHERE email = ?
        """, (email,))

        db.commit()

        session.pop("super_admin_setup_email", None)

        flash("Super Admin account created successfully. Please log in.", "success")
        return redirect(url_for("login"))

    return render_template("verify_super_admin.html")

@app.route("/register", methods=["GET", "POST"])
def register():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        roll = request.form.get("roll_number", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not all([name, roll, email, password]):
            flash("Please fill in all fields.", "error")
            return redirect(url_for("register"))

        if password != confirm_password:
            flash("Passwords do not match.", "error")
            return redirect(url_for("register"))

        if len(password) < 8:
            flash(
                "Password must contain at least 8 characters.",
                "error"
            )
            return redirect(url_for("register"))

        db = get_db()

        # Check whether this email or roll number already exists
        existing_user = db.execute("""
            SELECT id FROM users
            WHERE email = ? OR roll_number = ?
        """, (email, roll)).fetchone()

        if existing_user:
            flash(
                "Email or roll number already exists.",
                "error"
            )
            return redirect(url_for("register"))

        # Check for an existing pending registration
        pending = db.execute("""
            SELECT email, roll_number
            FROM pending_registrations
            WHERE email = ? OR roll_number = ?
        """, (email, roll)).fetchone()

        if pending and (
            pending["email"] != email
            or pending["roll_number"] != roll
        ):
            flash(
                "This email or roll number is already awaiting verification.",
                "error"
            )
            return redirect(url_for("register"))

        # Store registration temporarily with a hashed password
        try:
            db.execute("""
                INSERT INTO pending_registrations
                    (name, roll_number, email, password)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(email) DO UPDATE SET
                    name = excluded.name,
                    roll_number = excluded.roll_number,
                    password = excluded.password,
                    created_at = CURRENT_TIMESTAMP
            """, (
                name,
                roll,
                email,
                generate_password_hash(password)
            ))

            db.commit()

        except DATABASE_INTEGRITY_ERRORS:
            flash(
                "This roll number is already awaiting verification.",
                "error"
            )
            return redirect(url_for("register"))

        # Send registration OTP
        success, message = generate_and_send_otp(
            email,
            "registration"
        )

        if not success:
            flash(message, "error")
            return redirect(url_for("register"))

        flash(
            "OTP sent to your Gmail. Please verify your email.",
            "success"
        )

        return redirect(
            url_for("verify_registration", email=email)
        )

    return render_template("register.html")


# ==================================================
# 10. VERIFY STUDENT REGISTRATION OTP
# ==================================================

@app.route("/verify-registration", methods=["GET", "POST"])
def verify_registration():

    email = request.args.get(
        "email",
        request.form.get("email", "")
    ).strip().lower()

    if not email:
        flash("Please start registration again.", "error")
        return redirect(url_for("register"))

    db = get_db()

    pending = db.execute("""
        SELECT *
        FROM pending_registrations
        WHERE email = ?
    """, (email,)).fetchone()

    if not pending:
        flash(
            "No pending registration found. Please register again.",
            "error"
        )
        return redirect(url_for("register"))

    if request.method == "POST":

        otp = request.form.get("otp", "").strip()

        if not otp or not otp.isdigit() or len(otp) != 6:
            flash("Please enter a valid 6-digit OTP.", "error")
            return redirect(
                url_for("verify_registration", email=email)
            )

        verified, message = verify_email_otp(
            email,
            "registration",
            otp
        )

        if not verified:
            flash(message, "error")
            return redirect(
                url_for("verify_registration", email=email)
            )

        try:
            db.execute("""
                INSERT INTO users
                    (name, roll_number, email, password, role)
                VALUES (?, ?, ?, ?, 'student')
            """, (
                pending["name"],
                pending["roll_number"],
                pending["email"],
                pending["password"]
            ))

            db.execute("""
                DELETE FROM pending_registrations
                WHERE email = ?
            """, (email,))

            db.commit()

        except DATABASE_INTEGRITY_ERRORS:
            db.rollback()
            flash(
                "Email or roll number already exists. Please contact the administrator.",
                "error"
            )
            return redirect(url_for("register"))

        flash(
            "Email verified! Registration successful. Please login.",
            "success"
        )

        return redirect(url_for("login"))

    return render_template(
        "verify_registration.html",
        email=email
    )

# ==================================================
# RESEND STUDENT REGISTRATION OTP
# ==================================================

@app.route("/resend-registration-otp", methods=["POST"])
def resend_registration_otp():

    email = request.form.get("email", "").strip().lower()

    if not email:
        flash("Please start registration again.", "error")
        return redirect(url_for("register"))

    db = get_db()

    pending = db.execute("""
        SELECT email
        FROM pending_registrations
        WHERE email = ?
    """, (email,)).fetchone()

    if not pending:
        flash("No pending registration found.", "error")
        return redirect(url_for("register"))

    success, message = generate_and_send_otp(
        email,
        "registration"
    )

    if success:
        flash("A new OTP has been sent to your email.", "success")
    else:
        flash(message, "error")

    return redirect(
        url_for("verify_registration", email=email)
    )

# ==================================================
# FORGOT PASSWORD - REQUEST OTP
# ==================================================

@app.route("/forgot-password", methods=["GET", "POST"])
def forgot_password():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()

        if not email:
            flash("Please enter your email address.", "error")
            return redirect(url_for("forgot_password"))

        db = get_db()

        # Check whether this email belongs to an account
        user = db.execute("""
            SELECT id
            FROM users
            WHERE email = ?
        """, (email,)).fetchone()

        # Send OTP only when the account exists
        if user:
            generate_and_send_otp(
                email,
                "password_reset"
            )

        # Same message whether account exists or not
        flash(
            "If an account exists with this email, "
            "a password reset OTP will be sent.",
            "success"
        )

        return redirect(
            url_for("verify_password_reset", email=email)
        )

    return render_template("forgot_password.html")


# ==================================================
# PASSWORD RESET - VERIFY OTP
# ==================================================

@app.route("/verify-password-reset", methods=["GET", "POST"])
def verify_password_reset():

    email = request.args.get(
        "email",
        request.form.get("email", "")
    ).strip().lower()

    if not email:
        flash("Please enter your email again.", "error")
        return redirect(url_for("forgot_password"))

    if request.method == "POST":

        otp = request.form.get("otp", "").strip()

        if not otp or not otp.isdigit() or len(otp) != 6:
            flash("Please enter a valid 6-digit OTP.", "error")
            return redirect(
                url_for("verify_password_reset", email=email)
            )

        db = get_db()

        user = db.execute("""
            SELECT id
            FROM users
            WHERE email = ?
        """, (email,)).fetchone()

        if not user:
            flash("Invalid or expired OTP.", "error")
            return redirect(url_for("forgot_password"))

        verified, message = verify_email_otp(
            email,
            "password_reset",
            otp
        )

        if not verified:
            flash(message, "error")
            return redirect(
                url_for("verify_password_reset", email=email)
            )

        # Authorize this session to reset this account's password
        session.pop("password_reset_verified_email", None)
        session["password_reset_verified_email"] = email

        flash("OTP verified. You can now create a new password.", "success")

        return redirect(url_for("set_new_password"))

    return render_template(
        "verify_password_reset.html",
        email=email
    )


# ==================================================
# PASSWORD RESET - SET NEW PASSWORD
# ==================================================

@app.route("/set-new-password", methods=["GET", "POST"])
def set_new_password():

    email = session.get("password_reset_verified_email")

    # Only users who verified their OTP can continue
    if not email:
        flash("Please verify your reset OTP first.", "error")
        return redirect(url_for("forgot_password"))

    if request.method == "POST":

        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not password or not confirm_password:
            flash("Please fill in both password fields.", "error")
            return redirect(url_for("set_new_password"))

        if password != confirm_password:
            flash("Passwords do not match.", "error")
            return redirect(url_for("set_new_password"))

        if len(password) < 8:
            flash("Password must contain at least 8 characters.", "error")
            return redirect(url_for("set_new_password"))

        db = get_db()

        db.execute("""
            UPDATE users
            SET password = ?
            WHERE email = ?
        """, (
            generate_password_hash(password),
            email
        ))

        db.commit()

        # Remove reset permission after successful password change
        session.pop("password_reset_verified_email", None)

        flash(
            "Password changed successfully. Please login with your new password.",
            "success"
        )

        return redirect(url_for("login"))

    return render_template("set_new_password.html")

# ==================================================
# 10. TEACHER CREATES STUDENT
# ==================================================

@app.route("/create-student", methods=["GET", "POST"])
@role_required("teacher")
def create_student():

    if request.method == "POST":

        name = request.form.get("name", "").strip()

        roll = request.form.get("roll_number", "").strip()

        email = request.form.get("email", "").strip().lower()

        password = request.form.get("password", "")

        if not all([name, roll, email, password]):

            flash("Please fill in all fields.", "error")

            return redirect(url_for("create_student"))

        if len(password) < 8:

            flash(
                "Password must contain at least 8 characters.",
                "error"
            )

            return redirect(url_for("create_student"))

        try:

            db = get_db()

            db.execute("""
                INSERT INTO users
                (name, roll_number, email, password, role)
                VALUES (?, ?, ?, ?, 'student')
            """, (
                name,
                roll,
                email,
                generate_password_hash(password)
            ))

            db.commit()

            flash(
                "Student account created successfully.",
                "success"
            )

            return redirect(url_for("dashboard"))

        except DATABASE_INTEGRITY_ERRORS:

            flash(
                "Email or roll number already exists.",
                "error"
            )

    return render_template("create_student.html")


# ==================================================
# 11. STUDENT MANAGEMENT
# ==================================================

@app.route("/students")
@role_required("teacher")
def students():

    db = get_db()

    student_list = db.execute("""
        SELECT
            id,
            name,
            roll_number,
            email,

            datetime(
                created_at,
                '+5 hours',
                '+30 minutes'
            ) AS created_at

        FROM users

        WHERE role = 'student'

        ORDER BY id DESC

    """).fetchall()

    return render_template(
        "students.html",
        students=student_list,
        total_students=len(student_list)
    )


# ==================================================
# 12. EDIT STUDENT
# ==================================================

@app.route("/edit-student/<int:student_id>", methods=["GET", "POST"])
@role_required("teacher")
def edit_student(student_id):

    db = get_db()

    return_page = (
        "super_admin_student_management"
        if session.get("role") == "super_admin"
        else "students"
    )

    student = db.execute("""
        SELECT id, name, roll_number, email
        FROM users
        WHERE id = ? AND role = 'student'
    """, (student_id,)).fetchone()

    if student is None:

        flash("Student not found.", "error")

        return redirect(url_for(return_page))

    if request.method == "POST":

        name = request.form.get("name", "").strip()

        roll = request.form.get("roll_number", "").strip()

        email = request.form.get("email", "").strip().lower()

        if not all([name, roll, email]):

            flash("Please fill in all fields.", "error")

            return redirect(
                url_for("edit_student", student_id=student_id)
            )

        try:

            db.execute("""
                UPDATE users

                SET name = ?,
                    roll_number = ?,
                    email = ?

                WHERE id = ? AND role = 'student'

            """, (
                name,
                roll,
                email,
                student_id
            ))

            db.commit()

            flash(
                "Student details updated successfully!",
                "success"
            )

            return redirect(url_for(return_page))

        except DATABASE_INTEGRITY_ERRORS:

            flash(
                "Email or roll number already exists.",
                "error"
            )

    return render_template(
        "edit_student.html",
        student=student
    )


# ==================================================
# 13. DELETE STUDENT
# ==================================================

@app.route("/delete-student/<int:student_id>", methods=["POST"])
@role_required("teacher")
def delete_student(student_id):

    db = get_db()

    student = db.execute("""
        SELECT id, name
        FROM users
        WHERE id = ? AND role = 'student'
    """, (student_id,)).fetchone()

    if student is None:

        flash("Student not found.", "error")

        return redirect(url_for("students"))

    # Delete related attendance first.
    db.execute(
        "DELETE FROM attendance WHERE student_id = ?",
        (student_id,)
    )

    db.execute(
        "DELETE FROM users WHERE id = ? AND role = 'student'",
        (student_id,)
    )

    db.commit()

    flash(
        f"Student {student['name']} deleted successfully.",
        "success"
    )

    return redirect(url_for("students"))


# ==================================================
# 14. DAILY ATTENDANCE
# ==================================================


@app.route("/attendance", methods=["GET", "POST"])
@role_required("teacher")
def attendance():

    db = get_db()
    teacher_id = session["user_id"]

    # Get the teacher's current subject
    teacher = db.execute("""
        SELECT subject
        FROM users
        WHERE id = ? AND role = 'teacher'
    """, (teacher_id,)).fetchone()

    if teacher is None or not teacher["subject"] or teacher["subject"] == "Not assigned":

        flash("Please assign your teaching subject first.", "error")
        return redirect(url_for("teacher_subject"))

    # Find the subject ID belonging to this teacher
    subject = db.execute("""
        SELECT id, name
        FROM subjects
        WHERE teacher_id = ? AND name = ?
    """, (teacher_id, teacher["subject"].strip())).fetchone()

    if subject is None:

        flash("Your subject record was not found. Please update your subject.", "error")
        return redirect(url_for("teacher_subject"))

    subject_id = subject["id"]

    selected_date = (
        request.form.get("attendance_date")
        if request.method == "POST"
        else request.args.get("date")
    ) or date.today().isoformat()

    try:
        date.fromisoformat(selected_date)

    except ValueError:

        flash("Invalid date selected.", "error")
        return redirect(url_for("attendance"))


    students = db.execute("""
        SELECT DISTINCT
            u.id,
            u.name,
            u.roll_number,
            u.email
        FROM users u

        INNER JOIN student_subjects ss
            ON ss.student_id = u.id

        WHERE u.role = 'student'
        AND ss.subject_id = ?

        ORDER BY u.roll_number ASC
    """, (subject_id,)).fetchall()


    if request.method == "POST":

        if not students:

            flash(
                "No students are enrolled in your subject yet. "
                "Please enroll students before marking attendance.",
                "error"
            )

            return redirect(url_for("attendance"))

        for student in students:

            status = request.form.get(
                f"status_{student['id']}"
            )

            if status not in ["Present", "Absent"]:

                flash(
                    "Select attendance for every student.",
                    "error"
                )

                return redirect(
                    url_for("attendance", date=selected_date)
                )

        try:

            for student in students:

                status = request.form.get(
                    f"status_{student['id']}"
                )

                db.execute("""
                    INSERT INTO attendance
                    (
                        student_id,
                        subject_id,
                        attendance_date,
                        status,
                        marked_by
                    )
                    VALUES (?, ?, ?, ?, ?)

                    ON CONFLICT(
                        student_id,
                        subject_id,
                        attendance_date
                    )

                    DO UPDATE SET
                        status = excluded.status,
                        marked_by = excluded.marked_by

                """, (
                    student["id"],
                    subject_id,
                    selected_date,
                    status,
                    teacher_id
                ))

            db.commit()

            flash(
                "Attendance saved successfully!",
                "success"
            )

            return redirect(
                url_for("attendance", date=selected_date)
            )

        except DATABASE_ERRORS:

            db.rollback()

            flash(
                "Unable to save attendance.",
                "error"
            )

    # Load attendance only for this teacher's subject
    records = db.execute("""
        SELECT student_id, status
        FROM attendance
        WHERE attendance_date = ?
        AND subject_id = ?
    """, (selected_date, subject_id)).fetchall()

    attendance_records = {
        record["student_id"]: record["status"]
        for record in records
    }

    present_count = sum(
        status == "Present"
        for status in attendance_records.values()
    )

    absent_count = sum(
        status == "Absent"
        for status in attendance_records.values()
    )

    return render_template(
        "attendance.html",
        students=students,
        selected_date=selected_date,
        attendance_records=attendance_records,
        present_count=present_count,
        absent_count=absent_count
    )


# ==================================================
# 15. INDIVIDUAL ATTENDANCE REPORTS
# ==================================================


@app.route("/attendance-reports")
@role_required("teacher")
def attendance_reports():

    db = get_db()

    user_role = session.get("role")
    is_admin = session.get("is_admin", False)
    teacher_id = session.get("user_id")

    # Admin and Super Admin can view all subjects.
    # Regular teachers can view only their own subject.


    if user_role == "super_admin" or is_admin:

        selected_subject_id = request.args.get(
            "subject_id", type=int
        )

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            ORDER BY name ASC
        """).fetchall()

        students = []

    else:

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            WHERE teacher_id = ?
            ORDER BY name ASC
        """, (teacher_id,)).fetchall()

        selected_subject_id = request.args.get(
            "subject_id", type=int
        )

        if selected_subject_id is None and subjects:
            selected_subject_id = subjects[0]["id"]

        students = []



    # Validate selected subject.

    valid_subject_ids = {
        subject["id"] for subject in subjects
    }

    if selected_subject_id not in valid_subject_ids:

        selected_subject_id = (
            subjects[0]["id"] if subjects else None
        )

        if request.args.get("subject_id"):
            flash("Invalid subject selected.", "error")

    # Load only students enrolled in the selected subject.

    if selected_subject_id is not None:

        students = db.execute("""
            SELECT u.id, u.name, u.roll_number
            FROM users u
            JOIN student_subjects ss
                ON ss.student_id = u.id
            WHERE u.role = 'student'
            AND ss.subject_id = ?
            ORDER BY u.roll_number ASC
        """, (selected_subject_id,)).fetchall()
    selected_student_id = request.args.get(
        "student_id", type=int
    )

    selected_month = request.args.get(
        "month"
    ) or date.today().strftime("%Y-%m")

    try:
        datetime.strptime(selected_month, "%Y-%m")

    except ValueError:
        selected_month = date.today().strftime("%Y-%m")
        flash("Invalid month selected.", "error")

    student = None
    records = []

    total_days = 0
    present_count = 0
    absent_count = 0
    attendance_percentage = 0

    if selected_student_id and selected_subject_id:

        student = db.execute("""
            SELECT u.id, u.name, u.roll_number, u.email
            FROM users u
            JOIN student_subjects ss
                ON ss.student_id = u.id
            WHERE u.id = ?
            AND u.role = 'student'
            AND ss.subject_id = ?
        """, (
            selected_student_id,
            selected_subject_id
        )).fetchone()

        # Regular teacher must own the selected subject.
        if student and not (user_role == "super_admin" or is_admin):

            student_subject = db.execute("""
                SELECT id
                FROM subjects
                WHERE id = ?
                AND teacher_id = ?
            """, (
                selected_subject_id,
                teacher_id
            )).fetchone()

            if not student_subject:
                student = None

        if student:

            records = db.execute("""
                SELECT attendance_date, status
                FROM attendance
                WHERE student_id = ?
                AND subject_id = ?
                AND substr(attendance_date, 1, 7) = ?
                ORDER BY attendance_date DESC
            """, (
                selected_student_id,
                selected_subject_id,
                selected_month
            )).fetchall()

            total_days = len(records)

            present_count = sum(
                record["status"] == "Present"
                for record in records
            )

            absent_count = sum(
                record["status"] == "Absent"
                for record in records
            )

            if total_days > 0:

                attendance_percentage = round(
                    (present_count / total_days) * 100,
                    2
                )

        else:
            flash(
                "Student is not enrolled in the selected subject.",
                "error"
            )

    return render_template(
        "attendance_reports.html",
        students=students,
        subjects=subjects,
        selected_subject_id=selected_subject_id,
        student=student,
        records=records,
        selected_student_id=selected_student_id,
        selected_month=selected_month,
        total_days=total_days,
        present_count=present_count,
        absent_count=absent_count,
        attendance_percentage=attendance_percentage
    )

# ==================================================
# 16. MONTHLY ATTENDANCE OVERVIEW
# ==================================================


@app.route("/monthly-attendance")
@role_required("teacher")
def monthly_attendance():

    db = get_db()

    selected_month = request.args.get(
        "month"
    ) or date.today().strftime("%Y-%m")

    try:
        datetime.strptime(selected_month, "%Y-%m")
    except ValueError:
        selected_month = date.today().strftime("%Y-%m")
        flash("Invalid month selected.", "error")

    user_role = session.get("role")
    is_admin = session.get("is_admin", False)
    teacher_id = session.get("user_id")

    # Admin and Super Admin can view all subjects.
    if user_role == "super_admin" or is_admin:

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            ORDER BY name ASC
        """).fetchall()

    else:

        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            WHERE teacher_id = ?
            ORDER BY name ASC
        """, (teacher_id,)).fetchall()

    # Get attendance separately for each student and subject.
    if subjects:

        if user_role == "super_admin" or is_admin:

            subject_condition = ""

            params = [selected_month]

        else:

            subject_condition = "AND s.teacher_id = ?"

            params = [selected_month, teacher_id]

        students = db.execute(f"""
            SELECT
                u.id,
                u.name,
                u.roll_number,

                s.id AS subject_id,
                s.name AS subject_name,

                COUNT(a.attendance_date) AS total_days,

                COALESCE(
                    SUM(
                        CASE
                            WHEN a.status = 'Present' THEN 1
                            ELSE 0
                        END
                    ), 0
                ) AS present_days,

                COALESCE(
                    SUM(
                        CASE
                            WHEN a.status = 'Absent' THEN 1
                            ELSE 0
                        END
                    ), 0
                ) AS absent_days,

                CASE
                    WHEN COUNT(a.attendance_date) > 0

                    THEN ROUND(
                        100.0 * SUM(
                            CASE
                                WHEN a.status = 'Present' THEN 1
                                ELSE 0
                            END
                        ) / COUNT(a.attendance_date),
                        2
                    )

                    ELSE 0

                END AS attendance_percentage

            FROM student_subjects ss

            JOIN users u
                ON u.id = ss.student_id

            JOIN subjects s
                ON s.id = ss.subject_id

            LEFT JOIN attendance a
                ON a.student_id = u.id
                AND a.subject_id = s.id
                AND substr(a.attendance_date, 1, 7) = ?

            WHERE u.role = 'student'
            {subject_condition}

            GROUP BY
                u.id,
                u.name,
                u.roll_number,
                s.id,
                s.name

            ORDER BY
                s.name ASC,
                u.roll_number ASC

        """, params).fetchall()

    else:
        students = []

    # Statistics are calculated per student-subject record.
    total_students = len(students)

    low_attendance_count = sum(
        1 for student in students
        if student["total_days"] > 0
        and student["attendance_percentage"] < 75
    )

    students_with_records = [
        student for student in students
        if student["total_days"] > 0
    ]

    average_attendance = 0

    if students_with_records:

        average_attendance = round(
            sum(
                student["attendance_percentage"]
                for student in students_with_records
            ) / len(students_with_records),
            2
        )

    return render_template(
        "monthly_attendance.html",
        students=students,
        subjects=subjects,
        selected_month=selected_month,
        total_students=total_students,
        low_attendance_count=low_attendance_count,
        average_attendance=average_attendance
    )


# ==================================================
# EXAM ELIGIBILITY REPORT
# ==================================================


@app.route("/exam-eligibility")
@role_required("teacher")
def exam_eligibility():

    db = get_db()

    user_role = session.get("role")
    is_admin = session.get("is_admin", False)
    teacher_id = session.get("user_id")

    # Admin and Super Admin can view all enrolled subjects.
    # Regular teachers can view only their own subjects.

    if user_role == "super_admin" or is_admin:

        enrollments = db.execute("""
            SELECT
                u.id,
                u.name,
                u.roll_number,
                u.email,
                s.id AS subject_id,
                s.name AS subject_name
            FROM student_subjects ss
            JOIN users u ON u.id = ss.student_id
            JOIN subjects s ON s.id = ss.subject_id
            WHERE u.role = 'student'
            ORDER BY s.name ASC, u.roll_number ASC
        """).fetchall()

    else:

        enrollments = db.execute("""
            SELECT
                u.id,
                u.name,
                u.roll_number,
                u.email,
                s.id AS subject_id,
                s.name AS subject_name
            FROM student_subjects ss
            JOIN users u ON u.id = ss.student_id
            JOIN subjects s ON s.id = ss.subject_id
            WHERE u.role = 'student'
            AND s.teacher_id = ?
            ORDER BY s.name ASC, u.roll_number ASC
        """, (teacher_id,)).fetchall()

    student_results = []

    for enrollment in enrollments:

        summary = get_student_attendance_summary(
            enrollment["id"],
            enrollment["subject_id"]
        )

        student_results.append({
            "id": enrollment["id"],
            "name": enrollment["name"],
            "roll_number": enrollment["roll_number"],
            "email": enrollment["email"],
            "subject_id": enrollment["subject_id"],
            "subject_name": enrollment["subject_name"],
            **summary
        })

    low_attendance_students = [
        student for student in student_results
        if student["eligibility"] == "Not Eligible"
    ]

    eligible_count = sum(
        student["eligibility"] == "Eligible"
        for student in student_results
    )

    not_evaluated_count = sum(
        student["eligibility"] == "Not Evaluated"
        for student in student_results
    )

    return render_template(
        "exam_eligibility.html",
        students=student_results,
        low_attendance_students=low_attendance_students,
        eligible_count=eligible_count,
        not_eligible_count=len(low_attendance_students),
        not_evaluated_count=not_evaluated_count
    )



# ==================================================
# STUDENT: MY ATTENDANCE
# ==================================================



@app.route("/my-attendance")
@role_required("student")
def my_attendance():

    db = get_db()
    student_id = session["user_id"]

    selected_month = request.args.get("month", "").strip()

    # Validate the selected month
    if selected_month:
        try:
            datetime.strptime(selected_month, "%Y-%m")
        except ValueError:
            selected_month = ""

    # Get available attendance months
    months = db.execute("""
        SELECT DISTINCT SUBSTR(attendance_date, 1, 7) AS month
        FROM attendance
        WHERE student_id = ?
        ORDER BY month DESC
    """, (student_id,)).fetchall()

    # Get attendance records with subject names
    if selected_month:
        records = db.execute("""
            SELECT
                a.attendance_date,
                a.status,
                s.name AS subject
            FROM attendance a
            JOIN subjects s ON s.id = a.subject_id
            WHERE a.student_id = ?
            AND SUBSTR(a.attendance_date, 1, 7) = ?
            ORDER BY a.attendance_date DESC, s.name ASC
        """, (student_id, selected_month)).fetchall()

    else:
        records = db.execute("""
            SELECT
                a.attendance_date,
                a.status,
                s.name AS subject
            FROM attendance a
            JOIN subjects s ON s.id = a.subject_id
            WHERE a.student_id = ?
            ORDER BY a.attendance_date DESC, s.name ASC
        """, (student_id,)).fetchall()

    # Calculate statistics
    monthly_total_days = len(records)

    monthly_present_days = sum(
        1 for record in records
        if record["status"] == "Present"
    )

    monthly_absent_days = sum(
        1 for record in records
        if record["status"] == "Absent"
    )

    monthly_percentage = (
        round((monthly_present_days / monthly_total_days) * 100, 2)
        if monthly_total_days > 0 else 0
    )

    monthly_summary = {
        "total_days": monthly_total_days,
        "present_days": monthly_present_days,
        "absent_days": monthly_absent_days,
        "percentage": monthly_percentage
    }

    # Overall attendance summary
    attendance_summary = get_student_attendance_summary(student_id)

    return render_template(
        "my_attendance.html",
        records=records,
        attendance_summary=attendance_summary,
        months=months,
        selected_month=selected_month,
        monthly_summary=monthly_summary
    )




# ==================================================
# STUDENT: ATTENDANCE SUMMARY
# ==================================================


@app.route("/my-attendance-summary")
@role_required("student")
def my_attendance_summary():

    student_id = session["user_id"]

    subject_summaries = get_student_subject_summaries(student_id)

    return render_template(
        "my_attendance_summary.html",
        subject_summaries=subject_summaries
    )
# ==================================================
# TEACHER: SUBJECT PROFILE
# ==================================================


@app.route("/teacher/subject", methods=["GET", "POST"])
@role_required("teacher")
def teacher_subject():

    db = get_db()
    teacher_id = session["user_id"]

    if request.method == "POST":

        subject = request.form.get("subject", "").strip()

        if not subject:
            flash("Please enter your subject name.", "error")

        elif len(subject) > 100:
            flash("Subject name cannot exceed 100 characters.", "error")

        else:
            try:
                # Start a database transaction
                db.execute("BEGIN")

                # Create the subject if it does not already exist
                db.execute("""
                    INSERT INTO subjects
                    (name, teacher_id)
                    VALUES (?, ?)
                    ON CONFLICT (name, teacher_id) DO NOTHING
                """, (subject, teacher_id))

                # Update the teacher's current subject
                db.execute("""
                    UPDATE users
                    SET subject = ?
                    WHERE id = ? AND role = 'teacher'
                """, (subject, teacher_id))

                updated_teacher = db.execute("""
                    SELECT subject
                    FROM users
                    WHERE id = ?
                """, (teacher_id,)).fetchone()

                print("SAVED TEACHER SUBJECT:", updated_teacher["subject"])
                db.commit()

                flash(
                    "Your subject has been updated successfully!",
                    "success"
                )

                return redirect(url_for("teacher_subject"))

            except DATABASE_ERRORS:
                db.rollback()

                flash(
                    "Unable to update your subject. Please try again.",
                    "error"
                )

    teacher = db.execute("""
        SELECT subject
        FROM users
        WHERE id = ? AND role = 'teacher'
    """, (teacher_id,)).fetchone()

    return render_template(
        "teacher_subject.html",
        name=session["name"],
        subject=teacher["subject"] or ""
    )



# ==================================================
# 17. DASHBOARD
# ==================================================



@app.route("/dashboard")
@login_required
def dashboard():

    role = session["role"]
    is_admin = session.get("is_admin", False)
    db = get_db()

    # STUDENT DASHBOARD
    if role == "student":

        subject_summaries = get_student_subject_summaries(
            session["user_id"]
        )

        return render_template(
            "dashboard.html",
            name=session["name"],
            role=role,
            subject_summaries=subject_summaries
        )

    # ADMIN AND SUPER ADMIN DASHBOARDS
    if role == "super_admin" or (role == "teacher" and is_admin):

        teacher_subject = None

        if role == "teacher":
            teacher = db.execute("""
                SELECT subject
                FROM users
                WHERE id = ? AND role = 'teacher'
            """, (session["user_id"],)).fetchone()

            teacher_subject = (
                teacher["subject"]
                if teacher and teacher["subject"]
                else "Not assigned"
            )
        total_students = db.execute("""
            SELECT COUNT(*) FROM users
            WHERE role = 'student'
        """).fetchone()[0]

        total_teachers = db.execute("""
            SELECT COUNT(*) FROM users
            WHERE role = 'teacher'
        """).fetchone()[0]

        total_admins = db.execute("""
            SELECT COUNT(*) FROM users
            WHERE role = 'teacher' AND is_admin = 1
        """).fetchone()[0]

        dashboard_role = (
            "super_admin"
            if role == "super_admin"
            else "admin"
        )

        return render_template(
            "dashboard.html",
            name=session["name"],
            role=dashboard_role,
            is_admin=True,
            total_students=total_students,
            total_teachers=total_teachers,
            total_admins=total_admins,
            subject=teacher_subject
        )

    # NORMAL TEACHER DASHBOARD
    teacher = db.execute("""
        SELECT subject
        FROM users
        WHERE id = ? AND role = 'teacher'
    """, (session["user_id"],)).fetchone()

    subject = (
        teacher["subject"]
        if teacher and teacher["subject"]
        else "Not assigned"
    )

    total_students = db.execute("""
        SELECT COUNT(*) AS total
        FROM users
        WHERE role = 'student'
    """).fetchone()["total"]

    low_attendance_count = 0

    student_ids = db.execute("""
        SELECT id
        FROM users
        WHERE role = 'student'
    """).fetchall()

    for student in student_ids:
        summary = get_student_attendance_summary(student["id"])

        if summary["eligibility"] == "Not Eligible":
            low_attendance_count += 1

    return render_template(
        "dashboard.html",
        name=session["name"],
        role=role,
        total_students=total_students,
        low_attendance_count=low_attendance_count,
        subject=subject
    )


@app.route("/system-overview")
@role_required("super_admin")
def system_overview():

    db = get_db()

    total_students = db.execute("""
        SELECT COUNT(*)
        FROM users
        WHERE role = 'student'
    """).fetchone()[0]

    total_teachers = db.execute("""
        SELECT COUNT(*)
        FROM users
        WHERE role = 'teacher'
    """).fetchone()[0]

    total_admins = db.execute("""
        SELECT COUNT(*)
        FROM users
        WHERE role = 'teacher' AND is_admin = 1
    """).fetchone()[0]

    total_subjects = db.execute("""
        SELECT COUNT(*)
        FROM subjects
    """).fetchone()[0]

    total_attendance = db.execute("""
        SELECT COUNT(*)
        FROM attendance
    """).fetchone()[0]

    return render_template(
        "system_overview.html",
        total_students=total_students,
        total_teachers=total_teachers,
        total_admins=total_admins,
        total_subjects=total_subjects,
        total_attendance=total_attendance
    )



@app.route("/super-admin/admin-management", methods=["GET", "POST"])
@role_required("super_admin")
def admin_management():

    db = get_db()

    if request.method == "POST":

        teacher_id = request.form.get("teacher_id", type=int)
        action = request.form.get("action")

        if not teacher_id:
            flash("Invalid teacher account.", "danger")
            return redirect(url_for("admin_management"))

        if action == "appoint":

            result = db.execute("""
                UPDATE users
                SET is_admin = 1
                WHERE id = ? AND role = 'teacher'
            """, (teacher_id,))

            if result.rowcount:
                flash("Admin appointed successfully!", "success")
            else:
                flash("Teacher account not found.", "danger")

        elif action == "remove":

            result = db.execute("""
                UPDATE users
                SET is_admin = 0
                WHERE id = ? AND role = 'teacher'
            """, (teacher_id,))

            if result.rowcount:
                flash("Admin appointment removed successfully!", "success")
            else:
                flash("Teacher account not found.", "danger")

        else:
            flash("Invalid action.", "danger")

        db.commit()
        return redirect(url_for("admin_management"))

    teachers = db.execute("""
        SELECT id, name, email, subject, is_admin
        FROM users
        WHERE role = 'teacher'
        ORDER BY name
    """).fetchall()

    return render_template(
        "super_admin_admin_management.html",
        teachers=teachers
    )


@app.route("/admin/teacher-management")
@role_required("admin")
def teacher_management():

    db = get_db()

    teachers = db.execute("""
        SELECT
            id,
            name,
            email,
            subject,
            is_admin,
            is_active,
            created_at
        FROM users
        WHERE role = 'teacher'
        ORDER BY name
    """).fetchall()

    return render_template(
        "teacher_management.html",
        teachers=teachers
    )



@app.route("/super-admin/edit-teacher/<int:teacher_id>", methods=["GET", "POST"])
@role_required("super_admin")
def edit_teacher(teacher_id):

    db = get_db()

    # Find the teacher or admin account
    teacher = db.execute("""
        SELECT id, name, email, subject, is_admin
        FROM users
        WHERE id = ? AND role = 'teacher'
    """, (teacher_id,)).fetchone()

    if not teacher:
        flash("Teacher or Admin account not found.", "error")
        return redirect(url_for("teacher_management"))

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        subject = request.form.get("subject", "").strip()

        if not name or not email or not subject:
            flash("All fields are required.", "error")

        else:
            # Check whether another account uses this email
            existing_email = db.execute("""
                SELECT id FROM users
                WHERE email = ? AND id != ?
            """, (email, teacher_id)).fetchone()

            if existing_email:
                flash("This email address is already registered.", "error")

            else:
                db.execute("""
                    UPDATE users
                    SET name = ?, email = ?, subject = ?
                    WHERE id = ? AND role = 'teacher'
                """, (name, email, subject, teacher_id))

                db.commit()

                flash("Teacher/Admin details updated successfully.", "success")
                return redirect(url_for("teacher_management"))

    return render_template(
        "edit_teacher.html",
        teacher=teacher
    )



@app.route("/super-admin/toggle-teacher/<int:teacher_id>", methods=["POST"])
@role_required("super_admin")
def toggle_teacher_status(teacher_id):

    db = get_db()

    teacher = db.execute("""
        SELECT id, name, is_active
        FROM users
        WHERE id = ? AND role = 'teacher'
    """, (teacher_id,)).fetchone()

    if not teacher:
        flash("Teacher/Admin account not found.", "error")
        return redirect(url_for("teacher_management"))

    new_status = 0 if teacher["is_active"] else 1

    db.execute("""
        UPDATE users
        SET is_active = ?
        WHERE id = ? AND role = 'teacher'
    """, (new_status, teacher_id))

    db.commit()

    if new_status == 0:
        flash(
            f"{teacher['name']}'s account has been deactivated.",
            "success"
        )
    else:
        flash(
            f"{teacher['name']}'s account has been reactivated.",
            "success"
        )

    return redirect(url_for("teacher_management"))



@app.route("/super-admin/student-management")
@role_required("super_admin")
def super_admin_student_management():

    db = get_db()

    student_list = db.execute("""
        SELECT
            id,
            name,
            roll_number,
            email,
            datetime(
                created_at,
                '+5 hours',
                '+30 minutes'
            ) AS created_at
        FROM users
        WHERE role = 'student'
        ORDER BY id DESC
    """).fetchall()

    return render_template(
        "super_admin_students.html",
        students=student_list,
        total_students=len(student_list)
    )


# ==================================================
# 18. LOGOUT
# ==================================================

@app.route("/logout")
@login_required
def logout():

    session.clear()

    flash(
        "You have been logged out.",
        "success"
    )

    return redirect(url_for("login"))


# ==================================================
# 19. CREATE TEACHER COMMAND
# ==================================================


@app.cli.command("create-teacher")
def create_teacher():

    """Create a teacher account from the terminal."""

    name = click.prompt("Teacher name")

    email = click.prompt(
        "Teacher email"
    ).strip().lower()

    password = click.prompt(
        "Teacher password",
        hide_input=True
    )

    if len(password) < 8:
        click.echo(
            "Password must contain at least 8 characters."
        )
        return

    db = get_db()

    try:
        db.execute("""
            INSERT INTO users
            (name, email, password, role)
            VALUES (?, ?, ?, 'teacher')
        """, (
            name,
            email,
            generate_password_hash(password)
        ))

        db.commit()

        click.echo(
            "Teacher account created successfully!"
        )

    except Exception as error:
        db.rollback()

        if is_integrity_error(error):
            click.echo(
                "This email is already registered."
            )
        else:
            raise



@app.route("/admin/create-teacher", methods=["GET", "POST"])
@role_required("admin")
def admin_create_teacher():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        subject = request.form.get("subject", "").strip()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not name or not email or not subject or not password or not confirm_password:
            flash("Please fill in all fields.", "error")
            return redirect(url_for("admin_create_teacher"))

        if len(subject) > 100:
            flash("Subject name cannot exceed 100 characters.", "error")
            return redirect(url_for("admin_create_teacher"))

        if len(password) < 8:
            flash("Password must contain at least 8 characters.", "error")
            return redirect(url_for("admin_create_teacher"))

        if password != confirm_password:
            flash("Passwords do not match.", "error")
            return redirect(url_for("admin_create_teacher"))

        db = get_db()

        try:
            db.execute("BEGIN")

            existing_user = db.execute(
                "SELECT id FROM users WHERE email = ?",
                (email,)
            ).fetchone()

            if existing_user:
                db.rollback()
                flash("This email is already registered.", "error")
                return redirect(url_for("admin_create_teacher"))

            # Create teacher account
            db.execute("""
                INSERT INTO users (name, email, password, role, subject)
                VALUES (?, ?, ?, 'teacher', ?)
            """, (
                name,
                email,
                generate_password_hash(password),
                subject
            ))

            # Get the newly created teacher ID
            teacher = db.execute("""
                SELECT id FROM users
                WHERE email = ? AND role = 'teacher'
            """, (email,)).fetchone()

            teacher_id = teacher["id"]

            # Save teaching subject
            db.execute("""
                INSERT INTO subjects (name, teacher_id)
                VALUES (?, ?)
                ON CONFLICT (name, teacher_id) DO NOTHING
            """, (subject, teacher_id))

            db.commit()

            flash(
                "Teacher account created successfully!",
                "success"
            )

            return redirect(url_for("admin_create_teacher"))

        except DATABASE_ERRORS:
            db.rollback()
            flash(
                "Unable to create teacher account. Please try again.",
                "error"
            )
            return redirect(url_for("admin_create_teacher"))

    return render_template("admin_create_teacher.html")




@app.route("/enroll-student", methods=["GET", "POST"])
@login_required
def enroll_student():

    role = session.get("role")
    user_id = session["user_id"]
    is_admin = session.get("is_admin", False)

    if role not in ("teacher", "super_admin"):
        flash("You are not authorized to access this page.", "error")
        return redirect(url_for("dashboard"))

    db = get_db()

    # Get available subjects
    if role == "super_admin" or is_admin:
        subjects = db.execute("""
            SELECT s.id, s.name, u.name AS teacher_name
            FROM subjects s
            JOIN users u ON u.id = s.teacher_id
            ORDER BY s.name
        """).fetchall()
    else:
        subjects = db.execute("""
            SELECT id, name
            FROM subjects
            WHERE teacher_id = ?
            ORDER BY name
        """, (user_id,)).fetchall()

    # Get registered students
    students = db.execute("""
        SELECT id, name, roll_number, email
        FROM users
        WHERE role = 'student'
        ORDER BY name
    """).fetchall()

    if request.method == "POST":

        student_id = request.form.get("student_id", type=int)
        subject_id = request.form.get("subject_id", type=int)

        if not student_id or not subject_id:
            flash("Please select a student and subject.", "error")
            return redirect(url_for("enroll_student"))

        student = db.execute("""
            SELECT id FROM users
            WHERE id = ? AND role = 'student'
        """, (student_id,)).fetchone()

        # Verify subject permission
        if role == "super_admin" or is_admin:
            subject = db.execute("""
                SELECT id FROM subjects
                WHERE id = ?
            """, (subject_id,)).fetchone()
        else:
            subject = db.execute("""
                SELECT id FROM subjects
                WHERE id = ? AND teacher_id = ?
            """, (subject_id, user_id)).fetchone()

        if not student or not subject:
            flash("Invalid student or subject selection.", "error")
            return redirect(url_for("enroll_student"))

        try:
            db.execute("""
                INSERT INTO student_subjects
                (student_id, subject_id)
                VALUES (?, ?)
            """, (student_id, subject_id))

            db.commit()
            flash("Student enrolled successfully!", "success")

        except DATABASE_INTEGRITY_ERRORS:
            db.rollback()
            flash("This student is already enrolled in this subject.", "error")

        return redirect(url_for(
            "enroll_student",
            student_id=student_id
        ))

    # Get manually selected student
    selected_student_id = request.args.get("student_id", type=int)

    selected_student = None
    assigned_subjects = []

    if selected_student_id:
        selected_student = db.execute("""
            SELECT id, name, roll_number, email
            FROM users
            WHERE id = ? AND role = 'student'
        """, (selected_student_id,)).fetchone()

        if selected_student:
            if role == "super_admin" or is_admin:
                assigned_subjects = db.execute("""
                    SELECT s.id, s.name, u.name AS teacher_name
                    FROM student_subjects ss
                    JOIN subjects s ON s.id = ss.subject_id
                    JOIN users u ON u.id = s.teacher_id
                    WHERE ss.student_id = ?
                    ORDER BY s.name
                """, (selected_student_id,)).fetchall()
            else:
                assigned_subjects = db.execute("""
                    SELECT s.id, s.name, u.name AS teacher_name
                    FROM student_subjects ss
                    JOIN subjects s ON s.id = ss.subject_id
                    JOIN users u ON u.id = s.teacher_id
                    WHERE ss.student_id = ?
                    AND s.teacher_id = ?
                    ORDER BY s.name
                """, (selected_student_id, user_id)).fetchall()
        else:
            selected_student_id = None

    return render_template(
        "enroll_student.html",
        students=students,
        subjects=subjects,
        selected_student=selected_student,
        selected_student_id=selected_student_id,
        assigned_subjects=assigned_subjects
    )



@app.route("/remove-student-subject/<int:student_id>/<int:subject_id>",
           methods=["POST"])
@login_required
def remove_student_subject(student_id, subject_id):

    role = session.get("role")
    user_id = session["user_id"]
    is_admin = session.get("is_admin", False)

    if role not in ("teacher", "super_admin"):
        flash("You are not authorized to remove subjects.", "error")
        return redirect(url_for("dashboard"))

    db = get_db()

    # Verify that the student exists
    student = db.execute("""
        SELECT id FROM users
        WHERE id = ? AND role = 'student'
    """, (student_id,)).fetchone()

    # Verify subject ownership and permission
    if role == "super_admin" or is_admin:
        subject = db.execute("""
            SELECT id FROM subjects
            WHERE id = ?
        """, (subject_id,)).fetchone()
    else:
        subject = db.execute("""
            SELECT id FROM subjects
            WHERE id = ? AND teacher_id = ?
        """, (subject_id, user_id)).fetchone()

    if not student or not subject:
        flash("Invalid student or subject.", "error")
        return redirect(url_for("enroll_student"))

    # Check enrollment
    enrollment = db.execute("""
        SELECT id FROM student_subjects
        WHERE student_id = ? AND subject_id = ?
    """, (student_id, subject_id)).fetchone()

    if not enrollment:
        flash("This subject is not assigned to the student.", "error")
        return redirect(url_for(
            "enroll_student",
            student_id=student_id
        ))

    # Protect historical attendance
    attendance_exists = db.execute("""
        SELECT 1 FROM attendance
        WHERE student_id = ? AND subject_id = ?
        LIMIT 1
    """, (student_id, subject_id)).fetchone()

    if attendance_exists:
        flash(
            "Cannot remove this subject because attendance records exist. "
            "Historical attendance has been protected.",
            "error"
        )
        return redirect(url_for(
            "enroll_student",
            student_id=student_id
        ))

    # Delete only the enrollment relationship
    db.execute("""
        DELETE FROM student_subjects
        WHERE student_id = ? AND subject_id = ?
    """, (student_id, subject_id))

    db.commit()

    flash("Subject assignment removed successfully.", "success")

    return redirect(url_for(
        "enroll_student",
        student_id=student_id
    ))



# ==================================================
# 20. RUN APPLICATION
# ==================================================

if __name__ == "__main__":

    app.run(debug=True)

