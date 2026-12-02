import json
import re
import sqlite3
import secrets
from datetime import datetime, timezone
from pathlib import Path

from app.security.security_utils import hash_password, verify_password


DATABASE_PATH = Path(__file__).resolve().parents[2] / "data" / "classiq_auth.db"


def _connect():
    DATABASE_PATH.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(DATABASE_PATH, timeout=10)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def _now():
    return datetime.now(timezone.utc).isoformat()


def initialize_database():
    with _connect() as connection:
        connection.executescript("""
            CREATE TABLE IF NOT EXISTS teachers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                teacher_id TEXT NOT NULL UNIQUE COLLATE NOCASE,
                full_name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE COLLATE NOCASE,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'teacher'
                    CHECK(role IN ('admin', 'teacher')),
                assigned_classes TEXT NOT NULL DEFAULT '[]',
                status TEXT NOT NULL DEFAULT 'active'
                    CHECK(status IN ('active', 'disabled')),
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS password_reset_otps (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                teacher_id TEXT NOT NULL COLLATE NOCASE,
                purpose TEXT NOT NULL,
                otp_hash TEXT NOT NULL,
                created_at TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                attempts INTEGER NOT NULL DEFAULT 0,
                max_attempts INTEGER NOT NULL DEFAULT 5,
                consumed INTEGER NOT NULL DEFAULT 0,
                FOREIGN KEY(teacher_id)
                    REFERENCES teachers(teacher_id)
                    ON DELETE CASCADE
            );

            CREATE INDEX IF NOT EXISTS idx_otp_teacher
                ON password_reset_otps(teacher_id, purpose, consumed);
        """)

        columns = {
            row["name"]
            for row in connection.execute("PRAGMA table_info(teachers)")
        }
        if "must_change_password" not in columns:
            connection.execute("""
                ALTER TABLE teachers
                ADD COLUMN must_change_password INTEGER NOT NULL DEFAULT 0
            """)


def is_first_admin_required():
    initialize_database()
    with _connect() as connection:
        count = connection.execute(
            "SELECT COUNT(*) FROM teachers"
        ).fetchone()[0]
    return count == 0


def create_first_admin(teacher_id, full_name, email, password):
    teacher_id = str(teacher_id).strip()
    full_name = str(full_name).strip()
    email = str(email).strip().lower()

    if not teacher_id or not full_name:
        raise ValueError("Admin ID and full name are required.")
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("Enter a valid email address.")

    password_hash = hash_password(password)
    now = _now()

    with _connect() as connection:
        count = connection.execute(
            "SELECT COUNT(*) FROM teachers"
        ).fetchone()[0]

        if count != 0:
            raise PermissionError(
                "First Admin setup has already been completed."
            )

        connection.execute("""
            INSERT INTO teachers (
                teacher_id, full_name, email, password_hash,
                role, assigned_classes, status, created_at, updated_at
            )
            VALUES (?, ?, ?, ?, 'admin', '[]', 'active', ?, ?)
        """, (teacher_id, full_name, email, password_hash, now, now))

    return True


def register_teacher(
    teacher_id, full_name, email, password,
    assigned_classes=None, created_by=None
):
    teacher_id = str(teacher_id).strip()
    full_name = str(full_name).strip()
    email = str(email).strip().lower()

    if not teacher_id or not full_name:
        raise ValueError("Teacher ID and full name are required.")
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("Enter a valid email address.")
    if assigned_classes is None:
        assigned_classes = []
    if not isinstance(assigned_classes, (list, tuple)):
        raise ValueError("Assigned classes must be a list.")
    if not created_by:
        raise PermissionError("Only an Admin can register teachers.")

    password_hash = hash_password(password)
    now = _now()

    with _connect() as connection:
        admin = connection.execute("""
            SELECT role, status FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (str(created_by).strip(),)).fetchone()

        if not admin or admin["role"] != "admin" or admin["status"] != "active":
            raise PermissionError("Active Admin authorization is required.")

        connection.execute("""
            INSERT INTO teachers (
                teacher_id, full_name, email, password_hash,
                role, assigned_classes, status, created_at, updated_at,
                must_change_password
            )
            VALUES (?, ?, ?, ?, 'teacher', ?, 'active', ?, ?, 1)
        """, (
            teacher_id, full_name, email, password_hash,
            json.dumps(list(assigned_classes)), now, now
        ))

    return True


def list_teachers(requested_by):
    with _connect() as connection:
        admin = connection.execute("""
            SELECT role, status FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (str(requested_by).strip(),)).fetchone()

        if not admin or admin["role"] != "admin" or admin["status"] != "active":
            raise PermissionError("Active Admin authorization is required.")

        rows = connection.execute("""
            SELECT teacher_id, full_name, email, role,
                   assigned_classes, status, created_at
            FROM teachers
            ORDER BY role, full_name COLLATE NOCASE
        """).fetchall()

    return [
        {
            "teacher_id": row["teacher_id"],
            "full_name": row["full_name"],
            "email": row["email"],
            "role": row["role"],
            "assigned_classes": json.loads(row["assigned_classes"]),
            "status": row["status"],
            "created_at": row["created_at"]
        }
        for row in rows
    ]



def update_teacher_profile(requested_by, teacher_id, full_name, email, assigned_classes):
    """Allow an active Admin to update a teacher's profile without changing credentials."""
    requested_by = str(requested_by or "").strip()
    teacher_id = str(teacher_id or "").strip()
    full_name = str(full_name or "").strip()
    email = str(email or "").strip().lower()

    if not requested_by or not teacher_id or not full_name:
        raise ValueError("Admin, Teacher ID and full name are required.")
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("Enter a valid email address.")
    if not isinstance(assigned_classes, (list, tuple)):
        raise ValueError("Assigned classes must be a list.")

    with _connect() as connection:
        admin = connection.execute("""
            SELECT role, status FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (requested_by,)).fetchone()

        if not admin or admin["role"] != "admin" or admin["status"] != "active":
            raise PermissionError("Active Admin authorization is required.")

        target = connection.execute("""
            SELECT role FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (teacher_id,)).fetchone()

        if not target or target["role"] != "teacher":
            raise PermissionError("Only an existing teacher account can be edited.")

        connection.execute("""
            UPDATE teachers
            SET full_name = ?, email = ?, assigned_classes = ?, updated_at = ?
            WHERE teacher_id = ? COLLATE NOCASE AND role = 'teacher'
        """, (
            full_name, email, json.dumps(list(assigned_classes)),
            _now(), teacher_id
        ))

    return True


def set_teacher_status(requested_by, teacher_id, status):
    status = str(status).strip().lower()
    if status not in ("active", "disabled"):
        raise ValueError("Status must be active or disabled.")

    with _connect() as connection:
        admin = connection.execute("""
            SELECT role, status FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (str(requested_by).strip(),)).fetchone()

        if not admin or admin["role"] != "admin" or admin["status"] != "active":
            raise PermissionError("Active Admin authorization is required.")

        target = connection.execute("""
            SELECT role FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (str(teacher_id).strip(),)).fetchone()

        if not target:
            raise ValueError("Teacher account was not found.")
        if target["role"] == "admin":
            raise PermissionError("Admin accounts cannot be disabled here.")

        connection.execute("""
            UPDATE teachers
            SET status = ?, updated_at = ?
            WHERE teacher_id = ? COLLATE NOCASE
        """, (status, _now(), str(teacher_id).strip()))

    return True



def get_active_teacher_session(teacher_id):
    """Fetch the latest active teacher/admin account data for session validation."""
    initialize_database()
    teacher_id = str(teacher_id or "").strip()
    if not teacher_id:
        return None

    with _connect() as connection:
        row = connection.execute("""
            SELECT teacher_id, full_name, email, role,
                   assigned_classes, status, must_change_password
            FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (teacher_id,)).fetchone()

    if not row or row["status"] != "active":
        return None

    return {
        "teacher_id": row["teacher_id"],
        "full_name": row["full_name"],
        "email": row["email"],
        "role": row["role"],
        "assigned_classes": json.loads(row["assigned_classes"]),
        "status": row["status"],
        "must_change_password": bool(row["must_change_password"])
    }


def authenticate_teacher(teacher_id, password):
    initialize_database()
    teacher_id = str(teacher_id).strip()

    with _connect() as connection:
        row = connection.execute("""
            SELECT teacher_id, full_name, email, password_hash,
                   role, assigned_classes, status, must_change_password
            FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (teacher_id,)).fetchone()

    if not row or row["status"] != "active":
        return None

    if not verify_password(password, row["password_hash"]):
        return None

    return {
        "teacher_id": row["teacher_id"],
        "full_name": row["full_name"],
        "email": row["email"],
        "role": row["role"],
        "assigned_classes": json.loads(row["assigned_classes"]),
        "status": row["status"],
        "must_change_password": bool(row["must_change_password"])
    }


def get_teacher_by_email(email):
    email = str(email).strip().lower()

    with _connect() as connection:
        row = connection.execute("""
            SELECT teacher_id, full_name, email, role, status
            FROM teachers
            WHERE email = ? COLLATE NOCASE
        """, (email,)).fetchone()

    return dict(row) if row else None


def reset_teacher_password(requested_by, teacher_id, admin_password):
    """Allow an active Admin to reset an active teacher account."""
    requested_by = str(requested_by or "").strip()
    teacher_id = str(teacher_id or "").strip()

    if not requested_by or not teacher_id or not admin_password:
        raise ValueError("Admin credentials and Teacher ID are required.")

    temporary_password = secrets.token_urlsafe(12)
    new_hash = hash_password(temporary_password)

    with _connect() as connection:
        admin = connection.execute("""
            SELECT role, status, password_hash
            FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (requested_by,)).fetchone()

        if not admin or admin["role"] != "admin" or admin["status"] != "active":
            raise PermissionError("Active Admin authorization is required.")

        if not verify_password(admin_password, admin["password_hash"]):
            raise PermissionError("Admin password is incorrect.")

        target = connection.execute("""
            SELECT role, status
            FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (teacher_id,)).fetchone()

        if not target or target["status"] != "active":
            raise ValueError("Active teacher account was not found.")

        if target["role"] != "teacher":
            raise PermissionError("This reset option is only available for teacher accounts.")

        connection.execute("""
            UPDATE teachers
            SET password_hash = ?, must_change_password = 1, updated_at = ?
            WHERE teacher_id = ? COLLATE NOCASE
              AND role = 'teacher' AND status = 'active'
        """, (new_hash, _now(), teacher_id))

    return temporary_password


def change_teacher_password(teacher_id, current_password, new_password):
    """Change the signed-in user's password and clear the forced-change flag."""
    teacher_id = str(teacher_id or "").strip()

    if not teacher_id or not current_password:
        raise ValueError("Current password is required.")

    new_hash = hash_password(new_password)

    with _connect() as connection:
        row = connection.execute("""
            SELECT password_hash, status
            FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
        """, (teacher_id,)).fetchone()

        if not row or row["status"] != "active":
            raise PermissionError("Active account was not found.")

        if not verify_password(current_password, row["password_hash"]):
            raise PermissionError("Current password is incorrect.")

        connection.execute("""
            UPDATE teachers
            SET password_hash = ?, must_change_password = 0, updated_at = ?
            WHERE teacher_id = ? COLLATE NOCASE AND status = 'active'
        """, (new_hash, _now(), teacher_id))

    return True
