import json
from datetime import datetime

from app.security.teacher_auth import (
    initialize_database,
    _connect,
    _now,
)


def _require_admin(connection, requested_by):
    # Local desktop open-access mode does not require a teacher login.
    if str(requested_by or "").strip() == "LOCAL_OPEN_ACCESS":
        return

    admin = connection.execute("""
        SELECT role, status FROM teachers
        WHERE teacher_id = ? COLLATE NOCASE
    """, (str(requested_by or "").strip(),)).fetchone()

    if not admin or admin["role"] != "admin" or admin["status"] != "active":
        raise PermissionError("Active Admin authorization is required.")


def initialize_profiles():
    initialize_database()

    with _connect() as connection:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS teacher_profiles (
                teacher_id TEXT PRIMARY KEY COLLATE NOCASE,
                full_name TEXT NOT NULL,
                phone TEXT NOT NULL DEFAULT '',
                designation TEXT NOT NULL DEFAULT '',
                subjects TEXT NOT NULL DEFAULT '[]',
                assigned_classes TEXT NOT NULL DEFAULT '[]',
                joining_date TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)
        columns = {
            row["name"]
            for row in connection.execute("PRAGMA table_info(teacher_profiles)")
        }
        if "is_archived" not in columns:
            connection.execute("""
                ALTER TABLE teacher_profiles
                ADD COLUMN is_archived INTEGER NOT NULL DEFAULT 0
            """)


def create_teacher_profile(
    requested_by,
    teacher_id,
    full_name,
    subjects=None,
    assigned_classes=None,
    phone="",
    designation="",
    joining_date=""
):
    initialize_profiles()

    teacher_id = str(teacher_id or "").strip()
    full_name = str(full_name or "").strip()
    subjects = subjects or []
    assigned_classes = assigned_classes or []

    if not teacher_id or not full_name:
        raise ValueError("Teacher ID and Full Name are required.")

    if not isinstance(subjects, (list, tuple)):
        raise ValueError("Subjects must be a list.")

    if not isinstance(assigned_classes, (list, tuple)):
        raise ValueError("Assigned classes must be a list.")

    now = _now()

    with _connect() as connection:
        _require_admin(connection, requested_by)

        connection.execute("""
            INSERT INTO teacher_profiles (
                teacher_id, full_name, phone, designation,
                subjects, assigned_classes, joining_date,
                created_at, updated_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            teacher_id,
            full_name,
            str(phone or "").strip(),
            str(designation or "").strip(),
            json.dumps(list(subjects)),
            json.dumps(list(assigned_classes)),
            str(joining_date or "").strip(),
            now,
            now
        ))

    return True


def list_teacher_profiles(requested_by, academic_year=None):
    initialize_profiles()

    with _connect() as connection:
        _require_admin(connection, requested_by)
        rows = connection.execute("""
            SELECT p.*, COALESCE(t.status, 'NOT CREATED') AS account_status
            FROM teacher_profiles p
            LEFT JOIN teachers t
                ON t.teacher_id = p.teacher_id COLLATE NOCASE
                AND t.role = 'teacher'
            WHERE p.is_archived = 0
            ORDER BY p.full_name COLLATE NOCASE
        """).fetchall()

    result = []
    for row in rows:
        joining_date = str(row["joining_date"] or "").strip()
        year = ""
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y"):
            try:
                year = str(datetime.strptime(joining_date, fmt).year)
                break
            except ValueError:
                continue

        if academic_year is not None and year != str(academic_year):
            continue

        result.append({
            "teacher_id": row["teacher_id"],
            "full_name": row["full_name"],
            "phone": row["phone"],
            "designation": row["designation"],
            "subjects": json.loads(row["subjects"]),
            "assigned_classes": json.loads(row["assigned_classes"]),
            "joining_date": row["joining_date"],
            "account_status": row["account_status"],
            "created_at": row["created_at"]
        })

    return result


def update_teacher_profile_record(
    requested_by,
    teacher_id,
    full_name,
    subjects=None,
    assigned_classes=None,
    phone="",
    designation="",
    joining_date=""
):
    initialize_profiles()

    teacher_id = str(teacher_id or "").strip()
    full_name = str(full_name or "").strip()
    subjects = subjects or []
    assigned_classes = assigned_classes or []

    if not teacher_id or not full_name:
        raise ValueError("Teacher ID and Full Name are required.")

    if not isinstance(subjects, (list, tuple)):
        raise ValueError("Subjects must be a list.")

    if not isinstance(assigned_classes, (list, tuple)):
        raise ValueError("Assigned classes must be a list.")

    with _connect() as connection:
        _require_admin(connection, requested_by)

        cursor = connection.execute("""
            UPDATE teacher_profiles
            SET full_name = ?, phone = ?, designation = ?,
                subjects = ?, assigned_classes = ?,
                joining_date = ?, updated_at = ?
            WHERE teacher_id = ? COLLATE NOCASE
        """, (
            full_name,
            str(phone or "").strip(),
            str(designation or "").strip(),
            json.dumps(list(subjects)),
            json.dumps(list(assigned_classes)),
            str(joining_date or "").strip(),
            _now(),
            teacher_id
        ))

        if cursor.rowcount == 0:
            raise ValueError("Teacher profile was not found.")

    return True


def delete_teacher_profile(requested_by, teacher_id):
    initialize_profiles()

    with _connect() as connection:
        _require_admin(connection, requested_by)

        cursor = connection.execute("""
            UPDATE teacher_profiles
            SET is_archived = 1, updated_at = ?
            WHERE teacher_id = ? COLLATE NOCASE
              AND is_archived = 0
        """, (_now(), str(teacher_id or "").strip()))

        if cursor.rowcount == 0:
            raise ValueError("Teacher profile was not found.")

    return True
