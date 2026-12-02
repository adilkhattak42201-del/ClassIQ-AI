import sqlite3
from pathlib import Path
from datetime import datetime, timezone

DB_PATH = Path(__file__).resolve().parents[2] / "data" / "classiq_auth.db"


def _connect():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def _now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def initialize_teacher_records():
    with _connect() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS teacher_attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                teacher_id TEXT NOT NULL COLLATE NOCASE,
                attendance_date TEXT NOT NULL,
                status TEXT NOT NULL,
                attendance_time TEXT DEFAULT '',
                verification TEXT DEFAULT 'MANUAL',
                late_hours INTEGER DEFAULT 0,
                late_minutes INTEGER DEFAULT 0,
                remarks TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                UNIQUE(teacher_id, attendance_date)
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS teacher_teaching_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                teacher_id TEXT NOT NULL COLLATE NOCASE,
                record_date TEXT NOT NULL,
                subject TEXT DEFAULT '',
                classes TEXT DEFAULT '',
                taught_today TEXT DEFAULT '',
                previous_topics TEXT DEFAULT '',
                planned_tomorrow TEXT DEFAULT '',
                future_syllabus TEXT DEFAULT '',
                completed_topics TEXT DEFAULT '',
                remaining_topics TEXT DEFAULT '',
                progress TEXT DEFAULT '',
                feedback TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)
        conn.execute("""
            CREATE INDEX IF NOT EXISTS idx_teacher_attendance_lookup
            ON teacher_attendance(teacher_id, attendance_date)
        """)
        conn.execute("""
            CREATE INDEX IF NOT EXISTS idx_teacher_teaching_lookup
            ON teacher_teaching_records(teacher_id, record_date)
        """)


def add_teacher_attendance(teacher_id, attendance_date, status,
                           attendance_time="", verification="MANUAL",
                           late_hours=0, late_minutes=0, remarks=""):
    initialize_teacher_records()
    now = _now()
    with _connect() as conn:
        cur = conn.execute("""
            INSERT INTO teacher_attendance
            (teacher_id, attendance_date, status, attendance_time,
             verification, late_hours, late_minutes, remarks,
             created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (teacher_id.strip(), attendance_date, status, attendance_time,
              verification, int(late_hours), int(late_minutes), remarks,
              now, now))
        return cur.lastrowid


def list_teacher_attendance(teacher_id, start_date=None, end_date=None):
    initialize_teacher_records()
    query = "SELECT * FROM teacher_attendance WHERE teacher_id=?"
    params = [teacher_id.strip()]
    if start_date:
        query += " AND attendance_date>=?"
        params.append(start_date)
    if end_date:
        query += " AND attendance_date<=?"
        params.append(end_date)
    query += " ORDER BY attendance_date DESC, id DESC"
    with _connect() as conn:
        return [dict(r) for r in conn.execute(query, params).fetchall()]


def update_teacher_attendance(record_id, **fields):
    allowed = {"attendance_date", "status", "attendance_time",
               "verification", "late_hours", "late_minutes", "remarks"}
    updates = {k: v for k, v in fields.items() if k in allowed}
    if not updates:
        return False
    updates["updated_at"] = _now()
    clause = ", ".join(f"{k}=?" for k in updates)
    with _connect() as conn:
        cur = conn.execute(
            f"UPDATE teacher_attendance SET {clause} WHERE id=?",
            (*updates.values(), record_id)
        )
        return cur.rowcount > 0


def delete_teacher_attendance(record_id):
    with _connect() as conn:
        cur = conn.execute(
            "DELETE FROM teacher_attendance WHERE id=?", (record_id,)
        )
        return cur.rowcount > 0


def add_teaching_record(teacher_id, record_date, subject="", classes="",
                        taught_today="", previous_topics="",
                        planned_tomorrow="", future_syllabus="",
                        completed_topics="", remaining_topics="",
                        progress="", feedback=""):
    initialize_teacher_records()
    now = _now()
    with _connect() as conn:
        cur = conn.execute("""
            INSERT INTO teacher_teaching_records
            (teacher_id, record_date, subject, classes, taught_today,
             previous_topics, planned_tomorrow, future_syllabus,
             completed_topics, remaining_topics, progress, feedback,
             created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (teacher_id.strip(), record_date, subject, classes,
              taught_today, previous_topics, planned_tomorrow,
              future_syllabus, completed_topics, remaining_topics,
              progress, feedback, now, now))
        return cur.lastrowid


def list_teaching_records(teacher_id, start_date=None, end_date=None):
    initialize_teacher_records()
    query = "SELECT * FROM teacher_teaching_records WHERE teacher_id=?"
    params = [teacher_id.strip()]
    if start_date:
        query += " AND record_date>=?"
        params.append(start_date)
    if end_date:
        query += " AND record_date<=?"
        params.append(end_date)
    query += " ORDER BY record_date DESC, id DESC"
    with _connect() as conn:
        return [dict(r) for r in conn.execute(query, params).fetchall()]


def update_teaching_record(record_id, **fields):
    allowed = {"record_date", "subject", "classes", "taught_today",
               "previous_topics", "planned_tomorrow", "future_syllabus",
               "completed_topics", "remaining_topics", "progress", "feedback"}
    updates = {k: v for k, v in fields.items() if k in allowed}
    if not updates:
        return False
    updates["updated_at"] = _now()
    clause = ", ".join(f"{k}=?" for k in updates)
    with _connect() as conn:
        cur = conn.execute(
            f"UPDATE teacher_teaching_records SET {clause} WHERE id=?",
            (*updates.values(), record_id)
        )
        return cur.rowcount > 0


def delete_teaching_record(record_id):
    with _connect() as conn:
        cur = conn.execute(
            "DELETE FROM teacher_teaching_records WHERE id=?", (record_id,)
        )
        return cur.rowcount > 0


initialize_teacher_records()
