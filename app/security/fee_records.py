import os
import sqlite3
from pathlib import Path
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation

PROJECT_ROOT = Path(__file__).resolve().parents[2]

DB_PATH = Path(
    os.environ.get(
        "CLASSIQ_FEE_DB",
        str(PROJECT_ROOT / "data" / "classiq_fees.db")
    )
).resolve()

CURRENCY = "PKR"


def _connect():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def _now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _money(value):
    try:
        amount = Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, ValueError, TypeError):
        raise ValueError("Invalid fee amount.")

    if not amount.is_finite() or amount < 0:
        raise ValueError("Fee amount must be a valid non-negative number.")

    return str(amount.quantize(Decimal("0.01")))


def initialize_fee_records():
    with _connect() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS fee_structures (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fee_name TEXT NOT NULL,
                amount TEXT NOT NULL,
                effective_from TEXT NOT NULL,
                effective_to TEXT DEFAULT '',
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS student_fee_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id TEXT NOT NULL COLLATE NOCASE,
                fee_month TEXT NOT NULL,
                fee_name TEXT NOT NULL,
                amount TEXT NOT NULL,
                discount TEXT NOT NULL DEFAULT '0.00',
                due_date TEXT NOT NULL,
                remarks TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                UNIQUE(student_id, fee_month, fee_name)
            );

            CREATE TABLE IF NOT EXISTS fee_payments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fee_record_id INTEGER NOT NULL,
                student_id TEXT NOT NULL COLLATE NOCASE,
                payment_date TEXT NOT NULL,
                amount TEXT NOT NULL,
                payment_method TEXT DEFAULT 'Cash',
                reference TEXT DEFAULT '',
                remarks TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY(fee_record_id)
                    REFERENCES student_fee_records(id)
            );

            CREATE TABLE IF NOT EXISTS fee_audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                record_type TEXT NOT NULL,
                record_id INTEGER NOT NULL,
                action TEXT NOT NULL,
                old_values TEXT DEFAULT '',
                new_values TEXT DEFAULT '',
                reason TEXT NOT NULL,
                changed_by TEXT NOT NULL,
                changed_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS fee_settings (
                setting_key TEXT PRIMARY KEY,
                setting_value TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_fee_student
            ON student_fee_records(student_id, fee_month);

            CREATE INDEX IF NOT EXISTS idx_fee_due_date
            ON student_fee_records(due_date);

            CREATE INDEX IF NOT EXISTS idx_fee_payment_record
            ON fee_payments(fee_record_id, payment_date);
        """)

        columns = {
            row["name"] for row in
            conn.execute("PRAGMA table_info(fee_structures)").fetchall()
        }
        if "academic_year" not in columns:
            conn.execute(
                "ALTER TABLE fee_structures "
                "ADD COLUMN academic_year TEXT NOT NULL DEFAULT ''"
            )
        conn.execute("""
            UPDATE fee_structures
            SET academic_year = substr(effective_from, 1, 4)
            WHERE academic_year = ''
        """)


def add_fee_structure(fee_name, amount, effective_from,
                      effective_to="", changed_by="Admin",
                      academic_year=None):
    fee_name = str(fee_name).strip()
    if not fee_name:
        raise ValueError("Fee name is required.")

    amount = _money(amount)

    with _connect() as conn:
        cur = conn.execute("""
            INSERT INTO fee_structures
            (fee_name, amount, effective_from, effective_to,
             active, created_at, academic_year)
            VALUES (?, ?, ?, ?, 1, ?, ?)
        """, (fee_name, amount, effective_from,
              effective_to, _now(),
              str(academic_year or effective_from[:4])))

        record_id = cur.lastrowid

        conn.execute("""
            INSERT INTO fee_audit_log
            (record_type, record_id, action, new_values,
             reason, changed_by, changed_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, ("fee_structure", record_id, "CREATE",
              f"{fee_name}: {amount} {CURRENCY}",
              "New fee structure", changed_by, _now()))

        return record_id


def list_fee_structures(active_only=True, academic_year=None):
    clauses = []
    params = []

    if active_only:
        clauses.append("active=1")
    if academic_year is not None:
        clauses.append("academic_year=?")
        params.append(str(academic_year))

    query = "SELECT * FROM fee_structures"
    if clauses:
        query += " WHERE " + " AND ".join(clauses)
    query += " ORDER BY effective_from DESC, id DESC"

    with _connect() as conn:
        return [
            dict(row)
            for row in conn.execute(query, params).fetchall()
        ]


def create_student_fee(student_id, fee_month, fee_name,
                       amount, due_date, discount=0,
                       remarks="", changed_by="Admin"):
    student_id = str(student_id).strip()
    fee_name = str(fee_name).strip()

    if not student_id or not fee_name:
        raise ValueError("Student ID and fee name are required.")

    amount = Decimal(_money(amount))
    discount = Decimal(_money(discount))

    if discount > amount:
        raise ValueError("Discount cannot exceed fee amount.")

    now = _now()

    with _connect() as conn:
        existing = conn.execute("""
            SELECT id FROM student_fee_records
            WHERE student_id=? AND fee_month=?
            LIMIT 1
        """, (student_id, fee_month)).fetchone()

        if existing:
            raise ValueError(
                "Monthly fee already exists for this student and month."
            )

        cur = conn.execute("""
            INSERT INTO student_fee_records
            (student_id, fee_month, fee_name, amount, discount,
             due_date, remarks, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            student_id, fee_month, fee_name,
            str(amount), str(discount), due_date,
            remarks, now, now
        ))

        record_id = cur.lastrowid

        conn.execute("""
            INSERT INTO fee_audit_log
            (record_type, record_id, action, new_values,
             reason, changed_by, changed_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            "student_fee", record_id, "CREATE",
            f"Amount={amount}; Discount={discount}; Due={due_date}",
            "New student fee", changed_by, now
        ))

        return record_id


def add_fee_payment(fee_record_id, payment_date, amount,
                    payment_method="Cash", reference="",
                    remarks="", changed_by="Admin"):
    amount = Decimal(_money(amount))

    if amount <= 0:
        raise ValueError("Payment must be greater than zero.")

    now = _now()

    with _connect() as conn:
        fee = conn.execute("""
            SELECT * FROM student_fee_records WHERE id=?
        """, (fee_record_id,)).fetchone()

        if not fee:
            raise ValueError("Fee record not found.")

        paid = conn.execute("""
            SELECT COALESCE(SUM(CAST(amount AS REAL)), 0)
            FROM fee_payments WHERE fee_record_id=?
        """, (fee_record_id,)).fetchone()[0]

        balance = (
            Decimal(fee["amount"])
            - Decimal(fee["discount"])
            - Decimal(str(paid))
        )

        if amount > balance:
            raise ValueError(
                f"Payment exceeds remaining balance: {balance} {CURRENCY}"
            )

        cur = conn.execute("""
            INSERT INTO fee_payments
            (fee_record_id, student_id, payment_date, amount,
             payment_method, reference, remarks, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            fee_record_id, fee["student_id"], payment_date,
            str(amount), payment_method, reference, remarks, now
        ))

        payment_id = cur.lastrowid

        conn.execute("""
            INSERT INTO fee_audit_log
            (record_type, record_id, action, new_values,
             reason, changed_by, changed_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            "payment", payment_id, "PAYMENT",
            f"Amount={amount}; Method={payment_method}",
            "Fee payment received", changed_by, now
        ))

        return payment_id


def get_fee_status(fee_record_id, today=None):
    today = today or datetime.now().date().isoformat()

    with _connect() as conn:
        fee = conn.execute("""
            SELECT * FROM student_fee_records WHERE id=?
        """, (fee_record_id,)).fetchone()

        if not fee:
            return None

        payments = conn.execute("""
            SELECT COALESCE(SUM(CAST(amount AS REAL)), 0)
            FROM fee_payments WHERE fee_record_id=?
        """, (fee_record_id,)).fetchone()[0]

        total = Decimal(fee["amount"])
        discount = Decimal(fee["discount"])
        paid = Decimal(str(payments))
        balance = max(Decimal("0"), total - discount - paid)

        if balance == 0:
            payment_status = "Paid"
            due_status = "Clear"
        elif paid > 0:
            payment_status = "Partial"
            due_status = "Fee Due"
        else:
            payment_status = "Unpaid"
            due_status = "Fee Due"

        if balance > 0 and today > fee["due_date"]:
            overdue_days = (
                datetime.fromisoformat(today).date()
                - datetime.fromisoformat(fee["due_date"]).date()
            ).days

            if overdue_days <= 9:
                due_status = "Pending"
            elif overdue_days == 10:
                due_status = "Warning"
            else:
                due_status = "Overdue"

        return {
            **dict(fee),
            "total": str(total),
            "discount": str(discount),
            "paid": str(paid),
            "balance": str(balance),
            "payment_status": payment_status,
            "due_status": due_status,
            "status": payment_status,
            "currency": CURRENCY
        }

def list_student_fees(student_id):
    with _connect() as conn:
        rows = conn.execute("""
            SELECT id FROM student_fee_records
            WHERE student_id=?
            ORDER BY fee_month DESC, id DESC
        """, (str(student_id).strip(),)).fetchall()

    return [
        get_fee_status(row["id"])
        for row in rows
    ]
def get_student_fee_history(student_id, start_date=None, end_date=None):
    query = """
        SELECT id FROM student_fee_records
        WHERE student_id=?
    """
    params = [str(student_id).strip()]

    if start_date:
        query += " AND fee_month>=?"
        params.append(start_date[:7])

    if end_date:
        query += " AND fee_month<=?"
        params.append(end_date[:7])

    query += " ORDER BY fee_month DESC, id DESC"

    with _connect() as conn:
        rows = conn.execute(query, params).fetchall()

    history = [
        get_fee_status(row["id"])
        for row in rows
    ]

    return [record for record in history if record is not None]

def list_fee_payments(student_id=None, start_date=None, end_date=None):
    query = "SELECT * FROM fee_payments WHERE 1=1"
    params = []

    if student_id:
        query += " AND student_id=?"
        params.append(str(student_id).strip())

    if start_date:
        query += " AND payment_date>=?"
        params.append(start_date)

    if end_date:
        query += " AND payment_date<=?"
        params.append(end_date)

    query += " ORDER BY payment_date DESC, id DESC"

    with _connect() as conn:
        return [
            dict(row)
            for row in conn.execute(query, params).fetchall()
        ]


def correct_student_fee(fee_record_id, amount=None, discount=None,
                        due_date=None, remarks=None,
                        reason="", changed_by="Admin"):
    if not reason.strip():
        raise ValueError("Correction reason is required.")

    allowed = {
        "amount": _money,
        "discount": _money,
        "due_date": str,
        "remarks": str
    }

    updates = {}
    for key, value in (
        ("amount", amount),
        ("discount", discount),
        ("due_date", due_date),
        ("remarks", remarks)
    ):
        if value is not None:
            updates[key] = allowed[key](value)

    if not updates:
        raise ValueError("No correction values provided.")

    now = _now()

    with _connect() as conn:
        old = conn.execute("""
            SELECT * FROM student_fee_records WHERE id=?
        """, (fee_record_id,)).fetchone()

        if not old:
            raise ValueError("Fee record not found.")

        old_values = dict(old)

        new_amount = Decimal(updates.get("amount", old["amount"]))
        new_discount = Decimal(
            updates.get("discount", old["discount"])
        )

        if new_discount > new_amount:
            raise ValueError("Discount cannot exceed fee amount.")

        updates["updated_at"] = now
        clause = ", ".join(f"{key}=?" for key in updates)

        conn.execute(
            f"UPDATE student_fee_records SET {clause} WHERE id=?",
            (*updates.values(), fee_record_id)
        )

        conn.execute("""
            INSERT INTO fee_audit_log
            (record_type, record_id, action, old_values,
             new_values, reason, changed_by, changed_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            "student_fee", fee_record_id, "CORRECTION",
            str(old_values), str(updates),
            reason.strip(), changed_by, now
        ))

        return True


def set_fee_setting(key, value):
    with _connect() as conn:
        conn.execute("""
            INSERT INTO fee_settings
            (setting_key, setting_value, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(setting_key) DO UPDATE SET
                setting_value=excluded.setting_value,
                updated_at=excluded.updated_at
        """, (str(key), str(value), _now()))


def get_fee_setting(key, default=None):
    with _connect() as conn:
        row = conn.execute("""
            SELECT setting_value FROM fee_settings
            WHERE setting_key=?
        """, (str(key),)).fetchone()

    return row["setting_value"] if row else default


def list_fee_audit_log(record_type=None, record_id=None):
    query = "SELECT * FROM fee_audit_log WHERE 1=1"
    params = []

    if record_type:
        query += " AND record_type=?"
        params.append(record_type)

    if record_id is not None:
        query += " AND record_id=?"
        params.append(record_id)

    query += " ORDER BY changed_at DESC, id DESC"

    with _connect() as conn:
        return [
            dict(row)
            for row in conn.execute(query, params).fetchall()
        ]


initialize_fee_records()