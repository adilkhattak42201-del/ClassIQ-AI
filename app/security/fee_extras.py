"""Extra fee helpers for ClassIQ AI (reports and bulk creation).

Reads the existing fee tables and computes every amount with Decimal.
It never changes fee_records.py; new fees are created through
fee_records.create_student_fee, so audit logging stays exactly the same.
"""

from datetime import date, datetime
from decimal import Decimal, InvalidOperation

from app.security import fee_records

ZERO = Decimal("0")
MONTH_NAMES = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
]


def _dec(value):
    try:
        return Decimal(str(value).strip() or "0")
    except (InvalidOperation, ValueError, TypeError):
        return ZERO


def _parse_date(text):
    try:
        return datetime.strptime(str(text)[:10], "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return None


def load_ledger(academic_year, today=None):
    """One dict per monthly fee record of the academic year."""
    today = today or date.today()
    year = str(academic_year).strip()

    conn = fee_records._connect()
    try:
        records = conn.execute(
            "SELECT * FROM student_fee_records "
            "WHERE substr(fee_month, 1, 4) = ? "
            "ORDER BY fee_month, student_id",
            (year,),
        ).fetchall()
        payments = conn.execute(
            "SELECT fee_record_id, amount FROM fee_payments"
        ).fetchall()
    finally:
        conn.close()

    paid_by_record = {}
    for payment in payments:
        key = payment["fee_record_id"]
        paid_by_record[key] = paid_by_record.get(key, ZERO) + _dec(payment["amount"])

    ledger = []
    for record in records:
        total = _dec(record["amount"])
        discount = _dec(record["discount"])
        net = max(ZERO, total - discount)
        paid = paid_by_record.get(record["id"], ZERO)
        balance = max(ZERO, net - paid)
        due = _parse_date(record["due_date"])
        overdue_days = (today - due).days if (balance > 0 and due and today > due) else 0
        ledger.append({
            "id": record["id"],
            "student_id": str(record["student_id"]).strip(),
            "fee_month": str(record["fee_month"]),
            "fee_name": str(record["fee_name"]),
            "total": total,
            "discount": discount,
            "net": net,
            "paid": paid,
            "balance": balance,
            "due_date": str(record["due_date"]),
            "overdue_days": overdue_days,
        })
    return ledger


def year_overview(academic_year, today=None):
    ledger = load_ledger(academic_year, today)
    billed = sum((r["net"] for r in ledger), ZERO)
    collected = sum((r["paid"] for r in ledger), ZERO)
    outstanding = sum((r["balance"] for r in ledger), ZERO)
    rate = float(collected / billed * 100) if billed > 0 else None

    overdue_students = {r["student_id"].upper() for r in ledger if r["overdue_days"] > 0}

    monthly = []
    for number in range(1, 13):
        key = f"{academic_year}-{number:02d}"
        rows = [r for r in ledger if r["fee_month"] == key]
        monthly.append({
            "label": MONTH_NAMES[number - 1],
            "billed": sum((r["net"] for r in rows), ZERO),
            "collected": sum((r["paid"] for r in rows), ZERO),
        })

    conn = fee_records._connect()
    try:
        recent = conn.execute(
            "SELECT p.id, p.payment_date, p.student_id, p.amount, "
            "p.payment_method, p.reference "
            "FROM fee_payments p "
            "JOIN student_fee_records r ON r.id = p.fee_record_id "
            "WHERE substr(r.fee_month, 1, 4) = ? "
            "ORDER BY p.payment_date DESC, p.id DESC LIMIT 12",
            (str(academic_year),),
        ).fetchall()
    finally:
        conn.close()

    return {
        "billed": billed,
        "collected": collected,
        "outstanding": outstanding,
        "rate": rate,
        "records": len(ledger),
        "overdue_students": len(overdue_students),
        "monthly": monthly,
        "recent": [dict(row) for row in recent],
    }


def student_outstanding(academic_year, today=None):
    """Students who still owe money in the academic year."""
    groups = {}
    for record in load_ledger(academic_year, today):
        if record["balance"] <= 0:
            continue
        entry = groups.setdefault(record["student_id"], {
            "student_id": record["student_id"],
            "months": [],
            "balance": ZERO,
            "oldest_due": None,
            "max_overdue_days": 0,
        })
        entry["months"].append(record["fee_month"])
        entry["balance"] += record["balance"]
        due = record["due_date"]
        if entry["oldest_due"] is None or due < entry["oldest_due"]:
            entry["oldest_due"] = due
        entry["max_overdue_days"] = max(entry["max_overdue_days"], record["overdue_days"])

    result = []
    for entry in groups.values():
        entry["month_count"] = len(entry["months"])
        entry["status"] = "Overdue" if entry["max_overdue_days"] > 0 else "Not yet due"
        result.append(entry)
    result.sort(key=lambda item: (-item["balance"], item["student_id"].upper()))
    return result


def students_with_fee_for_month(fee_month):
    conn = fee_records._connect()
    try:
        rows = conn.execute(
            "SELECT DISTINCT student_id FROM student_fee_records WHERE fee_month = ?",
            (str(fee_month),),
        ).fetchall()
    finally:
        conn.close()
    return {str(row["student_id"]).strip().upper() for row in rows}


def bulk_create_fees(students, structure, fee_month, due_date,
                     discount="0", remarks="", changed_by="Admin"):
    """Create one monthly fee per student; skip students who already have one.

    Returns (created_count, skipped_count, failures).
    """
    existing = students_with_fee_for_month(fee_month)
    created, skipped, failures = 0, 0, []
    for student in students:
        sid = str(student["id"]).strip()
        if not sid:
            continue
        if sid.upper() in existing:
            skipped += 1
            continue
        try:
            fee_records.create_student_fee(
                student_id=sid,
                fee_month=fee_month,
                fee_name=structure["fee_name"],
                amount=structure["amount"],
                due_date=due_date,
                discount=discount,
                remarks=remarks,
                changed_by=changed_by,
            )
            created += 1
        except Exception as exc:
            failures.append(f"{sid}: {exc}")
    return created, skipped, failures


# ------------------------------------------------------------------
# Payment cancellation (a reversing entry - nothing is ever deleted)
# ------------------------------------------------------------------

CANCEL_PREFIX = "CANCEL:"


def cancelled_payment_ids(payments):
    """IDs (as text) of payments that already have a reversing entry."""
    return {
        str(item.get("reference", ""))[len(CANCEL_PREFIX):]
        for item in payments
        if str(item.get("reference", "")).startswith(CANCEL_PREFIX)
    }


def cancel_payment(payment_id, reason, changed_by="Admin", today=None):
    """Cancel a received payment by adding an equal negative payment.

    fee_records adds up all payments of a fee, so the balance returns to what
    it was. The original payment stays visible, the audit log records who
    cancelled it and why.
    """
    reason = str(reason or "").strip()
    if not reason:
        raise ValueError("A cancellation reason is required.")
    today = today or date.today()
    now = datetime.now().isoformat(timespec="seconds")
    reference = f"{CANCEL_PREFIX}{int(payment_id)}"

    conn = fee_records._connect()
    try:
        with conn:
            payment = conn.execute(
                "SELECT * FROM fee_payments WHERE id = ?", (int(payment_id),)
            ).fetchone()
            if not payment:
                raise ValueError("Payment not found.")
            amount = _dec(payment["amount"])
            if amount <= 0:
                raise ValueError("Only a received payment can be cancelled.")
            if conn.execute(
                "SELECT 1 FROM fee_payments WHERE reference = ?", (reference,)
            ).fetchone():
                raise ValueError("This payment is already cancelled.")

            cursor = conn.execute(
                "INSERT INTO fee_payments (fee_record_id, student_id, payment_date, "
                "amount, payment_method, reference, remarks, created_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (payment["fee_record_id"], payment["student_id"], today.isoformat(),
                 str(-amount.quantize(Decimal("0.01"))), payment["payment_method"],
                 reference, f"Cancellation of payment #{payment['id']}: {reason}", now),
            )
            conn.execute(
                "INSERT INTO fee_audit_log (record_type, record_id, action, "
                "old_values, new_values, reason, changed_by, changed_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                ("payment", payment["id"], "CANCEL",
                 f"Amount={amount}", f"Reversal payment #{cursor.lastrowid}",
                 reason, changed_by, now),
            )
            return cursor.lastrowid
    finally:
        conn.close()


# ------------------------------------------------------------------
# Date clean-up: make every stored date YYYY-MM-DD
# ------------------------------------------------------------------

DATE_COLUMNS = (
    ("fee_payments", "payment_date"),
    ("student_fee_records", "due_date"),
    ("fee_structures", "effective_from"),
    ("fee_structures", "effective_to"),
)


def normalize_existing_dates():
    """Rewrite dates such as 2026-10-2 as 2026-10-02. Returns (fixed, unreadable)."""
    import re
    fixed, unreadable = [], []
    conn = fee_records._connect()
    try:
        with conn:
            for table, column in DATE_COLUMNS:
                rows = conn.execute(f"SELECT id, {column} FROM {table}").fetchall()
                for row in rows:
                    value = row[column]
                    if value is None or str(value).strip() == "":
                        continue
                    text = str(value).strip()
                    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
                        continue
                    parsed = _parse_date(text)
                    if parsed is None:
                        unreadable.append((table, column, row["id"], text))
                        continue
                    conn.execute(
                        f"UPDATE {table} SET {column} = ? WHERE id = ?",
                        (parsed.isoformat(), row["id"]),
                    )
                    fixed.append((table, column, row["id"], text, parsed.isoformat()))
    finally:
        conn.close()
    return fixed, unreadable
