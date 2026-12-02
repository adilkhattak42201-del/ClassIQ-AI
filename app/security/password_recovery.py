import sqlite3
from datetime import datetime, timedelta, timezone

from app.security.security_utils import generate_otp, hash_otp
from app.security.email_service import send_password_reset_otp
from app.security.teacher_auth import (
    DATABASE_PATH,
    hash_password
)


OTP_LIFETIME_MINUTES = 10
OTP_MAX_ATTEMPTS = 5
OTP_RESEND_SECONDS = 60


def _now():
    return datetime.now(timezone.utc)


def request_password_reset(teacher_id):
    """Create an OTP. The caller must deliver it securely by email."""
    teacher_id = str(teacher_id).strip()

    if not teacher_id:
        return None

    now = _now()
    otp = generate_otp()

    with sqlite3.connect(DATABASE_PATH, timeout=10) as connection:
        connection.execute("PRAGMA foreign_keys = ON")
        connection.execute("BEGIN IMMEDIATE")

        teacher = connection.execute("""
            SELECT teacher_id, email
            FROM teachers
            WHERE teacher_id = ? COLLATE NOCASE
              AND status = 'active'
        """, (teacher_id,)).fetchone()

        if not teacher:
            return None

        canonical_id, email = teacher

        previous = connection.execute("""
            SELECT created_at
            FROM password_reset_otps
            WHERE teacher_id = ?
              AND purpose = 'password_reset'
            ORDER BY id DESC LIMIT 1
        """, (canonical_id,)).fetchone()

        if previous:
            previous_time = datetime.fromisoformat(previous[0])
            if previous_time.tzinfo is None:
                previous_time = previous_time.replace(tzinfo=timezone.utc)

            if (now - previous_time).total_seconds() < OTP_RESEND_SECONDS:
                raise ValueError("Please wait before requesting another OTP.")

        otp_digest = hash_otp(canonical_id, otp)

        connection.execute("""
            UPDATE password_reset_otps
            SET consumed = 1
            WHERE teacher_id = ?
              AND purpose = 'password_reset'
              AND consumed = 0
        """, (canonical_id,))

        cursor = connection.execute("""
            INSERT INTO password_reset_otps (
                teacher_id, purpose, otp_hash,
                created_at, expires_at, attempts, max_attempts, consumed
            )
            VALUES (?, 'password_reset', ?, ?, ?, 0, ?, 0)
        """, (
            canonical_id,
            otp_digest,
            now.isoformat(),
            (now + timedelta(minutes=OTP_LIFETIME_MINUTES)).isoformat(),
            OTP_MAX_ATTEMPTS
        ))
        otp_record_id = cursor.lastrowid

    return {
        "teacher_id": canonical_id,
        "email": email,
        "otp": otp,
        "otp_record_id": otp_record_id
    }


def reset_password_with_otp(teacher_id, otp, new_password):
    """Verify OTP and change password in one atomic transaction."""
    teacher_id = str(teacher_id).strip()

    if not teacher_id:
        return False

    new_hash = hash_password(new_password)
    now = _now()

    with sqlite3.connect(DATABASE_PATH, timeout=10) as connection:
        connection.execute("PRAGMA foreign_keys = ON")
        connection.execute("BEGIN IMMEDIATE")

        row = connection.execute("""
            SELECT id, otp_hash, expires_at, attempts, max_attempts
            FROM password_reset_otps
            WHERE teacher_id = ?
              AND purpose = 'password_reset'
              AND consumed = 0
            ORDER BY id DESC LIMIT 1
        """, (teacher_id,)).fetchone()

        if not row:
            return False

        otp_id, stored_hash, expires_at, attempts, max_attempts = row

        if attempts >= max_attempts:
            connection.execute(
                "UPDATE password_reset_otps SET consumed = 1 WHERE id = ?",
                (otp_id,)
            )
            return False

        expiry = datetime.fromisoformat(expires_at)
        if expiry.tzinfo is None:
            expiry = expiry.replace(tzinfo=timezone.utc)

        if now >= expiry:
            connection.execute(
                "UPDATE password_reset_otps SET consumed = 1 WHERE id = ?",
                (otp_id,)
            )
            return False

        try:
            calculated_hash = hash_otp(teacher_id, otp)
        except (ValueError, RuntimeError, TypeError):
            return False

        import hmac
        valid = hmac.compare_digest(calculated_hash, stored_hash)

        if not valid:
            attempts += 1
            connection.execute("""
                UPDATE password_reset_otps
                SET attempts = ?, consumed = ?
                WHERE id = ?
            """, (attempts, int(attempts >= max_attempts), otp_id))
            return False

        cursor = connection.execute("""
            UPDATE teachers
            SET password_hash = ?, updated_at = ?
            WHERE teacher_id = ? COLLATE NOCASE
              AND status = 'active'
        """, (new_hash, now.isoformat(), teacher_id))

        if cursor.rowcount != 1:
            return False

        connection.execute("""
            UPDATE password_reset_otps
            SET consumed = 1
            WHERE teacher_id = ?
              AND purpose = 'password_reset'
        """, (teacher_id,))

    return True


def request_and_send_password_reset(teacher_id):
    generic_message = (
        "If the account is eligible, a recovery email will be sent."
    )

    try:
        result = request_password_reset(teacher_id)
    except Exception:
        return generic_message

    if result is None:
        return generic_message

    try:
        send_password_reset_otp(result["email"], result["otp"])
    except Exception:
        try:
            with sqlite3.connect(DATABASE_PATH, timeout=10) as connection:
                connection.execute("""
                    UPDATE password_reset_otps
                    SET consumed = 1
                    WHERE id = ?
                      AND teacher_id = ? COLLATE NOCASE
                      AND consumed = 0
                """, (result["otp_record_id"], result["teacher_id"]))
        except sqlite3.Error:
            pass

    return generic_message
