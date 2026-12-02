import hashlib
import hmac
import os
import secrets


PASSWORD_ITERATIONS = 600_000
PASSWORD_ALGORITHM = "pbkdf2_sha256"


def hash_password(password: str) -> str:
    if not isinstance(password, str) or len(password) < 8:
        raise ValueError("Password must contain at least 8 characters.")

    salt = secrets.token_bytes(16)
    password_hash = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        PASSWORD_ITERATIONS
    )

    return (
        f"{PASSWORD_ALGORITHM}${PASSWORD_ITERATIONS}$"
        f"{salt.hex()}${password_hash.hex()}"
    )


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        algorithm, iterations, salt_hex, expected_hex = stored_hash.split("$")

        if algorithm != PASSWORD_ALGORITHM:
            return False

        iterations = int(iterations)
        if iterations < 100_000 or iterations > 2_000_000:
            return False

        salt = bytes.fromhex(salt_hex)
        expected_hash = bytes.fromhex(expected_hex)

        actual_hash = hashlib.pbkdf2_hmac(
            "sha256",
            password.encode("utf-8"),
            salt,
            iterations
        )

        return hmac.compare_digest(actual_hash, expected_hash)

    except (ValueError, TypeError, AttributeError):
        return False


def generate_otp() -> str:
    return f"{secrets.randbelow(1_000_000):06d}"


def hash_otp(teacher_id: str, otp: str, purpose: str = "password_reset") -> str:
    secret = os.environ.get("CLASSIQ_OTP_SECRET")

    if not secret:
        raise RuntimeError("CLASSIQ_OTP_SECRET environment variable is not configured.")

    if not isinstance(otp, str) or not (len(otp) == 6 and otp.isdigit()):
        raise ValueError("OTP must be exactly 6 digits.")

    message = f"{teacher_id.strip().lower()}:{purpose}:{otp}".encode("utf-8")

    return hmac.new(
        secret.encode("utf-8"),
        message,
        hashlib.sha256
    ).hexdigest()


def verify_otp(teacher_id: str, otp: str, stored_hash: str,
               purpose: str = "password_reset") -> bool:
    try:
        calculated_hash = hash_otp(teacher_id, otp, purpose)
        return hmac.compare_digest(calculated_hash, stored_hash)
    except (ValueError, RuntimeError, TypeError, AttributeError):
        return False
