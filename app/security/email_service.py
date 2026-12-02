import os
import smtplib
from email.message import EmailMessage


SMTP_HOST = "smtp.gmail.com"
SMTP_PORT = 587


def send_password_reset_otp(recipient_email, otp):
    sender = os.environ.get("CLASSIQ_SMTP_EMAIL")
    app_password = os.environ.get("CLASSIQ_SMTP_APP_PASSWORD")

    if not sender or not app_password:
        raise RuntimeError("Gmail SMTP environment variables are not configured.")

    if not recipient_email or "@" not in recipient_email:
        raise ValueError("Invalid recipient email address.")

    if not isinstance(otp, str) or len(otp) != 6 or not otp.isdigit():
        raise ValueError("Invalid OTP format.")

    message = EmailMessage()
    message["Subject"] = "ClassIQ AI - Password Recovery"
    message["From"] = sender
    message["To"] = recipient_email

    message.set_content(
        "Hello,\n\n"
        "Your ClassIQ AI password recovery code is:\n\n"
        f"{otp}\n\n"
        "This code expires in 10 minutes and can only be used once.\n"
        "If you did not request this code, please ignore this email.\n\n"
        "ClassIQ AI Security Team"
    )

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=20) as server:
        server.ehlo()
        server.starttls()
        server.ehlo()
        server.login(sender, app_password)
        server.send_message(message)

    return True
