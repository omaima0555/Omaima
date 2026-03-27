from src.email_utils import send_email_with_attachments

def check(pw: str) -> None:
    try:
        send_email_with_attachments(
            smtp_host="mail.groundupsports.pk",
            smtp_port=465,
            smtp_user="test@groundupsports.pk",
            smtp_password=pw,
            sender_email="test@groundupsports.pk",
            recipient_email="ali.hamza@mgapparel.com",
            subject="PW check",
            body_text="pw check",
            attachments=[],
        )
        print(f"OK:{pw}")
    except Exception as exc:
        print(f"FAIL:{pw}:{exc}")

check("hamzaali1")
check("H@mzaali1")
