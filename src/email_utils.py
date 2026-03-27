from __future__ import annotations

import smtplib
from dataclasses import dataclass
from email.message import EmailMessage
from typing import Iterable


@dataclass
class EmailAttachment:
    filename: str
    content: bytes
    mime_type: str


def _decode_smtp_error(error_bytes: bytes | None) -> str:
    if not error_bytes:
        return ""
    try:
        return error_bytes.decode("utf-8", errors="ignore").strip()
    except Exception:
        return ""


def send_email_with_attachments(
    smtp_host: str,
    smtp_port: int,
    smtp_user: str,
    smtp_password: str,
    sender_email: str,
    recipient_email: str,
    subject: str,
    body_text: str,
    attachments: Iterable[EmailAttachment],
) -> None:
    msg = EmailMessage()
    msg["From"] = sender_email
    msg["To"] = recipient_email
    msg["Subject"] = subject
    msg.set_content(body_text)

    for att in attachments:
        maintype, subtype = att.mime_type.split("/", 1)
        msg.add_attachment(att.content, maintype=maintype, subtype=subtype, filename=att.filename)

    try:
        if smtp_port == 465:
            with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=30) as server:
                server.ehlo()
                server.login(smtp_user, smtp_password)
                server.send_message(msg)
        else:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(smtp_user, smtp_password)
                server.send_message(msg)
    except smtplib.SMTPAuthenticationError as exc:
        server_msg = _decode_smtp_error(getattr(exc, "smtp_error", None))
        host_lower = smtp_host.lower()

        if "office365" in host_lower or "outlook" in host_lower:
            raise RuntimeError(
                "Office365 SMTP authentication failed. Check these settings: "
                "SMTP host=smtp.office365.com, port=587, STARTTLS on, username=full mailbox email, "
                "sender email should match the mailbox, and Authenticated SMTP must be enabled for this mailbox/tenant. "
                "If MFA is enabled, use an app password or a mailbox that allows SMTP AUTH. "
                f"Server response: {server_msg or exc}"
            ) from exc

        raise RuntimeError(f"SMTP authentication failed: {server_msg or exc}") from exc
