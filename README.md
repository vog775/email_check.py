# email_check.py
963
import email
from email.header import decode_header
from email.message import EmailMessage
import imaplib
import mimetypes
import os
import smtplib

IMAP_SERVER = "imap.gmail.com"
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

SOURCE_EMAIL = os.environ.get("SOURCE_EMAIL", "Mshahrani78@gmail.com")
SOURCE_PASS = os.environ.get("SOURCE_PASS", "GMAIL_APP_PASSWORD_HERE")

TARGET_EMAIL = "ah.shahrani78@outlook.sa"
SENDER_EMAIL = os.environ.get("SENDER_EMAIL", TARGET_EMAIL)
SENDER_PASS = os.environ.get("SENDER_PASS", "OUTLOOK_PASSWORD_OR_APP_PASS_HERE")

ATTACH_DIR = "attachments"
os.makedirs(ATTACH_DIR, exist_ok=True)


def decode_mime_words(value):
    if not value:
        return ""
    parts = decode_header(value)
    decoded = []
    for part, encoding in parts:
        if isinstance(part, bytes):
            decoded.append(part.decode(encoding or "utf-8", errors="replace"))
        else:
            decoded.append(str(part))
    return "".join(decoded)


def safe_filename(name):
    cleaned = os.path.basename(decode_mime_words(name)).strip()
    return cleaned or "attachment.bin"


def forward_unseen_to_outlook():
    mail = imaplib.IMAP4_SSL(IMAP_SERVER)
    summaries = []

    try:
        mail.login(SOURCE_EMAIL, SOURCE_PASS)
        mail.select("inbox")

        status, messages = mail.search(None, "UNSEEN")
        if status != "OK" or not messages or not messages[0]:
            return ["لا توجد رسائل جديدة غير مقروءة."]

        email_ids = messages[0].split()
        if not email_ids:
            return ["لا توجد رسائل جديدة غير مقروءة."]

        for email_id in email_ids:
            status, msg_data = mail.fetch(email_id, "(RFC822)")
            if status != "OK" or not msg_data or not msg_data[0]:
                continue

            raw_email = msg_data[0][1]
            msg = email.message_from_bytes(raw_email)

            subject = decode_mime_words(msg.get("Subject")) or "(بدون عنوان)"
            sender = decode_mime_words(msg.get("From")) or "(مرسل غير معروف)"

            saved_files = []
            for part in msg.walk():
                if part.get_content_maintype() == "multipart":
                    continue
                if part.get("Content-Disposition") is None:
                    continue

                raw_filename = part.get_filename()
                payload = part.get_payload(decode=True)
                if raw_filename and payload is not None:
                    fname = safe_filename(raw_filename)
                    fpath = os.path.join(ATTACH_DIR, fname)
                    with open(fpath, "wb") as f:
                        f.write(payload)
                    saved_files.append((fname, fpath, part.get_content_type()))

            forward_msg = EmailMessage()
            forward_msg["Subject"] = f"Fwd: {subject}"
            forward_msg["From"] = SENDER_EMAIL
            forward_msg["To"] = TARGET_EMAIL
            forward_msg.set_content(
                f"تم سحب الرسالة من: {SOURCE_EMAIL}\n"
                f"المرسل الأصلي: {sender}\n"
                f"العنوان الأصلي: {subject}\n"
                f"عدد المرفقات: {len(saved_files)}\n"
            )

            for fname, fpath, content_type in saved_files:
                with open(fpath, "rb") as f:
                    file_bytes = f.read()

                if content_type and "/" in content_type:
                    maintype, subtype = content_type.split("/", 1)
                else:
                    guessed, _ = mimetypes.guess_type(fname)
                    if guessed and "/" in guessed:
                        maintype, subtype = guessed.split("/", 1)
                    else:
                        maintype, subtype = "application", "octet-stream"

                forward_msg.add_attachment(
                    file_bytes,
                    maintype=maintype,
                    subtype=subtype,
                    filename=fname,
                )

            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as smtp:
                smtp.ehlo()
                smtp.starttls()
                smtp.ehlo()
                smtp.login(SENDER_EMAIL, SENDER_PASS)
                smtp.send_message(forward_msg)

            names_text = ", ".join(x[0] for x in saved_files) if saved_files else "بدون مرفقات"
            summaries.append(
                f"المرسل: {sender} | العنوان: {subject} | المرفقات: {names_text} -> أُرسلت إلى {TARGET_EMAIL}"
            )

    finally:
        try:
            mail.logout()
        except Exception:
            pass

    return summaries or ["لم يتم العثور على رسائل قابلة للمعالجة."]


if __name__ == "__main__":
    for line in forward_unseen_to_outlook():
        print(line)
