import csv
import html
import io
import os
import re
import smtplib
import threading
import uuid
from email.message import EmailMessage

from flask import Flask, jsonify, render_template, request
from openpyxl import load_workbook


class SafeDict(dict):
    def __missing__(self, key: str) -> str:
        # Keep unknown placeholders as-is instead of failing.
        return "{" + key + "}"


def _normalize_and_filter_rows(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    recipients: list[dict[str, str]] = []
    for row in rows:
        normalized = {k: (v or "").strip() for k, v in row.items() if k}
        email = normalized.get("email", "")
        if email:
            recipients.append(normalized)

    if not recipients:
        raise ValueError("No recipients found in data file.")

    return recipients


def load_recipients_csv_bytes(content: bytes) -> list[dict[str, str]]:
    recipients: list[dict[str, str]] = []
    with io.StringIO(content.decode("utf-8-sig"), newline="") as f:
        reader = csv.DictReader(f)
        required_columns = {"email"}
        if not reader.fieldnames or not required_columns.issubset(set(reader.fieldnames)):
            raise ValueError("CSV must include column: email")

        for row in reader:
            recipients.append({k: (v or "") for k, v in row.items() if k})

    return _normalize_and_filter_rows(recipients)


def load_recipients_xlsx_bytes(content: bytes) -> list[dict[str, str]]:
    workbook = load_workbook(filename=io.BytesIO(content), data_only=True)
    worksheet = workbook.active
    rows = list(worksheet.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Excel file is empty.")

    headers = [str(cell).strip() if cell is not None else "" for cell in rows[0]]
    if "email" not in headers:
        raise ValueError("Excel must include column: email")

    data_rows: list[dict[str, str]] = []
    for row in rows[1:]:
        item: dict[str, str] = {}
        for i, header in enumerate(headers):
            if not header:
                continue
            value = row[i] if i < len(row) else ""
            item[header] = "" if value is None else str(value)
        data_rows.append(item)

    return _normalize_and_filter_rows(data_rows)


def load_recipients_from_upload(filename: str, content: bytes) -> list[dict[str, str]]:
    ext = os.path.splitext(filename.lower())[1]
    if ext == ".xlsx":
        return load_recipients_xlsx_bytes(content)
    if ext == ".csv":
        return load_recipients_csv_bytes(content)
    raise ValueError("Recipients file must be .xlsx or .csv")


def read_docx_html_bytes(content: bytes) -> str:
    try:
        import mammoth
    except ModuleNotFoundError as exc:
        raise ModuleNotFoundError(
            "Missing dependency 'mammoth'. Install it with: pip install mammoth"
        ) from exc

    result = mammoth.convert_to_html(io.BytesIO(content))
    html_body = result.value.strip()
    if not html_body:
        raise ValueError("DOCX body is empty.")
    return f"<html><body>{html_body}</body></html>"


def load_body_template_from_upload(filename: str, content: bytes) -> tuple[str, bool]:
    ext = os.path.splitext(filename.lower())[1]
    if ext == ".docx":
        # Convert Word document to HTML so email keeps most formatting.
        return read_docx_html_bytes(content), True
    if ext in {".html", ".htm"}:
        return content.decode("utf-8"), True
    if ext in {".txt", ".md"}:
        return content.decode("utf-8"), False
    raise ValueError("Template file must be .docx, .html, .htm, .txt, or .md")


def is_html_template(filename: str, body: str, force_html: bool) -> bool:
    if force_html:
        return True
    if os.path.splitext(filename.lower())[1] in {".html", ".htm"}:
        return True
    return "<html" in body.lower() or "<body" in body.lower()


def html_to_text(html_body: str) -> str:
    # Keep a readable plain-text fallback for mail clients that do not render HTML.
    text = re.sub(r"<br\s*/?>", "\n", html_body, flags=re.IGNORECASE)
    text = re.sub(r"</p>", "\n\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    return html.unescape(text).strip()


def build_message(
    sender: str,
    to_email: str,
    subject: str,
    body: str,
    as_html: bool,
) -> EmailMessage:
    message = EmailMessage()
    message["From"] = sender
    message["To"] = to_email
    message["Subject"] = subject
    if as_html:
        message.set_content(html_to_text(body))
        message.add_alternative(body, subtype="html")
    else:
        message.set_content(body)
    return message


def prepare_bulk_email(
    template_filename: str,
    template_content: bytes,
    recipients_filename: str,
    recipients_content: bytes,
) -> tuple[str, bool, list[dict[str, str]]]:
    template_text, template_is_html = load_body_template_from_upload(
        template_filename,
        template_content,
    )
    as_html = template_is_html or is_html_template(template_filename, template_text, False)
    recipients = load_recipients_from_upload(recipients_filename, recipients_content)
    return template_text, as_html, recipients


def process_bulk_email(
    sender: str,
    app_password: str,
    subject: str,
    template_filename: str,
    template_content: bytes,
    recipients_filename: str,
    recipients_content: bytes,
    progress_hook=None,
) -> dict[str, object]:
    template_text, as_html, recipients = prepare_bulk_email(
        template_filename,
        template_content,
        recipients_filename,
        recipients_content,
    )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(sender, app_password)
        total = len(recipients)
        for index, recipient in enumerate(recipients, start=1):
            body = template_text.format_map(SafeDict(recipient))
            message = build_message(sender, recipient["email"], subject, body, as_html)
            smtp.send_message(message)
            if progress_hook is not None:
                progress_hook(index, total, recipient["email"])

    return {
        "sent_count": len(recipients),
        "recipient_count": len(recipients),
        "mode": "HTML" if as_html else "Plain text",
    }


app = Flask(__name__, template_folder="web_templates")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024
SEND_JOBS: dict[str, dict[str, object]] = {}
SEND_JOBS_LOCK = threading.Lock()


def update_job(job_id: str, **updates) -> None:
    with SEND_JOBS_LOCK:
        if job_id in SEND_JOBS:
            SEND_JOBS[job_id].update(updates)


def run_send_job(
    job_id: str,
    sender: str,
    app_password: str,
    subject: str,
    template_filename: str,
    template_content: bytes,
    recipients_filename: str,
    recipients_content: bytes,
) -> None:
    try:
        template_text, as_html, recipients = prepare_bulk_email(
            template_filename,
            template_content,
            recipients_filename,
            recipients_content,
        )
        total = len(recipients)
        update_job(job_id, status="running", total=total, mode="HTML" if as_html else "Plain text")

        def progress_hook(sent: int, total_count: int, email: str) -> None:
            percent = int((sent / total_count) * 100) if total_count else 0
            update_job(job_id, sent=sent, percent=percent, current_email=email)

        process_bulk_email(
            sender=sender,
            app_password=app_password,
            subject=subject,
            template_filename=template_filename,
            template_content=template_content,
            recipients_filename=recipients_filename,
            recipients_content=recipients_content,
            progress_hook=progress_hook,
        )
        update_job(job_id, status="done", sent=total, percent=100, message="Emails sent successfully.")
    except Exception as exc:
        update_job(job_id, status="error", message=str(exc))


@app.route("/", methods=["GET"])
def index():
    defaults = {
        "subject": "Hello from Bulk Mail Sender",
        "sender": "",
    }
    return render_template("index.html", defaults=defaults)


@app.route("/send", methods=["POST"])
def send_emails():
    sender = (request.form.get("sender") or "").strip()
    app_password = (request.form.get("app_password") or "").strip()
    subject = (request.form.get("subject") or "Hello from Bulk Mail Sender").strip()
    doc_file = request.files.get("doc_file")
    recipients_file = request.files.get("recipients_file")

    try:
        if not sender:
            raise ValueError("Sender email is required.")
        if not app_password:
            raise ValueError("App password is required.")
        if not doc_file or not doc_file.filename:
            raise ValueError("Please upload a template document (.docx).")
        if not recipients_file or not recipients_file.filename:
            raise ValueError("Please upload recipients file (.xlsx).")

        template_content = doc_file.read()
        recipients_content = recipients_file.read()
        _, mode_is_html, recipients = prepare_bulk_email(
            doc_file.filename,
            template_content,
            recipients_file.filename,
            recipients_content,
        )

        job_id = str(uuid.uuid4())
        with SEND_JOBS_LOCK:
            SEND_JOBS[job_id] = {
                "status": "queued",
                "message": "Starting...",
                "total": len(recipients),
                "sent": 0,
                "percent": 0,
                "mode": "HTML" if mode_is_html else "Plain text",
                "current_email": "",
            }

        thread = threading.Thread(
            target=run_send_job,
            args=(
                job_id,
                sender,
                app_password,
                subject,
                doc_file.filename,
                template_content,
                recipients_file.filename,
                recipients_content,
            ),
            daemon=True,
        )
        thread.start()
        return jsonify({"ok": True, "job_id": job_id})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


@app.route("/status/<job_id>", methods=["GET"])
def send_status(job_id: str):
    with SEND_JOBS_LOCK:
        job = SEND_JOBS.get(job_id)

    if not job:
        return jsonify({"ok": False, "error": "Job not found"}), 404

    return jsonify({"ok": True, "job": job})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
