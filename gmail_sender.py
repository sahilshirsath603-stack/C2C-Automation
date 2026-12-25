"""Email personalization, offline .eml preview generation, and Gmail SMTP dispatch."""

from __future__ import annotations

import csv
import html
import mimetypes
import re
import smtplib
from dataclasses import dataclass, field
from datetime import datetime, timezone
from email.message import EmailMessage
from email.utils import make_msgid
from pathlib import Path
from typing import Any

from candidate_manager import CandidateProfile, can_send_live_email
from client_config import (
    EMAIL_HISTORY_CSV,
    EMAIL_PREVIEWS_DIR,
    TEMPLATES_DIR,
    AppConfig,
    load_config,
)
from resume_manager import get_resume_info, resolve_resume_path
from utils.logger import get_logger
from utils.validators import EMAIL_HISTORY_HEADERS, ensure_csv_initialized, validate_email_address

logger = get_logger("c2c_automation.gmail_sender")

DEFAULT_SUBJECT_TEMPLATE = "Application for {job_title} – {candidate_name}"
DEFAULT_BODY_TEXT_TEMPLATE = (
    "Dear {recruiter_name},\n\n"
    "I came across your opening for the {job_title} position in {location}.\n\n"
    "I have {experience} years of experience working with {matching_skills} "
    "and am interested in discussing this opportunity.\n\n"
    "Please find my resume attached for your consideration.\n\n"
    "I look forward to hearing from you.\n\n"
    "Best regards,\n"
    "{candidate_name}\n"
    "{candidate_email}\n"
)


@dataclass(frozen=True)
class RenderedEmail:
    """Personalized email content ready for preview, .eml export, or SMTP dispatch."""

    recruiter_name: str
    recruiter_email: str
    job_title: str
    subject: str
    body_text: str
    body_html: str
    matching_skills: list[str]
    attachment_path: Path | None
    attachment_status: str


@dataclass
class EmailBatchResult:
    """Outcome of generating previews or sending emails."""

    previews_generated: int = 0
    emails_sent: int = 0
    failed_count: int = 0
    skipped_duplicates: int = 0
    skipped_limit: int = 0
    eml_paths: list[Path] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


def _load_template(filename: str, fallback: str) -> str:
    path = TEMPLATES_DIR / filename
    if path.exists():
        try:
            content = path.read_text(encoding="utf-8")
            if content.strip():
                return content
        except OSError:
            pass
    return fallback


def find_matching_candidate_skills(
    candidate: CandidateProfile,
    recruiter: dict[str, Any],
) -> list[str]:
    """Return candidate skills genuinely present in the candidate profile that match the JD."""
    matched = []
    for field in ('job_description', 'required_skills', 'job_title'):
        text = str(recruiter.get(field) or '')
        hits = []
        for skill in candidate.technical_skills:
            clean = skill.strip()
            if clean and (m := re.search(r"(?<!\w)"+re.escape(clean)+r"(?!\w)",text,re.I)):
                hits.append((m.start(), clean))
        for _, skill in sorted(hits):
            if skill.casefold() not in {v.casefold() for v in matched}:
                matched.append(skill)
    return matched[:5]


def outreach_hook(candidate, recruiter, matching):
    direct = find_matching_candidate_skills(candidate, {'job_description': recruiter.get('job_description')})
    if direct:
        focus = ' and '.join(direct[:2])
        return f"Your posting caught my attention because it mentions {focus}, which I could put to use on your team."
    if matching:
        return "My relevant skills include " + ", ".join(matching) + "."
    return "My attached resume outlines my technical background."


def _apply_placeholders(template: str, mapping: dict[str, str]) -> str:
    """Replace {key} placeholders safely without breaking CSS braces in HTML templates."""
    return re.sub(r'\{([a-z_]+)\}',lambda m:mapping.get(m[1],m[0]),template)


def render_personalized_email(
    candidate: CandidateProfile,
    recruiter: dict[str, Any],
) -> RenderedEmail:
    """Render personalized subject, plain-text body, and HTML body for a recruiter."""
    raw_name = str(recruiter.get("recruiter_name") or "").strip()
    recruiter_name = "Hiring Team" if (not raw_name or raw_name == "Not Available" or "@" in raw_name) else raw_name

    raw_title = str(recruiter.get("job_title") or "").strip()
    job_title = "Java Developer" if (not raw_title or raw_title == "Not Available") else raw_title

    raw_loc = str(recruiter.get("location") or "").strip()
    location = "the United States" if (not raw_loc or raw_loc == "Not Available") else raw_loc

    recruiter_email = str(recruiter.get("email") or "").strip()
    matching_skills = find_matching_candidate_skills(candidate, recruiter)
    skills_str = ", ".join(matching_skills)

    company=str(recruiter.get('company') or '').strip()
    company='' if company.lower() in ('unknown','not provided','not available','none') else company
    skills_str=skills_str or 'my technical background'
    ctx_plain = {
        'company':company,
        'company_phrase':(' at '+company) if company else '',
        'skill_sentence':outreach_hook(candidate, recruiter, matching_skills),

        "recruiter_name": recruiter_name,
        "job_title": job_title,
        "location": location,
        "experience": str(candidate.years_of_experience),
        "matching_skills": skills_str,
        "candidate_name": candidate.full_name,
        "candidate_email": candidate.email,
    }
    ctx_html = {k: html.escape(v) for k, v in ctx_plain.items()}

    subj_tpl = _load_template("email_subject.txt", DEFAULT_SUBJECT_TEMPLATE).strip()
    body_txt_tpl = _load_template("email_body.txt", DEFAULT_BODY_TEXT_TEMPLATE)
    body_html_tpl = _load_template("email_body.html", "")

    subject = _apply_placeholders(subj_tpl, ctx_plain)
    body_text = _apply_placeholders(body_txt_tpl, ctx_plain)
    if body_html_tpl:
        body_html = _apply_placeholders(body_html_tpl, ctx_html)
    else:
        body_html = "<html><body><pre>" + html.escape(body_text) + "</pre></body></html>"

    resume_info = get_resume_info(candidate.resume_path)
    attachment_path: Path | None = None
    if resume_info.exists and resume_info.is_supported:
        attachment_path = resolve_resume_path(candidate.resume_path)
        attachment_status = f"Attached ({resume_info.filename}, {resume_info.size_display})"
    else:
        attachment_status = f"No attachment ({resume_info.status_message})"

    return RenderedEmail(
        recruiter_name=recruiter_name,
        recruiter_email=recruiter_email,
        job_title=job_title,
        subject=subject,
        body_text=body_text,
        body_html=body_html,
        matching_skills=matching_skills,
        attachment_path=attachment_path,
        attachment_status=attachment_status,
    )


def build_email_message(
    rendered: RenderedEmail,
    *,
    sender_address: str,
    recipient_address: str | None = None,
) -> EmailMessage:
    """Construct a MIME EmailMessage with plain-text, HTML, and resume attachment."""
    msg = EmailMessage()
    msg["From"] = sender_address
    msg["To"] = recipient_address or rendered.recruiter_email
    msg["Subject"] = rendered.subject
    msg["Message-ID"] = make_msgid(domain="c2c-automation.local")
    msg.set_content(rendered.body_text)
    msg.add_alternative(rendered.body_html, subtype="html")

    if rendered.attachment_path and rendered.attachment_path.exists():
        ctype, _ = mimetypes.guess_type(str(rendered.attachment_path))
        maintype, subtype = (ctype.split("/", 1) if ctype and "/" in ctype else ("application", "octet-stream"))
        msg.add_attachment(
            rendered.attachment_path.read_bytes(),
            maintype=maintype,
            subtype=subtype,
            filename=rendered.attachment_path.name,
        )

    return msg


def load_email_history(csv_path: Path | None = None) -> list[dict[str, str]]:
    """Load email dispatch history from CSV."""
    target = csv_path or EMAIL_HISTORY_CSV
    ensure_csv_initialized(target, EMAIL_HISTORY_HEADERS)
    with target.open("r", newline="", encoding="utf-8") as handle:
        return list(csv.DictReader(handle))


def record_email_sent(
    *,
    candidate_name: str,
    recruiter_email: str,
    subject: str,
    message_id: str,
    status: str,
    csv_path: Path | None = None,
) -> None:
    """Append an actual email dispatch event to email_sent_history.csv."""
    target = csv_path or EMAIL_HISTORY_CSV
    ensure_csv_initialized(target, EMAIL_HISTORY_HEADERS)
    now_str = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

    with target.open("a", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=EMAIL_HISTORY_HEADERS)
        writer.writerow(
            {
                "candidate_name": candidate_name,
                "recruiter_email": recruiter_email.lower(),
                "subject": subject,
                "sent_at": now_str,
                "message_id": message_id,
                "replied": "0",
                "followup_count": "0",
                "status": status,
            }
        )


def _sent_today_count(history: list[dict[str, str]], candidate_name: str) -> int:
    today_prefix = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    return sum(
        1
        for row in history
        if row.get("candidate_name") == candidate_name
        and row.get("status") == "sent"
        and str(row.get("sent_at", "")).startswith(today_prefix)
    )


def generate_eml_previews(
    candidate: CandidateProfile,
    recruiters: list[dict[str, Any]],
    *,
    config: AppConfig | None = None,
    output_dir: Path | None = None,
    history_csv: Path | None = None,
    preview_attachment=None,
    review_batch=None,
) -> EmailBatchResult:
    """Offline Test Mode: generate .eml files in reports/email_previews/ without sending."""
    cfg = config or load_config()
    target_dir = output_dir or EMAIL_PREVIEWS_DIR
    target_dir.mkdir(parents=True, exist_ok=True)

    history = load_email_history(history_csv)
    already_sent_emails = {
        row.get("recruiter_email", "").strip().lower()
        for row in history
        if row.get("candidate_name") == candidate.full_name and row.get("status") == "sent"
    }

    result = EmailBatchResult()
    seen_batch: set[str] = set()
    ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    sender = cfg.gmail_address or candidate.email

    for idx, rec in enumerate(recruiters, start=1):
        email_addr = str(rec.get("email") or "").strip().lower()
        valid, _ = validate_email_address(email_addr)
        if not valid:
            continue
        if email_addr in already_sent_emails or email_addr in seen_batch:
            result.skipped_duplicates += 1
            continue
        if result.previews_generated >= cfg.daily_email_limit:
            result.skipped_limit += 1
            continue

        seen_batch.add(email_addr)
        rendered = render_personalized_email(candidate, rec)
        if preview_attachment:
            path = preview_attachment(rec)
            if path:
                from dataclasses import replace
                rendered = replace(rendered, attachment_path=path, attachment_status="Customized preview")
        msg = build_email_message(rendered, sender_address=sender)

        safe_slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", email_addr.split("@")[0])[:24]
        eml_path = target_dir / f"preview_{ts}_{idx:02d}_{safe_slug}.eml"
        eml_path.write_bytes(msg.as_bytes())

        result.previews_generated += 1
        result.eml_paths.append(eml_path)
        if review_batch is not None: review_batch.append((dict(rec),msg))

    logger.info("Generated %d offline .eml preview(s) in %s", result.previews_generated, target_dir.name)
    return result


def mask_email(email: str) -> str:
    """Mask the local-part of an email address for safe terminal/demo display."""
    cleaned = (email or "").strip()
    if "@" not in cleaned:
        return "***"
    local, domain = cleaned.split("@", 1)
    if len(local) <= 2:
        masked_local = local[0] + "***" if local else "***"
    else:
        masked_local = local[:2] + "***"
    return f"{masked_local}@{domain}"


def validate_smtp_config(config: AppConfig) -> tuple[bool, str]:
    """Validate Gmail SMTP configuration without exposing credentials."""
    missing: list[str] = []
    if not config.gmail_address:
        missing.append("GMAIL_ADDRESS")
    if not config.gmail_app_password:
        missing.append("GMAIL_APP_PASSWORD")
    if missing:
        return False, f"Missing SMTP credentials: {', '.join(missing)}"
    ok, err = validate_email_address(config.gmail_address)
    if not ok:
        return False, f"Invalid GMAIL_ADDRESS: {err}"
    return True, f"SMTP configured for {config.gmail_address} ({config.smtp_host}:{config.smtp_port})."


def prepare_controlled_test_email(
    candidate: CandidateProfile,
    recruiter: dict[str, Any],
    *,
    config: AppConfig | None = None,
) -> tuple[bool, str, RenderedEmail | None, str]:
    """Validate prerequisites and prepare a controlled test email without sending."""
    cfg = config or load_config()
    if not cfg.test_recipient_email:
        return False, "TEST_RECIPIENT_EMAIL is not configured in .env.", None, ""

    recip_ok, recip_norm = validate_email_address(cfg.test_recipient_email)
    if not recip_ok:
        return False, f"Invalid TEST_RECIPIENT_EMAIL: {recip_norm}", None, ""

    smtp_ok, smtp_msg = validate_smtp_config(cfg)
    if not smtp_ok:
        return False, smtp_msg, None, mask_email(recip_norm)

    rendered = render_personalized_email(candidate, recruiter)
    test_subject = rendered.subject if rendered.subject.startswith("[TEST]") else f"[TEST] {rendered.subject}"
    test_rendered = RenderedEmail(
        recruiter_name=rendered.recruiter_name,
        recruiter_email=recip_norm,
        job_title=rendered.job_title,
        subject=test_subject,
        body_text=rendered.body_text,
        body_html=rendered.body_html,
        matching_skills=rendered.matching_skills,
        attachment_path=rendered.attachment_path,
        attachment_status=rendered.attachment_status,
    )
    return True, "Controlled test email ready for confirmation.", test_rendered, mask_email(recip_norm)


def send_controlled_test_email(
    candidate: CandidateProfile,
    recruiter: dict[str, Any],
    *,
    config: AppConfig | None = None,
    confirmed: bool = False,
    confirmation_text: str | None = None,
    require_attachment: bool = False,
    smtp_factory: Any = smtplib.SMTP,
    history_csv: Path | None = None,
) -> tuple[bool, str]:
    """Controlled SMTP Test Mode: send a single test email to TEST_RECIPIENT_EMAIL."""
    cfg = config or load_config()
    is_confirmed = (confirmation_text == "SEND TEST") if confirmation_text is not None else confirmed
    if not is_confirmed:
        return False, "Controlled test email cancelled (explicit SEND TEST confirmation required)."

    prep_ok, prep_msg, test_rendered, masked_recip = prepare_controlled_test_email(
        candidate, recruiter, config=cfg
    )
    if not prep_ok or test_rendered is None:
        return False, prep_msg

    if require_attachment and (test_rendered.attachment_path is None or not test_rendered.attachment_path.exists()):
        return False, f"Resume attachment missing: {test_rendered.attachment_status}"

    msg = build_email_message(
        test_rendered,
        sender_address=cfg.gmail_address,
        recipient_address=test_rendered.recruiter_email,
    )

    try:
        with smtp_factory(cfg.smtp_host, cfg.smtp_port, timeout=20) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(cfg.gmail_address, cfg.gmail_app_password)
            server.send_message(msg)
    except smtplib.SMTPAuthenticationError as exc:
        logger.error("Controlled SMTP authentication failed.")
        return False, f"SMTP authentication failed (check GMAIL_ADDRESS and App Password): {exc}"
    except TimeoutError as exc:
        logger.error("Controlled SMTP connection timed out.")
        return False, f"SMTP connection timed out: {exc}"
    except (smtplib.SMTPException, OSError) as exc:
        logger.error("Controlled SMTP test failed: %s", type(exc).__name__)
        return False, f"SMTP error: {exc}"

    record_email_sent(
        candidate_name=candidate.full_name,
        recruiter_email=test_rendered.recruiter_email,
        subject=test_rendered.subject,
        message_id=str(msg["Message-ID"]),
        status="test_sent",
        csv_path=history_csv,
    )
    return True, f"Controlled test email delivered to {masked_recip}."


def send_outreach_emails(
    candidate: CandidateProfile,
    recruiters: list[dict[str, Any]],
    *,
    config: AppConfig | None = None,
    smtp_factory: Any = smtplib.SMTP,
    history_csv: Path | None = None,
) -> EmailBatchResult:
    """Live Mode outreach dispatcher (strictly disabled in Test/Demo mode)."""
    cfg = config or load_config()
    result = EmailBatchResult()

    allowed, demo_reason = can_send_live_email(candidate)
    if not allowed:
        result.errors.append(demo_reason)
        return result

    if cfg.test_mode or not cfg.live_email_enabled:
        result.errors.append(
            "Live email dispatch is disabled (TEST_MODE=true or LIVE_EMAIL_ENABLED=false)."
        )
        return result

    smtp_ok, smtp_msg = validate_smtp_config(cfg)
    if not smtp_ok:
        result.errors.append(smtp_msg)
        return result

    history = load_email_history(history_csv)
    sent_today = _sent_today_count(history, candidate.full_name)
    already_sent = {
        row.get("recruiter_email", "").strip().lower()
        for row in history
        if row.get("candidate_name") == candidate.full_name and row.get("status") == "sent"
    }

    for rec in recruiters:
        if str(rec.get("is_demo", "")).strip().lower() == "true" or str(rec.get("data_source", "")).strip().lower() == "demo":
            result.errors.append("Live email dispatch blocked for demo/sample recruiter records.")
            continue

        email_addr = str(rec.get("email") or "").strip().lower()
        valid, _ = validate_email_address(email_addr)
        if not valid:
            continue
        if email_addr in already_sent:
            result.skipped_duplicates += 1
            continue
        if sent_today >= cfg.daily_email_limit:
            result.skipped_limit += 1
            continue

        rendered = render_personalized_email(candidate, rec)
        msg = build_email_message(rendered, sender_address=cfg.gmail_address)
        try:
            with smtp_factory(cfg.smtp_host, cfg.smtp_port, timeout=20) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(cfg.gmail_address, cfg.gmail_app_password)
                server.send_message(msg)
            record_email_sent(
                candidate_name=candidate.full_name,
                recruiter_email=email_addr,
                subject=rendered.subject,
                message_id=str(msg["Message-ID"]),
                status="sent",
                csv_path=history_csv,
            )
            already_sent.add(email_addr)
            sent_today += 1
            result.emails_sent += 1
        except (smtplib.SMTPException, OSError) as exc:
            result.failed_count += 1
            result.errors.append(f"Failed for {email_addr}: {exc}")

    return result
