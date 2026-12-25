"""Recruiter data extraction, validation, CSV persistence, and Excel export."""

from __future__ import annotations

import csv
import re
import urllib.parse
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from rich.console import Console

from candidate_manager import CandidateProfile
from client_config import RECRUITERS_CSV, REPORTS_DIR
from linkedin_scraper import is_us_location
from utils.logger import get_logger
from utils.validators import RECRUITERS_HEADERS, ensure_csv_initialized, validate_email_address

logger = get_logger("c2c_automation.recruiter_extractor")

EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")

KNOWN_TECH_SKILLS: tuple[str, ...] = (
    "Java",
    "Java 17",
    "Spring Boot",
    "Spring",
    "Microservices",
    "REST APIs",
    "REST",
    "Hibernate",
    "JPA",
    "SQL",
    "PostgreSQL",
    "MySQL",
    "Oracle",
    "MongoDB",
    "Kafka",
    "AWS",
    "Azure",
    "GCP",
    "Docker",
    "Kubernetes",
    "Git",
    "React",
    "Angular",
    "Python",
    "CI/CD",
    "Jenkins",
    "Maven",
    "Gradle",
)

NOT_AVAILABLE = "Not Available"


@dataclass
class ExtractionStats:
    """Statistics produced during Stage 5 extraction."""

    processed_count: int = 0
    emails_extracted: int = 0
    missing_emails: int = 0
    newly_saved_recruiters: int = 0
    previously_saved_recruiters: int = 0
    duplicate_emails_skipped: int = 0
    unique_recruiters: int = 0
    saved_new_records: int = 0


@dataclass
class ExtractionResult:
    """Output of extracting and storing recruiter records."""

    records: list[dict[str, str]] = field(default_factory=list)
    eligible_records: list[dict[str, str]] = field(default_factory=list)
    new_records: list[dict[str, str]] = field(default_factory=list)
    previously_saved_records: list[dict[str, str]] = field(default_factory=list)
    missing_email_records: list[dict[str, str]] = field(default_factory=list)
    stats: ExtractionStats = field(default_factory=ExtractionStats)


def extract_valid_emails(*texts: str) -> list[str]:
    """Extract, normalize, validate, and deduplicate email addresses from text."""
    seen: set[str] = set()
    valid_emails: list[str] = []
    for text in texts:
        if not text:
            continue
        for match in EMAIL_REGEX.findall(text):
            ok, normalized = validate_email_address(match)
            if ok:
                lowered = normalized.lower()
                if lowered not in seen:
                    seen.add(lowered)
                    valid_emails.append(lowered)
    return valid_emails


def validate_post_url(url: str) -> str:
    """Validate HTTP/HTTPS URL or return 'Not Available'."""
    cleaned = (url or "").strip()
    if not cleaned:
        return NOT_AVAILABLE
    parsed = urllib.parse.urlparse(cleaned)
    if parsed.scheme in {"http", "https"} and parsed.netloc:
        return cleaned
    return NOT_AVAILABLE


def detect_technical_skills(job_description: str, job_title: str = "") -> list[str]:
    """Detect known technical skills mentioned in the job post."""
    combined = f"{job_title} {job_description}"
    found: list[str] = []
    seen_lower: set[str] = set()
    for skill in KNOWN_TECH_SKILLS:
        pattern = re.compile(rf"(?<![A-Za-z0-9]){re.escape(skill)}(?![A-Za-z0-9])", re.IGNORECASE)
        if pattern.search(combined) and skill.lower() not in seen_lower:
            seen_lower.add(skill.lower())
            found.append(skill)
    return found


def _clean_optional_text(value: Any) -> str:
    """Return stripped text or 'Not Available' if empty."""
    text = str(value or "").strip()
    return text if text else NOT_AVAILABLE


def _clean_recruiter_name(raw_name: Any) -> str:
    """Return recruiter name, avoiding raw email addresses as names."""
    name = str(raw_name or "").strip()
    if not name or "@" in name:
        return NOT_AVAILABLE
    return name


def extract_recruiter_records(
    posts: list[dict[str, Any]],
    candidate: CandidateProfile,
    *,
    data_source: str = "demo",
    console: Console | None = None,
    existing_emails_for_candidate: set[str] | None = None,
    existing_records_by_email: dict[str, dict[str, str]] | None = None,
) -> ExtractionResult:
    """Extract structured recruiter records from filtered eligible posts.

    Separates newly discovered recruiters from previously saved matching
    recruiters so repeated runs still return all eligible unique recruiters.
    """
    now_str = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    existing_map: dict[str, dict[str, str]] = {
        k.strip().lower(): dict(v) for k, v in (existing_records_by_email or {}).items()
    }
    for email_str in (existing_emails_for_candidate or set()):
        lowered = email_str.strip().lower()
        if lowered and lowered not in existing_map:
            existing_map[lowered] = {}

    seen_in_batch: set[str] = set()
    records: list[dict[str, str]] = []
    eligible_records: list[dict[str, str]] = []
    new_records: list[dict[str, str]] = []
    previously_saved_records: list[dict[str, str]] = []
    missing_email_records: list[dict[str, str]] = []
    stats = ExtractionStats(processed_count=len(posts))

    total = len(posts)
    for idx, post in enumerate(posts, start=1):
        recruiter_name = _clean_recruiter_name(post.get("recruiter_name"))
        company = _clean_optional_text(post.get("company"))
        job_title = _clean_optional_text(post.get("job_title"))
        location = _clean_optional_text(post.get("location"))
        employment_type = _clean_optional_text(post.get("employment_type"))
        job_description = str(post.get("job_description") or "").strip()
        post_url = validate_post_url(str(post.get("post_url") or ""))
        posted_at = _clean_optional_text(post.get("posted_at"))

        emails = extract_valid_emails(
            str(post.get("email") or ""),
            job_description,
        )
        primary_email = emails[0] if emails else NOT_AVAILABLE
        skills = detect_technical_skills(job_description, job_title)
        skills_str = ", ".join(skills) if skills else NOT_AVAILABLE
        us_ok, _ = is_us_location(location, job_description)
        us_label = "Yes" if us_ok else "No"

        if primary_email == NOT_AVAILABLE:
            status = "missing_email"
            stats.missing_emails += 1
        elif primary_email in seen_in_batch:
            status = "duplicate_in_batch"
            stats.duplicate_emails_skipped += 1
        elif primary_email in existing_map:
            status = "previously_saved"
            seen_in_batch.add(primary_email)
            stats.emails_extracted += 1
            stats.unique_recruiters += 1
            stats.previously_saved_recruiters += 1
            stats.duplicate_emails_skipped += 1
        else:
            status = "pending"
            seen_in_batch.add(primary_email)
            stats.emails_extracted += 1
            stats.unique_recruiters += 1
            stats.newly_saved_recruiters += 1

        if console:
            console.print(f"[blue][Extractor][/blue] Processing Post {idx}/{total}")
            console.print(f"[blue][Extractor][/blue] Name: {recruiter_name}")
            console.print(f"[blue][Extractor][/blue] Company: {company}")
            console.print(f"[blue][Extractor][/blue] Job: {job_title}")
            console.print(f"[blue][Extractor][/blue] Email: {primary_email}")
            console.print(f"[blue][Extractor][/blue] Skills: {skills_str}")
            console.print(f"[blue][Extractor][/blue] US-Based: {us_label}")
            console.print(f"[blue][Extractor][/blue] Post URL: {post_url}")
            console.print(f"[blue][Extractor][/blue] Status: {status}\n")

        if status == "duplicate_in_batch":
            continue

        built_record = {
            "recruiter_name": recruiter_name,
            "email": primary_email,
            "company": company,
            "job_title": job_title,
            "location": location,
            "employment_type": employment_type,
            "post_url": post_url,
            "job_description": job_description,
            "posted_at": posted_at,
            "extracted_at": now_str,
            "status": "pending" if status == "previously_saved" else status,
            "required_skills": skills_str,
            "us_based": us_label,
            "data_source": data_source,
            "candidate_id": candidate.candidate_id,
            "is_demo": str(candidate.is_demo or data_source == "demo"),
        }

        if status == "previously_saved":
            saved_rec = dict(existing_map[primary_email]) if existing_map[primary_email] else built_record
            previously_saved_records.append(saved_rec)
            eligible_records.append(saved_rec)
        elif status == "pending":
            new_records.append(built_record)
            eligible_records.append(built_record)
            records.append(built_record)
        else:
            missing_email_records.append(built_record)
            records.append(built_record)

    return ExtractionResult(
        records=records,
        eligible_records=eligible_records,
        new_records=new_records,
        previously_saved_records=previously_saved_records,
        missing_email_records=missing_email_records,
        stats=stats,
    )


def load_recruiters(
    csv_path: Path | None = None,
    *,
    is_demo_filter: bool | None = None,
) -> list[dict[str, str]]:
    """Load recruiter records from CSV, optionally filtering demo vs live records."""
    target = csv_path or RECRUITERS_CSV
    ensure_csv_initialized(target, RECRUITERS_HEADERS)

    with target.open("r", newline="", encoding="utf-8") as handle:
        rows = list(csv.DictReader(handle))

    if is_demo_filter is None:
        return rows

    expected = "true" if is_demo_filter else "false"
    return [r for r in rows if str(r.get("is_demo", "")).strip().lower() == expected]


def save_recruiters_to_csv(
    records: list[dict[str, str]],
    csv_path: Path | None = None,
) -> int:
    """Append unique recruiter records to recruiters.csv without duplicating existing rows."""
    target = csv_path or RECRUITERS_CSV
    ensure_csv_initialized(target, RECRUITERS_HEADERS)

    existing = load_recruiters(target)
    existing_keys: set[tuple[str, str, str, str]] = set()
    for row in existing:
        existing_keys.add(
            (
                row.get("email", "").strip().lower(),
                row.get("post_url", "").strip().lower(),
                row.get("candidate_id", "").strip().lower(),
                row.get("data_source", "").strip().lower(),
            )
        )

    new_rows: list[dict[str, str]] = []
    for rec in records:
        key = (
            rec.get("email", "").strip().lower(),
            rec.get("post_url", "").strip().lower(),
            rec.get("candidate_id", "").strip().lower(),
            rec.get("data_source", "").strip().lower(),
        )
        if key in existing_keys:
            continue
        existing_keys.add(key)
        new_rows.append({col: str(rec.get(col, "")) for col in RECRUITERS_HEADERS})

    if new_rows:
        with target.open("a", newline="", encoding="utf-8") as handle:
            writer = csv.DictWriter(handle, fieldnames=RECRUITERS_HEADERS)
            writer.writerows(new_rows)

    logger.info("Saved %d new recruiter record(s) to %s", len(new_rows), target.name)
    return len(new_rows)


def filter_recruiters(
    records: list[dict[str, str]],
    *,
    query: str = "",
    role: str = "",
    location: str = "",
) -> list[dict[str, str]]:
    """Filter recruiter records by search text, job role, or location."""
    filtered = records
    if query.strip():
        q = query.strip().lower()
        filtered = [
            r for r in filtered
            if any(
                q in str(r.get(col, "")).lower()
                for col in ("recruiter_name", "email", "company", "job_title", "location", "required_skills")
            )
        ]
    if role.strip():
        r_q = role.strip().lower()
        filtered = [r for r in filtered if r_q in str(r.get("job_title", "")).lower()]
    if location.strip():
        l_q = location.strip().lower()
        filtered = [r for r in filtered if l_q in str(r.get("location", "")).lower()]
    return filtered


def export_recruiters_csv(
    records: list[dict[str, str]],
    output_path: Path | None = None,
) -> Path:
    """Export recruiter records to a timestamped CSV file in reports/."""
    ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    target = output_path or (REPORTS_DIR / f"recruiters_export_{ts}.csv")
    target.parent.mkdir(parents=True, exist_ok=True)

    with target.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=RECRUITERS_HEADERS)
        writer.writeheader()
        for rec in records:
            writer.writerow({col: str(rec.get(col, "")) for col in RECRUITERS_HEADERS})

    return target


def export_recruiters_excel(
    records: list[dict[str, str]],
    output_path: Path | None = None,
) -> Path:
    """Export recruiter records to a styled Excel (.xlsx) workbook."""
    ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    target = output_path or (REPORTS_DIR / f"recruiters_export_{ts}.xlsx")
    target.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Recruiters"

    header_fill = PatternFill(start_color="0F4C81", end_color="0F4C81", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    ws.append(RECRUITERS_HEADERS)
    for col_idx in range(1, len(RECRUITERS_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for rec in records:
        ws.append([str(rec.get(col, "")) for col in RECRUITERS_HEADERS])

    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
        col_letter = col_cells[0].column_letter
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 48)

    wb.save(str(target))
    return target
