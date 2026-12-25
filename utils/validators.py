"""Input, email, menu, and CSV schema validation helpers."""

from __future__ import annotations

import csv
from pathlib import Path
from typing import Iterable

from email_validator import EmailNotValidError, validate_email

RECRUITERS_HEADERS: list[str] = [
    "recruiter_name",
    "email",
    "company",
    "job_title",
    "location",
    "employment_type",
    "post_url",
    "job_description",
    "posted_at",
    "extracted_at",
    "status",
    "required_skills",
    "us_based",
    "data_source",
    "candidate_id",
    "is_demo",
]

EMAIL_HISTORY_HEADERS: list[str] = [
    "candidate_name",
    "recruiter_email",
    "subject",
    "sent_at",
    "message_id",
    "replied",
    "followup_count",
    "status",
]


def validate_menu_choice(raw_input: str, valid_choices: Iterable[str]) -> str | None:
    """Validate and normalize a CLI menu selection.

    Returns the normalized choice string if valid, otherwise None.
    """
    cleaned = raw_input.strip()
    valid_set = {str(choice).strip() for choice in valid_choices}
    return cleaned if cleaned in valid_set else None


def validate_non_empty_text(value: str) -> str | None:
    """Return stripped text if non-empty, otherwise None."""
    cleaned = value.strip()
    return cleaned if cleaned else None


def validate_email_address(email: str) -> tuple[bool, str]:
    """Validate email syntax using email-validator without DNS checks.

    Returns (is_valid, normalized_email_or_error_message).
    """
    cleaned = (email or "").strip()
    if not cleaned:
        return False, "Email address is empty."
    try:
        result = validate_email(cleaned, check_deliverability=False)
        return True, result.normalized
    except EmailNotValidError as exc:
        return False, str(exc)


def ensure_csv_initialized(csv_path: Path, expected_headers: list[str]) -> tuple[bool, str]:
    """Create a CSV file with expected_headers if missing or empty, or verify/migrate headers.

    Returns (is_healthy, status_message).
    """
    csv_path.parent.mkdir(parents=True, exist_ok=True)

    if not csv_path.exists() or csv_path.stat().st_size == 0:
        with csv_path.open("w", newline="", encoding="utf-8") as handle:
            writer = csv.writer(handle)
            writer.writerow(expected_headers)
        return True, f"Initialized {csv_path.name} with {len(expected_headers)} headers."

    with csv_path.open("r", newline="", encoding="utf-8") as handle:
        reader = csv.reader(handle)
        existing_headers = next(reader, [])

    if existing_headers == expected_headers:
        return True, f"{csv_path.name} headers verified."

    # Preserve existing rows and migrate missing columns if schema drifted.
    with csv_path.open("r", newline="", encoding="utf-8") as handle:
        dict_reader = csv.DictReader(handle)
        existing_rows = list(dict_reader)

    with csv_path.open("w", newline="", encoding="utf-8") as handle:
        dict_writer = csv.DictWriter(handle, fieldnames=expected_headers)
        dict_writer.writeheader()
        for row in existing_rows:
            migrated = {col: row.get(col, "") for col in expected_headers}
            dict_writer.writerow(migrated)

    return True, f"Migrated {csv_path.name} headers to match expected schema."


def validate_csv_headers(csv_path: Path, expected_headers: list[str]) -> tuple[bool, str]:
    """Check whether a CSV file exists and has the exact expected headers."""
    if not csv_path.exists():
        return False, f"Missing CSV file: {csv_path}"
    if csv_path.stat().st_size == 0:
        return False, f"CSV file is empty: {csv_path}"

    with csv_path.open("r", newline="", encoding="utf-8") as handle:
        reader = csv.reader(handle)
        headers = next(reader, [])

    if headers != expected_headers:
        return (
            False,
            f"Header mismatch in {csv_path.name}: expected {expected_headers}, found {headers}",
        )
    return True, f"{csv_path.name} schema valid ({len(expected_headers)} columns)."


def initialize_all_csvs(data_dir: Path) -> dict[str, tuple[bool, str]]:
    """Initialize and validate both Stage 1 CSV databases in data_dir."""
    recruiters_csv = data_dir / "recruiters.csv"
    history_csv = data_dir / "email_sent_history.csv"
    return {
        "recruiters.csv": ensure_csv_initialized(recruiters_csv, RECRUITERS_HEADERS),
        "email_sent_history.csv": ensure_csv_initialized(history_csv, EMAIL_HISTORY_HEADERS),
    }
