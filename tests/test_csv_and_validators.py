"""Tests for CSV initialization, header validation, and input validators."""

from __future__ import annotations

import csv
from pathlib import Path

from utils.validators import (
    EMAIL_HISTORY_HEADERS,
    RECRUITERS_HEADERS,
    ensure_csv_initialized,
    initialize_all_csvs,
    validate_csv_headers,
    validate_email_address,
    validate_menu_choice,
    validate_non_empty_text,
)


def test_initialize_all_csvs_creates_expected_headers(tmp_path: Path) -> None:
    """Both CSV files should be created with exact Stage 1 headers."""
    results = initialize_all_csvs(tmp_path)
    assert results["recruiters.csv"][0] is True
    assert results["email_sent_history.csv"][0] is True

    rec_ok, _ = validate_csv_headers(tmp_path / "recruiters.csv", RECRUITERS_HEADERS)
    hist_ok, _ = validate_csv_headers(tmp_path / "email_sent_history.csv", EMAIL_HISTORY_HEADERS)
    assert rec_ok is True
    assert hist_ok is True


def test_csv_header_migration_preserves_rows(tmp_path: Path) -> None:
    """If an older CSV is missing columns, ensure_csv_initialized migrates headers."""
    csv_path = tmp_path / "recruiters.csv"
    with csv_path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["recruiter_name", "email"])
        writer.writerow(["Alex Recruiter", "alex@staffing.com"])

    ok, msg = ensure_csv_initialized(csv_path, RECRUITERS_HEADERS)
    assert ok is True
    assert "Migrated" in msg

    with csv_path.open("r", newline="", encoding="utf-8") as handle:
        rows = list(csv.DictReader(handle))
    assert len(rows) == 1
    assert rows[0]["recruiter_name"] == "Alex Recruiter"
    assert rows[0]["email"] == "alex@staffing.com"
    assert "status" in rows[0]


def test_validate_menu_choice() -> None:
    """Valid choices should be normalized; invalid inputs return None."""
    valid = [str(i) for i in range(0, 11)]
    assert validate_menu_choice(" 10 ", valid) == "10"
    assert validate_menu_choice("0", valid) == "0"
    assert validate_menu_choice("11", valid) is None
    assert validate_menu_choice("abc", valid) is None
    assert validate_menu_choice("", valid) is None


def test_validate_non_empty_text() -> None:
    """Empty or whitespace-only strings return None."""
    assert validate_non_empty_text("  hello  ") == "hello"
    assert validate_non_empty_text("   ") is None
    assert validate_non_empty_text("") is None


def test_validate_email_address() -> None:
    """Email validator accepts valid addresses and rejects malformed ones."""
    ok, normalized = validate_email_address("Recruiter@Example.COM")
    assert ok is True
    assert normalized == "Recruiter@example.com"

    bad_ok, _ = validate_email_address("not-an-email")
    assert bad_ok is False

    empty_ok, _ = validate_email_address("")
    assert empty_ok is False
