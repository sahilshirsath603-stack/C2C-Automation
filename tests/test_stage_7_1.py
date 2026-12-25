"""Tests for Stage 7.1: LinkedIn Assisted Search, Authorized Import, Controlled Gmail Test, and Demo Mode."""

from __future__ import annotations

import json
import smtplib
from io import StringIO
from pathlib import Path
from unittest.mock import MagicMock

import pytest
from openpyxl import Workbook
from rich.console import Console

import main as app_main
from candidate_manager import CandidateManager
from client_config import AppConfig
from gmail_sender import (
    mask_email,
    prepare_controlled_test_email,
    send_controlled_test_email,
)
from job_importer import (
    ImportedPostProvider,
    create_manual_post_record,
    get_data_source_label,
    import_authorized_posts,
)
from linkedin_login import InMemoryCredentialStore, LinkedInAuthManager
from linkedin_scraper import search_and_filter_posts
from recruiter_extractor import extract_recruiter_records, load_recruiters, save_recruiters_to_csv
from resume_manager import create_demo_resume_docx


def _smtp_config(
    *,
    gmail_address: str = "sender@example.com",
    app_password: str = "secret-app-pw",
    test_recipient: str = "myinbox@example.com",
) -> AppConfig:
    return AppConfig(
        gmail_address=gmail_address,
        gmail_app_password=app_password,
        gemini_api_key="",
        groq_api_key="",
        openrouter_api_key="",
        test_mode=True,
        daily_email_limit=10,
        followup_days=3,
        live_email_enabled=False,
        env_file_present=True,
        linkedin_data_mode="demo",
        smtp_host="smtp.gmail.com",
        smtp_port=587,
        test_recipient_email=test_recipient,
    )


def test_csv_excel_and_json_import_and_isolation(tmp_path: Path) -> None:
    """Authorized CSV, Excel, and JSON imports normalize fields and stay isolated from demo data."""
    csv_file = tmp_path / "jobs.csv"
    csv_file.write_text(
        "job_title,company,location,employment_type,recruiter_name,recruiter_email,job_description\n"
        "Java Developer,Authorized Staffing,Dallas, TX,C2C,Taylor Reed,taylor@example.com,\"Java, Spring Boot C2C role\"\n",
        encoding="utf-8",
    )
    # Fix CSV quoting cleanly
    csv_file.write_text(
        'job_title,company,location,employment_type,recruiter_name,recruiter_email,job_description\n'
        'Java Developer,Authorized Staffing,"Dallas, TX",C2C,Taylor Reed,taylor@example.com,"Java, Spring Boot C2C role"\n',
        encoding="utf-8",
    )
    csv_posts = import_authorized_posts(csv_file)
    assert len(csv_posts) == 1
    assert csv_posts[0]["is_demo"] is False
    assert csv_posts[0]["data_source"] == "imported"

    json_file = tmp_path / "jobs.json"
    json_file.write_text(
        json.dumps(
            [
                {
                    "job_title": "Spring Boot Developer",
                    "company": "CloudPartners",
                    "location": "Austin, TX",
                    "employment_type": "C2C",
                    "job_description": "Reach out to hiring@example.com for C2C Java Spring Boot.",
                }
            ]
        ),
        encoding="utf-8",
    )
    json_posts = import_authorized_posts(json_file)
    assert len(json_posts) == 1
    assert json_posts[0]["email"] == "hiring@example.com"

    xlsx_file = tmp_path / "jobs.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["job_title", "company", "location", "employment_type", "recruiter_email", "job_description"])
    ws.append(["Java Backend Developer", "Apex Corp", "Remote, USA", "C2C", "apex@example.com", "Java Microservices C2C"])
    wb.save(xlsx_file)
    xlsx_posts = import_authorized_posts(xlsx_file)
    assert len(xlsx_posts) == 1
    assert xlsx_posts[0]["email"] == "apex@example.com"
    assert get_data_source_label("imported") == "IMPORTED DATA"
    assert get_data_source_label("manual") == "MANUAL INPUT"


def test_manual_input_validation_and_pipeline_isolation(tmp_path: Path) -> None:
    """Manual entry validates empty description, auto-extracts email, and isolates from demo."""
    with pytest.raises(ValueError):
        create_manual_post_record(job_description="   ")

    manual_rec = create_manual_post_record(
        job_description="Urgent C2C Java Developer in Chicago, IL. Email resumes to jd@example.com. Skills: Java, Spring Boot, AWS.",
        job_title="Java Developer",
        company="Manual Staffing",
        location="Chicago, IL",
    )
    assert manual_rec["email"] == "jd@example.com"
    assert manual_rec["is_demo"] is False
    assert manual_rec["data_source"] == "manual"

    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    cand = mgr.add_candidate(
        candidate_id="real_cand",
        full_name="Real Candidate",
        email="real@example.com",
        target_roles="Java Developer",
        years_of_experience=6,
        technical_skills="Java, Spring Boot, AWS",
        is_demo=False,
    )

    provider = ImportedPostProvider([manual_rec], source_mode="manual")
    search_res = search_and_filter_posts(cand, data_mode="manual", provider=provider)
    assert search_res.stats.accepted_count == 1

    ext_res = extract_recruiter_records(search_res.accepted_posts, cand, data_source="manual")
    csv_path = tmp_path / "recruiters.csv"
    save_recruiters_to_csv(ext_res.records, csv_path=csv_path)

    live_only = load_recruiters(csv_path, is_demo_filter=False)
    demo_only = load_recruiters(csv_path, is_demo_filter=True)
    assert len(live_only) == 1
    assert len(demo_only) == 0


def test_controlled_test_email_masking_confirmation_and_errors(tmp_path: Path) -> None:
    """Controlled SMTP test enforces TEST_RECIPIENT_EMAIL, SEND TEST confirmation, and handles errors."""
    assert mask_email("sahil.dev@example.com") == "sa***@example.com"

    resume_file = create_demo_resume_docx(output_path=tmp_path / "demo_java_developer.docx")
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    mgr.edit_candidate("demo_java_developer", resume_path=str(resume_file))
    demo = mgr.get_active_candidate()
    assert demo is not None

    recruiter_with_other_email = {
        "recruiter_name": "External Recruiter",
        "email": "external.recruiter@example.com",
        "job_title": "Java Developer",
        "location": "Dallas, TX",
    }
    cfg = _smtp_config(test_recipient="myinbox@example.com")

    prep_ok, _, rendered, masked = prepare_controlled_test_email(demo, recruiter_with_other_email, config=cfg)
    assert prep_ok is True
    assert rendered is not None
    assert rendered.recruiter_email == "myinbox@example.com"  # Never uses extracted recruiter email!
    assert rendered.subject.startswith("[TEST]")
    assert masked == "my***@example.com"

    # Cancellation when confirmation != SEND TEST
    cancel_ok, cancel_msg = send_controlled_test_email(
        demo,
        recruiter_with_other_email,
        config=cfg,
        confirmation_text="yes",
        history_csv=tmp_path / "history.csv",
    )
    assert cancel_ok is False
    assert "cancelled" in cancel_msg.lower()

    # Missing attachment error
    mgr.edit_candidate("demo_java_developer", resume_path="missing_resume.docx")
    demo_missing = mgr.get_active_candidate()
    miss_ok, miss_msg = send_controlled_test_email(
        demo_missing,
        recruiter_with_other_email,
        config=cfg,
        confirmation_text="SEND TEST",
        require_attachment=True,
        history_csv=tmp_path / "history.csv",
    )
    assert miss_ok is False
    assert "attachment" in miss_msg.lower()

    # Restore valid resume & test timeout + auth failure
    mgr.edit_candidate("demo_java_developer", resume_path=str(resume_file))
    demo_valid = mgr.get_active_candidate()

    timeout_smtp = MagicMock()
    timeout_smtp.return_value.__enter__.return_value.send_message.side_effect = TimeoutError("Timed out")
    to_ok, to_msg = send_controlled_test_email(
        demo_valid,
        recruiter_with_other_email,
        config=cfg,
        confirmation_text="SEND TEST",
        smtp_factory=timeout_smtp,
        history_csv=tmp_path / "history.csv",
    )
    assert to_ok is False
    assert "timed out" in to_msg.lower()

    auth_smtp = MagicMock()
    auth_smtp.return_value.__enter__.return_value.login.side_effect = smtplib.SMTPAuthenticationError(535, b"Bad creds")
    au_ok, au_msg = send_controlled_test_email(
        demo_valid,
        recruiter_with_other_email,
        config=cfg,
        confirmation_text="SEND TEST",
        smtp_factory=auth_smtp,
        history_csv=tmp_path / "history.csv",
    )
    assert au_ok is False
    assert "authentication failed" in au_msg.lower()


def test_assisted_search_and_internship_demo_mode_offline_rehearsal(tmp_path: Path, monkeypatch) -> None:
    """Option 12 Assisted Search and Option 13 Demonstration Mode run cleanly offline."""
    resume_file = create_demo_resume_docx(output_path=tmp_path / "demo_java_developer.docx")
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    mgr.edit_candidate("demo_java_developer", resume_path=str(resume_file))

    opened_urls: list[str] = []
    auth_mgr = LinkedInAuthManager(
        credential_store=InMemoryCredentialStore(),
        browser_opener=lambda u: opened_urls.append(u) or True,
    )

    monkeypatch.setattr(app_main.RecruitmentCLI, "_copy_to_clipboard", staticmethod(lambda text: (True, "Copied")))

    # Option 12: choose role 1, mode 2 (Recommended), keep query, no ref_url, open=y, retry_broader=n -> Option 0 exit
    buf12 = StringIO()
    inputs12 = iter(["2", "1", "2", "", "", "y", "n", "0"])
    cli12 = app_main.RecruitmentCLI(
        console=Console(file=buf12, force_terminal=False, width=100),
        input_fn=lambda _: next(inputs12),
        candidate_manager=mgr,
        auth_manager=auth_mgr,
        recruiters_csv=tmp_path / "recruiters.csv",
        history_csv=tmp_path / "history.csv",
        reports_dir=tmp_path / "reports",
        email_previews_dir=tmp_path / "reports" / "email_previews",
    )
    assert cli12.run() == 0
    assert len(opened_urls) == 1
    assert "linkedin.com/search/results/content/" in opened_urls[0]
    assert "LinkedIn Assisted Search" in buf12.getvalue()

    # Option 13: Rehearse streamlined 9-step demo mode offline (including 'b' Back on step 2 -> step 1 -> step 2..9 -> Exit)
    demo_inputs = iter([
        "3",
        "",     # Step 1 -> Next
        "2",    # Step 2: Recommended mode
        "",     # Step 2: no reference URL
        "b",    # Step 2 -> Back to Step 1
        "",     # Step 1 -> Next
        "2",    # Step 2: Recommended mode
        "",     # Step 2: no reference URL
        "",     # Step 2 -> Next
        "n",    # Step 3: skip browser open
        "",     # Step 3 -> Next
        "1",    # Step 4: choose DEMO DATA
        "",     # Step 4 -> Next
        "",     # Step 5 -> Next
        "",     # Step 6 -> Next
        "",     # Step 7 -> Next
        "",     # Step 8 -> Next
        "",     # Step 9 -> Next (finishes loop)
        "0",    # Exit main menu
    ])
    buf13 = StringIO()
    cli13 = app_main.RecruitmentCLI(
        console=Console(file=buf13, force_terminal=False, width=100),
        input_fn=lambda _: next(demo_inputs),
        candidate_manager=mgr,
        auth_manager=auth_mgr,
        recruiters_csv=tmp_path / "recruiters.csv",
        history_csv=tmp_path / "history.csv",
        reports_dir=tmp_path / "reports",
        email_previews_dir=tmp_path / "reports" / "email_previews",
    )
    assert cli13.run() == 0
    out13 = buf13.getvalue()
    assert "INTERNSHIP DEMONSTRATION MODE — STEP 1/9" in out13
    assert "INTERNSHIP DEMONSTRATION MODE — STEP 9/9" in out13
    assert (tmp_path / "reports" / "latest_report.html").exists()
