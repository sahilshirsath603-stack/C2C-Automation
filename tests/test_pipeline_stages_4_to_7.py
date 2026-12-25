"""Comprehensive tests for Stage 4 (filtering), Stage 5 (extraction/export), Stage 6 (email), and Stage 7 (pipeline/report)."""

from __future__ import annotations

import smtplib
from io import StringIO
from pathlib import Path
from unittest.mock import MagicMock

from openpyxl import load_workbook
from rich.console import Console

import main as app_main
from analytics import PipelineReportData, generate_html_report
from candidate_manager import CandidateManager
from client_config import AppConfig
from data_providers import DemoPostProvider
from gmail_sender import (
    build_email_message,
    generate_eml_previews,
    load_email_history,
    render_personalized_email,
    send_controlled_test_email,
    send_outreach_emails,
)
from linkedin_scraper import (
    is_us_location,
    search_and_filter_posts,
)
from recruiter_extractor import (
    NOT_AVAILABLE,
    export_recruiters_csv,
    export_recruiters_excel,
    extract_recruiter_records,
    extract_valid_emails,
    load_recruiters,
    save_recruiters_to_csv,
)
from resume_manager import create_demo_resume_docx


def _test_config(*, daily_limit: int = 10, test_mode: bool = True, live_email: bool = False) -> AppConfig:
    return AppConfig(
        gmail_address="sender@example.com",
        gmail_app_password="app-password",
        gemini_api_key="",
        groq_api_key="",
        openrouter_api_key="",
        test_mode=test_mode,
        daily_email_limit=daily_limit,
        followup_days=3,
        live_email_enabled=live_email,
        env_file_present=True,
        linkedin_data_mode="demo",
        smtp_host="smtp.gmail.com",
        smtp_port=587,
        test_recipient_email="tester@example.com",
    )


def test_stage4_filtering_on_32_sample_posts(tmp_path: Path) -> None:
    """Stage 4 filters out W2-only, full-time-only, bench, hotlist, non-US, expired, and duplicates."""
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    demo = mgr.get_active_candidate()
    assert demo is not None

    res = search_and_filter_posts(demo, data_mode="demo", provider=DemoPostProvider())
    assert res.available is True
    assert res.stats.total_loaded >= 30
    assert res.stats.duplicate_count >= 2
    assert res.stats.rejected_count >= 10
    assert res.stats.accepted_count >= 10

    # Ensure multi-option C2C/W2 and C2C/Full-time posts were accepted, while W2-only was rejected
    accepted_ids = {p.get("post_id") for p in res.accepted_posts}
    assert "demo_005" in accepted_ids  # C2C / W2
    assert "demo_027" in accepted_ids  # C2C or Full-time
    assert "demo_006" not in accepted_ids  # W2 only
    assert "demo_008" not in accepted_ids  # Full-time only
    assert "demo_010" not in accepted_ids  # Bench sales
    assert "demo_012" not in accepted_ids  # Hotlist
    assert "demo_014" not in accepted_ids  # India
    assert "demo_017" not in accepted_ids  # Older than 24h


def test_us_location_detection() -> None:
    assert is_us_location("Dallas, TX")[0] is True
    assert is_us_location("Remote, USA")[0] is True
    assert is_us_location("Pune, India")[0] is False
    assert is_us_location("Toronto, Canada")[0] is False


def test_stage5_multiple_emails_missing_emails_csv_and_excel_export(tmp_path: Path) -> None:
    """Extractor handles multiple emails, missing emails, CSV dedup, and Excel export."""
    emails = extract_valid_emails(
        "first@example.com",
        "Contact SECOND@example.com or first@example.com or invalid@",
    )
    assert emails == ["first@example.com", "second@example.com"]

    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    demo = mgr.get_active_candidate()
    assert demo is not None

    sample_posts = [
        {
            "recruiter_name": "Alex Rivera",
            "email": "alex@example.com",
            "company": "Test Staffing",
            "job_title": "Java Developer",
            "location": "Dallas, TX",
            "employment_type": "C2C",
            "post_url": "https://www.linkedin.com/posts/1",
            "job_description": "Java, Spring Boot, AWS role.",
            "posted_at": "2026-12-25 06:00:00 UTC",
        },
        {
            "recruiter_name": "",
            "email": "",
            "company": "",
            "job_title": "Java Backend Developer",
            "location": "Austin, TX",
            "employment_type": "C2C",
            "post_url": "",
            "job_description": "No email here.",
            "posted_at": "2026-12-25 06:00:00 UTC",
        },
    ]

    ext = extract_recruiter_records(sample_posts, demo, data_source="demo")
    assert len(ext.records) == 2
    assert ext.records[0]["status"] == "pending"
    assert ext.records[1]["email"] == NOT_AVAILABLE
    assert ext.records[1]["recruiter_name"] == NOT_AVAILABLE
    assert ext.records[1]["status"] == "missing_email"

    csv_path = tmp_path / "recruiters.csv"
    saved1 = save_recruiters_to_csv(ext.records, csv_path=csv_path)
    saved2 = save_recruiters_to_csv(ext.records, csv_path=csv_path)
    assert saved1 == 2
    assert saved2 == 0  # Deduplicated on repeat save
    assert len(load_recruiters(csv_path=csv_path)) == 2

    exp_csv = export_recruiters_csv(ext.records, tmp_path / "export.csv")
    assert exp_csv.exists()

    exp_xlsx = export_recruiters_excel(ext.records, tmp_path / "export.xlsx")
    assert exp_xlsx.exists()
    wb = load_workbook(exp_xlsx)
    ws = wb.active
    assert ws.max_row == 3  # 1 header + 2 rows


def test_stage6_email_personalization_eml_smtp_limits_and_demo_block(tmp_path: Path) -> None:
    """Email generator personalizes with genuine skills, creates .eml with attachment, and blocks demo live sends."""
    resume_file = create_demo_resume_docx(output_path=tmp_path / "demo_java_developer.docx")
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    mgr.edit_candidate("demo_java_developer", resume_path=str(resume_file))
    demo = mgr.get_active_candidate()
    assert demo is not None

    rec = {
        "recruiter_name": "Not Available",
        "email": "recruiter@example.com",
        "job_title": "Java Backend Developer",
        "location": "Dallas, TX",
        "job_description": "Looking for Java, Spring Boot, and Kubernetes skills.",
        "required_skills": "Java, Spring Boot, Kubernetes",
        "is_demo": "True",
        "data_source": "demo",
    }

    rendered = render_personalized_email(demo, rec)
    assert rendered.recruiter_name == "Hiring Team"
    assert "Java Backend Developer" in rendered.subject
    assert "Java" in rendered.body_text
    assert rendered.attachment_path == resume_file.resolve()

    msg = build_email_message(rendered, sender_address="sender@example.com")
    assert len(list(msg.iter_attachments())) == 1

    # Offline EML generation with daily limit = 1
    rec2 = dict(rec, email="recruiter2@example.com")
    cfg = _test_config(daily_limit=1)
    eml_res = generate_eml_previews(
        demo,
        [rec, rec2],
        config=cfg,
        output_dir=tmp_path / "previews",
        history_csv=tmp_path / "history.csv",
    )
    assert eml_res.previews_generated == 1
    assert eml_res.skipped_limit == 1
    assert eml_res.eml_paths[0].exists()
    # Previews must NOT be recorded as sent emails
    assert load_email_history(tmp_path / "history.csv") == []

    # Live send blocked for demo candidate
    live_res = send_outreach_emails(
        demo,
        [rec],
        config=_test_config(test_mode=False, live_email=True),
        history_csv=tmp_path / "history.csv",
    )
    assert live_res.emails_sent == 0
    assert len(live_res.errors) >= 1

    # Controlled SMTP failure handling
    failing_smtp = MagicMock()
    failing_smtp.return_value.__enter__.return_value.login.side_effect = smtplib.SMTPAuthenticationError(535, b"Auth failed")
    ok, err_msg = send_controlled_test_email(
        demo,
        rec,
        config=cfg,
        confirmed=True,
        smtp_factory=failing_smtp,
        history_csv=tmp_path / "history.csv",
    )
    assert ok is False
    assert "SMTP" in err_msg


def test_stage7_html_report_and_repeated_end_to_end_pipeline(tmp_path: Path) -> None:
    """Option 11 pipeline runs end-to-end and repeated runs do not duplicate CSV records."""
    resume_file = create_demo_resume_docx(output_path=tmp_path / "demo_java_developer.docx")
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    mgr.edit_candidate("demo_java_developer", resume_path=str(resume_file))

    cli = app_main.RecruitmentCLI(
        console=Console(file=StringIO(), force_terminal=False, width=100),
        input_fn=lambda _: "n",
        candidate_manager=mgr,
        recruiters_csv=tmp_path / "recruiters.csv",
        history_csv=tmp_path / "history.csv",
        reports_dir=tmp_path / "reports",
        email_previews_dir=tmp_path / "reports" / "email_previews",
    )

    report1 = cli.run_complete_pipeline(auto_generate_previews=True, presentation_mode=False)
    assert isinstance(report1, PipelineReportData)
    assert report1.total_posts_loaded >= 30
    assert report1.c2c_eligible_jobs >= 10
    assert report1.email_previews_generated > 0
    assert report1.actual_emails_sent == 0
    assert (tmp_path / "reports" / "latest_report.html").exists()

    first_csv_count = len(load_recruiters(tmp_path / "recruiters.csv"))
    assert first_csv_count > 0

    # Repeat run 2 and run 3 should retrieve previously saved unique recruiters and regenerate .eml previews
    report2 = cli.run_complete_pipeline(auto_generate_previews=True, presentation_mode=False)
    assert report2 is not None
    assert report2.newly_saved_recruiters == 0
    assert report2.previously_saved_recruiters == report1.unique_recruiters
    assert report2.unique_recruiters == report1.unique_recruiters
    assert report2.email_previews_generated == report1.email_previews_generated
    assert len(report2.recruiters) == report1.unique_recruiters

    report3 = cli.run_complete_pipeline(auto_generate_previews=True, presentation_mode=False)
    assert report3 is not None
    assert report3.newly_saved_recruiters == 0
    assert report3.previously_saved_recruiters == report1.unique_recruiters
    assert report3.email_previews_generated == report1.email_previews_generated

    second_csv_count = len(load_recruiters(tmp_path / "recruiters.csv"))
    assert second_csv_count == first_csv_count

    # Direct HTML report generation check
    html_file = generate_html_report(report1, reports_dir=tmp_path / "reports2")
    assert html_file.exists()
    content = html_file.read_text(encoding="utf-8")
    assert "DEMO MODE" in content
    assert "C2C Recruitment Automation" in content
