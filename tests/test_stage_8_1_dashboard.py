"""Stage 8.1 integration tests for the SaaS Recruitment Analytics Dashboard."""

from __future__ import annotations

import json
from io import StringIO
from pathlib import Path

import pytest
from rich.console import Console

import main as app_main
from analytics import PipelineReportData, generate_html_report
from browser_posts import parse_cards
from candidate_manager import CandidateManager
from job_importer import ImportedPostProvider, parse_multiline_job_descriptions
from linkedin_scraper import search_and_filter_posts
from outreach_dashboard import refresh
from recruiter_extractor import extract_recruiter_records
from resume_manager import create_demo_resume_docx


def test_saas_dashboard_sections_charts_resumes_and_privacy(tmp_path: Path) -> None:
    """Verify all 10 sidebar tabs, 5 charts, resume scanning, EML previews, exports, and XSS escaping."""
    # Set up workspace folders in tmp_path
    resumes_dir = tmp_path / "resumes"
    cust_dir = tmp_path / "customized_resumes"
    verif_dir = cust_dir / "verification"
    reports_dir = tmp_path / "reports"
    previews_dir = reports_dir / "email_previews"
    for d in (resumes_dir, cust_dir, verif_dir, previews_dir):
        d.mkdir(parents=True, exist_ok=True)

    orig_docx = create_demo_resume_docx(output_path=resumes_dir / "demo_java_developer.docx")
    (cust_dir / "resume_abc123.pdf").write_bytes(b"%PDF-1.4 mock")
    (cust_dir / "resume_abc123.json").write_text(
        json.dumps({"job_title": "Java Developer", "ai_model": "gemini-2.0-flash", "matched_skills": ["Java", "Spring Boot"], "status": "Customized"}),
        encoding="utf-8",
    )
    (verif_dir / "sample_verif.pdf").write_bytes(b"%PDF-1.4 verif")

    (previews_dir / "preview_01.eml").write_text(
        "From: sender@example.com\nTo: recruiter@example.com\nSubject: Application for Java Developer\n\nHello!",
        encoding="utf-8",
    )

    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    mgr.edit_candidate("demo_java_developer", resume_path=str(orig_docx))
    cand = mgr.get_active_candidate()
    assert cand is not None

    history_csv = tmp_path / "email_sent_history.csv"
    history_csv.write_text(
        "candidate_name,recruiter_email,subject,sent_at,message_id,replied,followup_count,status\n"
        "Demo Java Developer,live@example.com,Java C2C,2026-12-20 10:00:00 UTC,<m1@local>,1,0,sent\n"
        "Demo Java Developer,tester@example.com,[TEST] Java C2C,2026-12-25 10:00:00 UTC,<m2@local>,0,0,test_sent\n",
        encoding="utf-8",
    )

    recruiters_csv = tmp_path / "recruiters.csv"
    recruiters_csv.write_text(
        "recruiter_name,email,company,job_title,location,employment_type,post_url,job_description,posted_at,extracted_at,status,required_skills,us_based,data_source,candidate_id,is_demo\n"
        "Alex<script>,alex@example.com,Acme,Java Developer,\"Dallas, TX\",C2C,https://www.linkedin.com/posts/1,\"5+ years Java, Spring Boot\",2026-12-25 08:00:00 UTC,2026-12-25 09:00:00 UTC,pending,\"Java, Spring Boot\",Yes,demo,demo_java_developer,True\n",
        encoding="utf-8",
    )

    report = PipelineReportData(
        candidate_name=cand.full_name,
        candidate_id=cand.candidate_id,
        data_source="demo",
        is_demo_mode=True,
        executed_at="2026-12-25 12:00:00 UTC",
        execution_seconds=0.42,
        total_posts_loaded=2,
        posts_within_24h=2,
        relevant_job_posts=2,
        us_based_jobs=1,
        c2c_eligible_jobs=1,
        rejected_posts=1,
        unique_recruiters=1,
        email_previews_generated=1,
        rejection_breakdown={"Non-US location": 1},
        recruiters=[{
            "recruiter_name": "Alex<script>",
            "email": "alex@example.com",
            "company": "Acme",
            "job_title": "Java Developer",
            "location": "Dallas, TX",
            "employment_type": "C2C",
            "post_url": "https://www.linkedin.com/posts/1",
            "job_description": "5+ years Java, Spring Boot",
            "posted_at": "2026-12-25 08:00:00 UTC",
            "status": "pending",
            "required_skills": "Java, Spring Boot",
        }],
        rejected_posts_detail=[{
            "post": {"job_title": "Java Dev", "location": "Pune, India", "job_description": "Java role"},
            "reason": "Non-US location",
        }],
        candidate_skills=cand.technical_skills,
        candidate_resume_path=cand.resume_path,
    )

    html_path = generate_html_report(
        report,
        reports_dir=reports_dir,
        candidate=cand,
        history_csv=history_csv,
        recruiters_csv=recruiters_csv,
        root_dir=tmp_path,
    )
    content = html_path.read_text(encoding="utf-8")

    # Verify all 10 sidebar tabs & 5 chart containers
    for tab_id in ("tab-overview", "tab-all-posts", "tab-eligible", "tab-rejected", "tab-contacts", "tab-resumes", "tab-outreach", "tab-followups", "tab-replies", "tab-reports"):
        assert tab_id in content
    for chart_id in ("chart-funnel", "chart-donut", "chart-outreach", "chart-rejections", "chart-skills"):
        assert chart_id in content

    # Verify privacy toggle, print PDF, exports, resume & EML links, and XSS safety
    assert "togglePrivacy()" in content
    assert "window.print()" in content
    assert "downloadRecruitersCSV()" in content
    assert "downloadEligibleCSV()" in content
    assert "downloadRejectedCSV()" in content
    assert (reports_dir / "latest_recruiters.xlsx").exists()
    assert "resume_abc123.pdf" in content
    assert "gemini-2.0-flash" in content
    assert "sample_verif.pdf" in content
    assert "preview_01.eml" in content
    assert "<script>alert" not in content
    assert "Alex<script>" not in content.split('<script id="dashboard-data"', 1)[0]

    # Verify outreach_dashboard.refresh() preserves SaaS dashboard
    cli = app_main.RecruitmentCLI(
        console=Console(file=StringIO(), force_terminal=False, width=100),
        input_fn=lambda _: "0",
        candidate_manager=mgr,
        recruiters_csv=recruiters_csv,
        history_csv=history_csv,
        reports_dir=reports_dir,
        email_previews_dir=previews_dir,
    )
    refresh(cli, cand)
    refreshed = (reports_dir / "latest_report.html").read_text(encoding="utf-8")
    assert "tab-overview" in refreshed
    assert "100.0%" in refreshed


def test_saved_linkedin_html_extraction_and_dashboard_if_available(tmp_path: Path) -> None:
    """Exercise saved search parsing with a fictional job card."""
    from tests.test_browser_posts import CARD
    markup = '<main>' + CARD + '</main>'
    cards = list(parse_cards(markup))
    assert len(cards) > 0

    raw_blocks = "\n---\n".join(text for _, text in cards)
    parsed_posts = parse_multiline_job_descriptions(raw_blocks)
    assert len(parsed_posts) == len(cards)

    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    cand = mgr.get_active_candidate()
    assert cand is not None

    provider = ImportedPostProvider(parsed_posts, source_mode="imported")
    search_res = search_and_filter_posts(cand, data_mode="imported", provider=provider)
    ext_res = extract_recruiter_records(search_res.accepted_posts, cand, data_source="imported")

    report = PipelineReportData(
        candidate_name=cand.full_name,
        candidate_id=cand.candidate_id,
        data_source="imported",
        is_demo_mode=False,
        executed_at="2026-12-25 12:00:00 UTC",
        execution_seconds=0.5,
        total_posts_loaded=search_res.stats.total_loaded,
        posts_within_24h=search_res.stats.within_time_range,
        relevant_job_posts=search_res.stats.relevant_roles,
        us_based_jobs=search_res.stats.us_based,
        c2c_eligible_jobs=search_res.stats.c2c_eligible,
        rejected_posts=search_res.stats.rejected_count,
        unique_recruiters=ext_res.stats.unique_recruiters,
        rejection_breakdown=search_res.stats.rejection_breakdown,
        recruiters=ext_res.eligible_records,
        rejected_posts_detail=[{"post": r.post, "reason": r.reason} for r in search_res.rejected_posts],
        candidate_skills=cand.technical_skills,
    )
    out_html = generate_html_report(report, reports_dir=tmp_path / "reports", candidate=cand, root_dir=tmp_path)
    assert out_html.exists()
    text = out_html.read_text(encoding="utf-8")
    assert "tab-overview" in text
    assert str(search_res.stats.total_loaded) in text
