"""Tests for Stage 7.3: Optimized queries, URL construction, multiline import, and streamlined demo."""

from __future__ import annotations

import urllib.parse
from io import StringIO
from pathlib import Path

from rich.console import Console

import pytest

import main as app_main
from candidate_manager import CandidateManager
from job_importer import extract_fields_from_description, parse_multiline_job_descriptions
from linkedin_login import (
    InMemoryCredentialStore,
    LinkedInAuthManager,
    launch_url_single_tab,
)
from resume_manager import create_demo_resume_docx
from search_config import (
    SearchConfig,
    build_linkedin_search_url,
    build_linkedin_search_url_from_reference,
    build_optimized_linkedin_query,
    build_search_query_by_mode,
)


def test_three_selectable_search_modes() -> None:
    """Broad, Recommended, and Strict search modes generate expected queries for candidate roles."""
    cfg = SearchConfig()
    assert build_search_query_by_mode("Java Developer", cfg, mode="broad") == "Java C2C"
    assert build_search_query_by_mode("Java Developer", cfg, mode="recommended") == '"Java Developer" AND "C2C"'
    strict_q = build_search_query_by_mode("Java Developer", cfg, mode="strict")
    assert strict_q.startswith('"Java Developer" AND "C2C" AND "Hiring" NOT "Hotlist" NOT "Bench Sales"')

    assert build_search_query_by_mode("Spring Boot Developer", cfg, mode="broad") == "Spring Boot C2C"
    assert build_search_query_by_mode("Senior Java Developer", cfg, mode="recommended") == '"Senior Java Developer" AND "C2C"'


def test_optimized_query_and_url_encoding() -> None:
    """Optimized boolean query and URL-encoded LinkedIn search URL are constructed accurately."""
    cfg = SearchConfig()
    query = build_optimized_linkedin_query("Java Developer", cfg)
    assert '"Java Developer"' in query
    assert '"C2C"' in query
    assert 'NOT "Hotlist"' in query
    assert 'NOT "Bench Sales"' in query

    url, checks = build_linkedin_search_url(query, time_range="Last 24 hours", sort_by="Latest")
    assert url.startswith("https://www.linkedin.com/search/results/content/?")
    assert " " not in url
    assert '"' not in url
    assert "%25" not in url  # No double URL encoding
    assert "origin=GLOBAL_SEARCH_HEADER" in url
    assert "sortBy=%5B%22date_posted%22%5D" in url
    assert "datePosted=%5B%22past-24h%22%5D" in url
    parsed = urllib.parse.urlparse(url)
    qs = urllib.parse.parse_qs(parsed.query)
    assert qs["keywords"][0] == query
    assert qs["origin"][0] == "GLOBAL_SEARCH_HEADER"
    assert qs["datePosted"][0] == '["past-24h"]'
    assert qs["sortBy"][0] == '["date_posted"]'
    assert len(checks) >= 3


def test_reference_url_template_and_no_double_encoding() -> None:
    """Reference URL replaces only keywords, validates domain/path, and avoids double encoding."""
    ref = (
        "https://www.linkedin.com/search/results/content/"
        "?datePosted=%5B%22past-24h%22%5D&keywords=old%20query"
        "&origin=GLOBAL_SEARCH_HEADER&sortBy=%5B%22date_posted%22%5D"
    )
    new_query = '"Java Developer" AND "C2C"'
    built = build_linkedin_search_url_from_reference(ref, new_query)
    assert "%25" not in built
    qs = urllib.parse.parse_qs(urllib.parse.urlparse(built).query)
    assert qs["keywords"][0] == new_query
    assert qs["origin"][0] == "GLOBAL_SEARCH_HEADER"
    assert qs["datePosted"][0] == '["past-24h"]'
    assert qs["sortBy"][0] == '["date_posted"]'

    with pytest.raises(ValueError):
        build_linkedin_search_url_from_reference("https://www.google.com/search?q=java", new_query)

    with pytest.raises(ValueError):
        build_linkedin_search_url_from_reference("https://www.linkedin.com/jobs/search/?keywords=java", new_query)


def test_single_tab_browser_launch_passes_one_argument(monkeypatch) -> None:
    """Browser launch must pass the complete URL as a single argv element with shell=False."""
    query = build_optimized_linkedin_query("Java Developer", SearchConfig())
    url, _ = build_linkedin_search_url(query)

    recorded_calls: list[tuple[list[str], bool]] = []

    def fake_popen(args: list[str], *, shell: bool = True, **kwargs):
        recorded_calls.append((args, shell))
        return object()

    monkeypatch.setattr("linkedin_login.detect_default_browser_executable", lambda: Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"))
    ok, msg = launch_url_single_tab(url, popen_fn=fake_popen)
    assert ok is True
    assert "msedge.exe" in msg
    assert len(recorded_calls) == 1
    argv, used_shell = recorded_calls[0]
    assert used_shell is False
    assert len(argv) == 2
    assert argv[1] == url

    # Unencoded URL with raw spaces or quotes must be rejected
    bad_ok, _ = launch_url_single_tab('https://www.linkedin.com/search/?keywords="Java Developer"')
    assert bad_ok is False


def test_multiline_job_description_auto_extraction() -> None:
    """Multiline parser extracts multiple jobs, emails, skills, locations, and handles missing fields."""
    raw = (
        "Role: Senior Java Developer\n"
        "Company: CloudScale Staffing\n"
        "Recruiter: Morgan Lee\n"
        "Location: Austin, TX\n"
        "Hiring for C2C contract with Java, Spring Boot, Kubernetes, and AWS.\n"
        "Send resume to morgan.lee@example.com or visit https://www.linkedin.com/posts/abc123\n"
        "---\n"
        "Full Stack Java Developer needed in Remote, USA on C2C / W2.\n"
        "Must know Java, Spring Boot, React, SQL."
    )
    records = parse_multiline_job_descriptions(raw)
    assert len(records) == 2

    first = records[0]
    assert first["job_title"] == "Senior Java Developer"
    assert first["company"] == "CloudScale Staffing"
    assert first["recruiter_name"] == "Morgan Lee"
    assert first["location"] == "Austin, TX"
    assert first["email"] == "morgan.lee@example.com"
    assert first["employment_type"] == "C2C"
    assert first["post_url"] == "https://www.linkedin.com/posts/abc123"
    assert first["is_demo"] is False

    second = records[1]
    assert second["location"] == "Remote, USA"
    assert second["employment_type"] == "C2C / W2"
    assert second["email"] == ""  # Missing email handled gracefully

    single = extract_fields_from_description("Java Backend Developer in Dallas, TX for C2C. Email: dev@example.com")
    assert single["email"] == "dev@example.com"
    assert single["location"] == "Dallas, TX"


def test_streamlined_demo_with_manual_multiline_import_and_repeat(tmp_path: Path) -> None:
    """Option 13 processes multiline manual input automatically and supports repeated runs."""
    resume_file = create_demo_resume_docx(output_path=tmp_path / "demo_java_developer.docx")
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    mgr.edit_candidate("demo_java_developer", resume_path=str(resume_file))

    auth_mgr = LinkedInAuthManager(
        credential_store=InMemoryCredentialStore(),
        browser_opener=lambda _: True,
    )

    manual_payload = (
        "Posted: 2h\n"
        "Role: Java Developer\n"
        "Company: NorthBridge Tech\n"
        "Recruiter: Sam Carter\n"
        "Location: Dallas, TX\n"
        "Urgent C2C Java Developer with Spring Boot, Microservices, AWS. Email sam.carter@example.com"
    )

    demo_inputs = iter([
        "3",
        "",             # Step 1 -> Next
        "2",            # Step 2: Recommended mode
        "",             # Step 2: no reference URL
        "",             # Step 2 -> Next
        "n",            # Step 3: skip browser
        "",             # Step 3 -> Next
        "3",            # Step 4: Manual input
        manual_payload, # Paste multiline text
        "",             # Step 4 -> Next
        "",             # Step 5 -> Next
        "",             # Step 6 -> Next
        "",             # Step 7 -> Next
        "",             # Step 8 -> Next
        "",             # Step 9 -> Next
        "0",            # Exit
    ])
    buf = StringIO()
    cli = app_main.RecruitmentCLI(
        console=Console(file=buf, force_terminal=False, width=100),
        input_fn=lambda _: next(demo_inputs),
        candidate_manager=mgr,
        auth_manager=auth_mgr,
        recruiters_csv=tmp_path / "recruiters.csv",
        history_csv=tmp_path / "history.csv",
        reports_dir=tmp_path / "reports",
        email_previews_dir=tmp_path / "reports" / "email_previews",
    )
    assert cli.run() == 0
    output = buf.getvalue()
    assert "MANUAL INPUT" in output
    assert "Sam Carter" in output
    assert (tmp_path / "reports" / "latest_report.html").exists()


def test_stage77_manual_import():
    from job_importer import review_manual_posts, ImportedPostProvider
    from candidate_manager import build_default_demo_candidate
    from linkedin_scraper import search_and_filter_posts
    from recruiter_extractor import extract_recruiter_records
    base="Title: Java Developer\nLocation: Dallas, TX\nPosted: 2h\nHiring C2C Java Developer jobs@example.com"
    rows,held=review_manual_posts("\n---\n".join([base,base.replace("Posted: 2h",""),base.replace("Location: Dallas, TX",""),base.replace("C2C",""),base+" hotlist",base.replace("2h","36h").replace("jobs@","old@")]))
    assert len(held)==4 and len(rows)==2
    c=build_default_demo_candidate()
    r=search_and_filter_posts(c,data_mode="manual",provider=ImportedPostProvider(rows,source_mode="manual"))
    assert len(r.accepted_posts)==1 and r.rejected_posts[0].category=="expired"
    out=extract_recruiter_records(r.accepted_posts,c,data_source="manual")
    assert [row["email"] for row in out.eligible_records]==["jobs@example.com"]
