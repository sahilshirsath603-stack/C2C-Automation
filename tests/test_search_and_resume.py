"""Tests for search configuration, query previews, C2C eligibility, and resume management."""

from __future__ import annotations

from pathlib import Path

from candidate_manager import DEMO_CANDIDATE_ID, CandidateManager
from resume_manager import (
    associate_resume_with_candidate,
    create_demo_resume_docx,
    get_resume_info,
    validate_resume_file,
)
from search_config import (
    DEFAULT_COUNTRY,
    DEFAULT_MAX_POSTS_PER_ROLE,
    DEFAULT_SORT_PREFERENCE,
    DEFAULT_TIME_RANGE,
    SearchConfig,
    build_search_query,
    is_c2c_post_eligible,
    preview_search_queries,
)


def test_search_config_defaults_and_query_generation() -> None:
    """Default SearchConfig builds expected boolean queries for roles."""
    cfg = SearchConfig()
    assert cfg.country == DEFAULT_COUNTRY
    assert cfg.time_range == DEFAULT_TIME_RANGE
    assert cfg.max_posts_per_role == DEFAULT_MAX_POSTS_PER_ROLE
    assert cfg.sort_preference == DEFAULT_SORT_PREFERENCE

    query = build_search_query("Java Developer", cfg)
    assert query.startswith('"Java Developer" C2C')
    assert "-hotlist" in query
    assert "-W2" in query
    assert "-fulltime" in query

    previews = preview_search_queries(["Java Developer", "Spring Boot Developer"], cfg)
    assert len(previews) == 2
    assert previews[1]["role"] == "Spring Boot Developer"


def test_custom_search_keywords_and_c2c_eligibility() -> None:
    """Custom keywords update queries and C2C filter distinguishes exclusive restrictions."""
    cfg = SearchConfig(
        positive_keywords=["Java", "C2C"],
        negative_keywords=["Hotlist", "W2 only"],
        max_posts_per_role=50,
    )
    query = build_search_query("Java Developer", cfg)
    assert query == '"Java Developer" C2C -hotlist -W2'

    # Multi-option post mentioning W2 or Full-time alongside C2C must NOT be rejected
    ok_multi, _ = is_c2c_post_eligible("Hiring Java Developer - C2C / W2 / Full-time in Dallas, TX")
    assert ok_multi is True

    # Exclusive restrictions must be rejected
    bad_w2, _ = is_c2c_post_eligible("Hiring Java Developer - W2 only, no vendors.")
    assert bad_w2 is False

    bad_ft, _ = is_c2c_post_eligible("Full-time only role for Java Developer, no C2C.")
    assert bad_ft is False


def test_resume_validation_demo_docx_and_missing_handling(tmp_path: Path) -> None:
    """Resume manager validates DOCX/PDF, creates demo DOCX, and handles missing files."""
    demo_docx = create_demo_resume_docx(output_path=tmp_path / "demo_java_developer.docx")
    assert demo_docx.exists()

    valid, _ = validate_resume_file(str(demo_docx), base_dir=tmp_path)
    assert valid is True

    info = get_resume_info(str(demo_docx), base_dir=tmp_path)
    assert info.exists is True
    assert info.is_supported is True
    assert info.filename == "demo_java_developer.docx"
    assert info.size_bytes > 0

    # Unsupported extension
    txt_file = tmp_path / "resume.txt"
    txt_file.write_text("plain text", encoding="utf-8")
    bad_ext_ok, bad_ext_msg = validate_resume_file(str(txt_file), base_dir=tmp_path)
    assert bad_ext_ok is False
    assert "Unsupported" in bad_ext_msg

    # Missing file handled gracefully
    missing_info = get_resume_info("resumes/does_not_exist.pdf", base_dir=tmp_path)
    assert missing_info.exists is False
    assert "Missing" in missing_info.status_message

    # Associate / replace resume on candidate
    pdf_file = tmp_path / "custom_resume.pdf"
    pdf_file.write_bytes(b"%PDF-1.4 sample")
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    ok, _, updated = associate_resume_with_candidate(
        mgr,
        DEMO_CANDIDATE_ID,
        str(pdf_file),
        base_dir=tmp_path,
    )
    assert ok is True
    assert updated is not None
    assert updated.resume_path.endswith("custom_resume.pdf")
