"""Tests for candidate CRUD, persistence, demo rules, and corrupted JSON handling."""

from __future__ import annotations

from pathlib import Path

import pytest

from candidate_manager import (
    DEMO_CANDIDATE_ID,
    CandidateManager,
    CandidateNotFoundError,
    CorruptedCandidateDataError,
    DuplicateCandidateError,
    ValidationError,
    can_send_live_email,
)


def test_initial_demo_candidate_seeded_and_not_recreated(tmp_path: Path) -> None:
    """Demo candidate is seeded on first init, and NOT recreated if deleted."""
    store = tmp_path / "candidates.json"
    mgr = CandidateManager(storage_path=store)

    candidates = mgr.list_candidates()
    assert len(candidates) == 1
    demo = candidates[0]
    assert demo.candidate_id == DEMO_CANDIDATE_ID
    assert demo.full_name == "Demo Java Developer"
    assert demo.email == "java.candidate@example.com"
    assert demo.years_of_experience == 5
    assert demo.employment_type == "C2C"
    assert demo.is_demo is True
    assert demo.is_active is True

    allowed, reason = can_send_live_email(demo)
    assert allowed is False
    assert "DEMO" in reason

    # Delete demo candidate and reload manager -> should NOT be recreated
    mgr.delete_candidate(DEMO_CANDIDATE_ID)
    mgr_reloaded = CandidateManager(storage_path=store)
    assert mgr_reloaded.list_candidates() == []
    assert mgr_reloaded.get_active_candidate() is None


def test_add_select_edit_delete_and_persistence(tmp_path: Path) -> None:
    """Full CRUD lifecycle persists across CandidateManager restarts."""
    store = tmp_path / "candidates.json"
    mgr = CandidateManager(storage_path=store)

    created = mgr.add_candidate(
        candidate_id="jane_doe",
        full_name="Jane Doe",
        email="Jane.Doe@example.com",
        phone="555-010-9999",
        target_roles="Python Developer, Data Engineer",
        years_of_experience="7",
        technical_skills="Python, FastAPI, AWS",
        preferred_locations="United States",
        employment_type="C2C",
        set_active=True,
    )
    assert created.candidate_id == "jane_doe"
    assert created.years_of_experience == 7
    assert created.is_demo is False
    assert can_send_live_email(created)[0] is True

    # Reload from disk to verify persistence
    mgr2 = CandidateManager(storage_path=store)
    active = mgr2.get_active_candidate()
    assert active is not None
    assert active.candidate_id == "jane_doe"

    # Edit candidate
    edited = mgr2.edit_candidate("jane_doe", years_of_experience=8, full_name="Jane M. Doe")
    assert edited.years_of_experience == 8
    assert edited.full_name == "Jane M. Doe"

    # Switch active back to demo
    mgr2.select_active_candidate(DEMO_CANDIDATE_ID)
    assert mgr2.get_active_candidate().candidate_id == DEMO_CANDIDATE_ID

    # Delete jane_doe
    deleted = mgr2.delete_candidate("jane_doe")
    assert deleted.candidate_id == "jane_doe"
    with pytest.raises(CandidateNotFoundError):
        mgr2.get_candidate("jane_doe")


def test_duplicate_id_and_invalid_inputs_rejected(tmp_path: Path) -> None:
    """Duplicate IDs, bad emails, invalid experience, and empty fields raise errors."""
    store = tmp_path / "candidates.json"
    mgr = CandidateManager(storage_path=store)

    with pytest.raises(DuplicateCandidateError):
        mgr.add_candidate(
            candidate_id=DEMO_CANDIDATE_ID,
            full_name="Duplicate",
            email="dup@example.com",
            target_roles="Java",
            years_of_experience=3,
            technical_skills="Java",
        )

    with pytest.raises(ValidationError):
        mgr.add_candidate(
            candidate_id="bad_email",
            full_name="Bad Email",
            email="not-an-email",
            target_roles="Java",
            years_of_experience=3,
            technical_skills="Java",
        )

    with pytest.raises(ValidationError):
        mgr.add_candidate(
            candidate_id="bad_exp",
            full_name="Bad Exp",
            email="ok@example.com",
            target_roles="Java",
            years_of_experience="-2",
            technical_skills="Java",
        )

    with pytest.raises(ValidationError):
        mgr.add_candidate(
            candidate_id="empty_name",
            full_name="   ",
            email="ok@example.com",
            target_roles="Java",
            years_of_experience=2,
            technical_skills="Java",
        )


def test_corrupted_json_raises_without_overwriting(tmp_path: Path) -> None:
    """Corrupted candidates.json must raise CorruptedCandidateDataError and stay intact."""
    store = tmp_path / "candidates.json"
    corrupted_content = "{ invalid json !!"
    store.write_text(corrupted_content, encoding="utf-8")

    mgr = CandidateManager(storage_path=store)
    with pytest.raises(CorruptedCandidateDataError):
        mgr.list_candidates()

    assert store.read_text(encoding="utf-8") == corrupted_content
