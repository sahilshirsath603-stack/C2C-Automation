"""Candidate profile management and persistent JSON storage."""

from __future__ import annotations

import json
import os
import re
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from client_config import DATA_DIR
from search_config import SearchConfig
from utils.logger import get_logger
from utils.validators import validate_email_address

logger = get_logger("c2c_automation.candidate_manager")

CANDIDATES_FILE = DATA_DIR / "candidates.json"
DEMO_CANDIDATE_ID = "demo_java_developer"
DEMO_RESUME_REL_PATH = "resumes/demo_java_developer.docx"


class CandidateManagerError(Exception):
    """Base exception for candidate management operations."""


class CorruptedCandidateDataError(CandidateManagerError):
    """Raised when candidates.json contains invalid or unreadable JSON."""


class DuplicateCandidateError(CandidateManagerError):
    """Raised when attempting to create a candidate with an existing ID."""


class CandidateNotFoundError(CandidateManagerError):
    """Raised when a requested candidate ID does not exist."""


class ValidationError(CandidateManagerError):
    """Raised when candidate input fields fail validation."""


def _utc_now_iso() -> str:
    """Return current UTC timestamp in ISO-8601 format."""
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _slugify_id(raw_id: str) -> str:
    """Normalize a candidate ID to lowercase alphanumeric + underscores."""
    cleaned = re.sub(r"[^a-zA-Z0-9_-]+", "_", raw_id.strip().lower()).strip("_")
    return cleaned


def parse_experience_years(value: Any) -> float:
    """Validate and parse years of experience as a non-negative number."""
    if isinstance(value, bool):
        raise ValidationError("Years of experience must be a number.")
    try:
        years = float(str(value).strip())
    except (TypeError, ValueError) as exc:
        raise ValidationError("Years of experience must be a valid number.") from exc
    if years < 0 or years > 60:
        raise ValidationError("Years of experience must be between 0 and 60.")
    return int(years) if years.is_integer() else round(years, 1)


def _normalize_str_list(items: list[str] | str | None, field_name: str, required: bool = True) -> list[str]:
    """Normalize a list or comma-separated string into a deduplicated list."""
    if items is None:
        raw_list: list[str] = []
    elif isinstance(items, str):
        raw_list = [part.strip() for part in items.split(",")]
    elif isinstance(items, list):
        raw_list = [str(part).strip() for part in items]
    else:
        raise ValidationError(f"{field_name} must be a list or comma-separated string.")

    seen: set[str] = set()
    cleaned: list[str] = []
    for item in raw_list:
        if item and item.lower() not in seen:
            seen.add(item.lower())
            cleaned.append(item)

    if required and not cleaned:
        raise ValidationError(f"{field_name} cannot be empty.")
    return cleaned


@dataclass
class CandidateProfile:
    """Structured candidate profile stored in data/candidates.json."""

    candidate_id: str
    full_name: str
    email: str
    phone: str = ""
    target_roles: list[str] = field(default_factory=list)
    years_of_experience: float | int = 0
    technical_skills: list[str] = field(default_factory=list)
    preferred_locations: list[str] = field(default_factory=lambda: ["United States"])
    employment_type: str = "C2C"
    resume_path: str = ""
    is_active: bool = False
    created_at: str = field(default_factory=_utc_now_iso)
    updated_at: str = field(default_factory=_utc_now_iso)
    is_demo: bool = False
    search_config: dict[str, Any] = field(default_factory=lambda: SearchConfig().to_dict())

    def to_dict(self) -> dict[str, Any]:
        """Serialize candidate profile to dictionary."""
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "CandidateProfile":
        """Deserialize candidate profile from dictionary."""
        if not isinstance(data, dict):
            raise CorruptedCandidateDataError("Candidate entry must be a JSON object.")

        search_cfg = SearchConfig.from_dict(data.get("search_config")).to_dict()
        return cls(
            candidate_id=str(data.get("candidate_id", "")).strip(),
            full_name=str(data.get("full_name", "")).strip(),
            email=str(data.get("email", "")).strip(),
            phone=str(data.get("phone", "")).strip(),
            target_roles=list(data.get("target_roles", [])),
            years_of_experience=data.get("years_of_experience", 0),
            technical_skills=list(data.get("technical_skills", [])),
            preferred_locations=list(data.get("preferred_locations", ["United States"])),
            employment_type=str(data.get("employment_type", "C2C")).strip() or "C2C",
            resume_path=str(data.get("resume_path", "")).strip(),
            is_active=bool(data.get("is_active", False)),
            created_at=str(data.get("created_at") or _utc_now_iso()),
            updated_at=str(data.get("updated_at") or _utc_now_iso()),
            is_demo=bool(data.get("is_demo", False)),
            search_config=search_cfg,
        )

    def get_search_config(self) -> SearchConfig:
        """Return typed SearchConfig for this candidate."""
        return SearchConfig.from_dict(self.search_config)


def build_default_demo_candidate() -> CandidateProfile:
    """Create the fictional Stage 2 demo Java Developer candidate."""
    now = _utc_now_iso()
    return CandidateProfile(
        candidate_id=DEMO_CANDIDATE_ID,
        full_name="Demo Java Developer",
        email="java.candidate@example.com",
        phone="",
        target_roles=[
            "Java Developer",
            "Java Backend Developer",
            "Senior Java Developer",
            "Full Stack Java Developer",
            "Java Spring Boot Developer",
        ],
        years_of_experience=5,
        technical_skills=[
            "Java",
            "Spring Boot",
            "Microservices",
            "REST APIs",
            "Hibernate",
            "SQL",
            "AWS",
            "Docker",
            "Kubernetes",
            "Git",
        ],
        preferred_locations=["United States"],
        employment_type="C2C",
        resume_path=DEMO_RESUME_REL_PATH,
        is_active=True,
        created_at=now,
        updated_at=now,
        is_demo=True,
        search_config=SearchConfig().to_dict(),
    )


def can_send_live_email(candidate: CandidateProfile) -> tuple[bool, str]:
    """Check whether live email dispatch is permitted for a candidate."""
    if candidate.is_demo:
        return (
            False,
            "Live email dispatch is blocked for DEMO candidates.",
        )
    return True, "Candidate is eligible for outreach when live mode is enabled."


class CandidateManager:
    """Manages candidate CRUD, active selection, and atomic JSON persistence."""

    def __init__(self, storage_path: Path | None = None) -> None:
        self.storage_path = storage_path or CANDIDATES_FILE
        self._ensure_initialized()

    def _ensure_initialized(self) -> None:
        """Initialize candidates.json with the demo candidate ONLY if the file does not exist."""
        self.storage_path.parent.mkdir(parents=True, exist_ok=True)
        if not self.storage_path.exists():
            demo = build_default_demo_candidate()
            payload = {
                "active_candidate_id": demo.candidate_id,
                "candidates": [demo.to_dict()],
            }
            self._atomic_write(payload)
            logger.info("Initialized candidates store with default demo candidate.")

    def _load_raw(self) -> dict[str, Any]:
        """Read and validate JSON from storage_path without overwriting corrupted files."""
        if not self.storage_path.exists():
            self._ensure_initialized()

        try:
            raw_text = self.storage_path.read_text(encoding="utf-8")
            data = json.loads(raw_text)
        except json.JSONDecodeError as exc:
            logger.error("Corrupted candidate JSON detected at %s", self.storage_path.name)
            raise CorruptedCandidateDataError(
                f"Candidate data file '{self.storage_path.name}' contains corrupted JSON: {exc}. "
                "File was NOT overwritten to protect your data."
            ) from exc
        except OSError as exc:
            raise CorruptedCandidateDataError(
                f"Unable to read candidate data file '{self.storage_path.name}': {exc}"
            ) from exc

        if not isinstance(data, dict) or not isinstance(data.get("candidates"), list):
            raise CorruptedCandidateDataError(
                f"Candidate data file '{self.storage_path.name}' has an invalid structure. "
                "File was NOT overwritten."
            )
        return data

    def _atomic_write(self, payload: dict[str, Any]) -> None:
        """Write JSON atomically using a temporary file and os.replace."""
        self.storage_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_path = self.storage_path.with_suffix(".json.tmp")
        serialized = json.dumps(payload, indent=2, ensure_ascii=False)
        with tmp_path.open("w", encoding="utf-8") as handle:
            handle.write(serialized)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_path, self.storage_path)

    def _save_state(self, candidates: list[CandidateProfile], active_id: str | None) -> None:
        """Sync is_active flags and atomically persist candidates."""
        for cand in candidates:
            cand.is_active = bool(active_id and cand.candidate_id == active_id)
        payload = {
            "active_candidate_id": active_id,
            "candidates": [c.to_dict() for c in candidates],
        }
        self._atomic_write(payload)

    def list_candidates(self) -> list[CandidateProfile]:
        """Return all stored candidate profiles."""
        data = self._load_raw()
        active_id = data.get("active_candidate_id")
        profiles: list[CandidateProfile] = []
        for entry in data["candidates"]:
            profile = CandidateProfile.from_dict(entry)
            profile.is_active = bool(active_id and profile.candidate_id == active_id)
            profiles.append(profile)
        return profiles

    def get_candidate(self, candidate_id: str) -> CandidateProfile:
        """Return a single candidate by ID or raise CandidateNotFoundError."""
        target = candidate_id.strip()
        for profile in self.list_candidates():
            if profile.candidate_id == target:
                return profile
        raise CandidateNotFoundError(f"Candidate '{target}' not found.")

    def get_active_candidate(self) -> CandidateProfile | None:
        """Return the currently active candidate, or None if none is selected."""
        data = self._load_raw()
        active_id = data.get("active_candidate_id")
        if not active_id:
            return None
        for entry in data["candidates"]:
            if entry.get("candidate_id") == active_id:
                profile = CandidateProfile.from_dict(entry)
                profile.is_active = True
                return profile
        return None

    def select_active_candidate(self, candidate_id: str) -> CandidateProfile:
        """Set and persist the active candidate by ID."""
        data = self._load_raw()
        candidates = [CandidateProfile.from_dict(item) for item in data["candidates"]]
        target = candidate_id.strip()
        selected: CandidateProfile | None = None
        for cand in candidates:
            if cand.candidate_id == target:
                selected = cand
                break
        if selected is None:
            raise CandidateNotFoundError(f"Candidate '{target}' not found.")

        self._save_state(candidates, selected.candidate_id)
        selected.is_active = True
        logger.info("Selected active candidate ID: %s", selected.candidate_id)
        return selected

    def add_candidate(
        self,
        *,
        candidate_id: str,
        full_name: str,
        email: str,
        target_roles: list[str] | str,
        years_of_experience: float | int | str,
        technical_skills: list[str] | str,
        preferred_locations: list[str] | str = "United States",
        employment_type: str = "C2C",
        phone: str = "",
        resume_path: str = "",
        is_demo: bool = False,
        set_active: bool = False,
    ) -> CandidateProfile:
        """Validate and add a new candidate profile."""
        data = self._load_raw()
        candidates = [CandidateProfile.from_dict(item) for item in data["candidates"]]
        active_id = data.get("active_candidate_id")

        norm_id = _slugify_id(candidate_id)
        if not norm_id:
            raise ValidationError("Candidate ID cannot be empty.")
        if any(c.candidate_id == norm_id for c in candidates):
            raise DuplicateCandidateError(f"Candidate ID '{norm_id}' already exists.")

        clean_name = (full_name or "").strip()
        if not clean_name:
            raise ValidationError("Full name cannot be empty.")

        email_ok, email_result = validate_email_address(email)
        if not email_ok:
            raise ValidationError(f"Invalid email address: {email_result}")

        exp = parse_experience_years(years_of_experience)
        roles = _normalize_str_list(target_roles, "Target job roles", required=True)
        skills = _normalize_str_list(technical_skills, "Technical skills", required=True)
        locations = _normalize_str_list(preferred_locations, "Preferred locations", required=True)
        emp_type = (employment_type or "").strip() or "C2C"

        now = _utc_now_iso()
        search_cfg = SearchConfig(employment_type=emp_type).to_dict()
        new_profile = CandidateProfile(
            candidate_id=norm_id,
            full_name=clean_name,
            email=email_result,
            phone=(phone or "").strip(),
            target_roles=roles,
            years_of_experience=exp,
            technical_skills=skills,
            preferred_locations=locations,
            employment_type=emp_type,
            resume_path=(resume_path or "").strip(),
            is_active=set_active,
            created_at=now,
            updated_at=now,
            is_demo=bool(is_demo),
            search_config=search_cfg,
        )

        candidates.append(new_profile)
        next_active = norm_id if set_active else active_id
        self._save_state(candidates, next_active)
        logger.info("Added candidate ID: %s (demo=%s)", norm_id, new_profile.is_demo)
        return new_profile

    def edit_candidate(self, candidate_id: str, **updates: Any) -> CandidateProfile:
        """Update fields of an existing candidate profile."""
        data = self._load_raw()
        candidates = [CandidateProfile.from_dict(item) for item in data["candidates"]]
        active_id = data.get("active_candidate_id")

        target_id = candidate_id.strip()
        target: CandidateProfile | None = None
        for cand in candidates:
            if cand.candidate_id == target_id:
                target = cand
                break
        if target is None:
            raise CandidateNotFoundError(f"Candidate '{target_id}' not found.")

        if "full_name" in updates and updates["full_name"] is not None:
            clean_name = str(updates["full_name"]).strip()
            if not clean_name:
                raise ValidationError("Full name cannot be empty.")
            target.full_name = clean_name

        if "email" in updates and updates["email"] is not None:
            email_ok, email_result = validate_email_address(str(updates["email"]))
            if not email_ok:
                raise ValidationError(f"Invalid email address: {email_result}")
            target.email = email_result

        if "phone" in updates and updates["phone"] is not None:
            target.phone = str(updates["phone"]).strip()

        if "years_of_experience" in updates and updates["years_of_experience"] is not None:
            target.years_of_experience = parse_experience_years(updates["years_of_experience"])

        if "target_roles" in updates and updates["target_roles"] is not None:
            target.target_roles = _normalize_str_list(
                updates["target_roles"], "Target job roles", required=True
            )

        if "technical_skills" in updates and updates["technical_skills"] is not None:
            target.technical_skills = _normalize_str_list(
                updates["technical_skills"], "Technical skills", required=True
            )

        if "preferred_locations" in updates and updates["preferred_locations"] is not None:
            target.preferred_locations = _normalize_str_list(
                updates["preferred_locations"], "Preferred locations", required=True
            )

        if "employment_type" in updates and updates["employment_type"] is not None:
            emp_type = str(updates["employment_type"]).strip()
            if not emp_type:
                raise ValidationError("Employment type cannot be empty.")
            target.employment_type = emp_type

        if "resume_path" in updates and updates["resume_path"] is not None:
            target.resume_path = str(updates["resume_path"]).strip()

        if "search_config" in updates and updates["search_config"] is not None:
            cfg = updates["search_config"]
            if isinstance(cfg, SearchConfig):
                target.search_config = cfg.to_dict()
            elif isinstance(cfg, dict):
                target.search_config = SearchConfig.from_dict(cfg).to_dict()
            else:
                raise ValidationError("Invalid search_config format.")

        target.updated_at = _utc_now_iso()
        self._save_state(candidates, active_id)
        logger.info("Updated candidate ID: %s", target.candidate_id)
        return target

    def update_search_config(self, candidate_id: str, config: SearchConfig) -> CandidateProfile:
        """Persist updated SearchConfig for a candidate."""
        return self.edit_candidate(candidate_id, search_config=config)

    def delete_candidate(self, candidate_id: str) -> CandidateProfile:
        """Delete a candidate by ID and update active selection if needed."""
        data = self._load_raw()
        candidates = [CandidateProfile.from_dict(item) for item in data["candidates"]]
        active_id = data.get("active_candidate_id")

        target_id = candidate_id.strip()
        remaining: list[CandidateProfile] = []
        deleted: CandidateProfile | None = None
        for cand in candidates:
            if cand.candidate_id == target_id:
                deleted = cand
            else:
                remaining.append(cand)

        if deleted is None:
            raise CandidateNotFoundError(f"Candidate '{target_id}' not found.")

        if active_id == target_id:
            active_id = remaining[0].candidate_id if remaining else None

        self._save_state(remaining, active_id)
        logger.info("Deleted candidate ID: %s", target_id)
        return deleted
