"""Modular data provider interface for job-post sources (Demo, CSV, Authorized LinkedIn)."""

from __future__ import annotations

import csv
import json
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

from client_config import RECRUITERS_CSV, SAMPLE_POSTS_FILE
from linkedin_login import STATUS_CONNECTED, LinkedInAuthManager


@dataclass(frozen=True)
class ProviderResult:
    """Standardized response returned by all PostProvider implementations."""

    provider_name: str
    available: bool
    message: str
    posts: list[dict[str, Any]] = field(default_factory=list)


class PostProvider(ABC):
    """Abstract base class for recruitment post data providers."""

    name: str = "BaseProvider"

    @abstractmethod
    def check_availability(self) -> tuple[bool, str]:
        """Return (is_available, status_message) without performing live scraping."""

    @abstractmethod
    def fetch_posts(self, limit: int | None = None) -> ProviderResult:
        """Retrieve recruitment posts from this provider."""


class DemoPostProvider(PostProvider):
    """Loads fictional sample recruitment posts from data/sample_posts.json."""

    name = "DemoPostProvider"

    def __init__(self, sample_file: Path | None = None) -> None:
        self.sample_file = sample_file or SAMPLE_POSTS_FILE

    def check_availability(self) -> tuple[bool, str]:
        if not self.sample_file.exists():
            return False, f"Sample dataset not found: {self.sample_file.name}"
        try:
            data = json.loads(self.sample_file.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            return False, f"Unable to read sample dataset: {exc}"
        if not isinstance(data, list) or len(data) == 0:
            return False, "Sample dataset is empty or invalid."
        return True, f"Demo dataset ready ({len(data)} sample posts)."

    def fetch_posts(self, limit: int | None = None) -> ProviderResult:
        ok, msg = self.check_availability()
        if not ok:
            return ProviderResult(self.name, False, msg, [])

        raw_posts = json.loads(self.sample_file.read_text(encoding="utf-8"))
        now = datetime.now(timezone.utc)
        resolved_posts: list[dict[str, Any]] = []

        for item in raw_posts:
            if not isinstance(item, dict):
                continue
            post = dict(item)
            hours_ago = float(post.get("hours_ago", 1))
            posted_dt = now - timedelta(hours=hours_ago)
            post["posted_at"] = posted_dt.strftime("%Y-%m-%d %H:%M:%S UTC")
            resolved_posts.append(post)

        if limit is not None and limit >= 0:
            resolved_posts = resolved_posts[:limit]

        return ProviderResult(
            provider_name=self.name,
            available=True,
            message=f"Loaded {len(resolved_posts)} demo posts with relative timestamps.",
            posts=resolved_posts,
        )


class CSVPostProvider(PostProvider):
    """Loads recruitment posts from a local CSV file (e.g., data/recruiters.csv)."""

    name = "CSVPostProvider"

    def __init__(self, csv_path: Path | None = None) -> None:
        self.csv_path = csv_path or RECRUITERS_CSV

    def check_availability(self) -> tuple[bool, str]:
        if not self.csv_path.exists():
            return False, f"CSV file not found: {self.csv_path.name}"
        return True, f"CSV provider ready ({self.csv_path.name})."

    def fetch_posts(self, limit: int | None = None) -> ProviderResult:
        ok, msg = self.check_availability()
        if not ok:
            return ProviderResult(self.name, False, msg, [])

        with self.csv_path.open("r", newline="", encoding="utf-8") as handle:
            rows = list(csv.DictReader(handle))

        if limit is not None and limit >= 0:
            rows = rows[:limit]

        return ProviderResult(
            provider_name=self.name,
            available=True,
            message=f"Loaded {len(rows)} record(s) from {self.csv_path.name}.",
            posts=rows,
        )


class AuthorizedLinkedInProvider(PostProvider):
    """Provider gated by LinkedIn OAuth authentication AND explicit API permissions.

    Authentication alone (OpenID Connect 'openid profile email') does NOT grant
    permission to search all LinkedIn posts. This provider explicitly reports
    missing API permissions rather than fabricating access or scraping.
    """

    name = "AuthorizedLinkedInProvider"

    def __init__(
        self,
        auth_manager: LinkedInAuthManager | None = None,
        granted_scopes: list[str] | None = None,
    ) -> None:
        self.auth_manager = auth_manager or LinkedInAuthManager()
        self.granted_scopes = granted_scopes

    def _effective_scopes(self) -> set[str]:
        if self.granted_scopes is not None:
            return {s.strip() for s in self.granted_scopes if s.strip()}
        session = self.auth_manager.store.load()
        if not session:
            return set()
        raw_scope = str(session.get("scope", ""))
        return {s.strip() for s in raw_scope.replace(",", " ").split() if s.strip()}

    def check_availability(self) -> tuple[bool, str]:
        status = self.auth_manager.get_connection_status()
        if status != STATUS_CONNECTED:
            return (
                False,
                f"LinkedIn API unavailable (connection status: {status}).",
            )

        return False, "LinkedIn sign-in permissions do not provide keyword search. Use --feed with an authorized company JSON endpoint."

    def fetch_posts(self, limit: int | None = None) -> ProviderResult:
        return ProviderResult(self.name, False, self.check_availability()[1], [])


def get_post_provider(
    mode: str,
    *,
    auth_manager: LinkedInAuthManager | None = None,
    sample_file: Path | None = None,
    csv_path: Path | None = None,
) -> PostProvider:
    """Factory returning the requested PostProvider implementation."""
    normalized = (mode or "demo").strip().lower()
    if normalized == "demo":
        return DemoPostProvider(sample_file=sample_file)
    if normalized == "csv":
        return CSVPostProvider(csv_path=csv_path)
    if normalized == "linkedin":
        return AuthorizedLinkedInProvider(auth_manager=auth_manager)
    raise ValueError(f"Unsupported data provider mode: '{mode}'")
