"""Configuration loader, directory definitions, and client candidate profiles."""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
RESUMES_DIR = BASE_DIR / "resumes"
CUSTOMIZED_RESUMES_DIR = BASE_DIR / "customized_resumes"
REPORTS_DIR = BASE_DIR / "reports"
EMAIL_PREVIEWS_DIR = REPORTS_DIR / "email_previews"
TEMPLATES_DIR = BASE_DIR / "templates"
LOGS_DIR = BASE_DIR / "logs"
TESTS_DIR = BASE_DIR / "tests"
UTILS_DIR = BASE_DIR / "utils"

REQUIRED_DIRECTORIES: list[Path] = [
    DATA_DIR,
    RESUMES_DIR,
    CUSTOMIZED_RESUMES_DIR,
    REPORTS_DIR,
    LOGS_DIR,
    TESTS_DIR,
    UTILS_DIR,
]

RECRUITERS_CSV = DATA_DIR / "recruiters.csv"
EMAIL_HISTORY_CSV = DATA_DIR / "email_sent_history.csv"
SAMPLE_POSTS_FILE = DATA_DIR / "sample_posts.json"
SESSION_FILE = BASE_DIR / "session.json"
ENV_FILE = BASE_DIR / ".env"
ENV_EXAMPLE_FILE = BASE_DIR / ".env.example"
DEFAULT_LINKEDIN_REDIRECT_URI = "http://localhost:8765/callback"
VALID_DATA_MODES: tuple[str, ...] = ("demo", "csv", "linkedin")


def _parse_bool(value: str | None, default: bool) -> bool:
    """Parse boolean environment strings safely."""
    if value is None or value.strip() == "":
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


def _parse_int(value: str | None, default: int, minimum: int = 1) -> int:
    """Parse integer environment strings safely with a lower bound."""
    if value is None or value.strip() == "":
        return default
    try:
        parsed = int(value.strip())
        return parsed if parsed >= minimum else default
    except ValueError:
        return default


@dataclass(frozen=True)
class AppConfig:
    """Runtime configuration loaded from environment variables."""

    gmail_address: str
    gmail_app_password: str
    gemini_api_key: str
    groq_api_key: str
    openrouter_api_key: str
    test_mode: bool
    daily_email_limit: int
    followup_days: int
    live_email_enabled: bool
    env_file_present: bool
    linkedin_client_id: str = ""
    linkedin_client_secret: str = ""
    linkedin_redirect_uri: str = DEFAULT_LINKEDIN_REDIRECT_URI
    linkedin_auth_enabled: bool = False
    linkedin_data_mode: str = "demo"
    smtp_host: str = "smtp.gmail.com"
    smtp_port: int = 587
    test_recipient_email: str = ""

    def missing_optional_credentials(self) -> list[str]:
        """Return names of optional credentials that are currently unset."""
        missing: list[str] = []
        if not self.gmail_address:
            missing.append("GMAIL_ADDRESS")
        if not self.gmail_app_password:
            missing.append("GMAIL_APP_PASSWORD")
        if not self.gemini_api_key:
            missing.append("GEMINI_API_KEY")
        if not self.groq_api_key:
            missing.append("GROQ_API_KEY")
        if not self.openrouter_api_key:
            missing.append("OPENROUTER_API_KEY")
        return missing

    def missing_linkedin_credentials(self) -> list[str]:
        """Return names of LinkedIn OAuth credentials that are currently unset."""
        missing: list[str] = []
        if not self.linkedin_client_id:
            missing.append("LINKEDIN_CLIENT_ID")
        if not self.linkedin_client_secret:
            missing.append("LINKEDIN_CLIENT_SECRET")
        return missing


def load_config(env_path: Path | None = None) -> AppConfig:
    """Load configuration from .env (if present) and process environment.

    Missing .env files or optional credentials never raise exceptions.
    Safe defaults keep TEST_MODE=True and LIVE_EMAIL_ENABLED=False.
    """
    target_env = env_path or ENV_FILE
    env_present = target_env.exists()
    if env_present:
        load_dotenv(dotenv_path=target_env, override=False)

    gmail_address = os.getenv("GMAIL_ADDRESS") or os.getenv("GMAIL_EMAIL") or ""
    raw_redirect = os.getenv("LINKEDIN_REDIRECT_URI", "").strip()
    raw_data_mode = os.getenv("LINKEDIN_DATA_MODE", "demo").strip().lower()
    data_mode = raw_data_mode if raw_data_mode in VALID_DATA_MODES else "demo"

    return AppConfig(
        gmail_address=gmail_address.strip(),
        gmail_app_password=os.getenv("GMAIL_APP_PASSWORD", "").strip(),
        gemini_api_key=os.getenv("GEMINI_API_KEY", "").strip(),
        groq_api_key=os.getenv("GROQ_API_KEY", "").strip(),
        openrouter_api_key=os.getenv("OPENROUTER_API_KEY", "").strip(),
        test_mode=_parse_bool(os.getenv("TEST_MODE"), default=True),
        daily_email_limit=_parse_int(os.getenv("DAILY_EMAIL_LIMIT"), default=10, minimum=1),
        followup_days=_parse_int(os.getenv("FOLLOWUP_DAYS"), default=3, minimum=1),
        live_email_enabled=_parse_bool(os.getenv("LIVE_EMAIL_ENABLED"), default=False),
        env_file_present=env_present,
        linkedin_client_id=os.getenv("LINKEDIN_CLIENT_ID", "").strip(),
        linkedin_client_secret=os.getenv("LINKEDIN_CLIENT_SECRET", "").strip(),
        linkedin_redirect_uri=raw_redirect or DEFAULT_LINKEDIN_REDIRECT_URI,
        linkedin_auth_enabled=_parse_bool(os.getenv("LINKEDIN_AUTH_ENABLED"), default=False),
        linkedin_data_mode=data_mode,
        smtp_host=os.getenv("SMTP_HOST", "smtp.gmail.com").strip() or "smtp.gmail.com",
        smtp_port=_parse_int(os.getenv("SMTP_PORT"), default=587, minimum=1),
        test_recipient_email=os.getenv("TEST_RECIPIENT_EMAIL", "").strip(),
    )


# Candidate role search mappings (populated per client in Stage 2+)
CANDIDATE_ROLES: dict[str, dict[str, Any]] = {
    "sample_java_dev": {
        "primary_role": "Java Developer",
        "search_roles": ["Java Developer", "Backend Java Engineer", "Spring Boot Developer"],
        "exclusion_keywords": ["hotlist", "fulltime", "available consultants", "Bench"],
    },
}

# Client candidate profiles (sample template for Stage 1 CLI selection)
CLIENTS: dict[str, dict[str, Any]] = {
    "sample_java_dev": {
        "name": "Sample Candidate (Template)",
        "email": "candidate@example.com",
        "phone": "000-000-0000",
        "linkedin": "https://www.linkedin.com/in/sample-candidate",
        "location": "Dallas, TX",
        "relocation": "Yes",
        "work_auth": "H1B",
        "availability": "Immediate",
        "experience": "6+ Years",
        "resume_candidates": ["resumes/sample_resume.docx"],
    },
}

# Filtering constants referenced by the architecture blueprint
NON_USA_INDICATORS: tuple[str, ...] = (
    "india",
    "pune",
    "noida",
    "hyderabad",
    "bangalore",
    "bengaluru",
    "chennai",
    "mumbai",
    "delhi",
    "gurgaon",
    "canada",
    "toronto",
    "uk",
    "london",
)

BENCH_EXCLUSION_PHRASES: tuple[str, ...] = (
    "on my bench",
    "candidate available",
    "available consultants",
    "marketing my consultant",
    "hotlist",
)


def get_clients() -> dict[str, dict[str, Any]]:
    """Return configured client profiles."""
    return CLIENTS


def ensure_required_directories() -> dict[str, bool]:
    """Ensure all required workspace directories exist and return status map."""
    status: dict[str, bool] = {}
    for directory in REQUIRED_DIRECTORIES:
        directory.mkdir(parents=True, exist_ok=True)
        status[directory.name] = directory.is_dir()
    return status
