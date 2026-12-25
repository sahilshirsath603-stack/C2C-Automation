"""Tests for configuration loading and safe defaults."""

from __future__ import annotations

from pathlib import Path

from client_config import AppConfig, ensure_required_directories, load_config


def test_load_config_defaults_without_env_file(tmp_path: Path, monkeypatch) -> None:
    """Missing .env should not crash and must keep safe test-mode defaults."""
    for key in (
        "GMAIL_ADDRESS",
        "GMAIL_EMAIL",
        "GMAIL_APP_PASSWORD",
        "GEMINI_API_KEY",
        "GROQ_API_KEY",
        "OPENROUTER_API_KEY",
        "TEST_MODE",
        "DAILY_EMAIL_LIMIT",
        "FOLLOWUP_DAYS",
        "LIVE_EMAIL_ENABLED",
    ):
        monkeypatch.delenv(key, raising=False)

    cfg = load_config(env_path=tmp_path / "nonexistent.env")
    assert isinstance(cfg, AppConfig)
    assert cfg.env_file_present is False
    assert cfg.test_mode is True
    assert cfg.live_email_enabled is False
    assert cfg.daily_email_limit == 10
    assert cfg.followup_days == 3
    assert len(cfg.missing_optional_credentials()) == 5


def test_load_config_from_env_file(tmp_path: Path, monkeypatch) -> None:
    """Values from .env should be parsed accurately."""
    for key in (
        "GMAIL_ADDRESS",
        "GMAIL_EMAIL",
        "GMAIL_APP_PASSWORD",
        "GEMINI_API_KEY",
        "GROQ_API_KEY",
        "OPENROUTER_API_KEY",
        "TEST_MODE",
        "DAILY_EMAIL_LIMIT",
        "FOLLOWUP_DAYS",
        "LIVE_EMAIL_ENABLED",
    ):
        monkeypatch.delenv(key, raising=False)

    env_file = tmp_path / ".env"
    env_file.write_text(
        "\n".join(
            [
                "GMAIL_ADDRESS=test@example.com",
                "GMAIL_APP_PASSWORD=abcd",
                "GEMINI_API_KEY=gem-key",
                "TEST_MODE=true",
                "DAILY_EMAIL_LIMIT=25",
                "FOLLOWUP_DAYS=5",
                "LIVE_EMAIL_ENABLED=false",
            ]
        ),
        encoding="utf-8",
    )

    cfg = load_config(env_path=env_file)
    assert cfg.env_file_present is True
    assert cfg.gmail_address == "test@example.com"
    assert cfg.gmail_app_password == "abcd"
    assert cfg.gemini_api_key == "gem-key"
    assert cfg.daily_email_limit == 25
    assert cfg.followup_days == 5
    assert cfg.test_mode is True
    assert cfg.live_email_enabled is False
    assert cfg.missing_optional_credentials() == ["GROQ_API_KEY", "OPENROUTER_API_KEY"]


def test_load_config_invalid_numeric_values_fallback(tmp_path: Path, monkeypatch) -> None:
    """Invalid integer values in environment should fall back to safe defaults."""
    monkeypatch.setenv("DAILY_EMAIL_LIMIT", "not-a-number")
    monkeypatch.setenv("FOLLOWUP_DAYS", "0")

    cfg = load_config(env_path=tmp_path / "missing.env")
    assert cfg.daily_email_limit == 10
    assert cfg.followup_days == 3


def test_required_directories_exist() -> None:
    """ensure_required_directories should verify all Stage 1 folders exist."""
    status = ensure_required_directories()
    assert all(status.values())
