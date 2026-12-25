"""Tests for LinkedIn OAuth 2.0 / OpenID Connect, keyring storage, and data providers."""

from __future__ import annotations

import time
from pathlib import Path
from unittest.mock import MagicMock

import requests

from client_config import AppConfig
from data_providers import (
    AuthorizedLinkedInProvider,
    CSVPostProvider,
    DemoPostProvider,
    get_post_provider,
)
from linkedin_login import (
    STATUS_CONNECTED,
    STATUS_DEMO_MODE,
    STATUS_DISCONNECTED,
    STATUS_EXPIRED,
    STATUS_NOT_CONFIGURED,
    InMemoryCredentialStore,
    LinkedInAuthManager,
    open_linkedin_manually,
)


def _make_config(
    *,
    client_id: str = "test_client_id",
    client_secret: str = "test_client_secret",
    redirect_uri: str = "http://localhost:8765/callback",
    auth_enabled: bool = True,
    data_mode: str = "linkedin",
) -> AppConfig:
    return AppConfig(
        gmail_address="",
        gmail_app_password="",
        gemini_api_key="",
        groq_api_key="",
        openrouter_api_key="",
        test_mode=True,
        daily_email_limit=10,
        followup_days=3,
        live_email_enabled=False,
        env_file_present=True,
        linkedin_client_id=client_id,
        linkedin_client_secret=client_secret,
        linkedin_redirect_uri=redirect_uri,
        linkedin_auth_enabled=auth_enabled,
        linkedin_data_mode=data_mode,
    )


def test_missing_oauth_credentials_and_demo_mode() -> None:
    """Missing credentials report Not Configured; demo mode reports Demo Mode."""
    demo_mgr = LinkedInAuthManager(
        config=_make_config(client_id="", client_secret="", auth_enabled=False, data_mode="demo"),
        credential_store=InMemoryCredentialStore(),
    )
    assert demo_mgr.get_connection_status() == STATUS_DEMO_MODE

    unconfigured_mgr = LinkedInAuthManager(
        config=_make_config(client_id="", client_secret="", auth_enabled=True, data_mode="linkedin"),
        credential_store=InMemoryCredentialStore(),
    )
    assert unconfigured_mgr.get_connection_status() == STATUS_NOT_CONFIGURED
    check = unconfigured_mgr.check_connection()
    assert check.success is False
    assert "LINKEDIN_CLIENT_ID" in check.message


def test_initiate_login_when_disabled_or_unconfigured() -> None:
    """initiate_login refuses cleanly when disabled or missing credentials."""
    disabled_mgr = LinkedInAuthManager(
        config=_make_config(auth_enabled=False, data_mode="demo"),
        credential_store=InMemoryCredentialStore(),
    )
    res = disabled_mgr.initiate_login()
    assert res.success is False
    assert "disabled" in res.message.lower()

    missing_mgr = LinkedInAuthManager(
        config=_make_config(client_id="", client_secret="", auth_enabled=True, data_mode="linkedin"),
        credential_store=InMemoryCredentialStore(),
    )
    res2 = missing_mgr.initiate_login()
    assert res2.success is False
    assert res2.status == STATUS_NOT_CONFIGURED


def test_invalid_oauth_state_and_cancelled_authorization() -> None:
    """Mismatched OAuth state and access_denied errors must be rejected."""
    mgr = LinkedInAuthManager(
        config=_make_config(),
        credential_store=InMemoryCredentialStore(),
    )

    bad_state = mgr.handle_callback(
        code="auth-code",
        state="wrong-state",
        expected_state="expected-state",
    )
    assert bad_state.success is False
    assert "state" in bad_state.message.lower()

    cancelled = mgr.handle_callback(
        code=None,
        state="expected-state",
        expected_state="expected-state",
        error="access_denied",
        error_description="User cancelled login",
    )
    assert cancelled.success is False
    assert "cancelled" in cancelled.message.lower()


def test_successful_callback_token_storage_expiry_and_disconnect() -> None:
    """Valid OAuth callback stores token securely, detects expiry, and disconnects cleanly."""
    mock_http = MagicMock()
    token_resp = MagicMock(status_code=200)
    token_resp.json.return_value = {
        "access_token": "secret-token-value",
        "expires_in": 3600,
        "scope": "openid profile email",
    }
    userinfo_resp = MagicMock(status_code=200)
    userinfo_resp.json.return_value = {
        "sub": "sub_12345",
        "name": "Test Operator",
        "email": "operator@example.com",
    }
    mock_http.post.return_value = token_resp
    mock_http.get.return_value = userinfo_resp

    store = InMemoryCredentialStore()
    mgr = LinkedInAuthManager(
        config=_make_config(),
        credential_store=store,
        http_client=mock_http,
    )

    result = mgr.handle_callback(
        code="valid-code",
        state="good-state",
        expected_state="good-state",
    )
    assert result.success is True
    assert result.status == STATUS_CONNECTED
    assert mgr.get_connection_status() == STATUS_CONNECTED
    profile = mgr.get_authenticated_profile()
    assert profile is not None
    assert profile["sub"] == "sub_12345"

    # Simulate expired token
    stored = store.load()
    assert stored is not None
    stored["expires_at"] = time.time() - 10
    store.save(stored)
    assert mgr.get_connection_status() == STATUS_EXPIRED
    assert mgr.get_authenticated_profile() is None

    # Disconnect
    disc = mgr.disconnect()
    assert disc.success is True
    assert mgr.get_connection_status() == STATUS_DISCONNECTED
    assert store.load() is None


def test_network_failure_during_token_exchange() -> None:
    """Network errors during token exchange fail gracefully without crashing."""
    mock_http = MagicMock()
    mock_http.post.side_effect = requests.ConnectionError("Simulated network outage")

    mgr = LinkedInAuthManager(
        config=_make_config(),
        credential_store=InMemoryCredentialStore(),
        http_client=mock_http,
    )
    result = mgr.handle_callback(
        code="valid-code",
        state="good-state",
        expected_state="good-state",
    )
    assert result.success is False
    assert "network error" in result.message.lower()


def test_manual_linkedin_open_does_not_authenticate() -> None:
    """Opening LinkedIn manually must not mark the session as connected."""
    opened, msg = open_linkedin_manually(browser_opener=lambda url: url == "https://www.linkedin.com")
    assert opened is True
    assert "does not authenticate" in msg.lower()


def test_demo_dataset_and_provider_selection(tmp_path: Path) -> None:
    """DemoPostProvider loads >=30 posts with relative timestamps; AuthorizedLinkedInProvider checks scopes."""
    demo = get_post_provider("demo")
    assert isinstance(demo, DemoPostProvider)
    ok, _ = demo.check_availability()
    assert ok is True

    res = demo.fetch_posts()
    assert res.available is True
    assert len(res.posts) >= 30
    assert all("posted_at" in p for p in res.posts)

    categories = {p.get("category") for p in res.posts}
    for expected in ("w2_only", "fulltime_only", "bench_sales", "hotlist", "non_us", "older_than_24h", "duplicate", "missing_email"):
        assert expected in categories

    # CSV provider
    csv_file = tmp_path / "recruiters.csv"
    csv_file.write_text("recruiter_name,email\nJane,jane@example.com\n", encoding="utf-8")
    csv_prov = get_post_provider("csv", csv_path=csv_file)
    assert isinstance(csv_prov, CSVPostProvider)
    csv_res = csv_prov.fetch_posts()
    assert csv_res.available is True
    assert len(csv_res.posts) == 1

    # Authorized LinkedIn provider with OIDC-only token -> reports missing API permissions
    store = InMemoryCredentialStore()
    store.save(
        {
            "access_token": "tok",
            "expires_at": time.time() + 3600,
            "scope": "openid profile email",
            "profile": {"sub": "123"},
        }
    )
    auth_mgr = LinkedInAuthManager(config=_make_config(), credential_store=store)
    li_prov = get_post_provider("linkedin", auth_manager=auth_mgr)
    assert isinstance(li_prov, AuthorizedLinkedInProvider)
    li_ok, li_msg = li_prov.check_availability()
    assert li_ok is False
    assert "permissions" in li_msg.lower()
