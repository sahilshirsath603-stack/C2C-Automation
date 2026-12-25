"""LinkedIn OAuth 2.0 / OpenID Connect authentication and connection manager.

Tokens and identity metadata are stored exclusively in the operating system's
secure credential store (via keyring). No plaintext token files, cookies, or
passwords are ever stored or logged.
"""

from __future__ import annotations

import json
import os
import secrets
import shutil
import subprocess
import sys
import time
import urllib.parse
import webbrowser
from dataclasses import dataclass
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from typing import Any, Callable, Protocol

import keyring
import requests
from keyring.errors import KeyringError, NoKeyringError

from client_config import AppConfig, load_config
from utils.logger import get_logger

logger = get_logger("c2c_automation.linkedin_login")

LINKEDIN_AUTH_URL = "https://www.linkedin.com/oauth/v2/authorization"
LINKEDIN_TOKEN_URL = "https://www.linkedin.com/oauth/v2/accessToken"
LINKEDIN_USERINFO_URL = "https://api.linkedin.com/v2/userinfo"
LINKEDIN_OIDC_SCOPES = "openid profile email"

KEYRING_SERVICE_NAME = "c2c_automation_linkedin"
KEYRING_ACCOUNT_NAME = "oauth_session"

STATUS_NOT_CONFIGURED = "Not Configured"
STATUS_DISCONNECTED = "Disconnected"
STATUS_CONNECTED = "Connected"
STATUS_EXPIRED = "Authorization Expired"
STATUS_DEMO_MODE = "Demo Mode"


class CredentialStore(Protocol):
    """Protocol for secure token/session storage backends."""

    def save(self, data: dict[str, Any]) -> None: ...
    def load(self) -> dict[str, Any] | None: ...
    def delete(self) -> None: ...
    def is_available(self) -> tuple[bool, str]: ...


class KeyringCredentialStore:
    """OS-backed secure credential storage using Python keyring."""

    def __init__(
        self,
        service_name: str = KEYRING_SERVICE_NAME,
        account_name: str = KEYRING_ACCOUNT_NAME,
    ) -> None:
        self.service_name = service_name
        self.account_name = account_name

    def is_available(self) -> tuple[bool, str]:
        """Check whether an active OS keyring backend is available."""
        try:
            backend = keyring.get_keyring()
            backend_name = type(backend).__name__
            if "Fail" in backend_name or "Null" in backend_name:
                return False, f"No usable keyring backend ({backend_name})."
            return True, f"OS keyring available ({backend_name})."
        except Exception as exc:
            return False, f"Keyring unavailable: {exc}"

    def save(self, data: dict[str, Any]) -> None:
        """Persist serialized session payload into the OS keyring."""
        try:
            keyring.set_password(
                self.service_name,
                self.account_name,
                json.dumps(data, ensure_ascii=False),
            )
        except (NoKeyringError, KeyringError) as exc:
            raise RuntimeError(f"Failed to save credentials to OS keyring: {exc}") from exc

    def load(self) -> dict[str, Any] | None:
        """Load session payload from the OS keyring."""
        try:
            raw = keyring.get_password(self.service_name, self.account_name)
        except (NoKeyringError, KeyringError):
            return None
        if not raw:
            return None
        try:
            parsed = json.loads(raw)
            return parsed if isinstance(parsed, dict) else None
        except json.JSONDecodeError:
            return None

    def delete(self) -> None:
        """Delete stored session payload from the OS keyring."""
        try:
            existing = keyring.get_password(self.service_name, self.account_name)
            if existing is not None:
                keyring.delete_password(self.service_name, self.account_name)
        except (NoKeyringError, KeyringError):
            pass


class InMemoryCredentialStore:
    """Ephemeral in-memory credential store for unit tests."""

    def __init__(self) -> None:
        self._payload: dict[str, Any] | None = None

    def is_available(self) -> tuple[bool, str]:
        return True, "In-memory test credential store."

    def save(self, data: dict[str, Any]) -> None:
        self._payload = dict(data)

    def load(self) -> dict[str, Any] | None:
        return dict(self._payload) if self._payload is not None else None

    def delete(self) -> None:
        self._payload = None


@dataclass(frozen=True)
class AuthResult:
    """Outcome of a LinkedIn authentication or connection check."""

    success: bool
    status: str
    message: str
    profile: dict[str, Any] | None = None


def validate_oauth_config(config: AppConfig) -> tuple[bool, str]:
    """Validate LinkedIn OAuth configuration without exposing secrets."""
    missing = config.missing_linkedin_credentials()
    if missing:
        return False, f"Missing OAuth credentials: {', '.join(missing)}"

    parsed = urllib.parse.urlparse(config.linkedin_redirect_uri)
    if parsed.scheme not in {"http", "https"} or not parsed.hostname or not parsed.port:
        return (
            False,
            "Invalid LINKEDIN_REDIRECT_URI. Expected format like http://localhost:8765/callback",
        )
    if parsed.hostname not in {"localhost", "127.0.0.1"}:
        return (
            False,
            "LINKEDIN_REDIRECT_URI must point to localhost or 127.0.0.1 for local OAuth callback.",
        )
    return True, "LinkedIn OAuth configuration is valid."


def _find_browser_from_app_paths(exe_name: str) -> Path | None:
    """Look up a browser executable path in Windows App Paths registry keys."""
    if sys.platform != "win32":
        return None
    try:
        import winreg

        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(
                    hive,
                    rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe_name}",
                ) as key:
                    val, _ = winreg.QueryValueEx(key, "")
                    if val and Path(val).exists():
                        return Path(val)
            except OSError:
                continue
    except ImportError:
        pass
    return None


def detect_default_browser_executable() -> Path | None:
    """Detect the installed default browser executable (Microsoft Edge or Google Chrome) on Windows."""
    if sys.platform != "win32":
        return None

    preferred_order: list[str] = ["msedge.exe", "chrome.exe"]
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice",
        ) as key:
            prog_id, _ = winreg.QueryValueEx(key, "ProgId")
            prog_lower = str(prog_id).lower()
            if "chrome" in prog_lower:
                preferred_order = ["chrome.exe", "msedge.exe"]
            elif "edge" in prog_lower:
                preferred_order = ["msedge.exe", "chrome.exe"]
    except OSError:
        pass

    fallback_paths: dict[str, list[Path]] = {
        "msedge.exe": [
            Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
            Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
        ],
        "chrome.exe": [
            Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
            Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
            Path(os.getenv("LOCALAPPDATA", "")) / "Google" / "Chrome" / "Application" / "chrome.exe",
        ],
    }

    for exe_name in preferred_order:
        reg_path = _find_browser_from_app_paths(exe_name)
        if reg_path:
            return reg_path
        which_path = shutil.which(exe_name)
        if which_path and Path(which_path).exists():
            return Path(which_path)
        for candidate in fallback_paths.get(exe_name, []):
            if str(candidate) and candidate.exists():
                return candidate

    return None


def launch_url_single_tab(
    url: str,
    *,
    popen_fn: Callable[..., Any] = subprocess.Popen,
    browser_opener: Callable[[str], bool] | None = None,
) -> tuple[bool, str]:
    """Launch a complete URL as exactly ONE argument in a single browser tab."""
    cleaned = (url or "").strip()
    if not cleaned or any(ch.isspace() for ch in cleaned) or '"' in cleaned:
        return False, "Refusing to launch invalid or unencoded URL."

    parsed = urllib.parse.urlparse(cleaned)
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        return False, f"Invalid URL scheme or host: {cleaned}"

    if browser_opener is not None and browser_opener is not webbrowser.open:
        opened = bool(browser_opener(cleaned))
        return opened, "Opened URL via configured browser opener." if opened else "Browser opener returned False."

    browser_exe = detect_default_browser_executable()
    if browser_exe is not None:
        try:
            popen_fn([str(browser_exe), cleaned], shell=False)
            return True, f"Opened single browser tab using {browser_exe.name}."
        except OSError as exc:
            logger.warning("Direct browser launch failed (%s), falling back to webbrowser.", exc)

    opened = webbrowser.open(cleaned, new=2)
    return (
        opened,
        "Opened URL in default browser." if opened else "Could not launch the default web browser.",
    )


def open_linkedin_manually(
    browser_opener: Callable[[str], bool] = webbrowser.open,
) -> tuple[bool, str]:
    """Open LinkedIn in the user's browser for manual inspection.

    Opening LinkedIn manually is NOT treated as proof of API authentication.
    """
    opened, _ = launch_url_single_tab(
        "https://www.linkedin.com",
        browser_opener=browser_opener,
    )
    if opened:
        return (
            True,
            "Opened LinkedIn in your default browser. Note: manual browsing does NOT authenticate API access.",
        )
    return False, "Could not launch the default web browser."


class LinkedInAuthManager:
    """Manages official LinkedIn OAuth 2.0 + OpenID Connect authentication."""

    def __init__(
        self,
        config: AppConfig | None = None,
        credential_store: CredentialStore | None = None,
        http_client: Any = None,
        browser_opener: Callable[[str], bool] = webbrowser.open,
    ) -> None:
        self.config = config or load_config()
        self.store: CredentialStore = credential_store or KeyringCredentialStore()
        self.http = http_client or requests
        self.browser_opener = browser_opener

    def build_authorization_url(self, state: str) -> str:
        """Construct the official LinkedIn OAuth 2.0 authorization URL."""
        params = {
            "response_type": "code",
            "client_id": self.config.linkedin_client_id,
            "redirect_uri": self.config.linkedin_redirect_uri,
            "state": state,
            "scope": LINKEDIN_OIDC_SCOPES,
        }
        return f"{LINKEDIN_AUTH_URL}?{urllib.parse.urlencode(params)}"

    def get_connection_status(self) -> str:
        """Return one of the canonical dashboard connection statuses."""
        if self.config.linkedin_data_mode == "demo" and not self.config.linkedin_auth_enabled:
            return STATUS_DEMO_MODE

        cfg_ok, _ = validate_oauth_config(self.config)
        if not cfg_ok:
            return STATUS_NOT_CONFIGURED

        session = self.store.load()
        if not session or not session.get("access_token"):
            return STATUS_DISCONNECTED

        expires_at = float(session.get("expires_at", 0))
        if expires_at and time.time() >= expires_at:
            return STATUS_EXPIRED

        return STATUS_CONNECTED

    def check_connection(self) -> AuthResult:
        """Inspect current authentication state and return detailed status."""
        status = self.get_connection_status()
        if status == STATUS_DEMO_MODE:
            return AuthResult(
                success=True,
                status=status,
                message="Running in Demo Mode (using local sample dataset; live LinkedIn auth disabled).",
            )
        if status == STATUS_NOT_CONFIGURED:
            _, reason = validate_oauth_config(self.config)
            return AuthResult(success=False, status=status, message=reason)
        if status == STATUS_DISCONNECTED:
            return AuthResult(
                success=False,
                status=status,
                message="Not connected. Use 'Connect LinkedIn Account' to authenticate.",
            )
        if status == STATUS_EXPIRED:
            return AuthResult(
                success=False,
                status=status,
                message="LinkedIn authorization token has expired. Please reconnect.",
            )

        profile = self.get_authenticated_profile()
        return AuthResult(
            success=True,
            status=STATUS_CONNECTED,
            message="LinkedIn OpenID Connect session is active.",
            profile=profile,
        )

    def get_authenticated_profile(self) -> dict[str, Any] | None:
        """Return cached OpenID Connect profile if session is connected and valid."""
        if self.get_connection_status() != STATUS_CONNECTED:
            return None
        session = self.store.load()
        if not session:
            return None
        profile = session.get("profile")
        return dict(profile) if isinstance(profile, dict) else None

    def disconnect(self) -> AuthResult:
        """Clear stored LinkedIn tokens and profile from secure storage."""
        self.store.delete()
        logger.info("Disconnected LinkedIn session from secure credential store.")
        return AuthResult(
            success=True,
            status=self.get_connection_status(),
            message="LinkedIn account disconnected and stored credentials removed.",
        )

    def handle_callback(
        self,
        *,
        code: str | None,
        state: str | None,
        expected_state: str,
        error: str | None = None,
        error_description: str | None = None,
    ) -> AuthResult:
        """Validate OAuth callback, exchange code for token, and verify OpenID identity."""
        if error:
            desc = error_description or error
            if error in {"access_denied", "user_cancelled_login", "user_cancelled_authorize"}:
                logger.info("LinkedIn authorization cancelled by user.")
                return AuthResult(
                    success=False,
                    status=self.get_connection_status(),
                    message=f"Authorization cancelled: {desc}",
                )
            logger.warning("LinkedIn authorization returned error: %s", error)
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message=f"LinkedIn authorization failed: {desc}",
            )

        if not state or not expected_state or not secrets.compare_digest(state, expected_state):
            logger.warning("LinkedIn OAuth state validation failed.")
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message="Invalid OAuth state parameter. Possible CSRF or stale login attempt.",
            )

        if not code:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message="Missing authorization code in OAuth callback.",
            )

        cfg_ok, cfg_msg = validate_oauth_config(self.config)
        if not cfg_ok:
            return AuthResult(success=False, status=STATUS_NOT_CONFIGURED, message=cfg_msg)

        # Exchange authorization code for access token
        try:
            token_resp = self.http.post(
                LINKEDIN_TOKEN_URL,
                data={
                    "grant_type": "authorization_code",
                    "code": code,
                    "redirect_uri": self.config.linkedin_redirect_uri,
                    "client_id": self.config.linkedin_client_id,
                    "client_secret": self.config.linkedin_client_secret,
                },
                headers={"Content-Type": "application/x-www-form-urlencoded"},
                timeout=15,
            )
        except requests.RequestException as exc:
            logger.error("Network error during LinkedIn token exchange: %s", type(exc).__name__)
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message=f"Network error contacting LinkedIn token endpoint: {exc}",
            )

        if token_resp.status_code != 200:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message=f"Token exchange failed (HTTP {token_resp.status_code}).",
            )

        try:
            token_data = token_resp.json()
        except ValueError:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message="Invalid JSON response from LinkedIn token endpoint.",
            )

        access_token = str(token_data.get("access_token", "")).strip()
        if not access_token:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message="LinkedIn token response did not include an access_token.",
            )

        expires_in = int(token_data.get("expires_in", 3600) or 3600)
        expires_at = time.time() + expires_in

        # Fetch and validate OpenID Connect userinfo
        try:
            profile_resp = self.http.get(
                LINKEDIN_USERINFO_URL,
                headers={"Authorization": f"Bearer {access_token}"},
                timeout=15,
            )
        except requests.RequestException as exc:
            logger.error("Network error during LinkedIn userinfo fetch: %s", type(exc).__name__)
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message=f"Network error fetching LinkedIn profile: {exc}",
            )

        if profile_resp.status_code != 200:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message=f"Failed to verify LinkedIn identity (HTTP {profile_resp.status_code}).",
            )

        try:
            profile_data = profile_resp.json()
        except ValueError:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message="Invalid JSON response from LinkedIn userinfo endpoint.",
            )

        if not isinstance(profile_data, dict) or not profile_data.get("sub"):
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message="LinkedIn identity response missing required 'sub' identifier.",
            )

        safe_profile = {
            "sub": str(profile_data.get("sub", "")),
            "name": str(profile_data.get("name", "")),
            "given_name": str(profile_data.get("given_name", "")),
            "family_name": str(profile_data.get("family_name", "")),
            "email": str(profile_data.get("email", "")),
        }

        session_payload = {
            "access_token": access_token,
            "expires_at": expires_at,
            "scope": str(token_data.get("scope", LINKEDIN_OIDC_SCOPES)),
            "profile": safe_profile,
        }
        self.store.save(session_payload)
        logger.info("LinkedIn OAuth authentication succeeded for subject %s.", safe_profile["sub"])

        return AuthResult(
            success=True,
            status=STATUS_CONNECTED,
            message=f"Connected to LinkedIn as {safe_profile.get('name') or safe_profile['sub']}.",
            profile=safe_profile,
        )

    def initiate_login(self, timeout_seconds: int = 120) -> AuthResult:
        """Start localhost OAuth callback server, open browser, and complete OAuth flow."""
        if not self.config.linkedin_auth_enabled:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message=(
                    "LinkedIn OAuth is disabled (LINKEDIN_AUTH_ENABLED=false). "
                    "Set LINKEDIN_AUTH_ENABLED=true and configure credentials in .env to connect."
                ),
            )

        cfg_ok, cfg_msg = validate_oauth_config(self.config)
        if not cfg_ok:
            return AuthResult(success=False, status=STATUS_NOT_CONFIGURED, message=cfg_msg)

        parsed = urllib.parse.urlparse(self.config.linkedin_redirect_uri)
        host = parsed.hostname or "localhost"
        port = parsed.port or 8765
        expected_path = parsed.path or "/callback"
        state = secrets.token_urlsafe(32)
        auth_url = self.build_authorization_url(state)

        captured_params: dict[str, str] = {}

        class _CallbackHandler(BaseHTTPRequestHandler):
            def do_GET(self) -> None:
                req_parsed = urllib.parse.urlparse(self.path)
                if req_parsed.path != expected_path:
                    self.send_response(404)
                    self.end_headers()
                    return

                query = urllib.parse.parse_qs(req_parsed.query)
                for key in ("code", "state", "error", "error_description"):
                    if key in query and query[key]:
                        captured_params[key] = query[key][0]

                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(
                    b"<html><body><h2>LinkedIn authorization received.</h2>"
                    b"<p>You may close this browser window and return to the terminal.</p>"
                    b"</body></html>"
                )

            def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
                return

        try:
            server = HTTPServer((host, port), _CallbackHandler)
            server.timeout = timeout_seconds
        except OSError as exc:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message=f"Could not start OAuth callback listener on {host}:{port}: {exc}",
            )

        try:
            if not self.browser_opener(auth_url):
                return AuthResult(
                    success=False,
                    status=self.get_connection_status(),
                    message="Failed to open browser for LinkedIn authorization.",
                )
            server.handle_request()
        finally:
            server.server_close()

        if not captured_params:
            return AuthResult(
                success=False,
                status=self.get_connection_status(),
                message="Timed out waiting for LinkedIn OAuth callback.",
            )

        return self.handle_callback(
            code=captured_params.get("code"),
            state=captured_params.get("state"),
            expected_state=state,
            error=captured_params.get("error"),
            error_description=captured_params.get("error_description"),
        )
