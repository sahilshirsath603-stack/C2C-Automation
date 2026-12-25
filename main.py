"""Main interactive CLI entry point for the C2C Recruitment & Outreach Automation System."""

from __future__ import annotations

import argparse
import importlib
import os
import shutil
import subprocess
import sys
import time
import webbrowser
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

from rich.console import Console
from rich.panel import Panel
from rich.progress import Progress, SpinnerColumn, TextColumn
from rich.prompt import Prompt
from rich.table import Table

from analytics import (
    PipelineReportData,
    find_latest_report,
    generate_html_report,
    render_terminal_summary,
)
from candidate_manager import (
    CandidateManager,
    CandidateManagerError,
    CandidateProfile,
    CorruptedCandidateDataError,
    can_send_live_email,
)
from client_config import (
    EMAIL_HISTORY_CSV,
    EMAIL_PREVIEWS_DIR,
    RECRUITERS_CSV,
    REPORTS_DIR,
    REQUIRED_DIRECTORIES,
    AppConfig,
    ensure_required_directories,
    load_config,
)
from data_providers import (
    AuthorizedLinkedInProvider,
    CSVPostProvider,
    DemoPostProvider,
    get_post_provider,
)
from gmail_sender import (
    generate_eml_previews,
    load_email_history,
    mask_email,
    prepare_controlled_test_email,
    render_personalized_email,
    send_controlled_test_email,
    validate_smtp_config,
)
from job_importer import (
    ImportedPostProvider,
    get_data_source_label,
    import_authorized_posts,
    parse_multiline_job_descriptions,
)
from linkedin_login import (
    STATUS_CONNECTED,
    STATUS_DEMO_MODE,
    STATUS_DISCONNECTED,
    STATUS_EXPIRED,
    STATUS_NOT_CONFIGURED,
    LinkedInAuthManager,
    launch_url_single_tab,
    open_linkedin_manually,
    validate_oauth_config,
)
from linkedin_scraper import RejectedPost, SearchRunResult, search_and_filter_posts
from recruiter_extractor import (
    export_recruiters_csv,
    export_recruiters_excel,
    extract_recruiter_records,
    filter_recruiters,
    load_recruiters,
    save_recruiters_to_csv,
)
from resume_manager import (
    associate_resume_with_candidate,
    create_demo_resume_docx,
    get_resume_info,
    list_available_resumes,
)
from search_config import (
    SEARCH_MODES,
    VALID_SORT_PREFERENCES,
    VALID_TIME_RANGES,
    build_linkedin_search_url,
    build_search_query,
    build_search_query_by_mode,
    preview_search_queries,
    validate_search_url,
)
from utils.logger import get_logger
from utils.validators import (
    EMAIL_HISTORY_HEADERS,
    RECRUITERS_HEADERS,
    initialize_all_csvs,
    validate_csv_headers,
    validate_menu_choice,
)

logger = get_logger("c2c_automation.main")

MENU_ITEMS: list[tuple[str, str]] = [
    ("1", "Candidate Management"),
    ("2", "Search LinkedIn"),
    ("3", "Run Recruitment Automation"),
    ("4", "View Recruiter Details"),
    ("5", "View Analytics Report"),
    ("6", "More Tools"),
    ("0", "Exit"),
]

TOOLS = [
    ("1", "Email Management"),
    ("2", "LinkedIn Connection"),
    ("3", "Filter Job Posts"),
    ("4", "System Diagnostics"),
    ("5", "Run Configured Pipeline"),
]

CANDIDATE_SUBMENU_ITEMS: list[tuple[str, str]] = [
    ("1", "View All Candidates"),
    ("2", "Select Candidate"),
    ("3", "Add Candidate"),
    ("4", "Edit Candidate"),
    ("5", "Delete Candidate"),
    ("6", "View Active Candidate"),
    ("7", "Manage Resume"),
    ("8", "Configure Search Keywords"),
    ("9", "Preview Search Queries"),
    ("0", "Back to Main Menu"),
]

LINKEDIN_SUBMENU_ITEMS: list[tuple[str, str]] = [
    ("1", "Connect LinkedIn Account"),
    ("2", "Check Connection Status"),
    ("3", "View Connected Profile"),
    ("4", "Disconnect Account"),
    ("5", "Validate Configuration"),
    ("6", "Open LinkedIn Manually"),
    ("0", "Return to Main Menu"),
]

RECRUITER_SUBMENU_ITEMS: list[tuple[str, str]] = [
    ("1", "View All Recruiters"),
    ("2", "Search Recruiters"),
    ("3", "View Recruiter Details"),
    ("4", "Filter by Job Role"),
    ("5", "Filter by Location"),
    ("6", "Export CSV"),
    ("7", "Export Excel"),
    ("8", "View Rejected Posts and Reasons"),
    ("0", "Back"),
]

EMAIL_SUBMENU_ITEMS: list[tuple[str, str]] = [
    ("1", "Preview Email"),
    ("2", "Generate Test Emails"),
    ("3", "View Email History"),
    ("4", "Validate Email Configuration"),
    ("5", "Send Controlled Test Email"),
    ("6", "Review Pending Emails"),
    ("0", "Back"),
]

REQUIRED_PACKAGES: list[tuple[str, str]] = [
    ("playwright", "playwright"),
    ("python-dotenv", "dotenv"),
    ("pandas", "pandas"),
    ("python-docx", "docx"),
    ("docx2pdf", "docx2pdf"),
    ("requests", "requests"),
    ("rich", "rich"),
    ("pytest", "pytest"),
    ("email-validator", "email_validator"),
    ("keyring", "keyring"),
    ("openpyxl", "openpyxl"),
]


@dataclass(frozen=True)
class DiagnosticResult:
    """Single diagnostic check outcome."""

    check: str
    status: str  # "OK", "WARN", or "FAIL"
    details: str


def _check_microsoft_word() -> DiagnosticResult:
    """Check whether Microsoft Word is installed without launching a Word process."""
    if sys.platform != "win32":
        return DiagnosticResult(
            check="Microsoft Word",
            status="WARN",
            details="Non-Windows OS detected; Word COM automation (docx2pdf) requires Windows.",
        )

    if shutil.which("winword"):
        return DiagnosticResult(
            check="Microsoft Word",
            status="OK",
            details="WINWORD.EXE found on PATH.",
        )

    try:
        import winreg

        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(
                    hive,
                    r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE",
                ) as key:
                    exe_path, _ = winreg.QueryValueEx(key, "")
                    if exe_path and Path(exe_path).exists():
                        return DiagnosticResult(
                            check="Microsoft Word",
                            status="OK",
                            details=f"Found at {exe_path}",
                        )
            except OSError:
                continue
    except ImportError:
        pass

    common_paths = [
        Path(r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"),
    ]
    for candidate in common_paths:
        if candidate.exists():
            return DiagnosticResult(
                check="Microsoft Word",
                status="OK",
                details=f"Found at {candidate}",
            )

    return DiagnosticResult(
        check="Microsoft Word",
        status="WARN",
        details="Microsoft Word not detected. Needed in later stages for docx2pdf conversion.",
    )


def _check_playwright_browser() -> DiagnosticResult:
    """Check whether Playwright Chromium browser binaries are installed."""
    local_app_data = os.getenv("LOCALAPPDATA")
    if local_app_data:
        ms_playwright = Path(local_app_data) / "ms-playwright"
        if ms_playwright.exists():
            chromium_dirs = [
                p for p in ms_playwright.iterdir()
                if p.is_dir() and p.name.startswith("chromium")
            ]
            if chromium_dirs:
                return DiagnosticResult(
                    check="Playwright Browser",
                    status="OK",
                    details=f"Chromium installed ({chromium_dirs[0].name}).",
                )

    return DiagnosticResult(
        check="Playwright Browser",
        status="WARN",
        details="Chromium browser binary not found. Run 'playwright install chromium' if needed.",
    )


def run_diagnostics(
    config: AppConfig | None = None,
    candidate_manager: CandidateManager | None = None,
    auth_manager: LinkedInAuthManager | None = None,
) -> list[DiagnosticResult]:
    """Execute all system diagnostic checks safely."""
    cfg = config or load_config()
    auth_mgr = auth_manager or LinkedInAuthManager(config=cfg)
    results: list[DiagnosticResult] = []

    py_ver = sys.version_info
    py_str = f"{py_ver.major}.{py_ver.minor}.{py_ver.micro}"
    if (py_ver.major, py_ver.minor) >= (3, 11):
        results.append(DiagnosticResult("Python Version", "OK", f"Python {py_str} (>= 3.11)"))
    else:
        results.append(DiagnosticResult("Python Version", "FAIL", f"Python {py_str} (< 3.11 required)"))

    missing_pkgs: list[str] = []
    for pkg_name, import_name in REQUIRED_PACKAGES:
        try:
            importlib.import_module(import_name)
        except Exception:
            missing_pkgs.append(pkg_name)

    if not missing_pkgs:
        results.append(
            DiagnosticResult(
                "Dependencies",
                "OK",
                f"All {len(REQUIRED_PACKAGES)} required packages are importable.",
            )
        )
    else:
        results.append(
            DiagnosticResult("Dependencies", "FAIL", f"Missing packages: {', '.join(missing_pkgs)}")
        )

    missing_dirs = [d.name for d in REQUIRED_DIRECTORIES if not d.is_dir()]
    if not missing_dirs:
        results.append(
            DiagnosticResult("Directories", "OK", f"All {len(REQUIRED_DIRECTORIES)} required directories exist.")
        )
    else:
        results.append(
            DiagnosticResult("Directories", "FAIL", f"Missing directories: {', '.join(missing_dirs)}")
        )

    rec_ok, rec_msg = validate_csv_headers(RECRUITERS_CSV, RECRUITERS_HEADERS)
    hist_ok, hist_msg = validate_csv_headers(EMAIL_HISTORY_CSV, EMAIL_HISTORY_HEADERS)
    results.append(
        DiagnosticResult("CSV Databases", "OK" if (rec_ok and hist_ok) else "FAIL", f"{rec_msg} | {hist_msg}")
    )

    try:
        mgr = candidate_manager or CandidateManager()
        all_cands = mgr.list_candidates()
        active = mgr.get_active_candidate()
        active_label = active.full_name if active else "None"
        results.append(
            DiagnosticResult("Candidate Store", "OK", f"{len(all_cands)} candidate(s) loaded; active: {active_label}.")
        )
    except CorruptedCandidateDataError as exc:
        results.append(DiagnosticResult("Candidate Store", "FAIL", str(exc)))

    missing_creds = cfg.missing_optional_credentials()
    mode_info = (
        f"TEST_MODE={cfg.test_mode}, LIVE_EMAIL_ENABLED={cfg.live_email_enabled}, "
        f"DAILY_EMAIL_LIMIT={cfg.daily_email_limit}, FOLLOWUP_DAYS={cfg.followup_days}"
    )
    if not cfg.env_file_present:
        results.append(
            DiagnosticResult("Configuration", "WARN", f".env not found (using safe defaults: {mode_info}).")
        )
    elif missing_creds:
        results.append(
            DiagnosticResult(
                "Configuration",
                "WARN",
                f".env loaded; optional credentials unset: {', '.join(missing_creds)}. ({mode_info})",
            )
        )
    else:
        results.append(DiagnosticResult("Configuration", "OK", f".env loaded with all credentials. ({mode_info})"))

    results.append(_check_microsoft_word())
    results.append(_check_playwright_browser())

    oauth_ok, oauth_msg = validate_oauth_config(cfg)
    results.append(
        DiagnosticResult(
            "LinkedIn OAuth",
            "OK" if oauth_ok else "WARN",
            f"{oauth_msg} (AUTH_ENABLED={cfg.linkedin_auth_enabled}, DATA_MODE={cfg.linkedin_data_mode})",
        )
    )
    results.append(
        DiagnosticResult(
            "OAuth Callback",
            "OK" if "localhost" in cfg.linkedin_redirect_uri or "127.0.0.1" in cfg.linkedin_redirect_uri else "WARN",
            f"Redirect URI: {cfg.linkedin_redirect_uri}",
        )
    )

    conn_result = auth_mgr.check_connection()
    results.append(
        DiagnosticResult(
            "LinkedIn Auth Status",
            "OK" if conn_result.status in {STATUS_CONNECTED, STATUS_DEMO_MODE} else "WARN",
            f"{conn_result.status} — {conn_result.message}",
        )
    )
    keyring_ok, keyring_msg = auth_mgr.store.is_available()
    results.append(DiagnosticResult("Credential Storage", "OK" if keyring_ok else "WARN", keyring_msg))

    demo_provider = DemoPostProvider()
    csv_provider = CSVPostProvider()
    li_provider = AuthorizedLinkedInProvider(auth_manager=auth_mgr)
    demo_ok, demo_msg = demo_provider.check_availability()
    results.append(DiagnosticResult("Sample Dataset", "OK" if demo_ok else "FAIL", demo_msg))
    csv_ok, csv_msg = csv_provider.check_availability()
    li_ok, li_msg = li_provider.check_availability()
    results.append(
        DiagnosticResult(
            "Data Providers",
            "OK" if (demo_ok and csv_ok) else "WARN",
            f"Demo: {'OK' if demo_ok else 'FAIL'} | CSV: {csv_msg} | LinkedIn: {'OK' if li_ok else li_msg}",
        )
    )

    return results


def render_diagnostics(console: Console, results: list[DiagnosticResult]) -> None:
    """Render diagnostic results in a Rich table."""
    table = Table(title="System Diagnostics", show_header=True, header_style="bold cyan")
    table.add_column("Check", style="bold white", no_wrap=True)
    table.add_column("Status", justify="center", no_wrap=True)
    table.add_column("Details", style="white")

    status_styles = {
        "OK": "[bold green]OK[/bold green]",
        "WARN": "[bold yellow]WARN[/bold yellow]",
        "FAIL": "[bold red]FAIL[/bold red]",
    }

    for item in results:
        table.add_row(item.check, status_styles.get(item.status, item.status), item.details)

    console.print(table)


class RecruitmentCLI:
    """Interactive Rich-based terminal interface."""

    def __init__(
        self,
        console: Console | None = None,
        input_fn: Callable[[str], str] | None = None,
        candidate_manager: CandidateManager | None = None,
        auth_manager: LinkedInAuthManager | None = None,
        recruiters_csv: Path | None = None,
        history_csv: Path | None = None,
        reports_dir: Path | None = None,
        email_previews_dir: Path | None = None,
    ) -> None:
        self.console = console or Console()
        self._input_fn = input_fn
        self.config: AppConfig = load_config()
        self.candidate_manager = candidate_manager or CandidateManager()
        self.auth_manager = auth_manager or LinkedInAuthManager(config=self.config)
        self.recruiters_csv = recruiters_csv or RECRUITERS_CSV
        self.history_csv = history_csv or EMAIL_HISTORY_CSV
        self.reports_dir = reports_dir or REPORTS_DIR
        self.email_previews_dir = email_previews_dir or EMAIL_PREVIEWS_DIR
        self.last_rejected_posts: list[RejectedPost] = []
        self.last_search_result: SearchRunResult | None = None
        self.presentation_mode: bool = False

    def _ask(self, prompt_text: str, default: str = "") -> str:
        if self._input_fn is not None:
            return self._input_fn(prompt_text)
        return Prompt.ask(prompt_text, default=default, console=self.console)

    def _pause_for_menu(self, message: str = "\n[dim]Press Enter to continue[/dim]") -> None:
        if self._input_fn is not None:
            return
        Prompt.ask(message, default="", console=self.console)

    def _presentation_pause(self, step_label: str) -> None:
        if self.presentation_mode and self._input_fn is None:
            Prompt.ask(f"\n[cyan][PRESENTATION][/cyan] Press Enter after {step_label}", default="", console=self.console)

    def _get_active_candidate_safe(self) -> tuple[CandidateProfile | None, str | None]:
        try:
            return self.candidate_manager.get_active_candidate(), None
        except CorruptedCandidateDataError as exc:
            return None, str(exc)

    def render_header(self) -> None:
        """Render the main dashboard showing active candidate and system state."""
        active, err = self._get_active_candidate_safe()
        email_mode = (
            "[green]TEST MODE (Offline .eml / Safe)[/green]"
            if self.config.test_mode or not self.config.live_email_enabled
            else "[red]LIVE EMAIL ENABLED[/red]"
        )
        li_status = self.auth_manager.get_connection_status()
        li_colors = {
            STATUS_CONNECTED: "green",
            STATUS_DEMO_MODE: "cyan",
            STATUS_DISCONNECTED: "yellow",
            STATUS_NOT_CONFIGURED: "yellow",
            STATUS_EXPIRED: "red",
        }
        li_color = li_colors.get(li_status, "white")
        is_demo_active = self.config.linkedin_data_mode == "demo" or (active is not None and active.is_demo)
        demo_banner = " | [bold yellow]DEMO MODE ACTIVE[/bold yellow]" if is_demo_active else ""

        if err:
            self.console.print(
                Panel(
                    f"[bold cyan]C2C RECRUITMENT AUTOMATION SYSTEM[/bold cyan]{demo_banner}\n"
                    f"[bold red]Candidate Store Error:[/bold red] {err}",
                    border_style="red",
                )
            )
            return

        if active is None:
            self.console.print(
                Panel(
                    f"[bold cyan]C2C RECRUITMENT AUTOMATION SYSTEM[/bold cyan]{demo_banner}\n"
                    "[yellow]Active Candidate:[/yellow] None selected (use Option 1 -> Select Candidate)\n"
                    f"Data Source: {self.config.linkedin_data_mode.upper()} | Email Mode: {email_mode}",
                    border_style="cyan",
                )
            )
            return

        demo_tag = " [bold yellow][DEMO][/bold yellow]" if active.is_demo else ""
        primary_role = active.target_roles[0] if active.target_roles else "Not specified"
        roles_count = len(active.target_roles)
        role_display = f"{primary_role} (+{roles_count - 1} more)" if roles_count > 1 else primary_role
        resume_info = get_resume_info(active.resume_path)
        resume_color = "green" if (resume_info.exists and resume_info.is_supported) else "yellow"

        grid = Table.grid(padding=(0, 2))
        grid.add_column(style="bold white", no_wrap=True)
        grid.add_column(style="white")

        grid.add_row(
            "Active Candidate:",
            f"[bold yellow]{active.full_name}[/bold yellow]{demo_tag} ({active.candidate_id})",
        )
        grid.add_row("Job Role:", role_display)
        grid.add_row("Experience:", f"{active.years_of_experience} years")
        grid.add_row("Location:", ", ".join(active.preferred_locations))
        grid.add_row("Employment Type:", active.employment_type)
        grid.add_row("Resume Status:", f"[{resume_color}]{resume_info.status_message}[/{resume_color}]")
        grid.add_row("LinkedIn Status:", f"[{li_color}]{li_status}[/{li_color}]")
        grid.add_row(
            "Data Source:",
            f"{self.config.linkedin_data_mode.upper()}{demo_banner}",
        )
        grid.add_row("Email Mode:", email_mode)

        self.console.print(
            Panel(
                grid,
                title="[bold cyan]C2C RECRUITMENT AUTOMATION SYSTEM[/bold cyan]",
                border_style="cyan",
            )
        )

    def render_menu(self) -> None:
        """Display the main menu table."""
        table = Table(show_header=True, header_style="bold cyan", border_style="blue")
        table.add_column("Option", justify="right", style="bold cyan", width=8)
        table.add_column("Action", style="white")
        for key, label in MENU_ITEMS:
            table.add_row(key, label)
        self.console.print(table)

    def handle_tools(self) -> None:
        table = Table("Option", "More Tools", border_style="blue")
        for key, label in TOOLS:
            table.add_row(key, label)
        table.add_row("0", "Back")
        self.console.print(table)
        choice = self._ask("Select tool", default="0").strip()
        tools = {"1": self.handle_email_management, "2": self.handle_linkedin_management,
                 "3": self.handle_search_job_posts, "4": self.handle_diagnostics,
                 "5": self.run_complete_pipeline}
        if choice in tools:
            tools[choice]()
        elif choice != "0":
            self.console.print("Invalid tool selection.")

    # ------------------------------------------------------------------
    # Option 1: Candidate Management Submenu
    # ------------------------------------------------------------------

    def _render_candidate_submenu(self) -> None:
        table = Table(title="Candidate Management", show_header=True, header_style="bold cyan", border_style="blue")
        table.add_column("Option", justify="right", style="bold cyan", width=8)
        table.add_column("Action", style="white")
        for key, label in CANDIDATE_SUBMENU_ITEMS:
            table.add_row(key, label)
        self.console.print(table)

    def _view_all_candidates(self) -> None:
        candidates = self.candidate_manager.list_candidates()
        if not candidates:
            self.console.print(Panel("No candidates found. Use 'Add Candidate' to create one.", style="yellow"))
            return

        table = Table(title="Registered Candidates", show_header=True, header_style="bold cyan")
        table.add_column("Active", justify="center", width=6)
        table.add_column("ID", style="bold white")
        table.add_column("Name", style="white")
        table.add_column("Primary Role", style="white")
        table.add_column("Exp", justify="right", width=6)
        table.add_column("Type", width=6)
        table.add_column("Resume", style="white")
        table.add_column("Tag", justify="center", width=6)

        for cand in candidates:
            active_mark = "[bold green]*[/bold green]" if cand.is_active else ""
            primary_role = cand.target_roles[0] if cand.target_roles else "-"
            r_info = get_resume_info(cand.resume_path)
            r_status = "[green]OK[/green]" if (r_info.exists and r_info.is_supported) else "[yellow]Missing[/yellow]"
            demo_badge = "[yellow]DEMO[/yellow]" if cand.is_demo else ""
            table.add_row(
                active_mark,
                cand.candidate_id,
                cand.full_name,
                primary_role,
                f"{cand.years_of_experience}y",
                cand.employment_type,
                f"{r_status} {r_info.filename}",
                demo_badge,
            )

        self.console.print(table)

    def _select_candidate(self) -> None:
        candidates = self.candidate_manager.list_candidates()
        if not candidates:
            self.console.print(Panel("No candidates available to select.", style="yellow"))
            return

        self._view_all_candidates()
        raw_id = self._ask("Enter Candidate ID to activate (or 0 to cancel)", default="0").strip()
        if raw_id == "0" or not raw_id:
            self.console.print("[dim]Selection cancelled.[/dim]")
            return

        selected = self.candidate_manager.select_active_candidate(raw_id)
        allowed, reason = can_send_live_email(selected)
        msg = f"[bold green]Active candidate set to:[/bold green] {selected.full_name} ({selected.candidate_id})"
        if not allowed:
            msg += f"\n[yellow]Note:[/yellow] {reason}"
        self.console.print(Panel(msg, border_style="green"))

    def _add_candidate(self) -> None:
        self.console.print(Panel("Add New Candidate Profile", style="cyan"))
        candidate_id = self._ask("Unique Candidate ID (e.g. john_doe)", default="").strip()
        full_name = self._ask("Full Name", default="").strip()
        email = self._ask("Email Address", default="").strip()
        phone = self._ask("Phone Number (optional)", default="").strip()
        roles_raw = self._ask("Target Job Roles (comma-separated)", default="").strip()
        exp_raw = self._ask("Years of Experience", default="").strip()
        skills_raw = self._ask("Technical Skills (comma-separated)", default="").strip()
        locations_raw = self._ask("Preferred Locations (comma-separated)", default="United States").strip()
        emp_type = self._ask("Employment Type", default="C2C").strip() or "C2C"
        resume_path = self._ask("Resume File Path (.docx or .pdf, optional)", default="").strip()
        set_active_raw = self._ask("Set as active candidate? (y/n)", default="y").strip().lower()

        created = self.candidate_manager.add_candidate(
            candidate_id=candidate_id,
            full_name=full_name,
            email=email,
            phone=phone,
            target_roles=roles_raw,
            years_of_experience=exp_raw,
            technical_skills=skills_raw,
            preferred_locations=locations_raw or "United States",
            employment_type=emp_type,
            resume_path=resume_path,
            set_active=set_active_raw in {"y", "yes", "true", "1"},
        )
        self.console.print(
            Panel(f"[bold green]Candidate created:[/bold green] {created.full_name} ({created.candidate_id})", border_style="green")
        )

    def _edit_candidate(self) -> None:
        self._view_all_candidates()
        target_id = self._ask("Enter Candidate ID to edit (or 0 to cancel)", default="0").strip()
        if target_id == "0" or not target_id:
            self.console.print("[dim]Edit cancelled.[/dim]")
            return

        existing = self.candidate_manager.get_candidate(target_id)
        full_name = self._ask(f"Full Name [{existing.full_name}]", default=existing.full_name).strip()
        email = self._ask(f"Email [{existing.email}]", default=existing.email).strip()
        phone = self._ask(f"Phone [{existing.phone or 'none'}]", default=existing.phone).strip()
        exp = self._ask(f"Years of Experience [{existing.years_of_experience}]", default=str(existing.years_of_experience)).strip()
        roles = self._ask(f"Target Roles [{', '.join(existing.target_roles)}]", default=", ".join(existing.target_roles)).strip()
        skills = self._ask(f"Technical Skills [{', '.join(existing.technical_skills)}]", default=", ".join(existing.technical_skills)).strip()
        locations = self._ask(f"Preferred Locations [{', '.join(existing.preferred_locations)}]", default=", ".join(existing.preferred_locations)).strip()
        emp_type = self._ask(f"Employment Type [{existing.employment_type}]", default=existing.employment_type).strip()

        updated = self.candidate_manager.edit_candidate(
            target_id,
            full_name=full_name or existing.full_name,
            email=email or existing.email,
            phone=phone if phone != "none" else "",
            years_of_experience=exp or existing.years_of_experience,
            target_roles=roles or existing.target_roles,
            technical_skills=skills or existing.technical_skills,
            preferred_locations=locations or existing.preferred_locations,
            employment_type=emp_type or existing.employment_type,
        )
        self.console.print(
            Panel(f"[bold green]Updated candidate:[/bold green] {updated.full_name} ({updated.candidate_id})", border_style="green")
        )

    def _delete_candidate(self) -> None:
        self._view_all_candidates()
        target_id = self._ask("Enter Candidate ID to delete (or 0 to cancel)", default="0").strip()
        if target_id == "0" or not target_id:
            self.console.print("[dim]Deletion cancelled.[/dim]")
            return

        candidate = self.candidate_manager.get_candidate(target_id)
        confirm = self._ask(
            f"Confirm deletion of '{candidate.full_name}' ({candidate.candidate_id})? Type YES to confirm",
            default="no",
        ).strip()
        if confirm != "YES":
            self.console.print("[yellow]Deletion aborted.[/yellow]")
            return

        deleted = self.candidate_manager.delete_candidate(target_id)
        self.console.print(
            Panel(f"[bold green]Deleted candidate:[/bold green] {deleted.full_name} ({deleted.candidate_id})", border_style="green")
        )

    def _view_active_candidate(self) -> None:
        active = self.candidate_manager.get_active_candidate()
        if active is None:
            self.console.print(Panel("No active candidate is currently selected.", style="yellow"))
            return

        r_info = get_resume_info(active.resume_path)
        sc = active.get_search_config()
        allowed, email_note = can_send_live_email(active)

        table = Table(title=f"Candidate Profile: {active.full_name}", show_header=False, border_style="cyan")
        table.add_column("Field", style="bold cyan", no_wrap=True)
        table.add_column("Value", style="white")
        table.add_row("Candidate ID", active.candidate_id)
        table.add_row("Demo Profile", "Yes (DEMO — live email blocked)" if active.is_demo else "No")
        table.add_row("Full Name", active.full_name)
        table.add_row("Email", active.email)
        table.add_row("Phone", active.phone or "(not provided)")
        table.add_row("Experience", f"{active.years_of_experience} years")
        table.add_row("Employment Type", active.employment_type)
        table.add_row("Preferred Locations", ", ".join(active.preferred_locations))
        table.add_row("Target Roles", ", ".join(active.target_roles))
        table.add_row("Technical Skills", ", ".join(active.technical_skills))
        table.add_row("Resume File", f"{r_info.filename} — {r_info.status_message}")
        table.add_row("Search Country / Range", f"{sc.country} | {sc.time_range} | Max {sc.max_posts_per_role}/role")
        table.add_row("Positive Keywords", ", ".join(sc.positive_keywords))
        table.add_row("Negative Keywords", ", ".join(sc.negative_keywords))
        table.add_row("Live Email Policy", email_note if not allowed else "Allowed when LIVE_EMAIL_ENABLED=true")
        self.console.print(table)

    def _manage_resume(self) -> None:
        active = self.candidate_manager.get_active_candidate()
        if active is None:
            self.console.print(Panel("Select an active candidate first.", style="yellow"))
            return

        current_info = get_resume_info(active.resume_path)
        self.console.print(
            Panel(
                f"Active Candidate: [bold]{active.full_name}[/bold]\n"
                f"Current Resume: {current_info.status_message}\n"
                f"Path: {active.resume_path or '(none)'}",
                title="Resume Management",
                border_style="cyan",
            )
        )

        available = list_available_resumes()
        if available:
            table = Table(title="Available Resumes in resumes/", show_header=True, header_style="bold cyan")
            table.add_column("Filename", style="white")
            table.add_column("Size", justify="right")
            table.add_column("Path", style="dim")
            for item in available:
                table.add_row(item.filename, item.size_display, item.path)
            self.console.print(table)

        new_path = self._ask("Enter path to .docx/.pdf resume to associate (or 0 to cancel)", default="0").strip()
        if new_path == "0" or not new_path:
            self.console.print("[dim]Resume update cancelled.[/dim]")
            return

        ok, msg, _ = associate_resume_with_candidate(self.candidate_manager, active.candidate_id, new_path)
        self.console.print(Panel(msg, border_style="green" if ok else "red"))

    def _configure_search_keywords(self) -> None:
        active = self.candidate_manager.get_active_candidate()
        if active is None:
            self.console.print(Panel("Select an active candidate first.", style="yellow"))
            return

        sc = active.get_search_config()
        pos_raw = self._ask(f"Positive Keywords [{', '.join(sc.positive_keywords)}]", default=", ".join(sc.positive_keywords)).strip()
        neg_raw = self._ask(f"Negative Keywords [{', '.join(sc.negative_keywords)}]", default=", ".join(sc.negative_keywords)).strip()
        country = self._ask(f"Country [{sc.country}]", default=sc.country).strip() or sc.country
        time_range = self._ask(f"Time Range ({', '.join(VALID_TIME_RANGES)}) [{sc.time_range}]", default=sc.time_range).strip() or sc.time_range
        max_posts_raw = self._ask(f"Max Posts per Role [{sc.max_posts_per_role}]", default=str(sc.max_posts_per_role)).strip()
        sort_pref = self._ask(f"Sort Preference ({', '.join(VALID_SORT_PREFERENCES)}) [{sc.sort_preference}]", default=sc.sort_preference).strip() or sc.sort_preference
        emp_type = self._ask(f"Employment Type [{sc.employment_type}]", default=sc.employment_type).strip() or sc.employment_type

        sc.positive_keywords = [k.strip() for k in pos_raw.split(",") if k.strip()] if pos_raw else sc.positive_keywords
        sc.negative_keywords = [k.strip() for k in neg_raw.split(",") if k.strip()] if neg_raw else sc.negative_keywords
        sc.country = country
        sc.time_range = time_range
        try:
            parsed_limit = int(max_posts_raw)
            if parsed_limit >= 1:
                sc.max_posts_per_role = parsed_limit
        except ValueError:
            self.console.print("[yellow]Invalid post limit; keeping previous value.[/yellow]")
        sc.sort_preference = sort_pref
        sc.employment_type = emp_type

        self.candidate_manager.update_search_config(active.candidate_id, sc)
        self.console.print(Panel(f"[bold green]Search configuration updated for {active.full_name}.[/bold green]", border_style="green"))

    def _preview_search_queries(self) -> None:
        active = self.candidate_manager.get_active_candidate()
        if active is None:
            self.console.print(Panel("Select an active candidate first.", style="yellow"))
            return

        sc = active.get_search_config()
        previews = preview_search_queries(active.target_roles, sc)
        if not previews:
            self.console.print(Panel("Active candidate has no target roles configured.", style="yellow"))
            return

        table = Table(title=f"Search Query Previews — {active.full_name}", show_header=True, header_style="bold cyan")
        table.add_column("Target Role", style="bold white", no_wrap=True)
        table.add_column("Generated Query", style="green")
        table.add_column("Filters", style="dim")
        for item in previews:
            filters = f"{item['country']} | {item['time_range']} | Max {item['max_posts']} | {item['sort']}"
            table.add_row(item["role"], item["query"], filters)
        self.console.print(table)

    def handle_candidate_management(self) -> None:
        """Run the interactive Candidate Management submenu."""
        valid = [key for key, _ in CANDIDATE_SUBMENU_ITEMS]
        while True:
            self._render_candidate_submenu()
            raw = self._ask("Candidate Menu choice (0-9)", default="")
            choice = validate_menu_choice(raw, valid)
            if choice is None:
                self.console.print("[bold red]Invalid input.[/bold red] Please enter 0-9.")
                self._pause_for_menu()
                continue
            if choice == "0":
                return

            try:
                if choice == "1":
                    self._view_all_candidates()
                elif choice == "2":
                    self._select_candidate()
                elif choice == "3":
                    self._add_candidate()
                elif choice == "4":
                    self._edit_candidate()
                elif choice == "5":
                    self._delete_candidate()
                elif choice == "6":
                    self._view_active_candidate()
                elif choice == "7":
                    self._manage_resume()
                elif choice == "8":
                    self._configure_search_keywords()
                elif choice == "9":
                    self._preview_search_queries()
            except CandidateManagerError as exc:
                self.console.print(Panel(f"[bold red]Error:[/bold red] {exc}", border_style="red"))

            self._pause_for_menu()

    # ------------------------------------------------------------------
    # Tools 2: LinkedIn Connection Management Submenu
    # ------------------------------------------------------------------

    def _render_linkedin_submenu(self) -> None:
        table = Table(title="LinkedIn Connection Management", show_header=True, header_style="bold cyan", border_style="blue")
        table.add_column("Option", justify="right", style="bold cyan", width=8)
        table.add_column("Action", style="white")
        for key, label in LINKEDIN_SUBMENU_ITEMS:
            table.add_row(key, label)
        self.console.print(table)

    def handle_linkedin_management(self) -> None:
        """Run the interactive LinkedIn Connection Management submenu."""
        valid = [key for key, _ in LINKEDIN_SUBMENU_ITEMS]
        while True:
            self._render_linkedin_submenu()
            raw = self._ask("LinkedIn Menu choice (0-6)", default="")
            choice = validate_menu_choice(raw, valid)
            if choice is None:
                self.console.print("[bold red]Invalid input.[/bold red] Please enter 0-6.")
                self._pause_for_menu()
                continue
            if choice == "0":
                return

            if choice == "1":
                result = self.auth_manager.initiate_login()
                self.console.print(Panel(result.message, title=f"Status: {result.status}", border_style="green" if result.success else "yellow"))
            elif choice == "2":
                result = self.auth_manager.check_connection()
                self.console.print(Panel(result.message, title=f"Status: {result.status}", border_style="green" if result.success else "yellow"))
            elif choice == "3":
                profile = self.auth_manager.get_authenticated_profile()
                if not profile:
                    status = self.auth_manager.get_connection_status()
                    self.console.print(Panel(f"No authenticated LinkedIn profile available (Status: {status}).", border_style="yellow"))
                else:
                    ptable = Table(title="Connected LinkedIn Profile", show_header=False, border_style="green")
                    ptable.add_column("Field", style="bold cyan")
                    ptable.add_column("Value", style="white")
                    for key in ("name", "email", "sub"):
                        if profile.get(key):
                            ptable.add_row(key.title(), str(profile[key]))
                    self.console.print(ptable)
            elif choice == "4":
                result = self.auth_manager.disconnect()
                self.console.print(Panel(result.message, title=f"Status: {result.status}", border_style="green"))
            elif choice == "5":
                ok, msg = validate_oauth_config(self.config)
                kr_ok, kr_msg = self.auth_manager.store.is_available()
                body = (
                    f"OAuth Config: {'[green]Valid[/green]' if ok else '[yellow]Incomplete[/yellow]'} — {msg}\n"
                    f"Redirect URI: {self.config.linkedin_redirect_uri}\n"
                    f"Auth Enabled: {self.config.linkedin_auth_enabled}\n"
                    f"Data Mode: {self.config.linkedin_data_mode}\n"
                    f"Credential Storage: {'[green]Available[/green]' if kr_ok else '[yellow]Unavailable[/yellow]'} — {kr_msg}"
                )
                self.console.print(Panel(body, title="LinkedIn Configuration Validation", border_style="cyan"))
            elif choice == "6":
                opened, msg = open_linkedin_manually(browser_opener=self.auth_manager.browser_opener)
                self.console.print(Panel(msg, border_style="cyan" if opened else "yellow"))

            self._pause_for_menu()

    # ------------------------------------------------------------------
    # Tools 3: Search Job Posts (Stage 4 + Stage 5 Extraction)
    # ------------------------------------------------------------------

    def _existing_recruiters_map(self, candidate_id: str, data_source: str) -> dict[str, dict[str, str]]:
        """Return existing recruiter records keyed by lowercase email for candidate + data_source."""
        existing = load_recruiters(self.recruiters_csv)
        mapping: dict[str, dict[str, str]] = {}
        for row in existing:
            if (
                row.get("candidate_id", "").strip() == candidate_id
                and row.get("data_source", "").strip().lower() == data_source.strip().lower()
            ):
                email = row.get("email", "").strip().lower()
                if email and email != "not available" and email not in mapping:
                    mapping[email] = row
        return mapping

    def _print_extraction_summary(self, ext_res: Any, saved_new: int) -> None:
        """Render separate counts for newly saved, previously saved, missing email, and total eligible."""
        st = ext_res.stats
        self.console.print(
            f"[green]Newly saved recruiters:[/green] {saved_new} | "
            f"[cyan]Previously saved recruiters:[/cyan] {st.previously_saved_recruiters} | "
            f"[yellow]Missing email records:[/yellow] {st.missing_emails} | "
            f"[bold green]Total eligible unique recruiters:[/bold green] {st.unique_recruiters}"
        )

    def handle_search_job_posts(self) -> None:
        """Execute Stage 4 filtering and Stage 5 extraction for the active candidate."""
        active, err = self._get_active_candidate_safe()
        if err or active is None:
            self.console.print(Panel(err or "Select an active candidate first.", border_style="red"))
            return

        data_mode = self.config.linkedin_data_mode
        provider = get_post_provider(data_mode, auth_manager=self.auth_manager, csv_path=self.recruiters_csv)

        search_res = search_and_filter_posts(
            active,
            data_mode=data_mode,
            provider=provider,
            console=self.console,
        )
        self.last_search_result = search_res
        self.last_rejected_posts = search_res.rejected_posts

        if not search_res.available:
            self.console.print(Panel(search_res.message, title="Data Provider Unavailable", border_style="yellow"))
            return

        existing_map = self._existing_recruiters_map(active.candidate_id, data_mode)
        ext_res = extract_recruiter_records(
            search_res.accepted_posts,
            active,
            data_source=data_mode,
            console=self.console,
            existing_records_by_email=existing_map,
        )
        saved_count = save_recruiters_to_csv(ext_res.records, csv_path=self.recruiters_csv)

        self.console.print(
            Panel(
                f"[bold green]Search & Extraction Complete[/bold green]\n"
                f"Posts Loaded: {search_res.stats.total_loaded} | "
                f"Accepted: {search_res.stats.accepted_count} | "
                f"Rejected: {search_res.stats.rejected_count}\n"
                f"Newly Saved Recruiters: {saved_count} | "
                f"Previously Saved Recruiters: {ext_res.stats.previously_saved_recruiters}\n"
                f"Missing Email Records: {ext_res.stats.missing_emails} | "
                f"Total Eligible Unique Recruiters: {ext_res.stats.unique_recruiters}",
                border_style="green",
            )
        )

    # ------------------------------------------------------------------
    # Option 4: View Recruiter Details Submenu
    # ------------------------------------------------------------------

    def _render_recruiter_table(self, records: list[dict[str, str]], title: str = "Recruiters") -> None:
        if not records:
            self.console.print(Panel("No matching recruiter records found.", border_style="yellow"))
            return

        table = Table(title=title, show_header=True, header_style="bold cyan")
        table.add_column("#", justify="right", width=4)
        table.add_column("Name", style="bold white")
        table.add_column("Company", style="white")
        table.add_column("Job Title", style="white")
        table.add_column("Location", style="white")
        table.add_column("Email", style="cyan")
        table.add_column("Type", width=10)
        table.add_column("Status", width=14)

        for idx, rec in enumerate(records, start=1):
            table.add_row(
                str(idx),
                rec.get("recruiter_name", ""),
                rec.get("company", ""),
                rec.get("job_title", ""),
                rec.get("location", ""),
                rec.get("email", ""),
                rec.get("employment_type", ""),
                rec.get("status", ""),
            )
        self.console.print(table)

    def handle_recruiter_details(self) -> None:
        """Run the View Recruiter Details submenu (Option 4)."""
        valid = [key for key, _ in RECRUITER_SUBMENU_ITEMS]
        while True:
            table = Table(title="Recruiter Data Management", show_header=True, header_style="bold cyan", border_style="blue")
            table.add_column("Option", justify="right", style="bold cyan", width=8)
            table.add_column("Action", style="white")
            for key, label in RECRUITER_SUBMENU_ITEMS:
                table.add_row(key, label)
            self.console.print(table)

            choice = validate_menu_choice(self._ask("Recruiter Menu choice (0-8)", default=""), valid)
            if choice is None:
                self.console.print("[bold red]Invalid input.[/bold red] Please enter 0-8.")
                self._pause_for_menu()
                continue
            if choice == "0":
                return

            records = load_recruiters(self.recruiters_csv)
            if choice == "1":
                self._render_recruiter_table(records, title=f"All Recruiters ({len(records)})")
            elif choice == "2":
                q = self._ask("Search text (name, company, email, role, skill)", default="")
                matched = filter_recruiters(records, query=q)
                self._render_recruiter_table(matched, title=f"Search Results ({len(matched)})")
            elif choice == "3":
                self._render_recruiter_table(records)
                if records:
                    idx_raw = self._ask(f"Enter record # (1-{len(records)})", default="1").strip()
                    try:
                        idx = int(idx_raw) - 1
                        rec = records[idx]
                        detail = Table(title="Recruiter Record Details", show_header=False, border_style="cyan")
                        detail.add_column("Field", style="bold cyan")
                        detail.add_column("Value", style="white")
                        for k, v in rec.items():
                            detail.add_row(k, str(v))
                        self.console.print(detail)
                    except (ValueError, IndexError):
                        self.console.print("[red]Invalid record number.[/red]")
            elif choice == "4":
                role_q = self._ask("Filter by Job Role", default="")
                matched = filter_recruiters(records, role=role_q)
                self._render_recruiter_table(matched, title=f"Role Filter: {role_q} ({len(matched)})")
            elif choice == "5":
                loc_q = self._ask("Filter by Location", default="")
                matched = filter_recruiters(records, location=loc_q)
                self._render_recruiter_table(matched, title=f"Location Filter: {loc_q} ({len(matched)})")
            elif choice == "6":
                ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
                out = export_recruiters_csv(records, self.reports_dir / f"recruiters_export_{ts}.csv")
                self.console.print(Panel(f"[green]Exported {len(records)} record(s) to:[/green] {out}", border_style="green"))
            elif choice == "7":
                ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
                out = export_recruiters_excel(records, self.reports_dir / f"recruiters_export_{ts}.xlsx")
                self.console.print(Panel(f"[green]Exported {len(records)} record(s) to:[/green] {out}", border_style="green"))
            elif choice == "8":
                if not self.last_rejected_posts:
                    self.console.print(Panel("No rejected posts recorded in this session yet. Run Option 3 first.", border_style="yellow"))
                else:
                    rtable = Table(title=f"Rejected Posts ({len(self.last_rejected_posts)})", show_header=True, header_style="bold yellow")
                    rtable.add_column("Job Title", style="white")
                    rtable.add_column("Location", style="white")
                    rtable.add_column("Rejection Reason", style="yellow")
                    for item in self.last_rejected_posts:
                        rtable.add_row(
                            str(item.post.get("job_title", "")),
                            str(item.post.get("location", "")),
                            item.reason,
                        )
                    self.console.print(rtable)

            self._pause_for_menu()

    # ------------------------------------------------------------------
    # Tools 1: Email Management Submenu
    # ------------------------------------------------------------------

    def handle_email_management(self) -> None:
        """Run the Email Management submenu (Tools 1)."""
        valid = [key for key, _ in EMAIL_SUBMENU_ITEMS]
        while True:
            table = Table(title="Email Management", show_header=True, header_style="bold cyan", border_style="blue")
            table.add_column("Option", justify="right", style="bold cyan", width=8)
            table.add_column("Action", style="white")
            for key, label in EMAIL_SUBMENU_ITEMS:
                table.add_row(key, label)
            self.console.print(table)

            choice = validate_menu_choice(self._ask("Email Menu choice (0-6)", default=""), valid)
            if choice is None:
                self.console.print("[bold red]Invalid input.[/bold red] Please enter 0-6.")
                self._pause_for_menu()
                continue
            if choice == "0":
                return

            active, err = self._get_active_candidate_safe()
            records = load_recruiters(self.recruiters_csv)
            pending = [r for r in records if r.get("status") == "pending"]

            if choice == "1":
                if err or active is None:
                    self.console.print(Panel(err or "Select an active candidate first.", border_style="red"))
                elif not pending:
                    self.console.print(Panel("No pending recruiters with valid emails. Run Option 3 first.", border_style="yellow"))
                else:
                    rendered = render_personalized_email(active, pending[0])
                    self.console.print(
                        Panel(
                            f"[bold cyan]To:[/bold cyan] {rendered.recruiter_email}\n"
                            f"[bold cyan]Subject:[/bold cyan] {rendered.subject}\n"
                            f"[bold cyan]Attachment:[/bold cyan] {rendered.attachment_status}\n\n"
                            f"{rendered.body_text}",
                            title="Email Preview (Offline)",
                            border_style="cyan",
                        )
                    )
            elif choice == "2":
                if err or active is None:
                    self.console.print(Panel(err or "Select an active candidate first.", border_style="red"))
                elif not pending:
                    self.console.print(Panel("No pending recruiters available.", border_style="yellow"))
                else:
                    res = generate_eml_previews(
                        active,
                        pending,
                        config=self.config,
                        output_dir=self.email_previews_dir,
                        history_csv=self.history_csv,
                    )
                    self.console.print(
                        Panel(
                            f"[green]Generated {res.previews_generated} .eml file(s)[/green] in {self.email_previews_dir}\n"
                            f"Skipped duplicates: {res.skipped_duplicates} | Daily limit skipped: {res.skipped_limit}\n"
                            "[dim]Note: Offline .eml previews are NOT counted as delivered emails.[/dim]",
                            border_style="green",
                        )
                    )
            elif choice == "3":
                history = load_email_history(self.history_csv)
                if not history:
                    self.console.print(Panel("No email dispatch history recorded yet.", border_style="yellow"))
                else:
                    htable = Table(title=f"Email Sent History ({len(history)})", show_header=True, header_style="bold cyan")
                    htable.add_column("Candidate")
                    htable.add_column("Recipient")
                    htable.add_column("Subject")
                    htable.add_column("Sent At")
                    htable.add_column("Status")
                    for row in history:
                        htable.add_row(
                            row.get("candidate_name", ""),
                            row.get("recruiter_email", ""),
                            row.get("subject", ""),
                            row.get("sent_at", ""),
                            row.get("status", ""),
                        )
                    self.console.print(htable)
            elif choice == "4":
                smtp_ok, smtp_msg = validate_smtp_config(self.config)
                body = (
                    f"SMTP Status: {'[green]Ready[/green]' if smtp_ok else '[yellow]Not Configured[/yellow]'} — {smtp_msg}\n"
                    f"Test Mode: {self.config.test_mode} | Live Email Enabled: {self.config.live_email_enabled}\n"
                    f"Test Recipient: {self.config.test_recipient_email or '(not set)'}\n"
                    f"Daily Limit: {self.config.daily_email_limit}"
                )
                self.console.print(Panel(body, title="Email Configuration Validation", border_style="cyan"))
            elif choice == "5":
                if err or active is None:
                    self.console.print(Panel(err or "Select an active candidate first.", border_style="red"))
                else:
                    sample_rec = pending[0] if pending else {
                        "recruiter_name": "Test Recruiter",
                        "job_title": active.target_roles[0] if active.target_roles else "Java Developer",
                        "location": "United States",
                        "email": self.config.test_recipient_email or "test@example.com",
                    }
                    prep_ok, prep_msg, test_rendered, masked_recip = prepare_controlled_test_email(
                        active,
                        sample_rec,
                        config=self.config,
                    )
                    if not prep_ok or test_rendered is None:
                        self.console.print(Panel(prep_msg, title="Controlled SMTP Test", border_style="yellow"))
                    else:
                        self.console.print(
                            Panel(
                                f"[bold cyan]Recipient (Masked):[/bold cyan] {masked_recip}\n"
                                f"[bold cyan]Subject:[/bold cyan] {test_rendered.subject}\n"
                                f"[bold cyan]Attachment:[/bold cyan] {test_rendered.attachment_status}\n\n"
                                f"{test_rendered.body_text}",
                                title="Controlled Test Email Preview",
                                border_style="cyan",
                            )
                        )
                        confirm_str = self._ask(
                            "Type SEND TEST to dispatch this single test email (or anything else to cancel)",
                            default="cancel",
                        ).strip()
                        ok, msg = send_controlled_test_email(
                            active,
                            sample_rec,
                            config=self.config,
                            confirmation_text=confirm_str,
                            history_csv=self.history_csv,
                        )
                        self.console.print(Panel(msg, title="SMTP Result", border_style="green" if ok else "yellow"))
            elif choice == "6":
                self._render_recruiter_table(pending, title=f"Pending Emails ({len(pending)})")

            self._pause_for_menu()

    # ------------------------------------------------------------------
    # Option 5: View Latest Report
    # ------------------------------------------------------------------

    def handle_view_latest_report(self) -> None:
        """Display latest HTML report path and optionally open it in the browser."""
        latest = find_latest_report(self.reports_dir)
        if latest is None:
            self.console.print(
                Panel("No pipeline reports found yet. Run Option 3 to generate a report.", border_style="yellow")
            )
            return

        self.console.print(
            Panel(
                f"[bold green]Latest Execution Report:[/bold green] {latest}\n"
                "This standalone HTML report works offline in any browser.",
                title="Execution Report",
                border_style="green",
            )
        )
        open_choice = self._ask("Open report in default browser? (y/n)", default="n").strip().lower()
        if open_choice in {"y", "yes"}:
            webbrowser.open(latest.resolve().as_uri())

    # ------------------------------------------------------------------
    # Tools 5: Run Complete Recruitment Pipeline (12 Steps)
    # ------------------------------------------------------------------

    def run_complete_pipeline(
        self,
        *,
        auto_generate_previews: bool | None = None,
        presentation_mode: bool | None = None,
    ) -> PipelineReportData | None:
        """Execute the 12-step end-to-end offline recruitment pipeline."""
        start_time = time.perf_counter()
        if presentation_mode is None and self._input_fn is None:
            pres_raw = self._ask("Enable Presentation Mode (pause between stages)? (y/n)", default="n").strip().lower()
            self.presentation_mode = pres_raw in {"y", "yes"}
        elif presentation_mode is not None:
            self.presentation_mode = presentation_mode

        self.console.print(Panel("[bold cyan]Starting 12-Step Complete Recruitment Pipeline[/bold cyan]", border_style="cyan"))

        # STEP 1: Validate active candidate and resume
        self.console.print("[blue][STEP 1/12][/blue] Validating active candidate and resume...")
        active, err = self._get_active_candidate_safe()
        if err or active is None:
            self.console.print(Panel(err or "No active candidate selected.", border_style="red"))
            return None
        resume_info = get_resume_info(active.resume_path)
        self.console.print(
            f"[green]Candidate:[/green] {active.full_name} ({'DEMO' if active.is_demo else 'LIVE'}) | "
            f"[green]Resume:[/green] {resume_info.status_message}"
        )
        self._presentation_pause("Step 1 (Candidate & Resume)")

        # STEP 2: Validate data provider
        self.console.print("[blue][STEP 2/12][/blue] Validating data provider...")
        data_mode = self.config.linkedin_data_mode
        provider = get_post_provider(data_mode, auth_manager=self.auth_manager, csv_path=self.recruiters_csv)
        prov_ok, prov_msg = provider.check_availability()
        if not prov_ok:
            self.console.print(Panel(prov_msg, title="Data Provider Unavailable", border_style="red"))
            return None
        self.console.print(f"[green]Provider Ready:[/green] {provider.name} — {prov_msg}")

        # STEP 3: Show search configuration
        self.console.print("[blue][STEP 3/12][/blue] Displaying candidate search configuration...")
        sc = active.get_search_config()
        self.console.print(
            f"Roles: {', '.join(active.target_roles)} | Country: {sc.country} | "
            f"Range: {sc.time_range} | Employment: {sc.employment_type} | Max/Role: {sc.max_posts_per_role}"
        )
        self._presentation_pause("Step 3 (Search Configuration)")

        # STEP 4 & STEP 5: Load recruitment posts & apply job filters
        self.console.print("[blue][STEP 4-5/12][/blue] Loading recruitment posts and applying filters...")
        with Progress(SpinnerColumn(), TextColumn("[progress.description]{task.description}"), console=self.console, transient=True) as progress:
            progress.add_task("Filtering posts...", total=None)
            search_res = search_and_filter_posts(active, data_mode=data_mode, provider=provider, console=self.console)
        self.last_search_result = search_res
        self.last_rejected_posts = search_res.rejected_posts
        self._presentation_pause("Step 5 (Job Filtering)")

        # STEP 6 & STEP 7 & STEP 8: Extract recruiter info, deduplicate, save CSV
        self.console.print("[blue][STEP 6-8/12][/blue] Extracting recruiters, deduplicating, and saving CSV...")
        existing_map = self._existing_recruiters_map(active.candidate_id, data_mode)
        ext_res = extract_recruiter_records(
            search_res.accepted_posts,
            active,
            data_source=data_mode,
            console=self.console,
            existing_records_by_email=existing_map,
        )
        saved_new = save_recruiters_to_csv(ext_res.records, csv_path=self.recruiters_csv)
        self._print_extraction_summary(ext_res, saved_new)
        self._presentation_pause("Step 8 (Extraction & CSV Storage)")

        # STEP 9: Display eligible recruiters for review (includes previously saved unique recruiters)
        self.console.print("[blue][STEP 9/12][/blue] Reviewing eligible recruiters...")
        eligible_for_email = ext_res.eligible_records
        self._render_recruiter_table(eligible_for_email, title=f"Eligible Unique Recruiters ({len(eligible_for_email)})")

        # STEP 10 & STEP 11: Ask whether to generate email previews & generate .eml files
        self.console.print("[blue][STEP 10-11/12][/blue] Offline email preview generation...")
        if auto_generate_previews is None:
            gen_raw = self._ask("Generate personalized offline .eml email previews with resume attached? (y/n)", default="y").strip().lower()
            do_previews = gen_raw in {"y", "yes", "true", "1"}
        else:
            do_previews = auto_generate_previews

        email_res = (
            generate_eml_previews(
                active,
                eligible_for_email,
                config=self.config,
                output_dir=self.email_previews_dir,
                history_csv=self.history_csv,
            )
            if do_previews and eligible_for_email
            else None
        )
        if email_res:
            self.console.print(
                f"[green]Generated {email_res.previews_generated} .eml preview(s)[/green] in {self.email_previews_dir}"
            )
        self._presentation_pause("Step 11 (Email Previews)")

        # STEP 12: Generate final execution report
        self.console.print("[blue][STEP 12/12][/blue] Generating final execution report...")
        elapsed = time.perf_counter() - start_time
        report_data = PipelineReportData(
            candidate_name=active.full_name,
            candidate_id=active.candidate_id,
            data_source=data_mode,
            is_demo_mode=(data_mode == "demo" or active.is_demo),
            executed_at=datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
            execution_seconds=elapsed,
            total_posts_loaded=search_res.stats.total_loaded,
            posts_within_24h=search_res.stats.within_time_range,
            relevant_job_posts=search_res.stats.relevant_roles,
            us_based_jobs=search_res.stats.us_based,
            c2c_eligible_jobs=search_res.stats.c2c_eligible,
            rejected_posts=search_res.stats.rejected_count,
            duplicate_posts=search_res.stats.duplicate_count,
            recruiter_emails_extracted=ext_res.stats.emails_extracted,
            unique_recruiters=ext_res.stats.unique_recruiters,
            newly_saved_recruiters=saved_new,
            previously_saved_recruiters=ext_res.stats.previously_saved_recruiters,
            missing_email_records=ext_res.stats.missing_emails,
            email_previews_generated=email_res.previews_generated if email_res else 0,
            actual_emails_sent=0,
            failed_operations=email_res.failed_count if email_res else 0,
            rejection_breakdown=search_res.stats.rejection_breakdown,
            recruiters=eligible_for_email,
            eml_files=[str(p) for p in email_res.eml_paths] if email_res else [],
            rejected_posts_detail=[{"post": r.post, "reason": r.reason} for r in search_res.rejected_posts],
            candidate_skills=list(active.technical_skills),
            candidate_resume_path=active.resume_path,
            followup_days=self.config.followup_days,
        )
        render_terminal_summary(self.console, report_data)
        html_path = generate_html_report(
            report_data,
            reports_dir=self.reports_dir,
            candidate=active,
            history_csv=self.history_csv,
            recruiters_csv=self.recruiters_csv,
        )
        self.console.print(Panel(f"[bold green]HTML Report saved:[/bold green] {html_path}", border_style="green"))
        return report_data

    # ------------------------------------------------------------------
    # Option 2: LinkedIn Assisted Search (Manual Browser Workflow)
    # ------------------------------------------------------------------

    @staticmethod
    def _copy_to_clipboard(text: str) -> tuple[bool, str]:
        """Copy text to system clipboard on Windows using clip.exe."""
        if sys.platform == "win32":
            try:
                subprocess.run(["clip"], input=text, text=True, check=True)
                return True, "Search query copied to Windows clipboard."
            except Exception as exc:
                return False, f"Clipboard copy unavailable: {exc}"
        return False, "Clipboard copy is only configured for Windows."

    def _prompt_search_mode(self, role: str, sc: Any) -> tuple[str, str]:
        """Display Broad / Recommended / Strict search modes and return (mode_name, query)."""
        mode_table = Table(title=f"Select LinkedIn Search Mode — {role}", show_header=True, header_style="bold cyan")
        mode_table.add_column("Option", justify="right", width=8)
        mode_table.add_column("Mode", style="bold white")
        mode_table.add_column("Generated Query", style="green")

        q_broad = build_search_query_by_mode(role, sc, mode="broad")
        q_rec = build_search_query_by_mode(role, sc, mode="recommended")
        q_strict = build_search_query_by_mode(role, sc, mode="strict")

        mode_table.add_row("1", "Broad Search", q_broad)
        mode_table.add_row("2", "Recommended Search (Default)", q_rec)
        mode_table.add_row("3", "Strict Search", q_strict)
        self.console.print(mode_table)

        choice = validate_menu_choice(self._ask("Choose search mode (1-3)", default="2"), ["1", "2", "3"]) or "2"
        mode_name = SEARCH_MODES[choice]
        query = build_search_query_by_mode(role, sc, mode=mode_name)
        return mode_name, query

    def handle_linkedin_assisted_search(self) -> None:
        """Option 2: Select search mode, build URL-encoded LinkedIn search link, and open single tab."""
        active, err = self._get_active_candidate_safe()
        if err or active is None:
            self.console.print(Panel(err or "Select an active candidate first.", border_style="red"))
            return

        sc = active.get_search_config()
        roles = active.target_roles or ["Java Developer"]
        table = Table(title="Target Roles for Assisted Search", show_header=True, header_style="bold cyan")
        table.add_column("#", justify="right", width=4)
        table.add_column("Role", style="white")
        for idx, role in enumerate(roles, start=1):
            table.add_row(str(idx), role)
        self.console.print(table)

        role_idx_raw = self._ask(f"Choose role number (1-{len(roles)})", default="1").strip()
        try:
            chosen_role = roles[max(0, min(len(roles) - 1, int(role_idx_raw) - 1))]
        except ValueError:
            chosen_role = roles[0]

        while True:
            self.console.print("[blue][SEARCH][/blue] Generating search query...")
            mode_name, generated_query = self._prompt_search_mode(chosen_role, sc)
            custom_query = self._ask(
                f"Search Query (Enter to keep or edit) [{generated_query}]",
                default=generated_query,
            ).strip() or generated_query

            ref_url = self._ask(
                "Optional working LinkedIn content search URL to use as template (Enter for default)",
                default="",
            ).strip()

            try:
                search_url, manual_checks = build_linkedin_search_url(
                    custom_query,
                    time_range=sc.time_range,
                    sort_by=sc.sort_preference,
                    reference_url=ref_url or None,
                )
            except ValueError as exc:
                self.console.print(f"[yellow]{exc} Using default URL parameters instead.[/yellow]")
                search_url, manual_checks = build_linkedin_search_url(
                    custom_query,
                    time_range=sc.time_range,
                    sort_by=sc.sort_preference,
                )

            checklist_text = "\n".join(f"  - {item}" for item in manual_checks)
            self.console.print(
                Panel(
                    f"[bold cyan]Mode:[/bold cyan] {mode_name.title()} Search\n"
                    f"[bold green]Query:[/bold green] {custom_query}\n"
                    f"[bold cyan]Preconfigured URL:[/bold cyan] {search_url}\n\n"
                    f"[bold yellow]Manual Verification Checklist (verify in LinkedIn UI):[/bold yellow]\n"
                    f"{checklist_text}\n\n"
                    "[dim]Negative keyword filtering runs in Python. Uses your existing browser session only.[/dim]",
                    title="LinkedIn Assisted Search",
                    border_style="cyan",
                )
            )

            open_ans = self._ask("Open preconfigured LinkedIn search in default browser? (y/n)", default="y").strip().lower()
            if open_ans in {"y", "yes"}:
                verified_url = validate_search_url(search_url)
                self.console.print("[blue][SEARCH][/blue] Opening LinkedIn search...")
                opened, launch_msg = launch_url_single_tab(
                    verified_url,
                    browser_opener=self.auth_manager.browser_opener,
                )
                self.console.print(f"[green]{launch_msg}[/green]" if opened else f"[yellow]{launch_msg}[/yellow]")

            retry_broader = self._ask(
                "Need a broader search due to insufficient results? (y/n)",
                default="n",
            ).strip().lower()
            if retry_broader not in {"y", "yes"}:
                break

    # ------------------------------------------------------------------
    # Simplified Data Import Helper & Option 3: Streamlined Demo Mode
    # ------------------------------------------------------------------

    def _read_multiline_input(self) -> str:
        """Read single or multiline authorized job descriptions until 'END' line."""
        if self._input_fn is not None:
            return self._input_fn("Paste authorized job description(s)")
        self.console.print(
            "[blue][INPUT][/blue] Paste authorized job description(s). "
            "Separate multiple jobs with '---' and type [bold]END[/bold] on a new line when done:"
        )
        lines: list[str] = []
        while True:
            line = input()
            if line.strip().upper() == "END":
                break
            lines.append(line)
        return "\n".join(lines)

    def _select_data_source_interactive(self) -> tuple[str, Any]:
        """Prompt user to choose Demo, File Import, Multiline Manual Input, or Authorized API."""
        table = Table(title="Select Input Data Source", show_header=True, header_style="bold cyan")
        table.add_column("Option", justify="right", width=8)
        table.add_column("Source", style="white")
        table.add_column("Label", style="yellow")
        table.add_row("1", "Built-in 32 Sample Posts (data/sample_posts.json)", "DEMO DATA")
        table.add_row("2", "Import Authorized File (CSV, Excel .xlsx, or JSON)", "IMPORTED DATA")
        table.add_row("3", "Paste Multiline Authorized Job Description(s)", "MANUAL INPUT")
        table.add_row("4", "Authorized LinkedIn API (when permissions available)", "AUTHORIZED API")
        self.console.print(table)

        choice = validate_menu_choice(self._ask("Choose data source (1-4)", default="1"), ["1", "2", "3", "4"]) or "1"
        if choice == "1":
            return "demo", get_post_provider("demo")

        if choice == "2":
            path_str = self._ask("Enter path to .csv, .xlsx, or .json file", default="").strip()
            if not path_str:
                self.console.print("[yellow]No file provided; falling back to DEMO DATA.[/yellow]")
                return "demo", get_post_provider("demo")
            try:
                posts = import_authorized_posts(Path(path_str))
                return "imported", ImportedPostProvider(posts, source_mode="imported")
            except Exception as exc:
                self.console.print(f"[red]Import failed ({exc}); falling back to DEMO DATA.[/red]")
                return "demo", get_post_provider("demo")

        if choice == "4":
            return "linkedin", get_post_provider("linkedin", auth_manager=self.auth_manager)

        from job_importer import review_manual_posts
        self.console.print("Paste posts with Title, Location, Posted (e.g. 2h), and contract type. Separate with --- and finish with END.")
        records, held = review_manual_posts(self._read_multiline_input())
        for reason in held:
            self.console.print(reason, markup=False)
        self.console.print(f"Manual input: {len(records)} ready for filtering, {len(held)} held or excluded.")
        return "manual", ImportedPostProvider(records, source_mode="manual")

    def _demo_step_nav(self, step_num: int, total_steps: int = 9) -> str:
        """Navigation prompt between Demonstration Mode steps: next, back, or exit."""
        raw = self._ask(
            f"[Step {step_num}/{total_steps}] Press Enter for Next, 'b' for Back, 'e' to Exit",
            default="",
        ).strip().lower()
        if raw in {"e", "exit", "0"}:
            return "exit"
        if raw in {"b", "back"}:
            return "back"
        return "next"

    def handle_internship_demo_mode(self) -> None:
        """Option 3: Streamlined 9-step Internship Demonstration Mode."""
        active, err = self._get_active_candidate_safe()
        if err or active is None:
            self.console.print(Panel(err or "Select an active candidate first.", border_style="red"))
            return

        data_mode = self.config.linkedin_data_mode
        provider = get_post_provider(data_mode, auth_manager=self.auth_manager, csv_path=self.recruiters_csv)
        search_res: SearchRunResult | None = None
        ext_res: Any = None
        saved_new_count = 0
        extracted_records: list[dict[str, str]] = []
        eml_paths: list[Path] = []
        generated_query = ""
        search_url = ""
        start_time = time.perf_counter()

        step = 1
        while 1 <= step <= 9:
            source_label = get_data_source_label(data_mode)
            self.console.print(
                Panel(
                    f"[bold cyan]INTERNSHIP DEMONSTRATION MODE — STEP {step}/9[/bold cyan] | "
                    f"Data Source: [bold yellow]{source_label}[/bold yellow]",
                    border_style="cyan",
                )
            )

            if step == 1:
                self._view_active_candidate()
            elif step == 2:
                self.console.print("[blue][SEARCH][/blue] Generating search query...")
                sc = active.get_search_config()
                primary_role = active.target_roles[0] if active.target_roles else "Java Developer"
                mode_name, generated_query = self._prompt_search_mode(primary_role, sc)
                ref_url = self._ask(
                    "Optional working LinkedIn content search URL template (Enter for default)",
                    default="",
                ).strip()
                try:
                    search_url, manual_checks = build_linkedin_search_url(
                        generated_query,
                        time_range=sc.time_range,
                        sort_by=sc.sort_preference,
                        reference_url=ref_url or None,
                    )
                except ValueError as exc:
                    self.console.print(f"[yellow]{exc} Using default URL parameters.[/yellow]")
                    search_url, manual_checks = build_linkedin_search_url(
                        generated_query,
                        time_range=sc.time_range,
                        sort_by=sc.sort_preference,
                    )
                self._preview_search_queries()
                self.console.print(
                    Panel(
                        f"[bold cyan]Selected Mode:[/bold cyan] {mode_name.title()} Search\n"
                        f"[bold green]Query:[/bold green] {generated_query}\n"
                        f"[bold cyan]Preconfigured URL:[/bold cyan] {search_url}",
                        border_style="cyan",
                    )
                )
            elif step == 3:
                if not search_url:
                    sc = active.get_search_config()
                    generated_query = build_search_query_by_mode(active.target_roles[0], sc, mode="recommended")
                    search_url, _ = build_linkedin_search_url(generated_query, time_range=sc.time_range, sort_by=sc.sort_preference)
                open_ans = self._ask("Open preconfigured LinkedIn search in browser? (y/n)", default="n").strip().lower()
                if open_ans in {"y", "yes"}:
                    verified_url = validate_search_url(search_url)
                    self.console.print("[blue][SEARCH][/blue] Opening LinkedIn search...")
                    opened, launch_msg = launch_url_single_tab(
                        verified_url,
                        browser_opener=self.auth_manager.browser_opener,
                    )
                    self.console.print(f"[green]{launch_msg}[/green]" if opened else f"[yellow]{launch_msg}[/yellow]")
                else:
                    self.console.print("[dim]Skipped browser launch.[/dim]")
            elif step == 4:
                extracted_records, eml_paths, ext_res, search_res, saved_new_count = [], [], None, None, 0
                data_mode, provider = self._select_data_source_interactive()
                if getattr(self,'browser_posts',''):
                    provider.name='LinkedIn posts'
                if data_mode == "manual" and not provider.check_availability()[0]:
                    self.console.print("Empty input. No new report created.")
                    return
                ok, msg = provider.check_availability()
                if getattr(self,"feed_text",None): msg="Company feed received. Review only."
                self.console.print(Panel(msg, title=f"Selected: {source_label}", border_style="green" if ok else "yellow"))
            elif step == 5:
                self.console.print("[blue][FILTER][/blue] Validating job requirements...")
                search_res = search_and_filter_posts(active, data_mode=data_mode, provider=provider, console=self.console)
                self.last_search_result = search_res
                self.last_rejected_posts = search_res.rejected_posts
                if search_res.available:
                    self.console.print("[blue][EXTRACT][/blue] Extracting recruiter information...")
                    existing_map = self._existing_recruiters_map(active.candidate_id, data_mode)
                    ext_res = extract_recruiter_records(
                        search_res.accepted_posts,
                        active,
                        data_source=data_mode,
                        console=self.console,
                        existing_records_by_email=existing_map,
                    )
                    extracted_records = ext_res.eligible_records
                    self.console.print("[blue][DATABASE][/blue] Saving eligible recruiters...")
                    saved_new_count = save_recruiters_to_csv(ext_res.records, csv_path=self.recruiters_csv)
            elif step == 6:
                if ext_res is not None:
                    self._print_extraction_summary(ext_res, saved_new_count)
                self._render_recruiter_table(extracted_records, title=f"Eligible Unique Recruiters ({len(extracted_records)})")
            elif step == 7:
                pending = [r for r in extracted_records if r.get("email") and r.get("email") != "Not Available"]
                if pending:
                    self.console.print("[blue][EMAIL][/blue] Generating personalized previews...")
                    rendered = render_personalized_email(active, pending[0])
                    self.console.print(
                        Panel(
                            f"To: {mask_email(rendered.recruiter_email)}\nSubject: {rendered.subject}\n"
                            f"Attachment: {rendered.attachment_status}\n\n{rendered.body_text}",
                            title="Personalized Email Preview",
                            border_style="cyan",
                        )
                    )
                    eml_res = generate_eml_previews(active, pending, config=self.config, output_dir=self.email_previews_dir, history_csv=self.history_csv)
                    eml_paths = eml_res.eml_paths
                    self.console.print(f"[green]Generated {eml_res.previews_generated} offline .eml preview(s).[/green]")
                else:
                    self.console.print("[yellow]No pending recruiters with valid emails for preview.[/yellow]")
            elif step == 8:
                export_source = extracted_records
                ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
                csv_out = export_recruiters_csv(export_source, self.reports_dir / f"run_export_{ts}.csv")
                xlsx_out = export_recruiters_excel(export_source, self.reports_dir / f"run_export_{ts}.xlsx")
                self.console.print(Panel(f"Exported {len(export_source)} eligible record(s):\nCSV: {csv_out}\nExcel: {xlsx_out}", title="Exports Created", border_style="green"))
            elif step == 9:
                self.console.print("[blue][REPORT][/blue] Generating analytics dashboard...")
                elapsed = time.perf_counter() - start_time
                stats = search_res.stats if search_res else None
                report_data = PipelineReportData(
                    candidate_name=active.full_name,
                    candidate_id=active.candidate_id,
                    data_source=data_mode,
                    is_demo_mode=(data_mode == "demo" or active.is_demo),
                    executed_at=datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
                    execution_seconds=elapsed,
                    total_posts_loaded=stats.total_loaded if stats else 0,
                    posts_within_24h=stats.within_time_range if stats else 0,
                    relevant_job_posts=stats.relevant_roles if stats else 0,
                    us_based_jobs=stats.us_based if stats else 0,
                    c2c_eligible_jobs=stats.c2c_eligible if stats else 0,
                    rejected_posts=stats.rejected_count if stats else 0,
                    duplicate_posts=stats.duplicate_count if stats else 0,
                    recruiter_emails_extracted=ext_res.stats.emails_extracted if ext_res else len(extracted_records),
                    unique_recruiters=ext_res.stats.unique_recruiters if ext_res else len(extracted_records),
                    newly_saved_recruiters=saved_new_count,
                    previously_saved_recruiters=ext_res.stats.previously_saved_recruiters if ext_res else 0,
                    missing_email_records=ext_res.stats.missing_emails if ext_res else 0,
                    email_previews_generated=len(eml_paths),
                    actual_emails_sent=0,
                    failed_operations=0,
                    rejection_breakdown=stats.rejection_breakdown if stats else {},
                    recruiters=extracted_records,
                    eml_files=[str(p) for p in eml_paths],
                    rejected_posts_detail=[{"post": r.post, "reason": r.reason} for r in search_res.rejected_posts] if search_res else [],
                    candidate_skills=list(active.technical_skills),
                    candidate_resume_path=active.resume_path,
                    followup_days=self.config.followup_days,
                )
                render_terminal_summary(self.console, report_data)
                html_path = generate_html_report(
                    report_data,
                    reports_dir=self.reports_dir,
                    candidate=active,
                    history_csv=self.history_csv,
                    recruiters_csv=self.recruiters_csv,
                )
                self.console.print(Panel(f"[bold green]HTML Dashboard Ready:[/bold green] {html_path}", border_style="green"))

            nav = self._demo_step_nav(step)
            if nav == "exit":
                return
            if nav == "back":
                step = max(1, step - 1)
            else:
                step += 1

    def handle_diagnostics(self) -> None:
        """Run and display system diagnostics."""
        results = run_diagnostics(
            self.config,
            candidate_manager=self.candidate_manager,
            auth_manager=self.auth_manager,
        )
        render_diagnostics(self.console, results)

    def dispatch(self, choice: str) -> bool:
        """Execute a validated menu choice. Returns False to exit, True to continue."""
        handlers: dict[str, Callable[[], None]] = {
            "1": self.handle_candidate_management,
            "2": self.handle_linkedin_assisted_search,
            "3": self.handle_internship_demo_mode,
            "4": self.handle_recruiter_details,
            "5": self.handle_view_latest_report,
            "6": self.handle_tools,
        }

        if choice == "0":
            self.console.print("\n[bold cyan]Goodbye! Exiting C2C Recruitment Automation System.[/bold cyan]")
            logger.info("Application exited cleanly by user.")
            return False

        action = handlers.get(choice)
        if action is None:
            self.console.print("[bold red]Invalid option. Choose a listed option.[/bold red]")
            return True

        action()
        return True

    def run(self) -> int:
        """Run the interactive CLI loop."""
        ensure_required_directories()
        initialize_all_csvs(self.recruiters_csv.parent)
        create_demo_resume_docx(overwrite=False)
        logger.info("C2C Automation CLI started (TEST_MODE=%s).", self.config.test_mode)

        valid_choices = [key for key, _ in MENU_ITEMS]
        running = True
        while running:
            try:
                self.render_header()
                self.render_menu()
                raw_choice = self._ask("Choose an option", default="")
                choice = validate_menu_choice(raw_choice.upper(), valid_choices)
                if choice is None:
                    self.console.print(
                        "[bold red]Invalid input.[/bold red] Choose a listed option."
                    )
                    self._pause_for_menu()
                    continue

                running = self.dispatch(choice)
                if running:
                    self._pause_for_menu()
            except (KeyboardInterrupt, EOFError):
                self.console.print("\n[bold cyan]Interrupted. Exiting gracefully.[/bold cyan]")
                logger.info("Application interrupted and exited gracefully.")
                break

        return 0


def main(argv: list[str] | None = None) -> int:
    """Application entry point."""
    parser = argparse.ArgumentParser(
        description="C2C Recruitment & Outreach Automation System"
    )
    parser.add_argument(
        "--diagnostics",
        action="store_true",
        help="Run system diagnostics once and exit.",
    )
    parser.add_argument(
        "--run-pipeline",
        action="store_true",
        help="Run the complete 12-step offline pipeline once and exit.",
    )
    parser.add_argument("--full-menu", action="store_true")
    parser.add_argument("--sync",action="store_true",help="Check Gmail headers for replies and review due reminders")
    parser.add_argument("--feed",action="store_true",help="Import configured company JSON feed")
    parser.add_argument("--linkedin-mail",action="store_true",help="Read LinkedIn post notifications from Gmail. Review only.")
    args = parser.parse_args(argv)
    if args.linkedin_mail and any((args.sync,args.full_menu,args.run_pipeline,args.feed,args.diagnostics)):
        parser.error("Run --linkedin-mail by itself.")

    ensure_required_directories()
    initialize_all_csvs(RECRUITERS_CSV.parent)
    create_demo_resume_docx(overwrite=False)

    if args.diagnostics:
        console = Console()
        results = run_diagnostics()
        render_diagnostics(console, results)
        has_failures = any(r.status == "FAIL" for r in results)
        return 1 if has_failures else 0

    if args.run_pipeline:
        cli = RecruitmentCLI()
        report = cli.run_complete_pipeline(auto_generate_previews=True, presentation_mode=False)
        return 0 if report is not None else 1

    cli = RecruitmentCLI() if args.full_menu else SimpleCLI()
    if args.linkedin_mail:
        from linkedin_notifications import collect
        cli.notification_mode=True
        try:
            cli.feed_text=collect(cli.config)
        except Exception as e:
            cli.console.print("Gmail read failed ("+type(e).__name__+"). Check Gmail app password and IMAP access. No new report.")
            return 1
        if not cli.feed_text:
            cli.console.print("No qualifying single-post Java notifications in the past day. No new report. No demo data used.")
            return 0
        cli.console.print("LinkedIn email excerpts only. Review the source before applying.")
        cli.handle_internship_demo_mode()
        return 0
    if args.sync or args.feed:
        from outreach_dashboard import refresh,fetch_feed
        from followup_sender import send_followups
        import os
        candidate,err=cli._get_active_candidate_safe()
        if not candidate or err or args.full_menu or (args.sync and args.feed): return 1
        try:
            if args.sync:
                send_followups(cli,candidate)
                refresh(cli,candidate)
                return 0
            cli.feed_text=fetch_feed(os.getenv('C2C_FEED_URL',''),os.getenv('C2C_FEED_TOKEN',''),roles=candidate.target_roles)
            cli.handle_internship_demo_mode()
            return 0
        except Exception:
            cli.console.print("Action incomplete. Check feed, Gmail settings, connection or pending send lock. No automatic retry.")
            return 1
    return cli.run()



def extract_post_phones(raw):
    import re
    found={}
    for line in raw.splitlines():
        line=re.sub(r'https?://\S+|\S+@\S+',' ',line)
        label=re.search(r'(?i)\b(?:phone|mobile|call|whatsapp|contact|tel|cell|direct)\b|[📞☎📱]',line)
        for m in re.finditer(r'(?<![\w+])(?:(?:\+?91|\+?1)[ .-]*)?(?:\(\d{3}\)|\d{3})[ .-]*\d{3}[ .-]*\d{4}(?!\w)|(?<![\w+])(?:\+?91[ .-]*)?\d{5}[ .-]\d{5}(?!\w)',line):
            value=m.group()
            digits=re.sub(r'\D','',value)
            if not label and not value.startswith('+') and not re.fullmatch(r'(?:\(\d{3}\)|\d{3})[ .-]+\d{3}[ .-]+\d{4}',value):
                continue
            if len(digits)==12 and digits.startswith('91'):
                value='+91 '+digits[2:]
            elif len(digits)==11 and digits.startswith('1'):
                value='+1 '+digits[1:4]+'-'+digits[4:7]+'-'+digits[7:]
            elif len(digits)!=10 or value.startswith('+'):
                continue
            found.setdefault(digits,value)
    return list(found.values())

class SimpleCLI(RecruitmentCLI):
    notification_mode=False

    def _select_data_source_interactive(self):
        import re, unicodedata
        from job_importer import extract_fields_from_description,review_manual_posts
        from recruiter_extractor import detect_technical_skills
        from linkedin_scraper import is_us_location
        rows=[]
        raw=getattr(self,'browser_posts','') or getattr(self,'feed_text',None) or self._read_multiline_input()
        candidate,_=self._get_active_candidate_safe()
        def split_roles(body):
            body=unicodedata.normalize('NFKC',body).replace('**','')
            marks=list(re.finditer(r'(?m)^[ \t]*\d{1,2}[.)][ \t]+([^\n]+)\n(?=[ \t]*(?:Location|City|Experience)\s*:)',body,re.I))
            if len(marks)<2:
                yield body
                return
            head=body[:marks[0].start()]
            footer=re.search(r'(?im)^[^\w\n]*(?:how to apply|send your profiles|apply at|send resumes)\b',body[marks[-1].end():])
            end=marks[-1].end()+footer.start() if footer else len(body)
            tail=body[end:]
            self.console.print(f"Found {len(marks)} openings in one post. Each opening is evaluated separately.")
            for idx,m in enumerate(marks):
                pos=marks[idx+1].start() if idx+1<len(marks) else end
                yield 'Title: '+m[1].strip()+'\n'+head+'\n'+body[m.end():pos]+'\n'+tail
        for block in (part for source in re.split(r'(?m)^[ \t]*(?:---+|===+)[ \t]*$',raw) for part in split_roles(source)):
            text=unicodedata.normalize('NFKC',block).replace('**','').replace('#','').strip()
            text=re.sub(r'\[([^\]]+)\]\([^)]+\)',r'\1',text)
            phones=extract_post_phones(text)
            text=re.sub(r'(?m)^[^\w\n]+','',text).strip()
            if not text: continue
            def find(pattern):
                m=re.search(pattern,text,re.I|re.M)
                return m[1].strip() if m else ''
            company=find(r'^(?:company|client|organization)[ \t]*:[ \t]*([^\n]+)') or find(r'^at\s+([^,\n]{2,70}),\s*we\b')
            company=company or find(r'^([^|\n]{2,60} Technologies)\s*\|') or find(r'^([^\n]{2,60}?) is actively seeking\b')
            title=find(r'^(?:role|title|job title|position)[ \t]*:[ \t]*([^\n]+)') or find(r'\b((?:senior |sr\.? |lead )?(?:full[ -]stack |backend )?java (?:backend |full[ -]stack |spring boot |oms )?(?:developer|engineer)s?)\b')
            declared=find(r'^(?:hiring|now hiring|we are hiring|urgent hiring)[: -]+([^\n]+)')
            if declared and re.search(r'(?i)\b(?:qa|sdet|tester|test automation|quality assurance)\b',declared.split(' for ')[0]):
                title=declared.split(' for ')[0]
            location=find(r'^(?:location|city|where|job location)[ \t]*:[ \t]*([^\n]+)')
            if not location:
                m=re.search(r'\b([A-Z][a-z]+(?: [A-Z][a-z]+){0,2},\s*(?:[A-Z]{2}\b|[A-Z][a-z]+(?: [A-Z][a-z]+)?\b))',text)
                location=m[1] if m else find(r'\b(remote[ ,\-]+(?:usa|us|united states)|(?:pan[- ]|across )?india|canada|united kingdom|usa|united states)\b(?!\s+(?:team|client|company|customer|hours))')
            states='Alabama Alaska Arizona Arkansas California Colorado Connecticut Delaware Florida Georgia Hawaii Idaho Illinois Indiana Iowa Kansas Kentucky Louisiana Maine Maryland Massachusetts Michigan Minnesota Mississippi Missouri Montana Nebraska Nevada Ohio Oklahoma Oregon Pennsylvania Tennessee Texas Utah Vermont Virginia Washington Wisconsin Wyoming'.split()+['New York','New Jersey','New Mexico','New Hampshire','North Carolina','North Dakota','South Carolina','South Dakota','Rhode Island','West Virginia']
            if ',' in location and location.split(',')[-1].strip().title() in states:
                location+=', USA'
            from linkedin_scraper import bench_signal
            ad=bench_signal(text)
            negative=find(r'\b(no c2c|c2c not allowed|w-?2 only|full[- ]time only)\b')
            c2c=find(r'\b(c2c|corp[- ]to[- ]corp)\b')
            row=extract_fields_from_description(text)
            if getattr(self,'browser_posts',''):
                row['post_url']=find(r'^Source: (https://www\.linkedin\.com/feed/update/urn:li:activity:\d+/)')
            stamp=find(r'^(?:posted(?: at)?|date posted)[ \t]*:[ \t]*([^\n]+)') or find(r'^([0-9]{1,4}\s*(?:minutes?|mins?|m|hours?|hrs?|h|days?|d|weeks?|w))\b')
            if not stamp and not self.notification_mode:
                stamp=find(r'\b(\d+\s*(?:hours?|minutes?|days?|h|m|d)) ago\b')
            if not getattr(self,'browser_posts','') and not getattr(self,'feed_text',None) and not ad and not negative and title and (not location or not stamp or not c2c):
                if self._ask("Missing details. Add verified facts? (y/n)",default="n").strip().lower()=="y":
                    if not location: location=self._ask("Job location or Enter if unknown",default="").strip()
                    if not stamp and not self.notification_mode: stamp=self._ask("Post age (e.g. 2h) or Enter if unknown",default="").strip()
                    if not c2c and self._ask("Explicitly accepts C2C? (y/n)",default="n").strip().lower()=="y":
                        c2c="C2C"
                        text+="\nContract: C2C"
            skills=detect_technical_skills(text,title)
            for skill in ('Python','QA','Java','Software Testing'):
                if re.search(r'\b'+skill+r'\b',text,re.I) and skill.lower() not in [x.lower() for x in skills]:
                    skills.append(skill)
            if self.notification_mode:
                source=find(r'^Source: (https://[^\s]+)')
                row['post_url']=source
                if not re.search(r'(?m)^Posted: \d{4}-',text): stamp=''
            row.update(company=company,job_title=title or 'Unspecified',location=location,posted_at='',employment_type=negative or ('C2C' if c2c else 'Unknown'))
            reason=''
            if ad:
                reason='Recruitment advertisement / available candidates'
                if 'india' in location.lower(): reason+=' (India)'
            elif negative: reason='Contract excludes C2C'
            elif location and not is_us_location(location,'')[0]: reason='Non-US or unverified location'
            elif not (title and location and c2c and stamp):
                reason='Needs review - missing '+', '.join(k for k,v in [('role',title),('location',location),('C2C',c2c),('post age',stamp)] if not v)
            else:
                verified,_=review_manual_posts(f'Title: {title}\nLocation: {location}\nPosted: {stamp}\n{text}')
                if verified: row['posted_at']=verified[0]['posted_at']
                else: reason='Needs review - unverified date or contract'
            years=find(r'^experience:[ \t]*(\d{1,2})\s*\+?\s*(?:years?|yrs?)\b')
            if years and candidate and int(years)>float(candidate.years_of_experience or 0):
                reason=' | '.join(filter(None,[reason, f'Experience required {years} years, candidate {candidate.years_of_experience}']))
            self.console.print("Role: "+(title or "Unknown"),markup=False)
            if reason: row['_manual_exclusion']=reason
            from recruiter_extractor import extract_valid_emails
            row.update(_number=len(rows)+1,_skills=', '.join(skills),_years=years,
                       _phones=phones,_contacts=extract_valid_emails(text),_age=stamp,
                       _experience_gap=bool(years and candidate and int(years)>float(candidate.years_of_experience or 0)))
            rows.append(row)
            self.console.print(f"Post {len(rows)} | {company or 'Company unknown'} | {location or 'Location unknown'}\nRecruiter: {row.get('recruiter_name') or 'Unknown'} | Email: {row.get('email') or 'Unavailable'}\nPhone: {', '.join(phones) or 'Not provided'}\nSkills: {', '.join(skills) or 'Unknown'} | Age: {stamp or 'Unknown'}",markup=False)
            if reason: self.console.print('Excluded: '+reason+' | Email skipped',markup=False)
        self.openings=rows
        provider=ImportedPostProvider(rows,source_mode='manual')
        if getattr(self,'feed_text',None):
            provider.name='Company feed'
            for row in rows: row['data_source']='company_feed'
        return 'manual',provider

    def save_review(self, result, active):
        import csv,html
        from linkedin_scraper import matches_candidate_role
        accepted={r['_number'] for r in result.accepted_posts}
        reasons={r.post['_number']:r.reason for r in result.rejected_posts}
        review=[]
        contacts=set()
        for r in self.openings:
            num=r['_number']
            reason=reasons.get(num,'')
            eligible=num in accepted
            emails=r['_contacts']
            contacts.update(e.lower() for e in emails)
            role_ok,_=matches_candidate_role({'job_title':r['job_title']},active.target_roles)
            if eligible:
                status='Eligible' if emails else 'Missing email'
                reason='Passed configured filters' if emails else 'No valid email provided'
            elif not reason:
                status,reason='Not selected','Result limit'
            elif r['_experience_gap'] or not role_ok or not reason.startswith('Needs review'):
                status='Excluded'
                if not role_ok and r['job_title']!='Unspecified' and 'role' not in reason.lower():
                    reason+=' | Outside target roles'
            else:
                status='Needs review'
            review.append({'Opening':num,'Role':r['job_title'],'Company':r['company'],
                'Location':r['location'],'Recruiter':r['recruiter_name'],'Emails':', '.join(emails),'Phone':', '.join(r['_phones']),
                'Contract':r['employment_type'],'Years required':r['_years'],'Posted':r['_age'],
                'Skills':r['_skills'],'Decision':status,'Reason':reason,'Source':r.get('post_url','')})
        self.reports_dir.mkdir(parents=True,exist_ok=True)
        file=self.reports_dir / datetime.now(timezone.utc).strftime('opening_review_%Y%m%d_%H%M%S_%f.csv')
        def safe(value):
            value=str(value)
            return "'"+value if value.lstrip().startswith(('=','+','-','@')) else value
        with file.open('x',encoding='utf-8-sig',newline='') as out:
            writer=csv.writer(out)
            writer.writerow(review[0].keys())
            writer.writerows([safe(v) for v in row.values()] for row in review)
        summary=f"{len(review)} opening{'s' if len(review)!=1 else ''} | Unique email addresses: {len(contacts)} | Unique phones: {len({v for r in self.openings for v in r['_phones']})} | Passed filters: {len(accepted)}"
        self.console.print(summary,markup=False)
        self.console.print(f"Review only: {file}",markup=False)
        cols=['Role','Company','Location','Recruiter','Emails','Phone','Years required','Posted','Decision','Reason']
        if self.notification_mode or getattr(self,'browser_posts',''): cols.append('Source')
        heading=''.join('<th>'+c+'</th>' for c in cols)
        body=''.join('<tr>'+''.join('<td>'+html.escape(str(row[c] or 'Not provided'))+'</td>' for c in cols)+'</tr>' for row in review)
        self.review_html=f'<section style="overflow-x:auto;margin:18px 0"><h2>All openings</h2><p>{summary}</p><table style="min-width:1050px;overflow-wrap:anywhere"><thead><tr>{heading}</tr></thead><tbody>{body}</tbody></table></section>'

    def goal_action(self,choice,candidate):
        from outreach_dashboard import refresh
        if choice=='8':
            from browser_posts import run
            return run(self,candidate)
        if choice in ('1','4'):
            self.handle_internship_demo_mode(start=1 if choice=='1' else 4)
        elif choice=='2':
            mode,provider=self._select_data_source_interactive()
            if not provider.check_availability()[0]:
                self.console.print('No posts available.')
                return
            result=search_and_filter_posts(candidate,data_mode=mode,provider=provider,console=self.console)
            self.save_review(result,candidate)
            self.console.print('Filter review only. No email generated.')
        elif choice=='3':
            from resume_customizer import prepare_preview
            self.console.print('Paste a job description. Finish with END on a separate line.')
            text=self._read_multiline_input()
            if not text.strip(): return
            def approve(changes):
                for old,new in changes:
                    self.console.print(f'Original: {old}\\nProposed: {new}',markup=False)
                return self._ask('Type APPROVE to accept these edits',default='').strip()=='APPROVE'
            self.console.print('Gemini mode shares job and resume excerpts with Google. Offline mode stays local.')
            if self._ask('Customize a copy? (y/n)',default='n').lower()=='y':
                prepare_preview(candidate,{'job_description':text},Path(__file__).resolve().parent/'customized_resumes',self.console,approve=approve)
        elif choice=='5':
            from followup_sender import send_followups
            send_followups(self,candidate)
            refresh(self,candidate)
        elif choice=='6':
            from reply_only import sync
            sync(self.config,candidate,Path(self.history_csv))
            refresh(self,candidate)
        elif choice=='7':
            refresh(self,candidate)
            self.handle_view_latest_report()
        else: self.console.print('Choose 0 through 8.')

    def run(self):
        ensure_required_directories()
        initialize_all_csvs(self.recruiters_csv.parent)
        while True:
            try:
                candidate,err=self._get_active_candidate_safe()
                if not candidate or err:
                    self.console.print('Select an active candidate using main.py --full-menu.')
                    return 1
                menu=Table(title='C2C Recruitment',border_style='cyan')
                for label in ('Option','Goal','Action'): menu.add_column(label)
                for row in [
                    ('1','LinkedIn search','Full workflow | paste posts manually'),
                    ('2','Strict filtering','Check pasted posts only'),
                    ('3','AI resume customization','Paste a job description'),
                    ('4','Gmail outreach','Paste posts, filter and review email'),
                    ('5','Threaded follow-ups','Check replies and review due reminders'),
                    ('6','IMAP reply sync','Read-only Gmail check'),
                    ('7','Analytics reporting','Open latest dashboard'),
                    ('8','Run complete workflow','LinkedIn browser or saved HTML'),
                    ('0','Exit','')]: menu.add_row(*row)
                mode='Test inbox only' if self.config.test_mode and not self.config.live_email_enabled else 'Live review enabled' if self.config.live_email_enabled and not self.config.test_mode and not candidate.is_demo else 'Preview only'
                self.console.print(candidate.full_name+' | '+mode,markup=False)
                self.console.print(menu)
                choice=self._ask('Choose',default='0').strip()
                if choice=='0': return 0
                self.goal_action(choice,candidate)
            except (KeyboardInterrupt,EOFError):
                return 0
            except Exception as exc:
                self.console.print('Action incomplete ('+type(exc).__name__+'). Check input, settings and history before retrying.')

    def handle_internship_demo_mode(self,start=1) -> None:
        """Option 3: Streamlined 9-step Internship Demonstration Mode."""
        active, err = self._get_active_candidate_safe()
        if err or active is None:
            self.console.print(Panel(err or "Select an active candidate first.", border_style="red"))
            return

        data_mode = "manual"
        provider = None
        search_res: SearchRunResult | None = None
        ext_res: Any = None
        saved_new_count = 0
        live_count = test_count = send_failures = 0
        extracted_records: list[dict[str, str]] = []
        eml_paths: list[Path] = []
        generated_query = ""
        search_url = ""
        start_time = time.perf_counter()

        step = start
        while 1 <= step <= 9:
            source_label = 'LINKEDIN POSTS' if getattr(self,'browser_posts','') else "LINKEDIN EMAIL EXCERPTS"  if self.notification_mode else "COMPANY FEED" if getattr(self,"feed_text",None) else get_data_source_label(data_mode)
            self.console.print(
                Panel(
                    f"[bold cyan]RECRUITMENT — STEP {step}/9[/bold cyan] | "
                    f"Data Source: [bold yellow]{source_label}[/bold yellow]",
                    border_style="cyan",
                )
            )

            if step == 1:
                self.console.print(active.full_name, markup=False)
            elif step == 2:
                self.console.print("[blue][SEARCH][/blue] Generating search query...")
                sc = active.get_search_config()
                primary_role = active.target_roles[0] if active.target_roles else "Java Developer"
                mode_name = "recommended"
                generated_query = build_search_query_by_mode(primary_role,sc,mode=mode_name)
                ref_url = ""
                try:
                    search_url, manual_checks = build_linkedin_search_url(
                        generated_query,
                        time_range=sc.time_range,
                        sort_by=sc.sort_preference,
                        reference_url=ref_url or None,
                    )
                except ValueError as exc:
                    self.console.print(f"[yellow]{exc} Using default URL parameters.[/yellow]")
                    search_url, manual_checks = build_linkedin_search_url(
                        generated_query,
                        time_range=sc.time_range,
                        sort_by=sc.sort_preference,
                    )

                self.console.print(
                    Panel(
                        f"[bold cyan]Selected Mode:[/bold cyan] {mode_name.title()} Search\n"
                        f"[bold green]Query:[/bold green] {generated_query}\n"
                        f"[bold cyan]Preconfigured URL:[/bold cyan] {search_url}",
                        border_style="cyan",
                    )
                )
            elif step == 3:
                if not search_url:
                    sc = active.get_search_config()
                    generated_query = build_search_query_by_mode(active.target_roles[0], sc, mode="recommended")
                    search_url, _ = build_linkedin_search_url(generated_query, time_range=sc.time_range, sort_by=sc.sort_preference)
                open_ans = "n" if getattr(self,"feed_text",None) else self._ask("Open preconfigured LinkedIn search in browser? (y/n)", default="n").strip().lower()
                if open_ans in {"y", "yes"}:
                    verified_url = validate_search_url(search_url)
                    self.console.print("[blue][SEARCH][/blue] Opening LinkedIn search...")
                    opened, launch_msg = launch_url_single_tab(
                        verified_url,
                        browser_opener=self.auth_manager.browser_opener,
                    )
                    self.console.print(f"[green]{launch_msg}[/green]" if opened else f"[yellow]{launch_msg}[/yellow]")
                else:
                    self.console.print("[dim]Skipped browser launch.[/dim]")
            elif step == 4:
                extracted_records, eml_paths, ext_res, search_res, saved_new_count = [], [], None, None, 0
                data_mode, provider = self._select_data_source_interactive()
                if getattr(self,'browser_posts',''):
                    provider.name='LinkedIn posts'
                if data_mode == "manual" and not provider.check_availability()[0]:
                    self.console.print("Empty input. No new report created.")
                    return
                ok, msg = provider.check_availability()
                if getattr(self,"feed_text",None): msg=source_label+' received. Review only.'
                self.console.print(Panel(msg, title=f"Selected: {source_label}", border_style="green" if ok else "yellow"))
            elif step == 5:
                self.console.print("[blue][FILTER][/blue] Validating job requirements...")
                search_res = search_and_filter_posts(active, data_mode=data_mode, provider=provider, console=self.console)
                self.save_review(search_res,active)
                self.last_search_result = search_res
                self.last_rejected_posts = search_res.rejected_posts
                if search_res.available:
                    self.console.print("[blue][EXTRACT][/blue] Extracting recruiter information...")
                    if getattr(self,'feed_text',None): data_mode='linkedin_notification' if self.notification_mode else 'company_feed'
                    if getattr(self,'browser_posts',''): data_mode='linkedin_posts'
                    existing_map = dict.fromkeys(self._existing_recruiters_map(active.candidate_id, data_mode), {})
                    ext_res = extract_recruiter_records(
                        search_res.accepted_posts,
                        active,
                        data_source=data_mode,
                        console=self.console,
                        existing_records_by_email=existing_map,
                    )
                    extracted_records = ext_res.eligible_records
                    if not self.notification_mode: self.console.print("Saving eligible recruiters...")
                    if not self.notification_mode: saved_new_count = save_recruiters_to_csv(ext_res.records, csv_path=self.recruiters_csv)
            elif step == 6:
                if ext_res is not None and not self.notification_mode:
                    self._print_extraction_summary(ext_res, saved_new_count)
                self._render_recruiter_table(extracted_records, title=f"Eligible Unique Recruiters ({len(extracted_records)})")
            elif step == 7:
                pending = [r for r in extracted_records if r.get("email") and r.get("email") != "Not Available"]
                if self.notification_mode:
                    self.console.print("Notification review only. No email or resume generated.")
                elif pending:
                    self.console.print("[blue][EMAIL][/blue] Generating personalized previews...")
                    from resume_customizer import prepare_preview
                    def approve(edits):
                        for before,after in edits:
                            self.console.print(f"Original: {before}\nProposed: {after}",markup=False,highlight=False)
                        return self._ask("Type APPROVE after checking every fact, or Enter to keep original wording",default="").strip()=="APPROVE"
                    def tailor(rec):
                        return prepare_preview(active, rec, Path(__file__).resolve().parent / 'customized_resumes', self.console, approve=None if getattr(self,'feed_text',None) else approve)
                    from outreach_review import review
                    batch=[]
                    eml_res = generate_eml_previews(active, pending, config=self.config, output_dir=self.email_previews_dir, history_csv=self.history_csv, preview_attachment=tailor, review_batch=batch)
                    eml_paths = eml_res.eml_paths
                    if batch:
                        first=batch[0][1]
                        self.console.print(str(first['Subject'])+'\n'+first.get_body(preferencelist=('plain',)).get_content(), markup=False)
                    if not getattr(self,"feed_text",None): live_count,test_count,send_failures=review(self,active,batch)
                    self.console.print(f"SMTP accepted: {test_count} test, {live_count} recruiter. Errors: {send_failures}")
                    self.console.print(f"[green]Generated {eml_res.previews_generated} offline .eml preview(s).[/green]")
                else:
                    self.console.print("[yellow]No pending recruiters with valid emails for preview.[/yellow]")
            elif step == 8:
                if self.notification_mode:
                    self.console.print("Use the review CSV with post links. No records added to the outreach queue.")
                else:
                    export_source = [] if self.notification_mode else extracted_records
                    ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
                    csv_out = export_recruiters_csv(export_source, self.reports_dir / f"run_export_{ts}.csv")
                    xlsx_out = export_recruiters_excel(export_source, self.reports_dir / f"run_export_{ts}.xlsx")
                    self.console.print(Panel(f"Exported {len(export_source)} eligible record(s):\nCSV: {csv_out}\nExcel: {xlsx_out}", title="Exports Created", border_style="green"))
            elif step == 9:
                self.console.print("[blue][REPORT][/blue] Generating analytics dashboard...")
                elapsed = time.perf_counter() - start_time
                stats = search_res.stats if search_res else None
                report_data = PipelineReportData(
                    candidate_name=active.full_name,
                    candidate_id=active.candidate_id,
                    data_source=data_mode,
                    is_demo_mode=(data_mode == "demo" or active.is_demo),
                    executed_at=datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
                    execution_seconds=elapsed,
                    total_posts_loaded=stats.total_loaded if stats else 0,
                    posts_within_24h=stats.within_time_range if stats else 0,
                    relevant_job_posts=stats.relevant_roles if stats else 0,
                    us_based_jobs=stats.us_based if stats else 0,
                    c2c_eligible_jobs=stats.c2c_eligible if stats else 0,
                    rejected_posts=stats.rejected_count if stats else 0,
                    duplicate_posts=stats.duplicate_count if stats else 0,
                    recruiter_emails_extracted=ext_res.stats.emails_extracted if ext_res else len(extracted_records),
                    unique_recruiters=ext_res.stats.unique_recruiters if ext_res else len(extracted_records),
                    newly_saved_recruiters=saved_new_count,
                    previously_saved_recruiters=ext_res.stats.previously_saved_recruiters if ext_res else 0,
                    missing_email_records=ext_res.stats.missing_emails if ext_res else 0,
                    email_previews_generated=len(eml_paths),
                    actual_emails_sent=live_count,
                    failed_operations=send_failures,
                    rejection_breakdown=stats.rejection_breakdown if stats else {},
                    recruiters=extracted_records,
                    eml_files=[str(p) for p in eml_paths],
                    rejected_posts_detail=[{"post": r.post, "reason": r.reason} for r in search_res.rejected_posts] if search_res else [],
                    candidate_skills=list(active.technical_skills),
                    candidate_resume_path=active.resume_path,
                    followup_days=self.config.followup_days,
                )
                render_terminal_summary(self.console, report_data)
                html_path = generate_html_report(
                    report_data,
                    reports_dir=self.reports_dir,
                    candidate=active,
                    history_csv=self.history_csv,
                    recruiters_csv=self.recruiters_csv,
                )
                page=html_path.read_text(encoding="utf8").replace('Posts Loaded','Openings Loaded').replace('Unique Recruiters','Eligible Recruiters').replace('Rejected Posts','Filtered Out').replace('>Rejected<','>Filtered Out<')
                page=page.replace('>MANUAL<','>COMPANY FEED<' if getattr(self,'feed_text',None) else '>MANUAL<')
                page=page.replace('</header>',f'</header><p>Gmail accepted {test_count} test and {live_count} recruiter messages. Send errors: {send_failures}. Inbox delivery unconfirmed.</p>'+self.review_html,1)
                for dest in (html_path,self.reports_dir/'latest_report.html'):
                    dest.write_text(page,encoding='utf8')
                from outreach_dashboard import refresh
                refresh(self,active)
                html_path.write_text((self.reports_dir/'latest_report.html').read_text(encoding='utf8'),encoding='utf8')
                if self.notification_mode:
                    self.console.print("Review saved. Run main.py and choose 7 to view your report.")
                self.console.print(Panel(f"[bold green]HTML Dashboard Ready:[/bold green] {html_path}", border_style="green"))

            step += 1


if __name__ == "__main__":
    raise SystemExit(main())
