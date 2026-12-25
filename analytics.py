"""Pipeline execution summary and standalone dark-themed HTML report generator."""

from __future__ import annotations

import html
import json
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from client_config import BASE_DIR, EMAIL_HISTORY_CSV, RECRUITERS_CSV, REPORTS_DIR
from dashboard_builder import build_dashboard_html
from utils.logger import get_logger

logger = get_logger("c2c_automation.analytics")


@dataclass
class PipelineReportData:
    """Actual statistics and records from a complete pipeline execution."""

    candidate_name: str
    candidate_id: str
    data_source: str
    is_demo_mode: bool
    executed_at: str
    execution_seconds: float
    total_posts_loaded: int = 0
    posts_within_24h: int = 0
    relevant_job_posts: int = 0
    us_based_jobs: int = 0
    c2c_eligible_jobs: int = 0
    rejected_posts: int = 0
    duplicate_posts: int = 0
    recruiter_emails_extracted: int = 0
    unique_recruiters: int = 0
    newly_saved_recruiters: int = 0
    previously_saved_recruiters: int = 0
    missing_email_records: int = 0
    email_previews_generated: int = 0
    actual_emails_sent: int = 0
    failed_operations: int = 0
    rejection_breakdown: dict[str, int] = field(default_factory=dict)
    recruiters: list[dict[str, Any]] = field(default_factory=list)
    eml_files: list[str] = field(default_factory=list)
    rejected_posts_detail: list[dict[str, Any]] = field(default_factory=list)
    candidate_skills: list[str] = field(default_factory=list)
    candidate_resume_path: str = ""
    followup_days: int = 3
    customized_resumes_meta: list[dict[str, Any]] = field(default_factory=list)


def render_terminal_summary(console: Console, data: PipelineReportData) -> None:
    """Render a professional Rich execution summary table and rejection breakdown."""
    demo_badge = " [bold yellow][DEMO MODE][/bold yellow]" if data.is_demo_mode else ""
    console.print(
        Panel(
            f"[bold cyan]Pipeline Execution Summary[/bold cyan]{demo_badge}\n"
            f"Candidate: [bold]{data.candidate_name}[/bold] | Data Source: {data.data_source.upper()} | "
            f"Executed: {data.executed_at} | Duration: {data.execution_seconds:.2f}s",
            border_style="cyan",
        )
    )

    stats_table = Table(title="Pipeline Statistics", show_header=True, header_style="bold cyan")
    stats_table.add_column("Metric", style="bold white")
    stats_table.add_column("Count", justify="right", style="bold green")

    rows = [
        ("Total Posts Loaded", str(data.total_posts_loaded)),
        ("Posts Within Last 24 Hours", str(data.posts_within_24h)),
        ("Relevant Job Posts", str(data.relevant_job_posts)),
        ("US-Based Jobs", str(data.us_based_jobs)),
        ("C2C Eligible Jobs", str(data.c2c_eligible_jobs)),
        ("Rejected Posts", str(data.rejected_posts)),
        ("Duplicate Posts", str(data.duplicate_posts)),
        ("Recruiter Emails Extracted", str(data.recruiter_emails_extracted)),
        ("Total Eligible Unique Recruiters", str(data.unique_recruiters)),
        ("Newly Saved Recruiters", str(data.newly_saved_recruiters)),
        ("Previously Saved Recruiters", str(data.previously_saved_recruiters)),
        ("Missing Email Records", str(data.missing_email_records)),
        ("Email Previews Generated (.eml)", str(data.email_previews_generated)),
        ("Actual Emails Sent", str(data.actual_emails_sent)),
        ("Failed Operations", str(data.failed_operations)),
        ("Total Execution Time", f"{data.execution_seconds:.2f}s"),
    ]
    for metric, val in rows:
        stats_table.add_row(metric, val)
    console.print(stats_table)

    if data.rejection_breakdown:
        rej_table = Table(title="Rejection Reason Breakdown", show_header=True, header_style="bold yellow")
        rej_table.add_column("Rejection Reason", style="white")
        rej_table.add_column("Count", justify="right", style="yellow")
        for reason, count in sorted(data.rejection_breakdown.items(), key=lambda item: item[1], reverse=True):
            rej_table.add_row(reason, str(count))
        console.print(rej_table)


def generate_html_report(
    data: PipelineReportData,
    output_path: Path | None = None,
    reports_dir: Path | None = None,
    *,
    candidate: Any = None,
    history_csv: Path | None = None,
    recruiters_csv: Path | None = None,
    root_dir: Path | None = None,
) -> Path:
    """Generate a standalone dark-themed SaaS HTML dashboard with zero backend dependencies."""
    target_dir = reports_dir or REPORTS_DIR
    target_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    target = output_path or (target_dir / f"pipeline_report_{ts}.html")

    # Persist run snapshot for outreach_dashboard.refresh()
    snapshot_path = target_dir / "latest_run_data.json"
    try:
        snapshot_path.write_text(json.dumps(asdict(data), ensure_ascii=False, default=str), encoding="utf-8")
    except OSError:
        pass

    resolved_root = root_dir or (target_dir.resolve().parent if target_dir.name == "reports" else BASE_DIR)
    html_content = build_dashboard_html(
        data,
        root_dir=resolved_root,
        history_csv=history_csv or EMAIL_HISTORY_CSV,
        reports_dir=target_dir,
        recruiters_csv=recruiters_csv or RECRUITERS_CSV,
        candidate=candidate,
    )

    target.write_text(html_content, encoding="utf-8")
    latest_path = target_dir / "latest_report.html"
    if target != latest_path:
        latest_path.write_text(html_content, encoding="utf-8")

    logger.info("Generated HTML report at %s", target.name)
    return target


def find_latest_report(reports_dir: Path | None = None) -> Path | None:
    """Return the most recent pipeline HTML report in reports/."""
    target_dir = reports_dir or REPORTS_DIR
    if not target_dir.exists():
        return None
    latest = target_dir / "latest_report.html"
    if latest.exists():
        return latest
    candidates = sorted(target_dir.glob("pipeline_report_*.html"), reverse=True)
    return candidates[0] if candidates else None
