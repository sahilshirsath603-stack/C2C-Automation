"""Tests for the Rich CLI navigation, candidate submenu, invalid inputs, and diagnostics."""

from __future__ import annotations

from io import StringIO
from pathlib import Path

from rich.console import Console

import main as app_main
from candidate_manager import CandidateManager


def _make_cli(inputs: list[str], tmp_path: Path) -> tuple[app_main.RecruitmentCLI, StringIO]:
    buffer = StringIO()
    console = Console(file=buffer, force_terminal=False, width=100)
    iterator = iter(inputs)
    mgr = CandidateManager(storage_path=tmp_path / "candidates.json")
    cli = app_main.RecruitmentCLI(
        console=console,
        input_fn=lambda _: next(iterator),
        candidate_manager=mgr,
    )
    return cli, buffer


def test_cli_navigation_exit_immediately(tmp_path: Path) -> None:
    """Choosing 0 should exit cleanly with return code 0."""
    cli, buffer = _make_cli(["0"], tmp_path)
    exit_code = cli.run()
    assert exit_code == 0
    assert "Goodbye" in buffer.getvalue()


def test_cli_invalid_input_then_exit(tmp_path: Path) -> None:
    """Invalid menu inputs should show an error message and recover cleanly."""
    cli, buffer = _make_cli(["99", "invalid", "0"], tmp_path)
    exit_code = cli.run()
    assert exit_code == 0
    output = buffer.getvalue()
    assert "Invalid input" in output
    assert "Goodbye" in output


def test_cli_candidate_submenu_navigation_and_preview(tmp_path: Path) -> None:
    """Option 1 should open Candidate Management submenu and support viewing/previewing."""
    cli, buffer = _make_cli(["1", "99", "1", "6", "9", "0", "0"], tmp_path)
    exit_code = cli.run()
    assert exit_code == 0
    output = buffer.getvalue()
    assert "Candidate Management" in output
    assert "Demo Java Developer" in output
    assert "Search Query Previews" in output
    assert "Invalid input" in output


def test_cli_linkedin_submenu_navigation(tmp_path: Path) -> None:
    """Option 2 should open LinkedIn Connection Management submenu."""
    cli, buffer = _make_cli(["6", "2", "99", "2", "5", "0", "0"], tmp_path)
    exit_code = cli.run()
    assert exit_code == 0
    output = buffer.getvalue()
    assert "LinkedIn Connection Management" in output
    assert "LinkedIn Configuration Validation" in output
    assert "Invalid input" in output


def test_compact_menu(tmp_path):
    cli, buffer = _make_cli(["9","7","8","6","0","0"],tmp_path)
    assert cli.run() == 0
    output = buffer.getvalue()
    assert "Run Recruitment Automation" in output and "Run Configured Pipeline" in output
    assert output.count("Invalid input") == 3
    for label in ("Customize Resume","Check Replies","Send Follow-ups","Next Stage","Coming in the next stage"):
        assert label not in output


def test_cli_diagnostics_option_and_flag(tmp_path: Path) -> None:
    """Option 10 and --diagnostics flag should execute without crashing."""
    cli, buffer = _make_cli(["6", "4", "0"], tmp_path)
    assert cli.run() == 0
    output = buffer.getvalue()
    assert "System Diagnostics" in output
    assert "Python Version" in output
    assert "CSV Databases" in output
    assert "Candidate Store" in output

    assert app_main.main(["--diagnostics"]) == 0


def test_tools_email_route(tmp_path):
    cli, buf = _make_cli(["6","1","0","0"], tmp_path)
    cli.render_menu()
    assert "Email Management" not in buf.getvalue()
    assert cli.run()==0
    assert "Send Controlled Test Email" in buf.getvalue()
