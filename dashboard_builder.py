"""Offline SaaS-style Recruitment Analytics Dashboard builder.

Generates a self-contained dark-navy HTML/CSS/JS dashboard with interactive
sidebar navigation, SVG charts, search/filter/sort/pagination, resume comparison,
EML preview/download, privacy masking toggle, and CSV/Excel/PDF exports.
"""

from __future__ import annotations

import email
import html
import json
import re
from collections import Counter
from datetime import datetime, timedelta, timezone
from email.policy import default as email_policy
from pathlib import Path
from typing import Any
from urllib.parse import quote

from followup_sender import due
from gmail_sender import load_email_history, mask_email
from recruiter_extractor import detect_technical_skills, export_recruiters_excel, load_recruiters


def _safe_json_for_script(obj: Any) -> str:
    """Serialize data to JSON safe for embedding inside <script> tags."""
    raw = json.dumps(obj, ensure_ascii=False, default=str)
    return raw.replace("</", "<\\/").replace("<!--", "<\\!--")


def _extract_phone(text: str) -> str:
    """Extract a US-style phone number from text if present, else 'Not provided'."""
    match = re.search(r"(?:\+?1[\s.-]?)?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}", text or "")
    return match.group(0).strip() if match else "Not provided"


def _extract_experience(text: str) -> str:
    """Extract required years of experience if mentioned, else 'Not provided'."""
    match = re.search(r"(\d+\+?\s*(?:to\s*\d+\s*)?years?)", text or "", re.IGNORECASE)
    return match.group(1).strip() if match else "Not provided"


def _normalize_missing(val: Any) -> str:
    """Normalize empty or 'Not Available' values to 'Not provided'."""
    s = str(val or "").strip()
    if not s or s.lower() in {"not available", "none", "n/a", "null"}:
        return "Not provided"
    return s


def _collect_resumes(root_dir: Path, candidate: Any = None, meta_list: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    """Dynamically read resumes from resumes/, customized_resumes/, and verification/."""
    meta_by_name: dict[str, dict[str, Any]] = {}
    for item in (meta_list or []):
        if isinstance(item, dict) and item.get("filename"):
            meta_by_name[str(item["filename"])] = item

    def make_url(p: Path) -> str:
        resolved = p.resolve()
        try:
            rel = resolved.relative_to(root_dir.resolve()).as_posix()
            return "../" + quote(rel)
        except ValueError:
            return resolved.as_uri()

    def scan_folder(folder: Path, category: str) -> list[dict[str, Any]]:
        if not folder.exists():
            return []
        groups: dict[str, list[Path]] = {}
        for p in folder.iterdir():
            if p.is_file() and p.suffix.lower() in {".pdf", ".docx"}:
                groups.setdefault(p.stem, []).append(p)
        items: list[dict[str, Any]] = []
        for stem, paths in groups.items():
            paths_sorted = sorted(paths, key=lambda x: x.suffix.lower(), reverse=True)
            pdf_path = next((p for p in paths_sorted if p.suffix.lower() == ".pdf"), None)
            docx_path = next((p for p in paths_sorted if p.suffix.lower() == ".docx"), None)
            latest_mtime = max(p.stat().st_mtime for p in paths_sorted)
            gen_dt = datetime.fromtimestamp(latest_mtime).strftime("%Y-%m-%d %H:%M")

            # Read verified metadata only if recorded in sidecar JSON or meta_list
            meta: dict[str, Any] = {}
            for candidate_name in (f"{stem}.json", f"{stem}.meta.json"):
                sidecar = folder / candidate_name
                if sidecar.is_file():
                    try:
                        loaded = json.loads(sidecar.read_text(encoding="utf-8"))
                        if isinstance(loaded, dict):
                            meta = loaded
                    except (OSError, json.JSONDecodeError):
                        pass
            for p in paths_sorted:
                if p.name in meta_by_name:
                    meta = {**meta, **meta_by_name[p.name]}

            text_preview = ""
            if docx_path and docx_path.exists():
                try:
                    from docx import Document

                    doc = Document(str(docx_path))
                    text_preview = "\n".join(para.text for para in doc.paragraphs if para.text.strip())[:4000]
                except Exception:
                    text_preview = ""

            items.append(
                {
                    "stem": stem,
                    "category": category,
                    "generated_at": str(meta.get("generated_at") or gen_dt),
                    "job_title": _normalize_missing(meta.get("job_title")),
                    "matched_skills": meta.get("matched_skills") if isinstance(meta.get("matched_skills"), list) else [],
                    "ai_model": _normalize_missing(meta.get("ai_model")),
                    "status": str(meta.get("status") or ("Sample" if category == "verification" else "Available")),
                    "pdf_url": make_url(pdf_path) if pdf_path else "",
                    "pdf_name": pdf_path.name if pdf_path else "",
                    "docx_url": make_url(docx_path) if docx_path else "",
                    "docx_name": docx_path.name if docx_path else "",
                    "text_preview": text_preview,
                }
            )
        items.sort(key=lambda x: x["generated_at"], reverse=True)
        return items

    original_info: dict[str, Any] = {"name": "Not provided", "pdf_url": "", "docx_url": "", "text_preview": ""}
    if candidate is not None and getattr(candidate, "resume_path", ""):
        from resume_manager import resolve_resume_path

        orig_path = resolve_resume_path(str(candidate.resume_path), base_dir=root_dir)
        if orig_path.is_file():
            ext = orig_path.suffix.lower()
            text_prev = ""
            if ext == ".docx":
                try:
                    from docx import Document

                    doc = Document(str(orig_path))
                    text_prev = "\n".join(para.text for para in doc.paragraphs if para.text.strip())[:4000]
                except Exception:
                    text_prev = ""
            original_info = {
                "name": orig_path.name,
                "pdf_url": make_url(orig_path) if ext == ".pdf" else "",
                "docx_url": make_url(orig_path) if ext == ".docx" else "",
                "text_preview": text_prev,
                "candidate_name": getattr(candidate, "full_name", "Candidate"),
            }

    resumes_dir_items = scan_folder(root_dir / "resumes", "original")
    customized_items = scan_folder(root_dir / "customized_resumes", "customized")
    verification_items = scan_folder(root_dir / "customized_resumes" / "verification", "verification")

    return {
        "original": original_info,
        "source_resumes": resumes_dir_items,
        "customized": customized_items,
        "verification": verification_items,
    }


def _collect_eml_previews(reports_dir: Path) -> list[dict[str, str]]:
    """Read existing .eml preview files from reports/email_previews/."""
    previews_dir = reports_dir / "email_previews"
    if not previews_dir.exists():
        return []

    previews: list[dict[str, str]] = []
    for eml_path in sorted(previews_dir.glob("*.eml"), key=lambda p: p.stat().st_mtime, reverse=True)[:100]:
        try:
            raw_bytes = eml_path.read_bytes()
            msg = email.message_from_bytes(raw_bytes, policy=email_policy)
            body_part = msg.get_body(preferencelist=("plain", "html"))
            body_text = body_part.get_content() if body_part else ""
            attachments = [part.get_filename() or "attachment" for part in msg.iter_attachments()]
            mtime = datetime.fromtimestamp(eml_path.stat().st_mtime, tz=timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
            previews.append(
                {
                    "filename": eml_path.name,
                    "rel_url": f"email_previews/{quote(eml_path.name)}",
                    "to": str(msg.get("To", "Not provided")),
                    "subject": str(msg.get("Subject", "Not provided")),
                    "body": str(body_text)[:3000],
                    "attachment": ", ".join(attachments) if attachments else "None",
                    "created_at": mtime,
                    "mode": "Offline Preview (.eml)",
                    "status": "Preview Generated",
                }
            )
        except Exception:
            continue
    return previews


def _collect_outreach_history(history_csv: Path, candidate: Any, followup_days: int) -> dict[str, Any]:
    """Read email_sent_history.csv and compute historical outreach, follow-ups, and replies."""
    rows = load_email_history(history_csv) if history_csv.exists() else []
    if candidate is not None:
        cand_rows = [r for r in rows if r.get("candidate_name") == getattr(candidate, "full_name", "")]
    else:
        cand_rows = rows

    sent_live = [r for r in cand_rows if r.get("status") == "sent"]
    test_sent = [r for r in cand_rows if r.get("status") == "test_sent"]
    followups = [r for r in cand_rows if str(r.get("status", "")).startswith("followup:")]
    replies = [r for r in sent_live if r.get("replied") == "1"]

    now = datetime.now(timezone.utc)
    due_rows = due(cand_rows, candidate, followup_days, now) if candidate is not None else []
    due_ids = {r.get("message_id", "") for r in due_rows}
    followed_ids = {str(r.get("status", ""))[9:] for r in followups}

    threads: list[dict[str, Any]] = []
    for r in sorted(sent_live + test_sent, key=lambda x: x.get("sent_at", ""), reverse=True):
        is_test = r.get("status") == "test_sent"
        msg_id = r.get("message_id", "")
        sent_at_str = r.get("sent_at", "")
        due_date_str = "N/A"
        if not is_test and sent_at_str:
            try:
                clean_dt = sent_at_str.replace(" UTC", "").strip()
                dt = datetime.strptime(clean_dt, "%Y-%m-%d %H:%M:%S")
                due_date_str = (dt + timedelta(days=followup_days)).strftime("%Y-%m-%d %H:%M UTC")
            except ValueError:
                due_date_str = "Not provided"

        if is_test:
            reply_status = "Test Message"
            fu_status = "N/A (Test)"
        elif r.get("replied") == "1":
            reply_status = "Replied"
            fu_status = "Stopped (Replied)"
        elif msg_id in followed_ids:
            reply_status = "Awaiting Reply"
            fu_status = "Follow-up Sent"
        elif msg_id in due_ids:
            reply_status = "Awaiting Reply"
            fu_status = "Due Now"
        else:
            reply_status = "Awaiting Reply"
            fu_status = "Scheduled"

        threads.append(
            {
                "recruiter_name": "Not provided",
                "recruiter_email": mask_email(r.get("recruiter_email", "Not provided")),
                "subject": html.escape(r.get("subject", "Not provided")),
                "sent_at": sent_at_str or "Not provided",
                "due_date": due_date_str,
                "followup_status": fu_status,
                "reply_status": reply_status,
                "followup_count": int(r.get("followup_count") or 0),
                "mode": "Test Mode" if is_test else "Live Mode",
                "delivery_status": "Accepted by SMTP (Test)" if is_test else "Sent",
                "message_id": msg_id,
            }
        )

    rate = f"{(len(replies) / len(sent_live) * 100):.1f}%" if sent_live else "N/A"
    return {
        "emails_sent_live": len(sent_live),
        "test_emails_sent": len(test_sent),
        "replies_received": len(replies),
        "followups_sent": len(followups),
        "pending_followups": len(due_rows),
        "response_rate": rate,
        "threads": threads,
    }


def _build_posts_payload(data: Any, root_dir: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """Build normalized all_posts, eligible_posts, and rejected_posts lists from real run data."""
    cand_skills_lower = {s.strip().lower(): s.strip() for s in getattr(data, "candidate_skills", []) if s.strip()}

    eligible_posts: list[dict[str, Any]] = []
    for rec in getattr(data, "recruiters", []):
        desc = str(rec.get("job_description") or "")
        skills_raw = _normalize_missing(rec.get("required_skills"))
        if skills_raw == "Not provided" and desc:
            detected = detect_technical_skills(desc, str(rec.get("job_title") or ""))
            skills_raw = ", ".join(detected) if detected else "Not provided"
        matched = [orig for low, orig in cand_skills_lower.items() if low in f"{desc} {skills_raw}".lower()]
        eligible_posts.append(
            {
                "job_title": _normalize_missing(rec.get("job_title")),
                "company": _normalize_missing(rec.get("company")),
                "recruiter_name": _normalize_missing(rec.get("recruiter_name")),
                "email": _normalize_missing(rec.get("email")),
                "phone": _normalize_missing(rec.get("phone")) if rec.get("phone") else _extract_phone(desc),
                "location": _normalize_missing(rec.get("location")),
                "experience": _extract_experience(desc),
                "posted_at": _normalize_missing(rec.get("posted_at")),
                "employment_type": _normalize_missing(rec.get("employment_type")),
                "skills": skills_raw,
                "matching_skills": ", ".join(matched) if matched else "Not provided",
                "status": "Eligible",
                "rejection_reason": "None",
                "post_url": _normalize_missing(rec.get("post_url")),
                "job_description": desc or "Not provided",
            }
        )

    rejected_posts: list[dict[str, Any]] = []
    for item in getattr(data, "rejected_posts_detail", []):
        post = item.get("post", item) if isinstance(item, dict) else {}
        reason = str(item.get("reason") or "Rejected") if isinstance(item, dict) else "Rejected"
        desc = str(post.get("job_description") or "")
        detected = detect_technical_skills(desc, str(post.get("job_title") or ""))
        rejected_posts.append(
            {
                "job_title": _normalize_missing(post.get("job_title")),
                "company": _normalize_missing(post.get("company")),
                "recruiter_name": _normalize_missing(post.get("recruiter_name")),
                "email": _normalize_missing(post.get("email")),
                "phone": _extract_phone(desc),
                "location": _normalize_missing(post.get("location")),
                "experience": _extract_experience(desc),
                "posted_at": _normalize_missing(post.get("posted_at")),
                "employment_type": _normalize_missing(post.get("employment_type")),
                "skills": ", ".join(detected) if detected else "Not provided",
                "matching_skills": "Not provided",
                "status": "Rejected",
                "rejection_reason": reason,
                "post_url": _normalize_missing(post.get("post_url")),
                "job_description": desc or "Not provided",
            }
        )

    all_posts = eligible_posts + rejected_posts
    return all_posts, eligible_posts, rejected_posts


def _compute_skill_counts(all_posts: list[dict[str, Any]]) -> list[list[Any]]:
    """Count most requested technical skills across extracted posts."""
    counter: Counter[str] = Counter()
    for p in all_posts:
        raw = str(p.get("skills") or "")
        if raw and raw != "Not provided":
            for s in raw.split(","):
                clean = s.strip()
                if clean:
                    counter[clean] += 1
    return [[k, v] for k, v in counter.most_common(10)]


def build_dashboard_html(
    data: Any,
    *,
    root_dir: Path,
    history_csv: Path,
    reports_dir: Path,
    recruiters_csv: Path | None = None,
    candidate: Any = None,
    review_note: str = "",
) -> str:
    """Build the complete offline SaaS Recruitment Analytics Dashboard HTML."""
    all_posts, eligible_posts, rejected_posts = _build_posts_payload(data, root_dir)
    resumes_payload = _collect_resumes(root_dir, candidate=candidate, meta_list=getattr(data, "customized_resumes_meta", []))
    eml_previews = _collect_eml_previews(reports_dir)
    outreach = _collect_outreach_history(history_csv, candidate, getattr(data, "followup_days", 3))
    skill_counts = _compute_skill_counts(all_posts)

    # Also ensure an Excel file for all stored recruiters exists for direct download link
    stored_recs = load_recruiters(recruiters_csv) if (recruiters_csv and recruiters_csv.exists()) else []
    latest_xlsx_name = ""
    if stored_recs:
        xlsx_target = reports_dir / "latest_recruiters.xlsx"
        try:
            export_recruiters_excel(stored_recs, xlsx_target)
            latest_xlsx_name = xlsx_target.name
        except Exception:
            latest_xlsx_name = ""

    customized_count = len(resumes_payload["customized"]) + len(resumes_payload["verification"])
    preview_count = max(int(getattr(data, "email_previews_generated", 0)), len(eml_previews))

    demo_pill = (
        '<span class="badge badge-demo">DEMO MODE</span>'
        if getattr(data, "is_demo_mode", False)
        else f'<span class="badge badge-live">{html.escape(str(getattr(data, "data_source", "LIVE")).upper())}</span>'
    )

    payload = {
        "meta": {
            "candidate_name": getattr(data, "candidate_name", "Candidate"),
            "candidate_id": getattr(data, "candidate_id", ""),
            "data_source": str(getattr(data, "data_source", "demo")).upper(),
            "is_demo_mode": bool(getattr(data, "is_demo_mode", False)),
            "executed_at": getattr(data, "executed_at", ""),
            "execution_seconds": round(float(getattr(data, "execution_seconds", 0.0)), 2),
            "review_note": review_note,
            "latest_xlsx": latest_xlsx_name,
        },
        "current_stats": {
            "total_posts": int(getattr(data, "total_posts_loaded", 0)),
            "within_24h": int(getattr(data, "posts_within_24h", 0)),
            "us_based": int(getattr(data, "us_based_jobs", 0)),
            "eligible_c2c": int(getattr(data, "c2c_eligible_jobs", 0)),
            "rejected": int(getattr(data, "rejected_posts", 0)),
            "unique_recruiters": int(getattr(data, "unique_recruiters", 0)),
            "newly_saved": int(getattr(data, "newly_saved_recruiters", 0)),
            "previously_saved": int(getattr(data, "previously_saved_recruiters", 0)),
            "missing_emails": int(getattr(data, "missing_email_records", 0)),
            "customized_resumes": customized_count,
            "email_previews": preview_count,
            "emails_sent": outreach["emails_sent_live"],
            "test_emails_sent": outreach["test_emails_sent"],
            "replies_received": outreach["replies_received"],
            "pending_followups": outreach["pending_followups"],
            "followups_sent": outreach["followups_sent"],
            "response_rate": outreach["response_rate"],
        },
        "rejection_breakdown": getattr(data, "rejection_breakdown", {}),
        "skill_counts": skill_counts,
        "all_posts": all_posts,
        "eligible_posts": eligible_posts,
        "rejected_posts": rejected_posts,
        "stored_recruiters": stored_recs,
        "resumes": resumes_payload,
        "eml_previews": eml_previews,
        "outreach": outreach,
    }
    json_blob = _safe_json_for_script(payload)

    cand_name_esc = html.escape(str(getattr(data, "candidate_name", "Candidate")))
    cand_id_esc = html.escape(str(getattr(data, "candidate_id", "")))
    source_esc = html.escape(str(getattr(data, "data_source", "demo")).upper())
    exec_esc = html.escape(str(getattr(data, "executed_at", "")))
    dur_val = float(getattr(data, "execution_seconds", 0.0))

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>C2C Recruitment Automation — Analytics Dashboard</title>
  <style>
    :root {{
      --bg-deep: #060d1b;
      --bg-navy: #0b1426;
      --bg-card: #111c33;
      --bg-card-hover: #162544;
      --border: #1e2d4d;
      --text: #e2e8f0;
      --muted: #94a3b8;
      --cyan: #22d3ee;
      --purple: #a855f7;
      --green: #10b981;
      --red: #f43f5e;
      --amber: #f59e0b;
      --shadow: 0 10px 30px rgba(0, 0, 0, 0.35);
    }}
    .bg-compat-fallback {{ background:#09111f; }}
    * {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{
      font-family: "Inter", "Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif;
      background: radial-gradient(circle at top right, rgba(168, 85, 247, 0.09), transparent 40%),
                  radial-gradient(circle at bottom left, rgba(34, 211, 238, 0.08), transparent 40%),
                  var(--bg-deep);
      color: var(--text);
      min-height: 100vh;
      display: flex;
    }}
    /* Sidebar */
    .sidebar {{
      width: 260px;
      flex-shrink: 0;
      background: var(--bg-navy);
      border-right: 1px solid var(--border);
      display: flex;
      flex-direction: column;
      padding: 20px 14px;
      position: sticky;
      top: 0;
      height: 100vh;
      overflow-y: auto;
    }}
    .brand {{
      padding: 8px 10px 18px;
      border-bottom: 1px solid var(--border);
      margin-bottom: 14px;
    }}
    .brand-title {{
      font-size: 1rem;
      font-weight: 700;
      background: linear-gradient(90deg, var(--cyan), var(--purple));
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      letter-spacing: 0.02em;
    }}
    .brand-sub {{ font-size: 0.76rem; color: var(--muted); margin-top: 3px; }}
    .nav-item {{
      display: flex;
      align-items: center;
      gap: 10px;
      padding: 10px 12px;
      border-radius: 10px;
      color: var(--muted);
      cursor: pointer;
      font-size: 0.88rem;
      font-weight: 500;
      border: 1px solid transparent;
      background: transparent;
      width: 100%;
      text-align: left;
      transition: all 0.18s ease;
      margin-bottom: 4px;
    }}
    .nav-item:hover {{ background: rgba(34, 211, 238, 0.08); color: var(--text); }}
    .nav-item.active {{
      background: linear-gradient(90deg, rgba(34, 211, 238, 0.16), rgba(168, 85, 247, 0.12));
      color: var(--cyan);
      border-color: rgba(34, 211, 238, 0.35);
    }}
    .nav-badge {{
      margin-left: auto;
      font-size: 0.72rem;
      padding: 2px 7px;
      border-radius: 999px;
      background: rgba(255,255,255,0.06);
      color: var(--muted);
    }}
    /* Main area */
    .main {{ flex: 1; min-width: 0; padding: 22px 28px; display: flex; flex-direction: column; gap: 20px; }}
    header.topbar {{
      background: var(--bg-card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 18px 22px;
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 14px;
      box-shadow: var(--shadow);
    }}
    .topbar h1 {{ font-size: 1.35rem; font-weight: 700; color: #f8fafc; }}
    .meta {{ color: var(--muted); font-size: 0.84rem; margin-top: 4px; }}
    .topbar-actions {{ display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
    .badge {{
      padding: 5px 12px;
      border-radius: 999px;
      font-size: 0.76rem;
      font-weight: 700;
      letter-spacing: 0.05em;
    }}
    .badge-demo {{ background: rgba(245, 158, 11, 0.16); color: var(--amber); border: 1px solid rgba(245, 158, 11, 0.5); }}
    .badge-live {{ background: rgba(16, 185, 129, 0.16); color: var(--green); border: 1px solid rgba(16, 185, 129, 0.5); }}
    .btn {{
      padding: 8px 14px;
      border-radius: 9px;
      border: 1px solid var(--border);
      background: var(--bg-navy);
      color: var(--text);
      font-size: 0.82rem;
      font-weight: 600;
      cursor: pointer;
      text-decoration: none;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.18s ease;
    }}
    .btn:hover {{ border-color: var(--cyan); color: var(--cyan); transform: translateY(-1px); }}
    .btn-primary {{ background: linear-gradient(90deg, rgba(34, 211, 238, 0.2), rgba(168, 85, 247, 0.2)); border-color: rgba(34, 211, 238, 0.45); color: var(--cyan); }}
    .btn-privacy.masked {{ border-color: rgba(168, 85, 247, 0.6); color: var(--purple); }}

    .section-view {{ display: none; animation: fadeIn 0.2s ease; }}
    .section-view.active {{ display: block; }}
    @keyframes fadeIn {{ from {{ opacity: 0; transform: translateY(4px); }} to {{ opacity: 1; transform: translateY(0); }} }}

    /* Cards Grid */
    .kpi-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }}
    .kpi-card {{
      background: var(--bg-card);
      border: 1px solid var(--border);
      border-radius: 13px;
      padding: 16px;
      box-shadow: var(--shadow);
      transition: transform 0.18s ease, border-color 0.18s ease;
    }}
    .kpi-card:hover {{ transform: translateY(-2px); border-color: rgba(34, 211, 238, 0.4); }}
    .kpi-label {{ font-size: 0.75rem; color: var(--muted); text-transform: uppercase; letter-spacing: 0.05em; }}
    .kpi-val {{ font-size: 1.7rem; font-weight: 700; margin-top: 6px; color: var(--cyan); }}
    .kpi-val.purple {{ color: var(--purple); }}
    .kpi-val.green {{ color: var(--green); }}
    .kpi-val.red {{ color: var(--red); }}

    .charts-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(330px, 1fr));
      gap: 16px;
      margin-bottom: 20px;
    }}
    .panel {{
      background: var(--bg-card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 18px 20px;
      box-shadow: var(--shadow);
      margin-bottom: 18px;
    }}
    .panel h2 {{ font-size: 1.05rem; color: var(--cyan); margin-bottom: 12px; display: flex; align-items: center; justify-content: space-between; gap: 10px; }}
    .panel-sub {{ font-size: 0.82rem; color: var(--muted); margin-bottom: 14px; }}

    /* Bar & Funnel charts */
    .bar-row {{ margin-bottom: 10px; }}
    .bar-head {{ display: flex; justify-content: space-between; font-size: 0.82rem; margin-bottom: 4px; color: var(--text); }}
    .bar-track {{ height: 9px; border-radius: 999px; background: rgba(255,255,255,0.06); overflow: hidden; }}
    .bar-fill {{ height: 100%; border-radius: 999px; background: linear-gradient(90deg, var(--cyan), var(--purple)); transition: width 0.4s ease; }}
    .bar-fill.red {{ background: linear-gradient(90deg, var(--red), var(--amber)); }}
    .bar-fill.green {{ background: linear-gradient(90deg, var(--green), var(--cyan)); }}
    .donut-wrap {{ display: flex; align-items: center; gap: 22px; flex-wrap: wrap; }}
    .legend-item {{ display: flex; align-items: center; gap: 8px; font-size: 0.85rem; margin-bottom: 6px; }}
    .dot {{ width: 10px; height: 10px; border-radius: 50%; display: inline-block; }}

    /* Controls & Tables */
    .controls {{ display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 14px; align-items: center; }}
    .input, .select {{
      padding: 8px 12px;
      border-radius: 9px;
      border: 1px solid var(--border);
      background: var(--bg-navy);
      color: var(--text);
      font-size: 0.84rem;
    }}
    .input {{ min-width: 220px; flex: 1; max-width: 360px; }}
    .table-wrap {{ overflow-x: auto; border-radius: 10px; border: 1px solid var(--border); }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.84rem; }}
    th, td {{ padding: 10px 12px; border-bottom: 1px solid var(--border); text-align: left; vertical-align: top; }}
    th {{ background: rgba(34, 211, 238, 0.06); color: var(--cyan); font-weight: 600; white-space: nowrap; }}
    tr:hover {{ background: rgba(255, 255, 255, 0.025); }}
    .pill {{ padding: 3px 9px; border-radius: 999px; font-size: 0.74rem; font-weight: 600; white-space: nowrap; display: inline-block; }}
    .pill-green {{ background: rgba(16, 185, 129, 0.16); color: var(--green); border: 1px solid rgba(16, 185, 129, 0.4); }}
    .pill-red {{ background: rgba(244, 63, 94, 0.16); color: var(--red); border: 1px solid rgba(244, 63, 94, 0.4); }}
    .pill-cyan {{ background: rgba(34, 211, 238, 0.14); color: var(--cyan); border: 1px solid rgba(34, 211, 238, 0.35); }}
    .pill-purple {{ background: rgba(168, 85, 247, 0.16); color: var(--purple); border: 1px solid rgba(168, 85, 247, 0.4); }}
    .pagination {{ display: flex; align-items: center; justify-content: flex-end; gap: 8px; margin-top: 12px; font-size: 0.82rem; color: var(--muted); }}
    .desc-box {{ margin-top: 6px; padding: 10px; background: var(--bg-navy); border-radius: 8px; border: 1px solid var(--border); font-size: 0.82rem; color: var(--muted); white-space: pre-wrap; max-width: 560px; }}
    .resume-card {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; padding: 14px; border: 1px solid var(--border); border-radius: 10px; background: var(--bg-navy); margin-bottom: 10px; }}
    .modal-backdrop {{ position: fixed; inset: 0; background: rgba(3, 7, 18, 0.78); display: none; align-items: center; justify-content: center; padding: 20px; z-index: 50; }}
    .modal-backdrop.open {{ display: flex; }}
    .modal {{ background: var(--bg-card); border: 1px solid var(--border); border-radius: 14px; max-width: 900px; width: 100%; max-height: 85vh; overflow-y: auto; padding: 22px; box-shadow: var(--shadow); }}
    .compare-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-top: 12px; }}
    .compare-col {{ background: var(--bg-navy); border: 1px solid var(--border); border-radius: 10px; padding: 14px; font-size: 0.82rem; white-space: pre-wrap; max-height: 420px; overflow-y: auto; }}
    @media (max-width: 1024px) {{
      body {{ flex-direction: column; }}
      .sidebar {{ width: 100%; height: auto; position: static; flex-direction: row; flex-wrap: wrap; gap: 6px; }}
      .brand {{ width: 100%; }}
      .nav-item {{ width: auto; }}
      .compare-grid {{ grid-template-columns: 1fr; }}
    }}
    @media print {{
      .sidebar, .topbar-actions, .controls, .pagination, .no-print {{ display: none !important; }}
      .section-view {{ display: block !important; page-break-inside: avoid; }}
      body {{ background: #fff; color: #111; }}
      .panel, .kpi-card, header.topbar {{ background: #fff; color: #111; border-color: #ccc; box-shadow: none; }}
    }}
  </style>
</head>
<body>
  <aside class="sidebar">
    <div class="brand">
      <div class="brand-title">C2C Recruitment Automation</div>
      <div class="brand-sub">Analytics &amp; Outreach Suite</div>
    </div>
    <button class="nav-item active" data-tab="overview">Dashboard Overview</button>
    <button class="nav-item" data-tab="all-posts">LinkedIn Job Posts <span class="nav-badge" id="nav-all-count">0</span></button>
    <button class="nav-item" data-tab="eligible">Eligible Jobs <span class="nav-badge" id="nav-elig-count">0</span></button>
    <button class="nav-item" data-tab="rejected">Rejected Jobs <span class="nav-badge" id="nav-rej-count">0</span></button>
    <button class="nav-item" data-tab="contacts">Recruiter Contacts</button>
    <button class="nav-item" data-tab="resumes">AI Customized Resumes</button>
    <button class="nav-item" data-tab="outreach">Email Outreach</button>
    <button class="nav-item" data-tab="followups">Follow-ups</button>
    <button class="nav-item" data-tab="replies">Gmail Replies</button>
    <button class="nav-item" data-tab="reports">Analytics Reports</button>
  </aside>

  <main class="main">
    <header class="topbar">
      <div>
        <h1>C2C Recruitment Automation — Analytics Dashboard</h1>
        <div class="meta">
          Candidate: <strong>{cand_name_esc}</strong> ({cand_id_esc})
          &nbsp;|&nbsp; Data Source: <strong>{source_esc}</strong>
          &nbsp;|&nbsp; Executed: <strong>{exec_esc}</strong>
          &nbsp;|&nbsp; Duration: <strong>{dur_val:.2f}s</strong>
        </div>
      </div>
      <div class="topbar-actions">
        {demo_pill}
        <button id="privacyToggle" class="btn btn-privacy" onclick="togglePrivacy()">Mask Contacts: OFF</button>
        <button class="btn btn-primary" onclick="window.print()">Print / Save PDF</button>
      </div>
    </header>

    <!-- 1. Dashboard Overview -->
    <section id="tab-overview" class="section-view active">
      <div class="kpi-grid" id="overview-kpis"></div>
      <div class="charts-grid">
        <div class="panel"><h2>Job Filtering Funnel</h2><div id="chart-funnel"></div></div>
        <div class="panel"><h2>Accepted vs Rejected Jobs</h2><div id="chart-donut"></div></div>
        <div class="panel"><h2>Email Outreach Activity</h2><div id="chart-outreach"></div></div>
        <div class="panel"><h2>Job Rejection Reasons</h2><div id="chart-rejections"></div></div>
        <div class="panel"><h2>Most Requested Technical Skills</h2><div id="chart-skills"></div></div>
      </div>
    </section>

    <!-- 2. LinkedIn Job Posts -->
    <section id="tab-all-posts" class="section-view">
      <div class="panel">
        <h2>LinkedIn Job Posts</h2>
        <div class="controls">
          <input id="allSearch" class="input" type="text" placeholder="Search title, company, recruiter, skills, location..." oninput="renderAllPosts()" />
          <select id="allStatusFilter" class="select" onchange="renderAllPosts()">
            <option value="">All Statuses</option>
            <option value="Eligible">Eligible</option>
            <option value="Rejected">Rejected</option>
          </select>
        </div>
        <div class="table-wrap"><table id="allPostsTable"></table></div>
      </div>
    </section>

    <!-- 3. Eligible Jobs -->
    <section id="tab-eligible" class="section-view">
      <div class="panel">
        <h2>Eligible C2C Jobs</h2>
        <p class="panel-sub">Latest job search results with green eligibility badges and matching candidate skills.</p>
        <div class="controls">
          <input id="eligSearch" class="input" type="text" placeholder="Search eligible jobs..." oninput="state.eligPage=1;renderEligible()" />
          <select id="eligSort" class="select" onchange="renderEligible()">
            <option value="posted_desc">Sort: Latest Posted</option>
            <option value="title_asc">Sort: Job Title (A-Z)</option>
            <option value="company_asc">Sort: Company (A-Z)</option>
          </select>
        </div>
        <div class="table-wrap"><table id="eligTable"></table></div>
        <div class="pagination" id="eligPager"></div>
      </div>
    </section>

    <!-- 4. Rejected Jobs -->
    <section id="tab-rejected" class="section-view">
      <div class="panel">
        <h2>Rejected Jobs &amp; Reasons</h2>
        <div class="controls">
          <input id="rejSearch" class="input" type="text" placeholder="Search rejected jobs or reasons..." oninput="state.rejPage=1;renderRejected()" />
          <select id="rejReasonFilter" class="select" onchange="state.rejPage=1;renderRejected()"></select>
        </div>
        <div class="table-wrap"><table id="rejTable"></table></div>
        <div class="pagination" id="rejPager"></div>
      </div>
    </section>

    <!-- 5. Recruiter Contacts -->
    <section id="tab-contacts" class="section-view">
      <div class="panel">
        <h2>Recruiter Contacts</h2>
        <div class="controls">
          <input id="contactSearch" class="input" type="text" placeholder="Search recruiter name, email, company, location..." oninput="renderContacts()" />
        </div>
        <div class="table-wrap"><table id="contactsTable"></table></div>
      </div>
    </section>

    <!-- 6. AI Customized Resumes -->
    <section id="tab-resumes" class="section-view">
      <div class="panel">
        <h2>AI Customized Resumes &amp; Templates</h2>
        <p class="panel-sub">Dynamically scanned from <code>resumes/</code>, <code>customized_resumes/</code>, and <code>customized_resumes/verification/</code>. Metadata is shown only when verified.</p>
        <div id="resumesContainer"></div>
      </div>
    </section>

    <!-- 7. Email Outreach -->
    <section id="tab-outreach" class="section-view">
      <div class="panel">
        <h2>Email Outreach &amp; Offline Previews</h2>
        <p class="panel-sub">Offline <code>.eml</code> previews are separated from actual SMTP deliveries recorded in <code>email_sent_history.csv</code>.</p>
        <div class="table-wrap"><table id="outreachTable"></table></div>
      </div>
    </section>

    <!-- 8. Follow-ups -->
    <section id="tab-followups" class="section-view">
      <div class="panel">
        <h2>Follow-up Schedule &amp; Status</h2>
        <div class="table-wrap"><table id="followupsTable"></table></div>
      </div>
    </section>

    <!-- 9. Gmail Replies -->
    <section id="tab-replies" class="section-view">
      <div class="panel">
        <h2>Gmail Replies</h2>
        <div class="table-wrap"><table id="repliesTable"></table></div>
      </div>
    </section>

    <!-- 10. Analytics Reports & Exports -->
    <section id="tab-reports" class="section-view">
      <div class="panel">
        <h2>Exports &amp; Comparative Statistics</h2>
        <div class="controls">
          <button class="btn btn-primary" onclick="downloadRecruitersCSV()">Download Recruiter CSV</button>
          <span id="excelExportWrap"></span>
          <button class="btn" onclick="downloadEligibleCSV()">Download Eligible Jobs CSV</button>
          <button class="btn" onclick="downloadRejectedCSV()">Download Rejected Jobs CSV</button>
          <button class="btn" onclick="window.print()">Print / Save Dashboard as PDF</button>
        </div>
        <div class="charts-grid" id="reportsSummaryGrid"></div>
      </div>
    </section>
  </main>

  <div id="modalBackdrop" class="modal-backdrop" onclick="closeModal(event)">
    <div class="modal" onclick="event.stopPropagation()">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
        <h3 id="modalTitle" style="color:var(--cyan);">Preview</h3>
        <button class="btn" onclick="document.getElementById('modalBackdrop').classList.remove('open')">Close</button>
      </div>
      <div id="modalBody"></div>
    </div>
  </div>

  <!--history-start-->{review_note}<div style="display:none"><div class="card-label">Follow-ups sent</div><div class="card-value">{outreach["followups_sent"]}</div><div class="card-label">Test messages</div><div class="card-value">{outreach["test_emails_sent"]}</div></div><!--history-end-->
  <script id="dashboard-data" type="application/json">{json_blob}</script>
  <script type="text/javascript">
    const DATA = JSON.parse(document.getElementById("dashboard-data").textContent);
    const state = {{ privacy: false, eligPage: 1, rejPage: 1, pageSize: 10 }};

    function esc(s) {{
      return String(s ?? "").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
    }}
    function maskEmailVal(e) {{
      if (!state.privacy || !e || e === "Not provided" || !e.includes("@")) return e;
      const [l, d] = e.split("@", 2);
      return (l.length > 2 ? l.slice(0,2) + "***" : "***") + "@" + d;
    }}
    function maskPhoneVal(p) {{
      if (!state.privacy || !p || p === "Not provided") return p;
      return "***-***-" + p.slice(-4);
    }}
    function togglePrivacy() {{
      state.privacy = !state.privacy;
      const btn = document.getElementById("privacyToggle");
      btn.textContent = state.privacy ? "Mask Contacts: ON" : "Mask Contacts: OFF";
      btn.classList.toggle("masked", state.privacy);
      renderAll();
    }}

    // Sidebar navigation
    document.querySelectorAll(".nav-item").forEach((btn) => {{
      btn.addEventListener("click", () => {{
        document.querySelectorAll(".nav-item").forEach((b) => b.classList.remove("active"));
        document.querySelectorAll(".section-view").forEach((v) => v.classList.remove("active"));
        btn.classList.add("active");
        document.getElementById("tab-" + btn.dataset.tab).classList.add("active");
      }});
    }});

    function renderOverview() {{
      const s = DATA.current_stats;
      const kpis = [
        ["Total LinkedIn Posts", s.total_posts, ""],
        ["Posts Within 24 Hours", s.within_24h, ""],
        ["US-Based Jobs", s.us_based, ""],
        ["Eligible C2C Jobs", s.eligible_c2c, "green"],
        ["Rejected Posts", s.rejected, "red"],
        ["Unique Recruiter Emails", s.unique_recruiters, "green"],
        ["Customized Resumes", s.customized_resumes, "purple"],
        ["Emails Sent", s.emails_sent, ""],
        ["Replies Received", s.replies_received, "green"],
        ["Pending Follow-ups", s.pending_followups, "purple"],
        ["Response Rate", s.response_rate, ""],
        ["Email Previews (.eml)", s.email_previews, "purple"],
      ];
      document.getElementById("overview-kpis").innerHTML = kpis.map(([lbl, val, cls]) =>
        `<div class="kpi-card"><div class="kpi-label">${{esc(lbl)}}</div><div class="kpi-val ${{cls}}">${{esc(val)}}</div></div>`
      ).join("");

      // Funnel
      const maxF = Math.max(1, s.total_posts);
      const funnelSteps = [
        ["Total Posts Loaded", s.total_posts, ""],
        ["Within 24 Hours", s.within_24h, ""],
        ["US-Based Jobs", s.us_based, ""],
        ["Eligible C2C Jobs", s.eligible_c2c, "green"],
        ["Unique Recruiters", s.unique_recruiters, "green"],
      ];
      document.getElementById("chart-funnel").innerHTML = funnelSteps.map(([l, v, c]) =>
        `<div class="bar-row"><div class="bar-head"><span>${{esc(l)}}</span><strong>${{v}}</strong></div><div class="bar-track"><div class="bar-fill ${{c}}" style="width:${{Math.round(v/maxF*100)}}%"></div></div></div>`
      ).join("");

      // Donut SVG
      const total = Math.max(1, s.eligible_c2c + s.rejected);
      const eligPct = Math.round(s.eligible_c2c / total * 100);
      const r = 46, circ = 2 * Math.PI * r;
      const eligLen = circ * (s.eligible_c2c / total);
      document.getElementById("chart-donut").innerHTML = `
        <div class="donut-wrap">
          <svg width="120" height="120" viewBox="0 0 120 120">
            <circle cx="60" cy="60" r="${{r}}" fill="none" stroke="rgba(244,63,94,0.45)" stroke-width="14"/>
            <circle cx="60" cy="60" r="${{r}}" fill="none" stroke="#10b981" stroke-width="14"
              stroke-dasharray="${{eligLen}} ${{circ}}" transform="rotate(-90 60 60)"/>
            <text x="60" y="65" text-anchor="middle" fill="#e2e8f0" font-size="16" font-weight="700">${{eligPct}}%</text>
          </svg>
          <div>
            <div class="legend-item"><span class="dot" style="background:#10b981"></span> Eligible: <strong>${{s.eligible_c2c}}</strong></div>
            <div class="legend-item"><span class="dot" style="background:#f43f5e"></span> Rejected: <strong>${{s.rejected}}</strong></div>
          </div>
        </div>`;

      // Outreach activity
      const outMax = Math.max(1, s.email_previews, s.emails_sent, s.test_emails_sent, s.followups_sent, s.replies_received);
      const outBars = [
        ["Offline .eml Previews", s.email_previews, ""],
        ["Controlled Test Emails", s.test_emails_sent, ""],
        ["Live Emails Sent", s.emails_sent, "green"],
        ["Follow-ups Sent", s.followups_sent, ""],
        ["Replies Received", s.replies_received, "green"],
      ];
      document.getElementById("chart-outreach").innerHTML = outBars.map(([l, v, c]) =>
        `<div class="bar-row"><div class="bar-head"><span>${{esc(l)}}</span><strong>${{v}}</strong></div><div class="bar-track"><div class="bar-fill ${{c}}" style="width:${{Math.round(v/outMax*100)}}%"></div></div></div>`
      ).join("");

      // Rejection reasons
      const rejEntries = Object.entries(DATA.rejection_breakdown || {{}}).sort((a,b) => b[1]-a[1]);
      const rejMax = Math.max(1, ...(rejEntries.map(e => e[1])));
      document.getElementById("chart-rejections").innerHTML = rejEntries.length ? rejEntries.map(([l, v]) =>
        `<div class="bar-row"><div class="bar-head"><span>${{esc(l)}}</span><strong>${{v}}</strong></div><div class="bar-track"><div class="bar-fill red" style="width:${{Math.round(v/rejMax*100)}}%"></div></div></div>`
      ).join("") : `<p class="panel-sub">No rejections recorded in this run.</p>`;

      // Top skills
      const skills = DATA.skill_counts || [];
      const skMax = Math.max(1, ...(skills.map(e => e[1])));
      document.getElementById("chart-skills").innerHTML = skills.length ? skills.map(([l, v]) =>
        `<div class="bar-row"><div class="bar-head"><span>${{esc(l)}}</span><strong>${{v}}</strong></div><div class="bar-track"><div class="bar-fill" style="width:${{Math.round(v/skMax*100)}}%"></div></div></div>`
      ).join("") : `<p class="panel-sub">No technical skills extracted yet.</p>`;
    }}

    function toggleDesc(id) {{
      const el = document.getElementById(id);
      if (el) el.style.display = el.style.display === "none" ? "block" : "none";
    }}

    function renderPostRows(rows, tableId, prefix) {{
      const table = document.getElementById(tableId);
      if (!rows.length) {{
        table.innerHTML = "<tr><td style='color:var(--muted);'>No matching posts found.</td></tr>";
        return;
      }}
      const head = `<thead><tr>
        <th>Job Title &amp; Company</th><th>Recruiter &amp; Contact</th><th>Location &amp; Type</th>
        <th>Skills</th><th>Status</th><th>Details</th>
      </tr></thead>`;
      const body = rows.map((p, i) => {{
        const badge = p.status === "Eligible"
          ? `<span class="pill pill-green">Eligible</span>`
          : `<span class="pill pill-red">Rejected</span><div style="font-size:0.75rem;color:var(--red);margin-top:4px;">${{esc(p.rejection_reason)}}</div>`;
        const urlBtn = (p.post_url && p.post_url !== "Not provided")
          ? `<a class="btn" style="padding:4px 8px;font-size:0.74rem;" href="${{esc(p.post_url)}}" target="_blank" rel="noopener">Post Link</a>` : "";
        const did = `${{prefix}}-desc-${{i}}`;
        return `<tr>
          <td><strong>${{esc(p.job_title)}}</strong><div style="color:var(--muted);font-size:0.78rem;">${{esc(p.company)}} &middot; Exp: ${{esc(p.experience)}}</div></td>
          <td>${{esc(p.recruiter_name)}}<div style="color:var(--cyan);font-size:0.78rem;">${{esc(maskEmailVal(p.email))}}</div><div style="color:var(--muted);font-size:0.75rem;">${{esc(maskPhoneVal(p.phone))}}</div></td>
          <td>${{esc(p.location)}}<div style="color:var(--muted);font-size:0.76rem;">${{esc(p.employment_type)}} &middot; ${{esc(p.posted_at)}}</div></td>
          <td style="max-width:220px;">${{esc(p.skills)}}</td>
          <td>${{badge}}</td>
          <td>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              <button class="btn" style="padding:4px 8px;font-size:0.74rem;" onclick="toggleDesc('${{did}}')">Expand JD</button>
              ${{urlBtn}}
            </div>
            <div id="${{did}}" class="desc-box" style="display:none;">${{esc(p.job_description)}}</div>
          </td>
        </tr>`;
      }}).join("");
      table.innerHTML = head + "<tbody>" + body + "</tbody>";
    }}

    function renderAllPosts() {{
      const q = document.getElementById("allSearch").value.toLowerCase();
      const st = document.getElementById("allStatusFilter").value;
      const filtered = DATA.all_posts.filter(p =>
        (!st || p.status === st) &&
        (!q || JSON.stringify(p).toLowerCase().includes(q))
      );
      renderPostRows(filtered, "allPostsTable", "all");
    }}

    function renderEligible() {{
      const q = document.getElementById("eligSearch").value.toLowerCase();
      const sort = document.getElementById("eligSort").value;
      let rows = DATA.eligible_posts.filter(p => !q || JSON.stringify(p).toLowerCase().includes(q));
      if (sort === "title_asc") rows.sort((a,b) => a.job_title.localeCompare(b.job_title));
      else if (sort === "company_asc") rows.sort((a,b) => a.company.localeCompare(b.company));
      const pages = Math.max(1, Math.ceil(rows.length / state.pageSize));
      state.eligPage = Math.min(state.eligPage, pages);
      const slice = rows.slice((state.eligPage-1)*state.pageSize, state.eligPage*state.pageSize);
      renderPostRows(slice, "eligTable", "elig");
      document.getElementById("eligPager").innerHTML = `Page ${{state.eligPage}} of ${{pages}} (${{rows.length}} items)
        <button class="btn" onclick="state.eligPage=Math.max(1,state.eligPage-1);renderEligible()">Prev</button>
        <button class="btn" onclick="state.eligPage=Math.min(${{pages}},state.eligPage+1);renderEligible()">Next</button>`;
    }}

    function renderRejected() {{
      const q = document.getElementById("rejSearch").value.toLowerCase();
      const rf = document.getElementById("rejReasonFilter").value;
      const rows = DATA.rejected_posts.filter(p => (!rf || p.rejection_reason === rf) && (!q || JSON.stringify(p).toLowerCase().includes(q)));
      const pages = Math.max(1, Math.ceil(rows.length / state.pageSize));
      state.rejPage = Math.min(state.rejPage, pages);
      const slice = rows.slice((state.rejPage-1)*state.pageSize, state.rejPage*state.pageSize);
      renderPostRows(slice, "rejTable", "rej");
      document.getElementById("rejPager").innerHTML = `Page ${{state.rejPage}} of ${{pages}} (${{rows.length}} items)
        <button class="btn" onclick="state.rejPage=Math.max(1,state.rejPage-1);renderRejected()">Prev</button>
        <button class="btn" onclick="state.rejPage=Math.min(${{pages}},state.rejPage+1);renderRejected()">Next</button>`;
    }}

    function renderContacts() {{
      const q = document.getElementById("contactSearch").value.toLowerCase();
      const source = DATA.stored_recruiters.length ? DATA.stored_recruiters : DATA.eligible_posts;
      const rows = source.filter(r => !q || JSON.stringify(r).toLowerCase().includes(q));
      const tbl = document.getElementById("contactsTable");
      if (!rows.length) {{ tbl.innerHTML = "<tr><td style='color:var(--muted);'>No recruiter contacts stored.</td></tr>"; return; }}
      tbl.innerHTML = `<thead><tr><th>Name</th><th>Email</th><th>Company</th><th>Job Title</th><th>Location</th><th>Status</th></tr></thead><tbody>` +
        rows.map(r => `<tr>
          <td><strong>${{esc(r.recruiter_name || "Not provided")}}</strong></td>
          <td style="color:var(--cyan);">${{esc(maskEmailVal(r.email || "Not provided"))}}</td>
          <td>${{esc(r.company || "Not provided")}}</td>
          <td>${{esc(r.job_title || "Not provided")}}</td>
          <td>${{esc(r.location || "Not provided")}}</td>
          <td><span class="pill pill-cyan">${{esc(r.status || "pending")}}</span></td>
        </tr>`).join("") + `</tbody>`;
    }}

    function openCompareModal(stem, textPreview) {{
      document.getElementById("modalTitle").textContent = "Compare Original vs Customized Resume: " + stem;
      const origText = DATA.resumes.original.text_preview || "Original resume preview unavailable.";
      document.getElementById("modalBody").innerHTML = `
        <div class="compare-grid">
          <div><strong>Original (${{esc(DATA.resumes.original.name)}})</strong><div class="compare-col">${{esc(origText)}}</div></div>
          <div><strong>Customized (${{esc(stem)}})</strong><div class="compare-col">${{esc(textPreview || "DOCX text preview unavailable.")}}</div></div>
        </div>`;
      document.getElementById("modalBackdrop").classList.add("open");
    }}

    function renderResumes() {{
      const r = DATA.resumes;
      const orig = r.original;
      let htmlOut = `<div class="resume-card">
        <div><strong>Original Candidate Resume</strong><div style="color:var(--muted);font-size:0.82rem;">${{esc(orig.name)}}</div></div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          ${{orig.pdf_url ? `<a class="btn btn-primary" href="${{esc(orig.pdf_url)}}" target="_blank" rel="noopener">View PDF</a>` : ""}}
          ${{orig.pdf_url ? `<a class="btn" href="${{esc(orig.pdf_url)}}" download>Download PDF</a>` : ""}}
          ${{orig.docx_url ? `<a class="btn" href="${{esc(orig.docx_url)}}" download>Download Word</a>` : ""}}
        </div>
      </div>`;

      const renderGroup = (title, items) => {{
        let block = `<h3 style="margin:16px 0 10px;color:var(--purple);font-size:0.95rem;">${{title}} (${{items.length}})</h3>`;
        if (!items.length) return block + `<p class="panel-sub">No files in this directory.</p>`;
        return block + items.map((item, idx) => `
          <div class="resume-card">
            <div>
              <strong>${{esc(item.stem)}}</strong> <span class="pill pill-purple">${{esc(item.status)}}</span>
              <div style="color:var(--muted);font-size:0.8rem;margin-top:4px;">
                Generated: ${{esc(item.generated_at)}} &middot; Job: ${{esc(item.job_title)}} &middot; AI Model: ${{esc(item.ai_model)}}
              </div>
              ${{item.matched_skills.length ? `<div style="color:var(--cyan);font-size:0.78rem;margin-top:3px;">Matched Skills: ${{esc(item.matched_skills.join(", "))}}</div>` : ""}}
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap;">
              ${{item.pdf_url ? `<a class="btn btn-primary" href="${{esc(item.pdf_url)}}" target="_blank" rel="noopener">View PDF</a>` : ""}}
              ${{item.pdf_url ? `<a class="btn" href="${{esc(item.pdf_url)}}" download>Download PDF</a>` : ""}}
              ${{item.docx_url ? `<a class="btn" href="${{esc(item.docx_url)}}" download>Download Word</a>` : ""}}
              ${{item.text_preview ? `<button class="btn" onclick='openCompareModal(${{JSON.stringify(item.stem)}}, ${{JSON.stringify(item.text_preview)}})'>Compare</button>` : ""}}
            </div>
          </div>`).join("");
      }};

      htmlOut += renderGroup("AI Customized Resumes", r.customized);
      htmlOut += renderGroup("Verification Sample Resumes", r.verification);
      document.getElementById("resumesContainer").innerHTML = htmlOut;
    }}

    function previewEml(idx) {{
      const p = DATA.eml_previews[idx];
      if (!p) return;
      document.getElementById("modalTitle").textContent = p.subject;
      document.getElementById("modalBody").innerHTML = `
        <div class="meta" style="margin-bottom:10px;">To: <strong>${{esc(maskEmailVal(p.to))}}</strong> &middot; Attachment: <strong>${{esc(p.attachment)}}</strong></div>
        <div class="compare-col" style="max-height:460px;">${{esc(p.body)}}</div>`;
      document.getElementById("modalBackdrop").classList.add("open");
    }}

    function renderOutreach() {{
      const tbl = document.getElementById("outreachTable");
      const previews = DATA.eml_previews || [];
      const threads = DATA.outreach.threads || [];
      const rows = [
        ...threads.map(t => ({{ ...t, isPreview: false }})),
        ...previews.map((p, idx) => ({{
          recruiter_name: "Not provided",
          recruiter_email: p.to,
          subject: p.subject,
          attachment: p.attachment,
          sent_at: p.created_at,
          delivery_status: p.status,
          mode: p.mode,
          rel_url: p.rel_url,
          previewIdx: idx,
          isPreview: true,
        }}))
      ];
      if (!rows.length) {{ tbl.innerHTML = "<tr><td style='color:var(--muted);'>No email previews or sent history recorded.</td></tr>"; return; }}
      tbl.innerHTML = `<thead><tr><th>Recipient</th><th>Subject</th><th>Attachment</th><th>Date</th><th>Mode</th><th>Status</th><th>Actions</th></tr></thead><tbody>` +
        rows.map(r => `<tr>
          <td style="color:var(--cyan);">${{esc(maskEmailVal(r.recruiter_email))}}</td>
          <td>${{esc(r.subject)}}</td>
          <td>${{esc(r.attachment || "Resume")}}</td>
          <td>${{esc(r.sent_at)}}</td>
          <td><span class="pill pill-purple">${{esc(r.mode)}}</span></td>
          <td><span class="pill pill-cyan">${{esc(r.delivery_status)}}</span></td>
          <td>${{r.isPreview ? `<button class="btn" style="padding:4px 8px;font-size:0.75rem;" onclick="previewEml(${{r.previewIdx}})">Preview</button> <a class="btn" style="padding:4px 8px;font-size:0.75rem;" href="${{esc(r.rel_url)}}" download>Download .eml</a>` : "Recorded in CSV"}}</td>
        </tr>`).join("") + `</tbody>`;
    }}

    function renderFollowupsAndReplies() {{
      const threads = (DATA.outreach.threads || []).filter(t => t.mode === "Live Mode");
      const fuTbl = document.getElementById("followupsTable");
      const repTbl = document.getElementById("repliesTable");
      if (!threads.length) {{
        fuTbl.innerHTML = "<tr><td style='color:var(--muted);'>No live recruiter outreach threads recorded yet.</td></tr>";
        repTbl.innerHTML = "<tr><td style='color:var(--muted);'>No Gmail replies recorded yet.</td></tr>";
        return;
      }}
      fuTbl.innerHTML = `<thead><tr><th>Subject</th><th>Recruiter Email</th><th>Initial Sent</th><th>Follow-up Due</th><th>Follow-up Status</th><th>Reply Status</th><th>Count</th></tr></thead><tbody>` +
        threads.map(t => `<tr>
          <td>${{esc(t.subject)}}</td>
          <td style="color:var(--cyan);">${{esc(maskEmailVal(t.recruiter_email))}}</td>
          <td>${{esc(t.sent_at)}}</td>
          <td>${{esc(t.due_date)}}</td>
          <td><span class="pill pill-purple">${{esc(t.followup_status)}}</span></td>
          <td><span class="pill ${{t.reply_status === 'Replied' ? 'pill-green' : 'pill-cyan'}}">${{esc(t.reply_status)}}</span></td>
          <td>${{t.followup_count}}</td>
        </tr>`).join("") + `</tbody>`;

      const replied = threads.filter(t => t.reply_status === "Replied");
      repTbl.innerHTML = replied.length
        ? `<thead><tr><th>Subject</th><th>Recruiter Email</th><th>Initial Sent</th><th>Status</th></tr></thead><tbody>` +
          replied.map(t => `<tr><td>${{esc(t.subject)}}</td><td style="color:var(--cyan);">${{esc(maskEmailVal(t.recruiter_email))}}</td><td>${{esc(t.sent_at)}}</td><td><span class="pill pill-green">Replied</span></td></tr>`).join("") + `</tbody>`
        : "<tr><td style='color:var(--muted);'>No Gmail replies recorded yet.</td></tr>";
    }}

    function renderReportsTab() {{
      const s = DATA.current_stats;
      const excelWrap = document.getElementById("excelExportWrap");
      excelWrap.innerHTML = DATA.meta.latest_xlsx
        ? `<a class="btn" href="${{esc(DATA.meta.latest_xlsx)}}" download>Download Recruiter Excel (.xlsx)</a>`
        : `<button class="btn" onclick="downloadRecruitersCSV()">Download Recruiter CSV</button>`;

      document.getElementById("reportsSummaryGrid").innerHTML = `
        <div class="panel" style="margin:0;">
          <h2>Current Execution Statistics (${{esc(DATA.meta.data_source)}})</h2>
          <table>
            <tr><td>Posts Loaded</td><td><strong>${{s.total_posts}}</strong></td></tr>
            <tr><td>Within 24 Hours</td><td><strong>${{s.within_24h}}</strong></td></tr>
            <tr><td>US-Based Jobs</td><td><strong>${{s.us_based}}</strong></td></tr>
            <tr><td>Eligible C2C Jobs</td><td><strong>${{s.eligible_c2c}}</strong></td></tr>
            <tr><td>Rejected Posts</td><td><strong>${{s.rejected}}</strong></td></tr>
            <tr><td>Unique Recruiters</td><td><strong>${{s.unique_recruiters}}</strong></td></tr>
            <tr><td>Newly Saved / Previously Saved</td><td><strong>${{s.newly_saved}} / ${{s.previously_saved}}</strong></td></tr>
          </table>
        </div>
        <div class="panel" style="margin:0;">
          <h2>Historical Outreach Statistics</h2>
          <table>
            <tr><td>Live Emails Sent</td><td><strong>${{s.emails_sent}}</strong></td></tr>
            <tr><td>Controlled Test Emails</td><td><strong>${{s.test_emails_sent}}</strong></td></tr>
            <tr><td>Replies Received</td><td><strong>${{s.replies_received}}</strong></td></tr>
            <tr><td>Follow-ups Sent</td><td><strong>${{s.followups_sent}}</strong></td></tr>
            <tr><td>Pending Follow-ups</td><td><strong>${{s.pending_followups}}</strong></td></tr>
            <tr><td>Response Rate</td><td><strong>${{esc(s.response_rate)}}</strong></td></tr>
          </table>
        </div>`;
    }}

    function toCSV(rows, cols) {{
      const escapeCell = v => '"' + String(v ?? "").replace(/"/g, '""') + '"';
      return [cols.join(","), ...rows.map(r => cols.map(c => escapeCell(r[c])).join(","))].join("\\r\\n");
    }}
    function triggerDownload(filename, content, mime="text/csv;charset=utf-8;") {{
      const blob = new Blob([content], {{ type: mime }});
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = filename;
      a.click();
      URL.revokeObjectURL(a.href);
    }}
    function downloadRecruitersCSV() {{
      const src = DATA.stored_recruiters.length ? DATA.stored_recruiters : DATA.eligible_posts;
      triggerDownload("recruiters_export.csv", toCSV(src, ["recruiter_name","email","company","job_title","location","employment_type","status","post_url"]));
    }}
    function downloadEligibleCSV() {{
      triggerDownload("eligible_jobs.csv", toCSV(DATA.eligible_posts, ["job_title","company","recruiter_name","email","location","employment_type","skills","posted_at","post_url"]));
    }}
    function downloadRejectedCSV() {{
      triggerDownload("rejected_jobs.csv", toCSV(DATA.rejected_posts, ["job_title","company","location","employment_type","rejection_reason","posted_at","post_url"]));
    }}
    function closeModal(e) {{
      if (e.target.id === "modalBackdrop") document.getElementById("modalBackdrop").classList.remove("open");
    }}

    function populateFilters() {{
      const reasons = [...new Set(DATA.rejected_posts.map(p => p.rejection_reason))].sort();
      document.getElementById("rejReasonFilter").innerHTML = `<option value="">All Rejection Reasons</option>` +
        reasons.map(r => `<option value="${{esc(r)}}">${{esc(r)}}</option>`).join("");
      document.getElementById("nav-all-count").textContent = DATA.all_posts.length;
      document.getElementById("nav-elig-count").textContent = DATA.eligible_posts.length;
      document.getElementById("nav-rej-count").textContent = DATA.rejected_posts.length;
    }}

    function renderAll() {{
      renderOverview();
      renderAllPosts();
      renderEligible();
      renderRejected();
      renderContacts();
      renderResumes();
      renderOutreach();
      renderFollowupsAndReplies();
      renderReportsTab();
    }}

    populateFilters();
    renderAll();
  </script>
</body>
</html>
"""
