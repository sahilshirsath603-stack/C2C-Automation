"""Authorized job post importer (CSV, Excel, JSON, and manual entry)."""

from __future__ import annotations

import csv
import json
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from data_providers import PostProvider, ProviderResult
from recruiter_extractor import extract_valid_emails, validate_post_url

DATA_SOURCE_LABELS: dict[str, str] = {
    "demo": "DEMO DATA",
    "manual": "MANUAL INPUT",
    "imported": "IMPORTED DATA",
    "csv": "IMPORTED DATA",
    "linkedin": "AUTHORIZED API",
}


def get_data_source_label(data_source: str) -> str:
    """Return canonical display label for a data source."""
    return DATA_SOURCE_LABELS.get((data_source or "demo").strip().lower(), "DEMO DATA")


def _normalize_imported_row(raw: dict[str, Any], source_tag: str) -> dict[str, Any]:
    """Normalize an imported or manually entered job post into standard pipeline fields."""
    desc = str(raw.get("job_description") or raw.get("description") or "").strip()
    raw_email = str(raw.get("recruiter_email") or raw.get("email") or "").strip()
    emails = extract_valid_emails(raw_email, desc)
    primary_email = emails[0] if emails else ""

    raw_url = str(raw.get("post_url") or raw.get("source_url") or raw.get("url") or "").strip()
    valid_url = validate_post_url(raw_url)
    post_url = "" if valid_url == "Not Available" else valid_url

    posted_at = str(raw.get("posted_at") or raw.get("posted_date") or "").strip()
    if not posted_at:
        posted_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

    return {
        "recruiter_name": str(raw.get("recruiter_name") or "").strip(),
        "email": primary_email,
        "company": str(raw.get("company") or "").strip(),
        "job_title": str(raw.get("job_title") or raw.get("title") or "").strip(),
        "location": str(raw.get("location") or "").strip(),
        "employment_type": str(raw.get("employment_type") or "C2C").strip() or "C2C",
        "post_url": post_url,
        "job_description": desc,
        "posted_at": posted_at,
        "data_source": source_tag,
        "is_demo": False,
    }


_RECRUITER_LINE_RE = re.compile(r"^(?:recruiter|name|contact)\s*[:\-]\s*(.+)$", re.IGNORECASE | re.MULTILINE)
_COMPANY_LINE_RE = re.compile(r"^(?:company|client|organization)\s*[:\-]\s*(.+)$", re.IGNORECASE | re.MULTILINE)
_TITLE_LINE_RE = re.compile(r"^(?:job\s*title|role|position|title)\s*[:\-]\s*(.+)$", re.IGNORECASE | re.MULTILINE)
_LOCATION_LINE_RE = re.compile(r"^(?:location|city|where)\s*[:\-]\s*(.+)$", re.IGNORECASE | re.MULTILINE)
_URL_RE = re.compile(r"https?://[^\s<>'\"]+", re.IGNORECASE)
_US_CITY_STATE_RE = re.compile(r"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,2},\s*[A-Z]{2})\b")


def extract_fields_from_description(block: str) -> dict[str, Any]:
    """Automatically extract recruiter, company, title, location, employment type, email, and URL from raw text."""
    text = (block or "").strip()
    if not text:
        raise ValueError("Job description cannot be empty.")

    emails = extract_valid_emails(text)
    primary_email = emails[0] if emails else ""

    rec_match = _RECRUITER_LINE_RE.search(text)
    recruiter_name = rec_match.group(1).strip() if rec_match else ""

    comp_match = _COMPANY_LINE_RE.search(text)
    company = comp_match.group(1).strip() if comp_match else ""

    title_match = _TITLE_LINE_RE.search(text)
    if title_match:
        job_title = title_match.group(1).strip()
    else:
        first_line = next((ln.strip() for ln in text.splitlines() if ln.strip()), "")
        job_title = first_line[:80] if first_line else "Java Developer"

    loc_match = _LOCATION_LINE_RE.search(text)
    if loc_match:
        location = loc_match.group(1).strip()
    else:
        city_state = _US_CITY_STATE_RE.search(text)
        if city_state:
            location = city_state.group(1).strip()
        elif "remote" in text.lower() and ("usa" in text.lower() or "us" in text.lower()):
            location = "Remote, USA"
        else:
            location = "United States"

    lowered = text.lower()
    if "w2 only" in lowered:
        employment_type = "W2 only"
    elif "full-time only" in lowered or "full time only" in lowered:
        employment_type = "Full-time only"
    elif "c2c" in lowered and "w2" in lowered:
        employment_type = "C2C / W2"
    elif "c2c" in lowered or "corp to corp" in lowered or "corp-to-corp" in lowered:
        employment_type = "C2C"
    else:
        employment_type = "C2C"

    url_match = _URL_RE.search(text)
    source_url = url_match.group(0).rstrip(".,)") if url_match else ""

    return _normalize_imported_row(
        {
            "job_description": text,
            "job_title": job_title,
            "company": company,
            "location": location,
            "employment_type": employment_type,
            "recruiter_name": recruiter_name,
            "recruiter_email": primary_email,
            "source_url": source_url,
        },
        source_tag="manual",
    )


def parse_multiline_job_descriptions(raw_text: str) -> list[dict[str, Any]]:
    """Parse one or multiple authorized job descriptions separated by '---' or '==='."""
    cleaned = (raw_text or "").strip()
    if not cleaned:
        raise ValueError("No job description text provided.")

    blocks = [b.strip() for b in re.split(r"\n\s*(?:---+|===+)\s*\n", cleaned) if b.strip()]
    return [extract_fields_from_description(block) for block in blocks]


def create_manual_post_record(
    *,
    job_description: str,
    job_title: str = "",
    company: str = "",
    location: str = "",
    employment_type: str = "C2C",
    posted_date: str = "",
    recruiter_name: str = "",
    recruiter_email: str = "",
    source_url: str = "",
) -> dict[str, Any]:
    """Validate and build a normalized record from manually entered authorized job data."""
    clean_desc = (job_description or "").strip()
    if not clean_desc:
        raise ValueError("Job description cannot be empty.")

    clean_title = (job_title or "").strip()
    if not clean_title:
        # Derive a concise title from the first line if omitted
        first_line = clean_desc.splitlines()[0].strip()[:80]
        clean_title = first_line or "Java Developer"

    return _normalize_imported_row(
        {
            "job_description": clean_desc,
            "job_title": clean_title,
            "company": company,
            "location": location or "United States",
            "employment_type": employment_type or "C2C",
            "posted_date": posted_date,
            "recruiter_name": recruiter_name,
            "recruiter_email": recruiter_email,
            "source_url": source_url,
        },
        source_tag="manual",
    )


def import_posts_from_csv(file_path: Path) -> list[dict[str, Any]]:
    """Import authorized job posts from a CSV file."""
    if not file_path.exists() or not file_path.is_file():
        raise FileNotFoundError(f"CSV file not found: {file_path}")
    with file_path.open("r", newline="", encoding="utf-8") as handle:
        rows = list(csv.DictReader(handle))
    return [_normalize_imported_row(row, "imported") for row in rows if any(str(v).strip() for v in row.values())]


def import_posts_from_json(file_path: Path) -> list[dict[str, Any]]:
    """Import authorized job posts from a JSON file (list of objects)."""
    if not file_path.exists() or not file_path.is_file():
        raise FileNotFoundError(f"JSON file not found: {file_path}")
    data = json.loads(file_path.read_text(encoding="utf-8"))
    if not isinstance(data, list):
        raise ValueError("JSON import file must contain a list of job post objects.")
    return [_normalize_imported_row(item, "imported") for item in data if isinstance(item, dict)]


def import_posts_from_excel(file_path: Path) -> list[dict[str, Any]]:
    """Import authorized job posts from the active sheet of an Excel (.xlsx) workbook."""
    if not file_path.exists() or not file_path.is_file():
        raise FileNotFoundError(f"Excel file not found: {file_path}")
    wb = load_workbook(file_path, read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    headers = [str(h or "").strip() for h in next(rows_iter, ())]
    if not headers:
        return []

    imported: list[dict[str, Any]] = []
    for values in rows_iter:
        if not any(v is not None and str(v).strip() for v in values):
            continue
        row_dict = {headers[i]: (values[i] if i < len(values) else "") for i in range(len(headers))}
        imported.append(_normalize_imported_row(row_dict, "imported"))
    return imported


def import_authorized_posts(file_path: Path) -> list[dict[str, Any]]:
    """Dispatch import by file extension (.csv, .json, .xlsx)."""
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        return import_posts_from_csv(file_path)
    if suffix == ".json":
        return import_posts_from_json(file_path)
    if suffix == ".xlsx":
        return import_posts_from_excel(file_path)
    raise ValueError(f"Unsupported import format '{suffix}'. Supported: .csv, .json, .xlsx")


class ImportedPostProvider(PostProvider):
    """PostProvider wrapping imported or manually entered authorized job records."""

    def __init__(self, posts: list[dict[str, Any]], source_mode: str = "imported") -> None:
        self._posts = [dict(p) for p in posts]
        self.source_mode = source_mode
        self.name = f"ImportedPostProvider ({get_data_source_label(source_mode)})"

    def check_availability(self) -> tuple[bool, str]:
        if not self._posts:
            return False, "No imported or manual job posts provided."
        return True, f"{len(self._posts)} {get_data_source_label(self.source_mode)} post(s) ready."

    def fetch_posts(self, limit: int | None = None) -> ProviderResult:
        ok, msg = self.check_availability()
        if not ok:
            return ProviderResult(self.name, False, msg, [])
        items = self._posts[:limit] if (limit is not None and limit >= 0) else list(self._posts)
        return ProviderResult(self.name, True, msg, items)


def review_manual_posts(raw):
    """Preserve source timestamps and hold unverified records for review."""
    from datetime import timedelta
    now = datetime.now(timezone.utc)
    ready, held = [], []
    for i, text in enumerate(re.split(r"(?m)^\s*(?:---+|===+)\s*$",raw),1):
        if not text.strip():
            continue
        row = extract_fields_from_description(text)
        reasons = []
        stamp = re.search(r"(?im)^\s*(?:posted(?: at)?|date posted)\s*:\s*([^\n]+)",text)
        label = stamp[1].strip() if stamp else ""
        age = re.search(r"(?im)^\s*(?:posted(?: at)?\s*:\s*)?(\d{1,4})\s*(mo|months?|minutes?|mins?|m|hours?|hrs?|h|days?|d|weeks?|w)\b",text)
        dt = None
        if age:
            unit = age[2].lower()
            if not unit.startswith("mo"):
                dt = now - timedelta(minutes=int(age[1])*dict(m=1,h=60,d=1440,w=10080)[unit[0]])
        elif label:
            try:
                dt = datetime.fromisoformat(label.replace("Z","+00:00"))
            except ValueError:
                pass
        if not dt or not dt.tzinfo or dt > now:
            reasons.append("add Posted: 2h or a timestamp with timezone")
        else:
            row["posted_at"] = dt.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
        if not re.search(r"(?im)^\s*(?:location|city|where)[ \t]*:[ \t]*\S",text):
            if re.search(r"(?i)\bremote\s*[,\-]?\s*(?:us|usa|united states)\b",text):
                row["location"]="Remote, USA"
            else:
                reasons.append("add Location: City, ST or country")
        if not re.search(r"(?i)\b(?:c2c|corp[ -]to[ -]corp|w2 only|full[ -]time only)\b",text):
            reasons.append("confirm contract type")
        from linkedin_scraper import bench_signal
        if bench_signal(text) or re.search(r"(?i)\b(?:no\s+c2c|c2c\s+not\s+allowed)\b",text):
            reasons.append("excluded contract or candidate advertising")
        if not _TITLE_LINE_RE.search(text):
            title = next((line.strip() for line in text.splitlines() if re.search(r"(?i)\bjava\b.*\b(?:developer|engineer)\b",line)),None)
            if title:
                row["job_title"]=title[:120]
            else:
                reasons.append("add Title: job title")
        if reasons:
            held.append(f"Post {i}: " + ", ".join(reasons))
        else:
            ready.append(row)
    return ready, held
