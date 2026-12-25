# C2C Recruitment Automation System

An end-to-end Python recruitment and cold-outreach automation pipeline for US-based Corp-to-Corp (C2C) contract opportunities, featuring a Rich terminal interface and a self-contained dark-navy SaaS analytics dashboard.

**Author:** Sahil

---

## Project Overview

The C2C Recruitment Automation System streamlines recruiter discovery, job post filtering, AI-assisted resume tailoring, personalized Gmail outreach, threaded follow-ups, IMAP reply detection, and interactive HTML analytics reporting—all with strict safety controls (`TEST_MODE=true`, `LIVE_EMAIL_ENABLED=false` by default) and privacy masking for demonstrations.

---

## Seven Core Recruitment Features

1. **Candidate & Resume Management** (`candidate_manager.py`, `resume_manager.py`)
   - Atomic JSON persistence (`data/candidates.json`) for multi-candidate CRUD, active selection, and demo safeguards.
   - DOCX/PDF resume validation, metadata inspection, and fictional sample resume generation.
2. **Search Configuration & Assisted LinkedIn Discovery** (`search_config.py`, `linkedin_login.py`, `browser_posts.py`)
   - Three selectable search modes (**Broad**, **Recommended**, **Strict**), URL-encoded single-tab browser launch, and approved feed/HTML/file import (`job_importer.py`).
3. **10-Rule Job Filtering & Recruiter Extraction** (`linkedin_scraper.py`, `recruiter_extractor.py`)
   - Role matching, positive/negative keyword filtering, US location validation, 24-hour UTC freshness, C2C eligibility (accepting `C2C / W2` while rejecting `W2 only` / `Full-time only` / bench sales / hotlists), duplicate detection, and CSV/Excel (`.xlsx`) export.
4. **AI Resume Customization** (`resume_customizer.py`, `lock_util.py`)
   - Style-preserving DOCX tailoring using Gemini / Groq / OpenRouter with Word COM locking (`docx2pdf`) for PDF compilation.
5. **Personalized Gmail Outreach & Offline Previews** (`gmail_sender.py`)
   - Editable subject, plain-text, and HTML templates with genuine-skill matching, offline `.eml` generation with attachments, controlled single-recipient SMTP testing (`SEND TEST` confirmation), and daily sending limits.
6. **Threaded Follow-Up Automation** (`followup_sender.py`)
   - Identifies unanswered outreach after `FOLLOWUP_DAYS` and sends threaded follow-ups using `In-Reply-To` and `References` headers.
7. **IMAP Reply Detection & SaaS Analytics Dashboard** (`imap_reply_detector.py`, `analytics.py`, `dashboard_builder.py`, `outreach_dashboard.py`)
   - Scans Gmail INBOX via IMAP SSL to mark replied threads and generates a standalone offline dark-navy HTML dashboard (`reports/latest_report.html`).

---

## Technology Stack

- **Language:** Python 3.11+
- **Terminal UI:** `rich`
- **Data & Exports:** `pandas`, `openpyxl`, `csv`, `json`
- **Document Processing:** `python-docx`, `docx2pdf`, `lxml`
- **Browser & Web:** `playwright`, `requests`
- **Validation & Security:** `email-validator`, `python-dotenv`, `keyring`
- **Email & Protocols:** Python standard library `smtplib`, `imaplib`, `email`
- **Testing:** `pytest`

---

## Architecture

```mermaid
flowchart LR
    A[Rich CLI / main.py] --> B[Candidate & Search Config]
    A --> C[Data Sources: Demo / Import / Browser / Feed]
    C --> D[Job Filter Engine\nlinkedin_scraper.py]
    D --> E[Recruiter Extractor\nrecruiter_extractor.py]
    E --> F[(recruiters.csv)]
    E --> G[AI Resume Customizer\nresume_customizer.py]
    G --> H[Gmail Sender\ngmail_sender.py]
    H --> I[(email_sent_history.csv)]
    I --> J[Follow-up Sender\nfollowup_sender.py]
    I --> K[IMAP Reply Detector\nimap_reply_detector.py]
    F --> L[SaaS Dashboard Builder\ndashboard_builder.py]
    I --> L
    L --> M[reports/latest_report.html]
```

---

## Installation Instructions

1. **Prerequisites**
   - Python **3.11** or newer
   - Windows (required for Microsoft Word COM `docx2pdf` conversion)

2. **Clone and set up virtual environment**
   ```powershell
   git clone <repository-url>
   cd C2C-Automation
   python -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   ```

3. *(Optional)* Install Playwright browser binaries:
   ```powershell
   .\.venv\Scripts\playwright.exe install chromium
   ```

---

## Environment Configuration

1. Copy `.env.example` to `.env`:
   ```powershell
   Copy-Item .env.example .env
   ```
2. Configure variables in `.env` (never commit `.env` to Git):
   - `GMAIL_ADDRESS` / `GMAIL_APP_PASSWORD` — Gmail address and 2FA App Password
   - `SMTP_HOST` / `SMTP_PORT` — Defaults to `smtp.gmail.com:587`
   - `TEST_RECIPIENT_EMAIL` — Target inbox for controlled `[TEST]` emails
   - `GEMINI_API_KEY`, `GROQ_API_KEY`, `OPENROUTER_API_KEY` — Optional AI provider keys
   - `TEST_MODE=true`, `LIVE_EMAIL_ENABLED=false`, `DAILY_EMAIL_LIMIT=10`, `FOLLOWUP_DAYS=3`
   - `LINKEDIN_CLIENT_ID`, `LINKEDIN_CLIENT_SECRET`, `LINKEDIN_REDIRECT_URI`, `LINKEDIN_AUTH_ENABLED`, `LINKEDIN_DATA_MODE`

---

## Application Usage

```powershell
# Launch interactive Rich CLI
.\.venv\Scripts\python.exe main.py

# Run system diagnostics
.\.venv\Scripts\python.exe main.py --diagnostics

# Run offline end-to-end pipeline
.\.venv\Scripts\python.exe main.py --run-pipeline
```

---

## Dashboard Features

Generated automatically at `reports/latest_report.html` (works 100% offline with embedded CSS/JS/SVG):
- **10 Sidebar Sections:** Overview, LinkedIn Job Posts, Eligible Jobs, Rejected Jobs, Recruiter Contacts, AI Customized Resumes, Email Outreach, Follow-ups, Gmail Replies, and Analytics Reports.
- **5 Interactive Charts:** Filtering funnel, Accepted vs. Rejected donut, Outreach activity, Rejection reasons, and Top requested technical skills.
- **Search, Filter, Sort & Pagination:** Expandable job descriptions, exact rejection reasons, and resume side-by-side comparison modal.
- **Privacy & Exports:** 1-click contact masking toggle (`Mask Contacts: ON/OFF`), CSV/Excel exports, `.eml` downloads, and Print/Save as PDF.

---

## Testing Instructions

```powershell
# Run full automated test suite
.\.venv\Scripts\python.exe -m pytest -v
```

---

## Current Limitations and Future Improvements

- **LinkedIn API Access:** Standard OpenID Connect scopes authenticate identity only and do not grant LinkedIn post-search API access; live collection relies on authorized feeds, imported files, or user-assisted browser workflows.
- **Windows Dependency:** `docx2pdf` relies on Microsoft Word COM automation on Windows; cross-platform LibreOffice fallback is a planned enhancement.
- **Offline Dashboard Exports:** Browser-side CSV downloads use client-side Blobs, while `.xlsx` exports are generated alongside the report.
