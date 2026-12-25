# C2C Recruitment Automation

A Python application for reviewing US contract jobs, preparing tailored applications and tracking recruiter replies. The default configuration uses fictional data and keeps live email disabled.

## Try the offline demo

Use Python 3.11 or later. In Windows PowerShell run

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
Copy-Item .env.example .env
.\.venv\Scripts\python.exe main.py --run-pipeline
Start-Process .\reports\latest_report.html
```

Run the copy command only on first setup. The sample posts are in `data/sample_posts.json`. No Gmail or Gemini credentials are needed for the offline demo.

## Interactive workflow

Start with `.\.venv\Scripts\python.exe main.py`.

| Option | Task |
| --- | --- |
| 1 | Open a role-based search and paste job posts |
| 2 | Check US location, age, role, C2C restrictions and recruiter advertisements |
| 3 | Tailor a resume copy using matched skills and optional Gemini suggestions |
| 4 | Review personalized email drafts and resume attachments |
| 5 | Review threaded follow-ups for unanswered applications |
| 6 | Match Gmail reply headers to recorded messages |
| 7 | Explore the local dashboard and exports |
| 8 | Import saved search results and run the connected workflow |

Option 8 supports saved LinkedIn HTML pages. The normal browser path requires saving the results manually. The optional Playwright path depends on the browser, sign-in and page layout. Only process posts you have permission to use. Relative timestamps reflect the saved page, so use fresh results.

## Optional integrations

- Keep credentials in a local `.env`. Keep `TEST_MODE=true` and `LIVE_EMAIL_ENABLED=false` while evaluating the project.
- For Gmail testing, configure your address, an app password and the same address as the test recipient. Test messages are excluded from recruiter reply rates.
- To enable Gemini, set `C2C_RESUME_MODE=gemini`, `GEMINI_API_KEY` and `C2C_GEMINI_MODEL`. Resume and job excerpts may be sent to Google. Use authorized data and review suggested changes for accuracy.
- Word-based PDF export requires Microsoft Word on Windows and `C2C_EXPORT_PDF=true`. Keep the original resume available.
- Follow-ups require a review step. SMTP acceptance does not confirm inbox delivery.

Generated dashboards, contact lists, email history and resumes can contain personal data. Keep them local.

## Verification

```powershell
.\.venv\Scripts\python.exe -m pytest -q
.\.venv\Scripts\python.exe main.py --diagnostics
```

Tests use fictional fixtures and simulated external services. They do not establish live LinkedIn availability or email delivery.
