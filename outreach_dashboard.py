"""Optional approved HTTPS JSON feed and candidate history dashboard."""
import os,re,html,json
from pathlib import Path
from urllib.parse import urlsplit
from datetime import datetime,timezone
import requests
from gmail_sender import load_email_history
from followup_sender import due

def fetch_feed(url,token='',get=None,roles=None):
    u=urlsplit(url)
    if u.scheme!='https' or not u.hostname or u.username or u.password: raise ValueError('Invalid feed')
    h={'Accept':'application/json'}
    if token: h['Authorization']='Bearer '+token
    params={'roles':','.join(roles),'country':'US','hours':24,'contract':'C2C'} if roles else {}
    r=(get or requests.get)(url,params=params,headers=h,allow_redirects=False,timeout=(5,20))
    if r.status_code!=200: raise ValueError('Feed unavailable')
    data=r.json()
    rows=data.get('posts') if isinstance(data,dict) else data
    if not isinstance(rows,list) or not rows: raise ValueError('No feed rows')
    blocks=[]
    for row in rows[:100]:
        if not isinstance(row,dict): raise ValueError('Bad record')
        text=str(row.get('job_description') or row.get('description') or '').strip()
        if not text: raise ValueError('Missing description')
        fields=[]
        for key,label in [('job_title','Title'),('title','Title'),('location','Location'),('posted_at','Posted'),('employment_type','Contract'),('recruiter_name','Recruiter'),('company','Company'),('email','Email'),('post_url','Source')]:
            if row.get(key): fields.append(label+': '+' '.join(str(row[key]).split()))
        blocks.append('\n'.join(fields+[re.sub(r'(?m)^[ \t]*(?:---+|===+)[ \t]*$','',text)]))
    return '\n---\n'.join(blocks)

def resume_panel(root,candidate):
    from resume_manager import resolve_resume_path
    from urllib.parse import quote
    def link(p):
        if not p.is_file() or p.suffix.lower() not in ('.docx','.pdf'):
            return ''
        p=p.resolve()
        url='../'+quote(p.relative_to(root).as_posix()) if p.is_relative_to(root) else p.as_uri()
        label='Open PDF' if p.suffix.lower()=='.pdf' else 'Download Word'
        attr='target="_blank" rel="noopener"' if label=='Open PDF' else 'download'
        return f'<a href="{html.escape(url,quote=True)}" {attr}>{label}</a>'
    source=resolve_resume_path(str(candidate.resume_path or ''),base_dir=root)
    original=link(source)
    panel="""<style>.cvbox a{display:inline-block;border:1px solid #4cacc4;border-radius:8px;padding:7px 12px;color:#83edff;text-decoration:none;margin:4px}.cvbox a:hover{background:#214054}.cvbox article{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;padding:10px 0;border-top:1px solid #304057}.cvbox small{color:#b5c7de;display:block;margin-top:5px}.cvbox summary{margin-top:12px}</style>
    <section class="history cvbox"><h2>Resumes</h2>"""
    panel+='<article><div>Original resume<small>'+html.escape(source.name)+'</small></div>'+(original or 'No file available')+'</article>'
    base=root/'customized_resumes'
    panel+='<p>Customized files from all profiles on this computer. Check the document before sharing.</p>'
    for folder,title in [(base,'Customized resumes'),(base/'verification','Verification samples')]:
        groups={}
        for p in folder.glob('*'):
            if p.suffix.lower() in ('.pdf','.docx') and p.is_file() and p.resolve().is_relative_to(base):
                groups.setdefault(p.stem,[]).append(p)
        items=[]
        for stem,paths in groups.items():
            stamp=max(p.stat().st_mtime for p in paths)
            date=datetime.fromtimestamp(stamp).strftime('%d %b %Y, %H:%M')
            buttons=''.join(link(p) for p in sorted(paths,reverse=True))
            items.append((stamp,f'<article><div>{date}<small>{html.escape(stem)}</small></div><div>{buttons}</div></article>'))
        panel+=f'<details open><summary>{title} ({len(items)})</summary>'
        panel+=(''.join(v for _,v in sorted(items,reverse=True)) or '<p>No files yet.</p>')+'</details>'
    return panel+'</section>'

def refresh(cli, candidate):
    rows = [r for r in load_email_history(cli.history_csv) if r["candidate_name"] == candidate.full_name]
    sent = [r for r in rows if r["status"] == "sent"]
    replies = sum(r["replied"] == "1" for r in sent)
    rate = f"{replies / len(sent):.1%}" if sent else "N/A"
    reminders = sum(r["status"].startswith("followup:") for r in rows)
    tests = sum(r["status"] == "test_sent" for r in rows)
    now = datetime.now(timezone.utc)
    waiting = {r["message_id"] for r in due(rows, candidate, cli.config.followup_days, now)}
    stats = [
        ("Initial emails", len(sent)),
        ("Replied threads", replies),
        ("Reply rate", rate),
        ("Awaiting reply", len(sent) - replies),
        ("Follow-ups sent", reminders),
        ("Due for review", len(waiting)),
        ("Test messages", tests),
    ]
    cli.console.print(" | ".join(f"{k}: {v}" for k, v in stats), markup=False)

    from analytics import PipelineReportData
    from dashboard_builder import build_dashboard_html

    folder = Path(cli.reports_dir)
    folder.mkdir(parents=True, exist_ok=True)
    latest = folder / "latest_report.html"
    snapshot_path = folder / "latest_run_data.json"

    report_data: PipelineReportData | None = None
    if snapshot_path.is_file():
        try:
            snap = json.loads(snapshot_path.read_text(encoding="utf-8"))
            if isinstance(snap, dict) and snap.get("candidate_id") == candidate.candidate_id:
                report_data = PipelineReportData(**{
                    k: v for k, v in snap.items()
                    if k in PipelineReportData.__dataclass_fields__
                })
        except (OSError, json.JSONDecodeError, TypeError):
            report_data = None

    existing_note = ""
    if report_data is None:
        if latest.is_file():
            existing_text = latest.read_text(encoding="utf-8")
            marker = f"Candidate: <strong>{html.escape(candidate.full_name)}</strong> ({html.escape(candidate.candidate_id)})"
            if marker in existing_text:
                if "dashboard-data" not in existing_text:
                    existing_note = re.sub(r"</?header[^>]*>", "", existing_text)
                else:
                    m = re.search(r"<!--history-start-->(.*?)<!--history-end-->", existing_text, flags=re.S)
                    if m:
                        existing_note = m.group(1)
            else:
                import uuid
                (folder / f"previous_report_{uuid.uuid4().hex}.html").write_bytes(latest.read_bytes())
        report_data = PipelineReportData(
            candidate_name=candidate.full_name,
            candidate_id=candidate.candidate_id,
            data_source=getattr(cli.config, "linkedin_data_mode", "demo"),
            is_demo_mode=bool(candidate.is_demo),
            executed_at=now.strftime("%Y-%m-%d %H:%M:%S UTC"),
            execution_seconds=0.0,
            candidate_skills=list(getattr(candidate, "technical_skills", [])),
            candidate_resume_path=str(getattr(candidate, "resume_path", "")),
            followup_days=int(getattr(cli.config, "followup_days", 3)),
        )

    page = build_dashboard_html(
        report_data,
        root_dir=folder.resolve().parent,
        history_csv=Path(cli.history_csv),
        reports_dir=folder,
        recruiters_csv=Path(getattr(cli, "recruiters_csv", folder.resolve().parent / "data" / "recruiters.csv")),
        candidate=candidate,
        review_note=existing_note,
    )
    temp = folder / "latest_report.tmp"
    temp.write_text(page, encoding="utf-8")
    temp.replace(latest)
