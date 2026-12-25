from linkedin_notifications import extract,collect
from email.message import EmailMessage
from email.utils import format_datetime
from datetime import datetime,timezone,timedelta
from unittest.mock import MagicMock,Mock
from types import SimpleNamespace
import main
from pathlib import Path
now=datetime.now(timezone.utc).replace(microsecond=0)
url='https://www.linkedin.com/posts/author_activity-1234567890123456789-test'
def email(text='2h',domain='linkedin.com',date=now):
    msg=EmailMessage()
    msg['From']='updates@'+domain
    msg['Date']=format_datetime(date)
    msg.set_content(f'<p>{text}</p><p>Hiring Java Developer C2C in Dallas, TX. Contact jobs@example.com</p><a href="{url}?tracking=private">View post</a>',subtype='html')
    return msg.as_bytes()
def test_recent():
    link,body=extract(email(),now)
    assert link==url and 'private' not in body and (now-timedelta(hours=2)).isoformat() in body
    assert not extract(email(domain='notlinkedin.com'),now)
    assert not extract(email(date=now-timedelta(days=2)),now)
    assert not extract(email('https://linkedin.com/posts/another-post'),now)
    assert 'Posted:' not in extract(email('New post'),now)[1]
def test_readonly():
    client=MagicMock()
    client.__enter__.return_value=client
    client.login.return_value=client.select.return_value=('OK',[])
    client.uid.side_effect=[('OK',[b'1 2']),('OK',[(b'1',email()),(b'2',email())])]
    data=collect(SimpleNamespace(gmail_address='demo@example.com',gmail_app_password='fake'),Mock(return_value=client),now)
    assert data.count('jobs@example.com')==1
    client.select.assert_called_once_with('INBOX',readonly=True)
    assert 'PEEK' in client.uid.call_args.args[-1]
def test_pipeline(tmp_path,monkeypatch):
    from candidate_manager import CandidateManager
    import linkedin_notifications
    cli=main.RecruitmentCLI
    class Local(main.SimpleCLI):
        def __init__(self):
            super().__init__(candidate_manager=CandidateManager(storage_path=tmp_path/'cand.json'),reports_dir=tmp_path,recruiters_csv=tmp_path/'record.csv',history_csv=tmp_path/'history.csv',email_previews_dir=tmp_path/'email',input_fn=lambda _: (_ for _ in ()).throw(AssertionError()))
    monkeypatch.setattr(main,'SimpleCLI',Local)
    monkeypatch.setattr(linkedin_notifications,'collect',lambda c:extract(email(),now)[1])
    assert main.main(['--linkedin-mail'])==0
    html=(tmp_path/'latest_report.html').read_text(encoding='utf8')
    assert 'jobs@example.com' in html and 'LINKEDIN_NOTIFICATION' in html
    assert url in next(tmp_path.glob('opening_review*.csv')).read_text(encoding='utf8')
    assert not list(tmp_path.rglob('*.eml'))
    assert 'jobs@example.com' not in (tmp_path/'record.csv').read_text()
