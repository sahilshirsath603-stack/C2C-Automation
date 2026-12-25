from types import SimpleNamespace
from unittest.mock import Mock,MagicMock
from datetime import datetime,timezone,timedelta
from dataclasses import replace
from pathlib import Path
import pytest
from client_config import load_config
from candidate_manager import build_default_demo_candidate
from gmail_sender import load_email_history
from imap_reply_detector import save_rows,check_replies
from followup_sender import due,draft,send_followups
from outreach_dashboard import fetch_feed,refresh

@pytest.fixture
def setup(tmp_path):
    cfg=replace(load_config(),test_mode=False,live_email_enabled=True,gmail_address='self@example.com',gmail_app_password='fake',followup_days=3,daily_email_limit=2)
    c=build_default_demo_candidate()
    c.is_demo=False
    row=dict(candidate_name=c.full_name,recruiter_email='person@fictional.org',message_id='<abc@local>',replied='0',status='sent',subject='Java Developer',followup_count='0',sent_at='2026-01-01 00:00:00 UTC')
    cli=SimpleNamespace(config=cfg,history_csv=tmp_path/'history.csv',console=Mock(),reports_dir=tmp_path)
    cli._ask=Mock(side_effect=['1','FOLLOW UP person@fictional.org'])
    save_rows(cli.history_csv,[row])
    return cli,c,row

def mail(headers):
    conn=MagicMock()
    conn.login.return_value=conn.select.return_value=('OK',[])
    conn.uid.side_effect=[('OK',[b'1']),('OK',[(b'x',headers)])]
    conn.__enter__.return_value=conn
    return conn

reply=b'From: person@fictional.org\r\nIn-Reply-To: <abc@local>\r\n\r\n'
wrong=b'From: other@example.com\r\nReferences: <abc@local>\r\n\r\n'
@pytest.mark.parametrize('headers,n',[(reply,1),(wrong,0),(b'Auto-Submitted: auto-replied\r\n'+reply,0),(b'From: person@fictional.org\r\nReferences: <abc@local>\r\n',1)])
def test_matching(setup,headers,n):
    cli,c,r=setup
    conn=mail(headers)
    rows,count=check_replies(cli.config,c,cli.history_csv,Mock(return_value=conn))
    assert count==n and load_email_history(cli.history_csv)[0]['replied']==str(n)
    conn.select.assert_called_with('INBOX',readonly=True)
    assert 'BODY.PEEK' in conn.uid.call_args.args[-1]

def test_boundary(setup):
    cli,c,r=setup
    assert not due([r],c,3,datetime(2026,1,3,tzinfo=timezone.utc))
    assert due([r],c,3,datetime(2026,1,4,tzinfo=timezone.utc))
    assert not due([dict(r,status='test_sent')],c,3,datetime(2026,1,5,tzinfo=timezone.utc))

def test_reply_before_send(setup):
    cli,c,r=setup
    smtp=MagicMock()
    send_followups(cli,c,Mock(side_effect=[mail(wrong),mail(reply)]),smtp)
    smtp.assert_not_called()
    assert load_email_history(cli.history_csv)[0]['replied']=='1'

def test_thread(setup):
    cli,c,r=setup
    smtp=MagicMock()
    server=smtp.return_value.__enter__.return_value
    server.send_message.return_value={}
    send_followups(cli,c,Mock(side_effect=[mail(wrong),mail(wrong)]),smtp)
    msg=server.send_message.call_args.args[0]
    assert msg['In-Reply-To']==msg['References']==r['message_id']
    rows=load_email_history(cli.history_csv)
    assert len(rows)==2 and not due(rows,c,3,datetime.now(timezone.utc))
    h=reply.replace(b'<abc@local>',str(msg['Message-ID']).encode())
    assert check_replies(cli.config,c,cli.history_csv,Mock(return_value=mail(h)))[1]==1
    refresh(cli,c)
    refresh(cli,c)
    html=(cli.reports_dir/'latest_report.html').read_text()
    assert '100.0%' in html and html.count('history-start')==1

def test_test_lockout(setup):
    cli,c,r=setup
    cli.config=replace(cli.config,test_mode=True)
    smtp=MagicMock()
    send_followups(cli,c,Mock(return_value=mail(wrong)),smtp)
    smtp.assert_not_called()

def test_no_data(setup):
    cli,c,r=setup
    save_rows(cli.history_csv,[dict(r,status='test_sent')])
    conn=Mock()
    send_followups(cli,c,conn)
    conn.assert_not_called()

def test_feed():
    r=Mock(status_code=200)
    r.json.return_value={'posts':[{'title':'Java Developer','description':'Hiring C2C','location':'Dallas, TX'}]}
    get=Mock(return_value=r)
    assert 'Dallas, TX' in fetch_feed('https://example.org/posts',get=get)
    assert not get.call_args.kwargs['allow_redirects']
    with pytest.raises(ValueError): fetch_feed('http://example.org/posts',get=get)
