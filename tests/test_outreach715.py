from dataclasses import replace
from types import SimpleNamespace
from unittest.mock import Mock
import pytest
from candidate_manager import build_default_demo_candidate
from client_config import load_config
from gmail_sender import generate_eml_previews,load_email_history,find_matching_candidate_skills
from outreach_review import review

@pytest.fixture
def case(tmp_path):
    c=build_default_demo_candidate()
    cfg=replace(load_config(),gmail_address='self@example.com',test_recipient_email='self@example.com',
                gmail_app_password='fake',test_mode=True,live_email_enabled=False,smtp_host='smtp.gmail.com',smtp_port=587,daily_email_limit=1)
    cli=SimpleNamespace(config=cfg,history_csv=tmp_path/'history.csv',console=Mock())
    rec=dict(email='hiring@fictional.invalid',job_title='Java Developer',job_description='Java and AWS',
             company='Demo Co',candidate_id=c.candidate_id,is_demo='True',status='pending',data_source='manual')
    rec['email']='hiring@fictional.org'
    path=tmp_path/'custom.docx'
    path.write_bytes(b'custom resume bytes')
    batch=[]
    generate_eml_previews(c,[rec],config=cfg,history_csv=cli.history_csv,output_dir=tmp_path,
                          preview_attachment=lambda _:path,review_batch=batch)
    smtp=Mock()
    smtp.return_value.send_message.return_value={}
    return cli,c,batch,smtp

def run(case,phrase='SEND TEST'):
    case[0]._ask=Mock(side_effect=['1',phrase])
    return review(*case)

def test_test_message(case):
    cli,c,batch,smtp=case
    assert run(case)==(0,1,0)
    call=smtp.return_value.send_message.call_args
    assert call.kwargs['to_addrs']==['self@example.com']
    msg=call.args[0]
    assert msg['To']=='self@example.com' and msg['Subject'].startswith('[TEST]')
    assert 'Demo Co' in msg.get_body(preferencelist=('plain',)).get_content()
    assert next(msg.iter_attachments()).get_payload(decode=True)==b'custom resume bytes'
    assert load_email_history(cli.history_csv)[0]['status']=='test_sent'
    assert run(case)==(0,0,0)
    smtp.return_value.send_message.assert_called_once()

def test_cancel(case):
    assert run(case,'')==(0,0,0)
    case[3].assert_not_called()

def test_other_inbox(case):
    case[0].config=replace(case[0].config,test_recipient_email='other@example.com')
    assert run(case)==(0,0,0)
    case[3].assert_not_called()

def test_live_gate_and_repeat(case):
    cli,c,batch,smtp=case
    cli.config=replace(cli.config,test_mode=False,live_email_enabled=True,daily_email_limit=5)
    phrase='SEND hiring@fictional.org'
    assert run(case,phrase)==(0,0,0)
    c.is_demo=False
    assert run(case,phrase)==(0,0,0)
    batch[0][0]['is_demo']='False'
    assert run(case,'SEND TEST')==(0,0,0)
    smtp.assert_not_called()
    assert run(case,phrase)==(1,0,0)
    assert run(case,phrase)==(0,0,0)
    smtp.return_value.send_message.assert_called_once()

def test_uncertain(case):
    case[3].return_value.send_message.side_effect=TimeoutError()
    assert run(case)==(0,0,1)
    assert run(case)==(0,0,0)
    case[3].return_value.send_message.assert_called_once()

def test_skill_boundaries():
    c=build_default_demo_candidate()
    assert 'Java' not in find_matching_candidate_skills(c,{'job_title':'JavaScript Developer'})
    assert find_matching_candidate_skills(c,{'job_title':'Rust developer'})==[]
