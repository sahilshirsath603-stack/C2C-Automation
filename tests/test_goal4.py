from tests.test_outreach715 import case,run
from gmail_sender import render_personalized_email

def test_dispatch(case):
    cli,c,batch,smtp=case
    assert run(case)==(0,1,0)
    msg=smtp.return_value.send_message.call_args.args[0]
    assert 'Java and AWS' in msg.get_body(preferencelist=('plain',)).get_content()
    assert 'Java and AWS' in msg.get_body(preferencelist=('html',)).get_content()
    assert next(msg.iter_attachments()).get_payload(decode=True)==b'custom resume bytes'
    assert smtp.return_value.starttls.called
    assert smtp.return_value.send_message.call_args.kwargs['to_addrs']==['self@example.com']

def test_focus(case):
    c=case[1]
    m=render_personalized_email(c,dict(job_title='Java Developer',job_description='Rust, Docker and Spring Boot',company='Demo Co'))
    assert 'Docker and Spring Boot' in m.body_text and 'Rust' not in m.body_text
    assert 'Demo Co' in m.body_text
