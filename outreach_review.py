"""Explicit one-message approval for the compact CLI. Never sends on preview."""
from copy import deepcopy
from datetime import datetime,timezone
from email.utils import make_msgid,formatdate
from pathlib import Path
import smtplib,ssl
from gmail_sender import (load_email_history,record_email_sent,validate_email_address,
                          validate_smtp_config,mask_email)

def review(cli,candidate,batch,transport=None):
    cfg=cli.config
    say=lambda text:cli.console.print(text,markup=False)
    if not batch: return (0,0,0)
    live=cfg.live_email_enabled and not cfg.test_mode
    test=cfg.test_mode and not cfg.live_email_enabled
    if not (live or test):
        say('Preview only. Inconsistent email settings.')
        return (0,0,0)
    if live and (candidate.is_demo or not candidate.is_active):
        say('Live sending blocked for demo or inactive profiles.')
        return (0,0,0)
    if not validate_smtp_config(cfg)[0] or cfg.smtp_host.lower()!='smtp.gmail.com' or cfg.smtp_port!=587:
        say('Offline previews saved. Gmail SMTP is not configured for this workflow.')
        return (0,0,0)
    sender=cfg.gmail_address.strip().lower()
    if not validate_email_address(sender)[0] or (test and cfg.test_recipient_email.strip().lower()!=sender):
        say('Check Gmail address. Test mode requires your own inbox.')
        return (0,0,0)
    for i,(record,message) in enumerate(batch,1):
        say(f"{i}. {record.get('job_title','')} | {record.get('company','')} | {mask_email(record['email'])}")
    label='your own inbox only' if test else 'LIVE recruiter outreach'
    choice=cli._ask(f'Review one email ({label}). Number or Enter to skip',default='').strip()
    if not choice.isdecimal() or len(choice)>6 or not 1<=int(choice)<=len(batch):
        return (0,0,0)
    rec,original=batch[int(choice)-1]
    msg=deepcopy(original)
    dest=sender if test else rec['email'].strip().lower()
    if not validate_email_address(dest)[0] or not dest.isascii():
        say('Invalid recipient. Skipped.')
        return (0,0,0)
    if live and (str(rec.get('is_demo','')).lower()!='false' or rec.get('data_source') not in ('manual','linkedin_posts')
                 or rec.get('candidate_id')!=candidate.candidate_id or rec.get('status')!='pending'
                 or dest.split('@')[-1] in {'example.com','example.org','example.net'}
                 or str(msg['To']).lower()!=dest):
        say('Recipient or candidate not eligible. Skipped.')
        return (0,0,0)
    attachments=list(msg.iter_attachments())
    if len(attachments)!=1 or not attachments[0].get_payload(decode=True):
        say('No resume attached. Skipped.')
        return (0,0,0)
    for field in ('To','Cc','Bcc','From','Date','Message-ID'):
        del msg[field]
    msg['From']=sender
    msg['To']=dest
    msg['Date']=formatdate(localtime=True)
    msg['Message-ID']=make_msgid()
    if test: msg.replace_header('Subject','[TEST] '+str(msg['Subject']))
    show=mask_email(dest) if test else dest
    say(f"To: {show}\nSubject: {msg['Subject']}\nResume: {attachments[0].get_filename()}\n\n"+msg.get_body(preferencelist=('plain',)).get_content())
    phrase='SEND TEST' if test else 'SEND '+dest
    if cli._ask('Confirm with '+phrase+' or Enter to cancel',default='').strip()!=phrase:
        say('Cancelled. No message sent.')
        return (0,0,0)
    history=Path(cli.history_csv)
    lock=history.with_suffix('.sending')
    try:
        lock.touch(exist_ok=False)
    except OSError:
        say('Another send may be in progress. Check history before retrying.')
        return (0,0,0)
    pending=False
    try:
        rows=load_email_history(history)
        today=datetime.now(timezone.utc).date().isoformat()
        sent=[r for r in rows if r.get('status') in ('sent','test_sent','uncertain') or r.get('status','').startswith('followup:')]
        if live and any(r['candidate_name']==candidate.full_name and r['recruiter_email'].lower()==dest and r['status']!='test_sent' for r in sent):
            say('Prior send or uncertain status. Duplicate skipped.')
            return (0,0,0)
        if sum(r['sent_at'].startswith(today) for r in sent)>=cfg.daily_email_limit:
            say('Daily email limit reached.')
            return (0,0,0)
        server=(transport or smtplib.SMTP)('smtp.gmail.com',587,timeout=20)
        try:
            server.ehlo()
            server.starttls(context=ssl.create_default_context())
            server.ehlo()
            server.login(sender,cfg.gmail_app_password)
            pending=True
            if server.send_message(msg,from_addr=sender,to_addrs=[dest]):
                pending=False
                raise smtplib.SMTPException('refused')
            record_email_sent(candidate_name=candidate.full_name,recruiter_email=dest,
                subject=str(msg['Subject']),message_id=str(msg['Message-ID']),
                status='test_sent' if test else 'sent',csv_path=history)
            pending=False
        finally:
            try: server.quit()
            except (OSError,smtplib.SMTPException): pass
        say('Gmail accepted one message. Inbox delivery is unconfirmed.')
        return (int(live),int(test),0)
    except (OSError,smtplib.SMTPException,ValueError):
        say('Uncertain send. Check Gmail Sent and reconcile the .sending lock before retrying.' if pending else 'Gmail or history error. No automatic retry.')
        return (0,0,1)
    finally:
        if not pending: lock.unlink(missing_ok=True)
