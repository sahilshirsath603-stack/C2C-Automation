"""One reviewed threaded reminder per original live message."""
from datetime import datetime,timedelta,timezone
from email.message import EmailMessage
from email.utils import make_msgid,formatdate
from pathlib import Path
import ssl,smtplib
from imap_reply_detector import check_replies,save_rows,sent_date,pending_rows
from utils.validators import validate_email_address

def due(rows,candidate,days,now):
    return [r for r in pending_rows(rows,candidate) if r['followup_count']=='0'
            and sent_date(r)+timedelta(days=max(1,days))<=now
            and not any(x['status']=='followup:'+r['message_id'] for x in rows)]

def draft(cfg,candidate,r):
    msg=EmailMessage()
    msg['To']=r['recruiter_email']
    msg['From']=cfg.gmail_address
    msg['Subject']='Re: '+r['subject']
    msg['Message-ID']=make_msgid()
    msg['Date']=formatdate(localtime=True)
    msg['In-Reply-To']=msg['References']=r['message_id']
    from gmail_sender import find_matching_candidate_skills
    skills=find_matching_candidate_skills(candidate,{'job_title':r['subject']})
    pitch=(" My background includes "+", ".join(skills[:3])+".") if skills else ""
    msg.set_content(f"Hello,\n\nI wanted to follow up on my application sent on {r['sent_at'][:10]} ({r['subject']}).{pitch} Is the position still open? I would be happy to provide any additional details.\n\nBest regards,\n{candidate.full_name}")
    return msg

def send_followups(cli,candidate,connect=None,transport=None):
    cfg=cli.config
    path=Path(cli.history_csv)
    say=lambda t:cli.console.print(t,markup=False)
    lock=path.with_suffix('.sending')
    lock.touch(exist_ok=False)
    uncertain=False
    try:
        rows,count=check_replies(cfg,candidate,path,connect)
        now=datetime.now(timezone.utc)
        ready=due(rows,candidate,cfg.followup_days,now)
        say(f'New thread replies: {count}. Follow-ups due: {len(ready)}.')
        if not ready or candidate.is_demo or not candidate.is_active or cfg.test_mode or not cfg.live_email_enabled: return
        for i,r in enumerate(ready,1): say(f"{i}. {r['recruiter_email']} | {r['subject']}")
        choice=cli._ask('Review one follow-up by number or Enter to skip',default='').strip()
        if not choice.isdecimal() or len(choice)>5 or not 1<=int(choice)<=len(ready): return
        r=ready[int(choice)-1]
        dest=r['recruiter_email']
        if not validate_email_address(dest)[0] or dest.split('@')[-1].lower() in ('example.com','example.org','example.net'): return
        msg=draft(cfg,candidate,r)
        say(f"To: {dest}\n{msg['Subject']}\n{msg.get_content()}")
        phrase='FOLLOW UP '+dest
        if cli._ask('Type '+phrase+' or Enter to cancel',default='').strip()!=phrase: return
        rows,_=check_replies(cfg,candidate,path,connect)
        current=next((v for v in due(rows,candidate,cfg.followup_days,now) if v['message_id']==r['message_id']),None)
        if not current or current!=r: say('Thread changed. Skipped.'); return
        if sum(v['sent_at'].startswith(now.date().isoformat()) for v in rows)>=cfg.daily_email_limit:
            say('Daily limit reached.'); return
        with (transport or smtplib.SMTP)('smtp.gmail.com',587,timeout=20) as server:
            server.starttls(context=ssl.create_default_context())
            server.login(cfg.gmail_address,cfg.gmail_app_password)
            uncertain=True
            if server.send_message(msg,from_addr=cfg.gmail_address,to_addrs=[dest]): raise RuntimeError('Send refused')
            current['followup_count']='1'
            rows.append(dict(current,status='followup:'+r['message_id'],message_id=str(msg['Message-ID']),
                             subject=str(msg['Subject']),sent_at=now.strftime('%Y-%m-%d %H:%M:%S UTC')))
            save_rows(path,rows)
            uncertain=False
            say('Gmail accepted the follow-up.')
    finally:
        if not uncertain: lock.unlink(missing_ok=True)
        else: say('Uncertain result. Check Sent and history before clearing the .sending lock.')
