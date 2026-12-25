"""Read only the Gmail thread headers for pending outreach."""
import csv,imaplib,os,re,ssl,tempfile
from datetime import datetime,timedelta,timezone
from email.parser import BytesHeaderParser
from email.utils import parseaddr
from email import policy
from pathlib import Path
from gmail_sender import load_email_history
from utils.validators import EMAIL_HISTORY_HEADERS

def save_rows(path,rows):
    path=Path(path)
    with tempfile.NamedTemporaryFile('w',encoding='utf8',newline='',dir=path.parent,delete=False) as f:
        writer=csv.DictWriter(f,fieldnames=EMAIL_HISTORY_HEADERS)
        writer.writeheader()
        writer.writerows(rows)
    os.replace(f.name,path)

def sent_date(r):
    return datetime.strptime(r['sent_at'],'%Y-%m-%d %H:%M:%S UTC').replace(tzinfo=timezone.utc)

def pending_rows(rows,candidate):
    return [r for r in rows if r['status']=='sent' and r['candidate_name']==candidate.full_name
            and r['replied']!='1' and re.fullmatch(r'<[^<>\s]+>',r['message_id'])]

def check_replies(cfg,candidate,path,connect=None):
    rows=load_email_history(path)
    pending=pending_rows(rows,candidate)
    if not pending: return rows,0
    if not cfg.gmail_address or not cfg.gmail_app_password: raise ValueError('Missing Gmail settings')
    lookup={r['message_id']:r for r in pending}
    for r in rows:
        parent=r['status'].removeprefix('followup:')
        if r['status'].startswith('followup:') and parent in lookup:
            lookup[r['message_id']]=lookup[parent]
    since=min(map(sent_date,pending))-timedelta(days=1)
    date=f"{since.day:02d}-{'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()[since.month-1]}-{since.year}"
    def ok(pair):
        if pair[0]!='OK': raise RuntimeError('IMAP incomplete')
        return pair[1]
    with (connect or imaplib.IMAP4_SSL)('imap.gmail.com',993,ssl_context=ssl.create_default_context(),timeout=25) as mail:
        ok(mail.login(cfg.gmail_address,cfg.gmail_app_password))
        ok(mail.select('INBOX',readonly=True))
        ids=ok(mail.uid('search',None,'SINCE',date))[0].split()
        for i in range(0,len(ids),100):
            chunk=ids[i:i+100]
            data=ok(mail.uid('fetch',b','.join(chunk).decode('ascii'),'(BODY.PEEK[HEADER.FIELDS (FROM IN-REPLY-TO REFERENCES AUTO-SUBMITTED)])'))
            parts=[v[1] for v in data if isinstance(v,tuple)]
            if len(parts)!=len(chunk): raise RuntimeError('Partial IMAP result')
            for raw in parts:
                h=BytesHeaderParser(policy=policy.default).parsebytes(raw)
                if str(h.get('Auto-Submitted','no')).lower()!='no': continue
                sender=parseaddr(str(h.get('From','')))[1].lower()
                for ref in re.findall(r'<[^<>\s]+>',str(h.get('In-Reply-To',''))+' '+str(h.get('References',''))):
                    row=lookup.get(ref)
                    if row and sender==row['recruiter_email'].lower(): row['replied']='1'
    count=sum(r['replied']=='1' for r in pending)
    if count: save_rows(path,rows)
    return rows,count
