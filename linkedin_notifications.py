"""Read-only import of recent LinkedIn post notification excerpts."""
import imaplib, ssl, re
from datetime import datetime, timezone, timedelta
from email.parser import BytesParser
from email.policy import default
from email.utils import parseaddr,parsedate_to_datetime
from html.parser import HTMLParser
from urllib.parse import urlsplit,unquote

class Plain(HTMLParser):
    def __init__(self):
        super().__init__()
        self.values=[]
        self.hidden=0
    def handle_starttag(self,t,a):
        if t in ('style','script','head'): self.hidden+=1
        if not self.hidden and t in ('br','div','p','li','tr'): self.values.append('\n')
        if not self.hidden and t=='a':
            url=dict(a).get('href') or ''
            if url.startswith('mailto:'): self.values.append(' '+unquote(url[7:].split('?')[0])+' ')
    def handle_data(self,d):
        if not self.hidden: self.values.append(d)
    def handle_endtag(self,t):
        if t in ('style','script','head'): self.hidden=max(0,self.hidden-1)
        if t in ('div','p','li','tr'): self.values.append('\n')

def extract(raw,now):
    m=BytesParser(policy=default).parsebytes(raw)
    domain=parseaddr(str(m.get('From','')))[1].lower().partition('@')[2]
    if domain!='linkedin.com' and not domain.endswith('.linkedin.com'): return
    sent=parsedate_to_datetime(str(m.get('Date','')))
    if not sent.tzinfo or not now-timedelta(hours=24)<=sent<=now: return
    sent=sent.astimezone(timezone.utc)
    links={}
    versions=[]
    for p in m.walk():
        if p.is_attachment() or p.get_content_type() not in ('text/plain','text/html'): continue
        body=p.get_content()
        for url in re.findall(r"""https://[^\s"'<>()]+""",body):
            u=urlsplit(url)
            if u.hostname not in ('linkedin.com','www.linkedin.com'): continue
            path=u.path.rstrip('.,')
            if not re.match(r'^/(posts/|feed/update/urn:li:activity:)',path): continue
            aid=re.search(r'(?:activity[-:])(\d{10,})',path)
            links[aid[1] if aid else path]='https://www.linkedin.com'+path
        if p.get_content_type()=='text/html':
            parser=Plain()
            parser.feed(body)
            body=''.join(parser.values)
        text=re.sub(r'https?://\S+',' ',body)
        text=re.split(r'(?im)^\s*(?:unsubscribe|you are receiving|this email was intended|manage notifications|you received this email)',text)[0]
        text=re.sub(r'(?im)\S+@(?:[\w.-]+\.)?linkedin\.com\b','',text)
        text=re.sub(r'(?m)^[ \t]*(?:---+|===+)[ \t]*$','',text)
        text='\n'.join(s.strip() for s in text.splitlines() if s.strip())
        if re.search(r'(?i)\b(?:java|spring boot)\b',text) and re.search(r'(?i)\b(?:developer|engineer|c2c)\b',text):
            versions.append(text)
    if len(links)!=1 or not versions: return
    text=max(versions,key=lambda t:('@' in t,len(t)))
    url=next(iter(links.values()))
    match=re.search(r'(?im)^(?:posted(?: at)?:\s*)?(\d{1,3})\s*(min(?:ute)?s?|m|h(?:ou)?rs?|hours?|h|days?|d)\b(?:\s+ago)?(?:\s*[•·].*)?$',text)
    stamp=''
    if match:
        delta=int(match[1])*{'m':1,'h':60,'d':1440}[match[2].lower()[0]]
        stamp='Posted: '+(sent-timedelta(minutes=delta)).isoformat()+'\n'
    text=re.sub(r'(?im)^posted(?: at)?:[^\n]*','',text)
    text=re.sub(r'(?i)\b\d+\s*(?:hours?|minutes?|days?|h|m|d) ago\b','',text)
    text=re.sub(r'(?im)^\d+\s*(?:hours?|minutes?|days?|h|m|d)\b[^\n]*','',text)
    return url,stamp+'Source: '+url+'\n'+text

def collect(cfg,connect=None,now=None):
    if not cfg.gmail_address or not cfg.gmail_app_password: raise ValueError('Missing Gmail settings')
    now=now or datetime.now(timezone.utc)
    def ok(pair):
        if pair[0]!='OK': raise RuntimeError('IMAP failed')
        return pair[1]
    found={}
    with (connect or imaplib.IMAP4_SSL)('imap.gmail.com',993,ssl_context=ssl.create_default_context(),timeout=20) as client:
        ok(client.login(cfg.gmail_address,cfg.gmail_app_password))
        ok(client.select('INBOX',readonly=True))
        ids=ok(client.uid('search',None,'X-GM-RAW','"from:linkedin.com newer_than:2d smaller:1M"'))[0].split()[-100:]
        for i in range(0,len(ids),10):
            parts=ok(client.uid('fetch',b','.join(ids[i:i+10]).decode('ascii'),'(BODY.PEEK[])'))
            for item in parts:
                if not isinstance(item,tuple): continue
                try: result=extract(item[1],now)
                except (LookupError,ValueError,TypeError,UnicodeError,OverflowError): continue
                if result: found[result[0]]=result[1]
    return '\n---\n'.join(found.values())
