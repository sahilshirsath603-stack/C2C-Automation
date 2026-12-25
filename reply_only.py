"""Run from the project root. Sync replies without opening the follow-up workflow."""
from pathlib import Path
import sys, ssl, imaplib
if __name__ == '__main__':
    sys.path.insert(0,str(Path.cwd()))
from imap_reply_detector import check_replies, pending_rows
from gmail_sender import load_email_history
from candidate_manager import CandidateManager
from client_config import load_config, EMAIL_HISTORY_CSV

def sync(cfg,candidate,path,connect=None):
    lock=path.with_suffix('.sending')
    lock.touch(exist_ok=False)
    try:
        if not cfg.gmail_address or not cfg.gmail_app_password:
            raise ValueError('Missing Gmail settings')
        pending=pending_rows(load_email_history(path),candidate)
        if not pending:
            with (connect or imaplib.IMAP4_SSL)('imap.gmail.com',993,ssl_context=ssl.create_default_context(),timeout=25) as mail:
                if mail.login(cfg.gmail_address,cfg.gmail_app_password)[0]!='OK' or mail.select('INBOX',readonly=True)[0]!='OK':
                    raise RuntimeError('Gmail unavailable')
            print('Gmail read-only connection OK. No pending live messages for this profile. Test emails excluded. No headers fetched.')
            return 0
        rows,count=check_replies(cfg,candidate,path,connect)
        print(f'Checked {len(pending)} pending threads. New replies saved: {count}. Still awaiting replies: {len(pending_rows(rows,candidate))}.')
        return count
    finally:
        lock.unlink(missing_ok=True)

if __name__=='__main__':
    try:
        candidate=CandidateManager().get_active_candidate()
        if not candidate: raise SystemExit('No active candidate.')
        sync(load_config(),candidate,EMAIL_HISTORY_CSV)
    except FileExistsError:
        raise SystemExit('Sending lock present. Check pending mail before retrying.')
    except Exception as exc:
        raise SystemExit('Reply sync failed ('+type(exc).__name__+'). Check Gmail settings, connection and history file.')
