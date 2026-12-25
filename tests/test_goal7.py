from tests.test_finish720 import setup
from outreach_dashboard import refresh
from imap_reply_detector import save_rows

def test_mixed(setup):
    cli,c,r=setup
    save_rows(cli.history_csv,[dict(r,replied='1',subject='<script>'),dict(r,message_id='<2@local>'),dict(r,status='test_sent'),dict(r,status='followup:<abc@local>'),dict(r,candidate_name='Other')])
    path=cli.reports_dir/'latest_report.html'
    path.write_text(f'<header>Candidate: <strong>{c.full_name}</strong> ({c.candidate_id})</header><p>Jobs loaded</p>')
    for _ in range(2): refresh(cli,c)
    s=path.read_text(encoding='utf8')
    assert '50.0%' in s and 'Jobs loaded' in s and s.count('Latest job search')==1
    assert '<script>' not in s and '&lt;script&gt;' in s and r['recruiter_email'] not in s
    assert 'Follow-ups sent</div><div class="card-value">1' in s
    assert 'Test messages</div><div class="card-value">1' in s

def test_other_profile(setup):
    cli,c,r=setup
    save_rows(cli.history_csv,[dict(r,status='test_sent')])
    path=cli.reports_dir/'latest_report.html'
    path.write_text('<header>Another candidate</header>')
    refresh(cli,c)
    s=path.read_text(encoding='utf8')
    assert 'N/A' in s and 'Another candidate' not in s and 'background:#09111f' in s
    assert next(cli.reports_dir.glob('previous_report*')).read_text()=='<header>Another candidate</header>'
