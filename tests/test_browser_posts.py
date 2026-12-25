from pathlib import Path
from unittest.mock import patch,Mock
from io import StringIO
from rich.console import Console
from dataclasses import replace
from candidate_manager import CandidateManager
from resume_manager import create_demo_resume_docx
from main import SimpleCLI
from browser_posts import parse_cards,run

CARD="""<article data-id="urn:li:activity:123456"><a href="/in/person">Test Recruiter</a><span>2h</span><div class="update-components-text">Hiring Java Developer<br>Location: Austin, TX<br>Contract: C2C<br>Java, Spring Boot and AWS<br>Send resume to jobs@example.org</div></article>"""

def test_parse():
    assert len(list(parse_cards(CARD)))==1
    for age in ('2d','24h','1mo',''):
        assert not list(parse_cards(CARD.replace('2h',age)))

def test_offline_flow(tmp_path,monkeypatch):
    monkeypatch.setenv('C2C_RESUME_MODE','offline')
    monkeypatch.setenv('C2C_EXPORT_PDF','false')
    path=tmp_path/'results.html'
    path.write_text('<main>'+CARD+CARD+CARD.replace('123456','321').replace('Austin, TX','Toronto, Canada')+'</main>')
    mgr=CandidateManager(storage_path=tmp_path/'people.json')
    candidate=mgr.get_active_candidate()
    candidate.resume_path=str(create_demo_resume_docx(output_path=tmp_path/'demo.docx'))
    mgr.get_active_candidate=Mock(return_value=candidate)
    buffer=StringIO()
    cli=SimpleCLI(console=Console(file=buffer,width=160),input_fn=lambda q:str(path) if 'HTML file' in q else 'n',candidate_manager=mgr,recruiters_csv=tmp_path/'r.csv',history_csv=tmp_path/'h.csv',reports_dir=tmp_path/'reports',email_previews_dir=tmp_path/'emails')
    cli.config=replace(cli.config,test_mode=True,live_email_enabled=False)
    with patch('main.__file__',str(tmp_path/'main.py')),patch('outreach_review.review',return_value=(0,0,0)) as review,patch('followup_sender.send_followups') as follow:
        cli.goal_action('8',candidate)
        follow.assert_not_called()
        assert not cli.browser_posts
        assert len(cli.openings)==2 and len(cli.last_search_result.accepted_posts)==1,buffer.getvalue()
        review.assert_called_once()
        batch=review.call_args.args[2]
        assert len(batch)==1 and next(batch[0][1].iter_attachments()).get_filename().startswith('resume_')
        assert 'LINKEDIN' in (cli.reports_dir/'latest_report.html').read_text(encoding='utf8')

def test_browser_flow(tmp_path,monkeypatch):
    monkeypatch.setenv('LOCALAPPDATA',str(tmp_path))
    from unittest.mock import MagicMock
    from candidate_manager import build_default_demo_candidate
    from browser_posts import collect
    cli=Mock()
    cli._ask.side_effect=['p','','p','','']
    with patch('playwright.sync_api.sync_playwright') as launch:
        opener=launch.return_value.__enter__.return_value.chromium.launch_persistent_context
        browser=opener.return_value
        browser.pages=[]
        page=browser.new_page.return_value
        page.locator.return_value.first.is_visible.return_value=False
        page.url='https://www.linkedin.com/search/results/content/?keywords=Java'
        page.locator.return_value.first.evaluate.return_value=CARD
        text=collect(cli,build_default_demo_candidate())
        assert text.count('jobs@example.org')==1
        assert 'datePosted=' in page.goto.call_args.args[0]
        browser.close.assert_called_once()

        assert cli._ask.call_count==2
        assert opener.call_args.kwargs['chromium_sandbox'] is True
        first=opener.call_args.kwargs['user_data_dir']
        assert str(tmp_path) in first
        page.goto.side_effect=lambda *args,**kwargs: setattr(page,'url','https://www.linkedin.com/login' if page.goto.call_count==2 else args[0])
        assert collect(cli,build_default_demo_candidate())==text
        assert opener.call_args.kwargs['user_data_dir']==first
        assert cli._ask.call_count==5
        assert browser.close.call_count==2

def test_default_browser(tmp_path):
    from browser_posts import collect
    from candidate_manager import build_default_demo_candidate
    file=tmp_path/'posts.html'
    file.write_text(CARD)
    cli=Mock()
    cli._ask.return_value=''
    with patch('linkedin_login.launch_url_single_tab',return_value=(True,'Opened')) as launch, patch('tkinter.Tk'),patch('tkinter.filedialog.askopenfilename',return_value=str(file)),patch('playwright.sync_api.sync_playwright') as pw:
        assert 'jobs@example.org' in collect(cli,build_default_demo_candidate())
        assert 'datePosted=' in launch.call_args.args[0]
        pw.assert_not_called()
