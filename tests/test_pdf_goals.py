from unittest.mock import Mock
from docx import Document
from candidate_manager import build_default_demo_candidate
from resume_manager import create_demo_resume_docx
from linkedin_scraper import matches_candidate_role,is_us_location,_post_dedup_key
from outreach_dashboard import fetch_feed
import resume_customizer as rc
import pytest

def test_qa_and_javascript():
    for title in ('QA Java Developer','JavaScript Developer','SDET'):
        assert not matches_candidate_role({'job_title':title},['Java Developer'])[0]
    assert not is_us_location('Jerusalem')[0]
    assert matches_candidate_role({'job_title':'Lead Java OMS Developer'},['Java Developer'])[0]

def test_same_post():
    a=dict(post_url='https://example.com/post',job_title='Java Developer',location='Austin, TX')
    assert _post_dedup_key(a)!=_post_dedup_key(dict(a,location='Dallas, TX'))

def test_query_parameters():
    get=Mock()
    get.return_value.status_code=200
    get.return_value.json.return_value=[{'description':'Hiring Java Developer C2C'}]
    fetch_feed('https://example.com/jobs',get=get,roles=['Java Developer'])
    assert get.call_args.kwargs['params']==dict(roles='Java Developer',country='US',contract='C2C',hours=24)

@pytest.mark.parametrize('accept,change',[(True,False),(False,False),(True,True)])
def test_rewrite(monkeypatch,tmp_path,accept,change):
    original=create_demo_resume_docx(output_path=tmp_path/'sample.docx')
    c=build_default_demo_candidate()
    c.resume_path=str(original)
    doc=Document(original)
    def rank(job,skills,bullets,summary):
        return dict(skills=list(range(len(skills))),bullets=list(range(len(bullets))),
                    rewritten_summary=summary.replace('designing','building').replace('5 years','9 years' if change else '5 years'),
                    rewritten_paragraphs=bullets)
    monkeypatch.setenv('C2C_RESUME_MODE','gemini')
    monkeypatch.setenv('C2C_EXPORT_PDF','false')
    monkeypatch.setattr(rc,'rank_with_gemini',rank)
    dest,mode,_=rc.customize_resume(c,{'job_title':'Java Developer'},tmp_path,approve=lambda edits:accept)
    out=Document(dest)
    assert ('building' in out.paragraphs[4].text)==(accept and not change)
    assert '9 years' not in out.paragraphs[4].text
    assert out.paragraphs[8].runs[0].bold and doc.paragraphs[4].text==Document(original).paragraphs[4].text

def test_mixed_styles():
    p=Document().add_paragraph()
    p.add_run('Built ')
    p.add_run('Java').bold=True
    rc.replace_runs(p,'Developed Java')
    assert p.text=='Developed Java' and p.runs[1].bold
