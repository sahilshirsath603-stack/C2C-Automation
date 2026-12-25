import pytest, json
from pathlib import Path
from email import policy
from email.parser import BytesParser
from docx import Document
import resume_customizer as rc
from resume_manager import create_demo_resume_docx
from candidate_manager import build_default_demo_candidate
from gmail_sender import generate_eml_previews
from unittest.mock import Mock

@pytest.mark.parametrize('mode',['offline','gemini','invalid','pdf_error'])
def test_resume(tmp_path,monkeypatch,mode):
    src=create_demo_resume_docx(output_path=tmp_path/'original.docx')
    raw=src.read_bytes()
    c=build_default_demo_candidate()
    c.resume_path=str(src)
    row=dict(job_title='Java Developer',email='demo@example.com',job_description='Docker Kubernetes SQL Rust')
    monkeypatch.setenv('C2C_EXPORT_PDF','true' if mode=='pdf_error' else 'false')
    monkeypatch.setenv('C2C_RESUME_MODE','gemini' if mode in ('invalid','gemini') else 'offline')
    monkeypatch.setenv('GEMINI_API_KEY','fake')
    monkeypatch.setenv('C2C_GEMINI_MODEL','gemini-test')
    monkeypatch.setattr(rc,'export_pdf',Mock(side_effect=RuntimeError()))
    res=Mock(status_code=200)
    plan={'skills':[2,3,1,0],'bullets':[1,2,0]} if mode=='gemini' else {'skills':['Rust']}
    res.json.return_value={'candidates':[{'content':{'parts':[{'text':json.dumps(plan)}]}}]}
    request=Mock(return_value=res)
    monkeypatch.setattr(rc.requests,'post',request)
    dest,label,skills=rc.customize_resume(c,row,tmp_path)
    assert (label=='Gemini ranking')==(mode=='gemini')
    assert request.called==(mode in ('gemini','invalid'))
    assert src.read_bytes()==raw and dest!=src
    doc=Document(dest)
    assert 'Relevant skills:' in doc.paragraphs[4].text and 'Rust' not in str(skills)
    assert 'Containerized' in doc.paragraphs[9].text
    assert doc.paragraphs[8].runs[0].bold
    batch=generate_eml_previews(c,[row],output_dir=tmp_path,history_csv=tmp_path/'history.csv',preview_attachment=lambda r:dest)
    msg=BytesParser(policy=policy.default).parsebytes(batch.eml_paths[0].read_bytes())
    assert next(msg.iter_attachments()).get_payload(decode=True)==dest.read_bytes()
