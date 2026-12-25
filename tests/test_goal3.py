import json, sys
from unittest.mock import Mock
import pytest
import check_resume as check
import resume_customizer as rc

@pytest.mark.parametrize("status",[200,404])
def test_model_check(status,tmp_path,monkeypatch,capsys):
    monkeypatch.setattr(check,'__file__',str(tmp_path/'check_resume.py'))
    monkeypatch.setattr(sys,'argv',['check_resume.py'])
    for k in ['C2C_GEMINI_MODEL','C2C_RESUME_MODE','C2C_EXPORT_PDF','GEMINI_API_KEY']:
        monkeypatch.setenv(k,'secret-test-value')
    def post(url,**kw):
        payload=kw['json']
        prompt=payload['contents'][0]['parts'][0]['text']
        data=json.JSONDecoder().raw_decode(prompt[prompt.index('{"job":'):])[0]
        plan=dict(skills=list(range(len(data['skills']))),bullets=list(range(len(data['bullets']))),rewritten_summary=data['summary'].replace('designing','building'),rewritten_paragraphs=data['bullets'])
        return Mock(status_code=status,json=lambda:dict(candidates=[dict(content=dict(parts=[dict(text=json.dumps(plan))]))]))
    monkeypatch.setattr(rc.requests,'post',post)
    monkeypatch.setattr(rc,'export_pdf',Mock(side_effect=RuntimeError))
    monkeypatch.setattr('builtins.input',Mock(side_effect=['APPROVE','SAVE'] if status==200 else []))
    check.main()
    out=capsys.readouterr().out
    assert 'secret-test-value' not in out
    env=tmp_path/'.env'
    if status==200:
        assert 'Gemini rewrite reviewed' in out, out
        assert 'gemini-3.8-flash' in env.read_text()
        assert 'building' in ' '.join(p.text for p in check.Document(next(tmp_path.rglob('*.docx'))).paragraphs)
    else:
        assert 'HTTP 404' in out and not env.exists()
