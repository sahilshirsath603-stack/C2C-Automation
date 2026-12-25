from outreach_dashboard import resume_panel
from types import SimpleNamespace

def test_resume_links(tmp_path):
    c=SimpleNamespace(resume_path='original file.docx')
    for name in [c.resume_path,'customized_resumes/a.pdf','customized_resumes/a.docx','customized_resumes/verification/sample.pdf','customized_resumes/secret.txt']:
        p=tmp_path/name
        p.parent.mkdir(exist_ok=True,parents=True)
        p.touch()
    h=resume_panel(tmp_path,c)
    assert '../original%20file.docx' in h and 'Customized resumes (1)' in h
    assert '../customized_resumes/verification/sample.pdf' in h and 'secret' not in h
    assert h.count('Open PDF')==2 and h.count('Download Word')==2
