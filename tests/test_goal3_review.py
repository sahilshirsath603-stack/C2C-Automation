from docx import Document
from resume_customizer import rewrite_proposal

def test_partial_review():
    d=Document()
    p=d.add_paragraph('5 years in Java')
    b=d.add_paragraph('Built Java APIs')
    notes=[]
    plan=dict(rewritten_summary='9 years in Java',rewritten_paragraphs=['Developed Java APIs'])
    assert rewrite_proposal(plan,[p,b],'Java',notes)==[(b,'Developed Java APIs')]
    assert 'numbers changed' in notes[0]
    assert p.text=='5 years in Java'
