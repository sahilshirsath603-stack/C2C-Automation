"""Check Gemini against a fictional profile without sending email or reading any inbox."""
import os,sys,re,hashlib
from pathlib import Path
from dotenv import load_dotenv,set_key
from docx import Document
from candidate_manager import build_default_demo_candidate
from resume_manager import create_demo_resume_docx
from resume_customizer import customize_resume

def main():
    env=Path(__file__).resolve().with_name('.env')
    load_dotenv(env)
    model=sys.argv[1] if len(sys.argv)>1 else 'gemini-3.8-flash'
    if not re.fullmatch(r'gemini-[0-9.]+-flash(?:-lite)?',model):
        raise SystemExit('Expected a Gemini Flash model name.')
    if not os.getenv('GEMINI_API_KEY'): raise SystemExit('GEMINI_API_KEY is missing.')
    print('Testing',model,'using fictional data only. No email will be sent.')
    os.environ.update(C2C_GEMINI_MODEL=model,C2C_RESUME_MODE='gemini',C2C_EXPORT_PDF='true')
    folder=env.parent/'customized_resumes'/'verification'
    folder.mkdir(parents=True,exist_ok=True)
    import tempfile
    with tempfile.TemporaryDirectory() as d:
        source=create_demo_resume_docx(output_path=Path(d)/'fictional.docx')
        c=build_default_demo_candidate()
        c.resume_path=str(source)
        before=hashlib.sha256(source.read_bytes()).digest()
        def confirm(changes):
            for a,b in changes:
                print('Original:',a,'\nProposed:',b,flush=True)
            return input('Type APPROVE if these edits are accurate, or Enter to decline: ').strip()=='APPROVE'
        dest,mode,skills=customize_resume(c,dict(job_title='Java Developer',job_description='Java Spring Boot Docker AWS SQL'),folder,confirm)
        print('Engine:',mode,'\nFile:',dest)
        if before!=hashlib.sha256(source.read_bytes()).digest(): raise RuntimeError('Source changed')
        copy=Document(dest.with_suffix('.docx'))
        print('DOCX readable:',bool(copy.paragraphs),'| Original unchanged: yes')
        print('PDF export:', 'OK' if dest.suffix.lower()=='.pdf' else 'not verified')
        if mode.startswith('Gemini rewrite reviewed'):
            if input('Type SAVE to use this model in the application: ').strip()=='SAVE':
                set_key(str(env),'C2C_GEMINI_MODEL',model,quote_mode='never')
                print('Model saved. Restart the application.')
        else: print('No model change. Full AI rewrite was not approved or verified.')
if __name__=='__main__': main()
