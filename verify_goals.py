"""Local verification. Only --gemini submits fictional examples to the configured Gemini API."""
import argparse,os,tempfile
from pathlib import Path
from dotenv import load_dotenv
from candidate_manager import build_default_demo_candidate
from resume_manager import create_demo_resume_docx
from resume_customizer import customize_resume,export_pdf,load_word_document
from docx import Document

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('--gemini',action='store_true',help='Call Gemini with a fictional resume and synthetic job')
    args=parser.parse_args()
    load_dotenv(Path(__file__).with_name('.env'))
    print('LinkedIn collection: '+('feed URL configured, not verified' if os.environ.get('C2C_FEED_URL') else 'no authorized search feed configured'))
    os.environ['C2C_EXPORT_PDF']='false'
    os.environ['C2C_RESUME_MODE']='gemini' if args.gemini else 'offline'
    with tempfile.TemporaryDirectory() as d:
        c=build_default_demo_candidate()
        src=create_demo_resume_docx(output_path=Path(d)/'fictional.docx')
        c.resume_path=str(src)
        def preview(edits):
            print('Temporary fictional test only. No changes to candidate records.')
            return True
        path,mode,skills=customize_resume(c,dict(job_title='Java Developer',job_description='Java Spring Boot Docker AWS'),d,approve=preview)
        print('Resume engine:',mode)
        print('DOCX readable:',bool(Document(path).paragraphs))
        try:
            pdf=export_pdf(path)
            print('Word PDF export:',pdf.exists())
            converted=load_word_document(pdf)
            print('PDF reimport contains text:',any(p.text.strip() for p in converted.paragraphs))
        except Exception as exc:
            print('Word PDF check incomplete:',type(exc).__name__)
    print('No email sent. No inbox accessed.')
if __name__=='__main__': main()
