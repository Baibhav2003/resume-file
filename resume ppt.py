import os
import sys
import json
import re
from dataclasses import dataclass
from typing import List, Dict, Optional

try:
    from docx import Document
    from docx.shared import Pt
except Exception:
    Document = None

@dataclass
class WorkItem:
    title: str
    employer: str
    start_date: str
    end_date: str
    bullets: List[str]

@dataclass
class ResumeData:
    name: str
    contact: Dict[str, str]
    trade: str
    summary: str
    skills: List[str]
    certifications: List[str]
    experience: List[WorkItem]
    education: List[str]
    languages: List[str]
    extras: Dict[str, str]

# Trade suggestions (short list for prototype)
TRADE_SUGGESTIONS = {
    'electrician': {
        'skills': ['AC/DC systems', 'Wiring', 'Circuit troubleshooting', 'Blueprint reading'],
        'certs': ['OSHA 10', 'Journeyman License']
    },
    'plumber': {
        'skills': ['Pipefitting', 'Hydronic systems', 'Drainage troubleshooting', 'Soldering'],
        'certs': ['OSHA 10', 'Plumbing License']
    },
    'welder': {
        'skills': ['MIG/TIG welding', 'Blueprint reading', 'Welding inspection'],
        'certs': ['AWS Certification', 'OSHA 10']
    },
    'carpenter': {
        'skills': ['Framing', 'Finish carpentry', 'Blueprint reading'],
        'certs': ['OSHA 10', 'Carpentry apprenticeship certificate']
    }
}

GENERIC_SKILLS = ['Safety compliance', 'Tool maintenance', 'Problem solving', 'Team collaboration']

# Detect whether we can safely call input()
IS_INTERACTIVE = sys.stdin is not None and sys.stdin.isatty()

def safe_input(prompt: str, default: str = "") -> str:
    """A safe input wrapper. If the environment is non-interactive, return the
    default value and print a short message. Also catches OSError/EOFError.
    """
    try:
        if IS_INTERACTIVE:
            return input(prompt) or default
        else:
            # Non-interactive environment (like sandbox) — use defaults or env JSON
            print(f"[non-interactive] {prompt} -> using default: {default}")
            return default
    except (OSError, EOFError) as e:
        print(f"[input error] {e}; using default: {default}")
        return default

# Allow supplying answers via environment variable RESUME_JSON (JSON string)
# or via a file path RESUME_INPUT (path to a JSON file). This is convenient for
# automated or sandboxed runs.

def load_env_input() -> Optional[Dict]:
    j = os.getenv('RESUME_JSON')
    if j:
        try:
            return json.loads(j)
        except Exception as e:
            print(f"Failed to parse RESUME_JSON: {e}")
    path = os.getenv('RESUME_INPUT')
    if path and os.path.exists(path):
        try:
            with open(path, 'r', encoding='utf8') as f:
                return json.load(f)
        except Exception as e:
            print(f"Failed to read RESUME_INPUT file {path}: {e}")
    return None

# Simple heuristic bullet generator (no external AI required)
def generate_bullets(brief: str, n: int = 4) -> List[str]:
    base = re.sub(r"\s+", " ", brief.strip())
    if not base:
        return []
    heuristics = [
        f"Performed {base} safely and efficiently.",
        f"Operated and maintained tools and equipment used for {base}.",
        f"Collaborated with team members to complete {base} tasks on schedule.",
        f"Followed safety procedures and delivered quality results while {base}."
    ]
    return heuristics[:n]

class ResumeBuilder:
    def suggest_for_trade(self, trade: str) -> Dict[str, List[str]]:
        t = (trade or '').lower()
        for k in TRADE_SUGGESTIONS:
            if k in t or t in k:
                return TRADE_SUGGESTIONS[k]
        return {'skills': GENERIC_SKILLS, 'certs': []}

    def generate_bullets_for_job(self, brief: str, n: int = 4) -> List[str]:
        return generate_bullets(brief, n=n)

    def build_resume(self, data: ResumeData) -> Dict[str, str]:
        text = f"""{data.name}
{data.contact.get('phone','')} | {data.contact.get('email','')} | {data.contact.get('city','')}

SUMMARY
{data.summary}

SKILLS
{', '.join(data.skills)}

CERTIFICATIONS
{', '.join(data.certifications)}

EXPERIENCE
"""
        for ex in data.experience:
            text += f"\n{ex.title} — {ex.employer} ({ex.start_date} - {ex.end_date})\n"
            for b in ex.bullets:
                text += f" - {b}\n"
        text += f"\nEDUCATION\n{'; '.join(data.education)}\n\nLANGUAGES\n{', '.join(data.languages)}\n"

        out_dir = os.path.abspath('resumes_output')
        os.makedirs(out_dir, exist_ok=True)
        safe_name = re.sub(r"[^A-Za-z0-9]+", "_", data.name) or 'resume'
        txt_path = os.path.join(out_dir, f"{safe_name}.txt")
        with open(txt_path, 'w', encoding='utf8') as f:
            f.write(text)

        # Optionally write DOCX if python-docx is installed
        docx_path = None
        if Document is not None:
            try:
                doc = Document()
                style = doc.styles['Normal']
                style.font.name = 'Arial'
                style.font.size = Pt(11)
                doc.add_heading(data.name, level=0)
                doc.add_paragraph(f"{data.contact.get('phone','')} | {data.contact.get('email','')} | {data.contact.get('city','')}")
                doc.add_heading('Summary', level=1)
                doc.add_paragraph(data.summary)
                doc.add_heading('Skills', level=1)
                doc.add_paragraph(', '.join(data.skills))
                doc.add_heading('Certifications', level=1)
                doc.add_paragraph(', '.join(data.certifications))
                doc.add_heading('Experience', level=1)
                for ex in data.experience:
                    p = doc.add_paragraph()
                    p.add_run(f"{ex.title} — {ex.employer} ({ex.start_date} - {ex.end_date})").bold = True
                    for b in ex.bullets:
                        doc.add_paragraph(f"• {b}")
                doc.add_heading('Education', level=1)
                doc.add_paragraph('; '.join(data.education))
                doc.add_heading('Languages', level=1)
                doc.add_paragraph(', '.join(data.languages))
                docx_path = os.path.join(out_dir, f"{safe_name}.docx")
                doc.save(docx_path)
            except Exception as e:
                print(f"Failed to save DOCX: {e}")

        return {'text': text, 'txt_path': txt_path, 'docx_path': docx_path}

# Helper to build ResumeData either from interactive prompts or from environment JSON

def collect_resume_data() -> ResumeData:
    # First try to load structured input from environment variables (for non-interactive runs)
    env_input = load_env_input()
    if env_input:
        print('[env input] Loaded resume data from RESUME_JSON or RESUME_INPUT file')
        # Validate some fields and fill defaults
        name = env_input.get('name', 'Unnamed Worker')
        contact = env_input.get('contact', {})
        trade = env_input.get('trade', 'general')
        summary = env_input.get('summary', f"Experienced {trade} professional.")
        skills = env_input.get('skills') or TRADE_SUGGESTIONS.get(trade, {}).get('skills', GENERIC_SKILLS)
        certs = env_input.get('certifications') or TRADE_SUGGESTIONS.get(trade, {}).get('certs', [])
        experience_list = []
        for ex in env_input.get('experience', []):
            experience_list.append(WorkItem(title=ex.get('title','Worker'), employer=ex.get('employer',''), start_date=ex.get('start',''), end_date=ex.get('end',''), bullets=ex.get('bullets',[])))
        if not experience_list:
            # Put a placeholder experience if none provided
            experience_list = [WorkItem(title='Worker', employer='Local Employer', start_date='2020', end_date='Present', bullets=[])]
        education = env_input.get('education', [])
        languages = env_input.get('languages', ['English'])
        extras = env_input.get('extras', {})
        return ResumeData(name=name, contact=contact, trade=trade, summary=summary, skills=skills, certifications=certs, experience=experience_list, education=education, languages=languages, extras=extras)

    # If interactive, use safe_input to prompt the user
    builder = ResumeBuilder()
    print('\nAI Resume Builder — Blue-Collar (CLI Mode)')
    name = safe_input('Full name: ', 'Unnamed Worker').strip()
    phone = safe_input('Phone: ', '').strip()
    email = safe_input('Email: ', '').strip()
    city = safe_input('City: ', '').strip()
    trade = safe_input('Trade (electrician/plumber/welder/carpenter/other): ', 'general').strip()

    suggestions = builder.suggest_for_trade(trade or 'general')
    print('\nSuggested skills:', ', '.join(suggestions['skills']))
    print('Suggested certifications:', ', '.join(suggestions['certs']))

    skills_raw = safe_input('Enter skills (comma separated) or press Enter to use suggested: ', ', '.join(suggestions['skills']))
    certs_raw = safe_input('Enter certifications (comma separated) or press Enter to use suggested: ', ', '.join(suggestions['certs']))

    brief = safe_input('Describe a recent job task for bullet generation: ', '').strip()
    bullets = builder.generate_bullets_for_job(brief, n=4) if brief else []

    exp_title = safe_input('Most recent job title: ', 'Worker').strip()
    exp_employer = safe_input('Employer: ', 'Local Employer').strip()
    exp_start = safe_input('Start year: ', '2020').strip()
    exp_end = safe_input('End year or Present: ', 'Present').strip()

    work = WorkItem(title=exp_title, employer=exp_employer, start_date=exp_start, end_date=exp_end, bullets=bullets)

    skills = [s.strip() for s in skills_raw.split(',') if s.strip()]
    certs = [c.strip() for c in certs_raw.split(',') if c.strip()]

    data = ResumeData(
        name=name or 'Unnamed Worker',
        contact={'phone': phone, 'email': email, 'city': city},
        trade=trade,
        summary=safe_input('Short summary of your work (or Press Enter to use default): ', f"Experienced {trade} professional.") or f"Experienced {trade} professional.",
        skills=skills or suggestions['skills'],
        certifications=certs or suggestions['certs'],
        experience=[work],
        education=[],
        languages=['English'],
        extras={}
    )
    return data

# Minimal unit test(s) — these run automatically when RUN_TESTS env var is set to '1'

def run_tests():
    print('\nRunning automated tests...')
    builder = ResumeBuilder()
    # Test 1: build resume with minimal sample data
    sample = ResumeData(
        name='Test Worker',
        contact={'phone':'000','email':'test@example.com','city':'Nowhere'},
        trade='electrician',
        summary='Test summary',
        skills=['Wiring','Troubleshooting'],
        certifications=['OSHA 10'],
        experience=[WorkItem(title='Electrician', employer='ACME', start_date='2019', end_date='2023', bullets=['Fixed wiring','Installed panels'])],
        education=['High School'],
        languages=['English'],
        extras={}
    )
    out = builder.build_resume(sample)
    if not os.path.exists(out['txt_path']):
        raise AssertionError('Test 1 failed: resume file not created')
    print('Test 1 passed — resume file created at', out['txt_path'])

    # Test 2: generate bullets from empty brief should return empty list
    b = builder.generate_bullets_for_job('', n=4)
    if b != []:
        raise AssertionError('Test 2 failed: expected empty bullets for empty brief')
    print('Test 2 passed')
    print('All tests passed.')

# Main entry point

def main():
    # if RUN_TESTS=1 in environment, run tests and exit
    if os.getenv('RUN_TESTS') == '1':
        run_tests()
        return

    # Collect data (from env JSON or interactive prompts/fallbacks)
    data = collect_resume_data()
    builder = ResumeBuilder()
    out = builder.build_resume(data)
    print(f"\nResume saved at: {out['txt_path']}")
    if out.get('docx_path'):
        print(f"DOCX saved at: {out['docx_path']}")

if __name__ == '__main__':
    main()

# Quick usage notes (printed when the file is opened as reference):
# - To run interactively (if your terminal supports input): just run the script.
# - To run non-interactively, supply a JSON payload via the RESUME_JSON env var
#   or place a JSON file and set RESUME_INPUT=/path/to/file. Example RESUME_JSON:
#   export RESUME_JSON='{"name":"Ram","contact":{"phone":"123"},"trade":"plumber","experience":[{"title":"Plumber","employer":"Local","start":"2021","end":"Present","bullets":["Installed pipes"]}] }'
# - To run automated tests: export RUN_TESTS=1 and run the script; tests will create
#   output files in ./resumes_output and assert they exist.
