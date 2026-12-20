# ATS Resume Analyzer

Upload a resume (`PDF`/`DOCX`/`TXT`) + paste a job description to get a transparent 0-100 score, gap analysis, and ATS layout checks. Download your resume in its original format with your chosen bullet rewrites and verified technical skills inserted into the existing Skills section. Job-description keywords and soft skills remain feedback unless supported by real experience.

PDF edits stay on the original page and match the source font; individual bullet rewrites that don't fit safely are skipped instead of breaking the layout, and font/space issues in the Skills section are reported clearly. Fully offline: no API keys, no external calls.

## Run
    pip install -r requirements.txt
    SECRET_KEY=change-me python app.py        # or: gunicorn app:app
    pip install -r requirements-dev.txt && python -m pytest -v

## Score (100 pts)
Hard skills 35 · JD keyword coverage 25 · text similarity 10 · sections 10 · formatting/contact 10 · soft skills 5 · writing quality 5.
Checks that don't apply to a given JD are dropped and the weights re-normalised. Experience years, degree match, and PDF/DOCX layout checks appear as non-penalising insights.

## Features
- Drag-and-drop upload with live JD word-count check
- Projected score preview when selecting missing technical skills
- Toggleable bullet rewrites applied consistently across PDF, DOCX, and TXT exports
- Dark mode toggle (saved locally) and print-friendly summary report

## Layout
`app.py` routes · `ats_core/skills.py` taxonomy (edit to add skills) · `scoring.py` · `suggestions.py` · `export.py` · `extract.py`

Uploads are parsed from a temp file that is deleted immediately. The original file and analysis results are retained temporarily for downloads and deleted after 1 hour.
