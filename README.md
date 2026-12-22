# ATS Resume Analyzer

Upload a resume (`PDF`/`DOCX`/`TXT`) + paste a job description to get a transparent 0-100 score, gap analysis, JD keyword highlighting, and ATS layout checks. Download your tailored resume in its original format, or export a clean single-column **ATS-safe DOCX** fallback for complex PDFs. Offline by default (no API keys required), with optional **Automatic mode (AI)** via Gemini or any OpenAI-compatible endpoint.

## Run
    pip install -r requirements.txt
    SECRET_KEY=change-me python app.py        # or: gunicorn app:app
    pip install -r requirements-dev.txt && python -m pytest -v

### Windows Workflow (no manual `python app.py`)
- **Double-click `start.bat`** — starts Flask with live auto-reload (`FLASK_DEBUG=1`) and opens `http://127.0.0.1:5000` (or just opens the browser if already running).
- **Double-click `test.bat`** — runs the full `pytest` suite and keeps results visible.
- **Silent background mode (no console window)**:
  - Start: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\start_background.ps1`
  - Status: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\status.ps1`
  - Stop: double-click `stop.bat` (or run `scripts\stop.ps1`)
- **Optional auto-start on Windows login**:
  - Enable: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\toggle_autostart.ps1 -Action enable`
  - Disable: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\toggle_autostart.ps1 -Action disable`
- **Editor shortcuts**: `.vscode/launch.json` (`F5` debug with auto-reload) and `.vscode/tasks.json` (background start/stop/status and default test task).

Logs and PID files live under `instance/` (already gitignored).

### Docker
    docker build -t ats-analyzer .
    docker run -p 5000:5000 -e SECRET_KEY=change-me ats-analyzer

## Score (100 pts)
Hard skills 35 · JD keyword coverage 25 · text similarity 10 · sections 10 · formatting/contact 10 · soft skills 5 · writing quality 5.
Checks that don't apply to a given JD are dropped and the weights re-normalised. Experience years, degree match, Skills-only flags, and PDF/DOCX layout checks appear as non-penalising insights.

## Features
- **Seamless tailoring workflow**: draft JD preservation, client-side validation, inline PDF skip/error notices, and friendly expired-link pages
- **PDF pre-flight checks**: per-bullet editability badges before download, multi-span prefix handling, and tinted-background color matching
- **ATS-safe DOCX fallback**: generates a single-column, zero-table `.docx` from extracted resume sections
- **Exact server-side re-scoring**: live before/after score preview and one-click *Re-analyze edits* comparison report
- **Editable JSON taxonomy**: role skill packs (`software`, `data`, `product`, `marketing`, `finance`) in `ats_core/skills_data.json` plus custom skills per analysis
- **JD keyword highlighter**: XSS-safe inline highlighting of matched vs missing skills and keywords
- **Local history, dark mode & print view**: stored strictly in the browser
- **Offline JSON API**: `GET /api/skills`, `POST /api/analyze`, `POST /api/tailor/<token>`
- **Optional Automatic mode (AI)**: `GET /api/ai/status`, `POST /results/<token>/auto-edit`, `POST /api/auto-edit/<token>`

### Optional Automatic Mode (API)
The app stays **100% offline** unless you configure a provider via environment variables or a local `.env` file (copy `.env.example` to `.env`, which is already gitignored):
- **Gemini (default)**: install `pip install -U google-genai` and set `GEMINI_API_KEY=...` (default model: `gemini-4-hydrogen`). Uses `store=False` so resumes are not retained by the API.
- **OpenAI-compatible endpoint**: set `OPENAI_BASE_URL`, `OPENAI_API_KEY` (optional for localhost Ollama/LM Studio), and `OPENAI_MODEL`.

Automatic mode auto-selects the best detected Skills subheadings and suggests factual bullet rewrites in a reviewable diff before download. It never invents employers, dates, metrics, or Education/Certifications edits.

## Security & Privacy
Uploads are parsed from a temp file that is deleted immediately. Source files and analysis results are retained in `RESULT_DIR` for 1 hour and automatically purged. CSRF protection and security headers (`CSP`, `X-Content-Type-Options`, `X-Frame-Options`, `Referrer-Policy`) are enabled by default.
