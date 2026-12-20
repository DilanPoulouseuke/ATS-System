import json
import io
import mimetypes
import os
import re
import tempfile
import time
import uuid
from pathlib import Path

from flask import Flask, abort, flash, redirect, render_template, request, send_file, url_for
from werkzeug.utils import secure_filename

from ats_core.export import add_skills_to_docx, add_skills_to_text, tailor_pdf
from ats_core.extract import ALLOWED_EXTENSIONS, contact_info, extract_text, inspect_layout
from ats_core.scoring import score
from ats_core.suggestions import analyze_writing, build_tips

app = Flask(__name__)
# Set SECRET_KEY in the environment for production; the random fallback only affects flash messages.
app.secret_key = os.environ.get("SECRET_KEY") or os.urandom(32)
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024  # 5 MB uploads
RESULT_DIR = Path(os.environ.get("RESULT_DIR", Path(tempfile.gettempdir()) / "ats_results"))
RESULT_DIR.mkdir(parents=True, exist_ok=True)
RESULT_TTL = 60 * 60  # analysis results and source resumes expire after an hour
TOKEN_RE = re.compile(r"^[0-9a-f]{32}$")


def _purge_old():
    now = time.time()
    for f in RESULT_DIR.glob("*"):
        try:
            if now - f.stat().st_mtime > RESULT_TTL:
                f.unlink(missing_ok=True)
        except OSError:
            continue


def _load(token):
    if not TOKEN_RE.match(token):
        abort(404)
    p = RESULT_DIR / f"{token}.json"
    if not p.exists():
        abort(404)
    return json.loads(p.read_text(encoding="utf-8"))


@app.route("/")
def index():
    return render_template("index.html")


@app.post("/analyze")
def analyze():
    f = request.files.get("resume_file")
    job_text = (request.form.get("job_description") or "").strip()
    if not f or not f.filename:
        flash("Please choose a resume file.")
        return redirect(url_for("index"))
    ext = os.path.splitext(secure_filename(f.filename))[1].lower()
    if ext not in ALLOWED_EXTENSIONS:
        flash("Unsupported file type. Upload a PDF, DOCX or TXT resume.")
        return redirect(url_for("index"))
    if len(job_text.split()) < 20:
        flash("Paste the full job description (at least a few sentences).")
        return redirect(url_for("index"))

    # Parse from a temporary file; retain a separate source copy for the short-lived download.
    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        f.save(tmp.name)
    try:
        resume_text = extract_text(tmp.name, ext)
        layout = inspect_layout(tmp.name, ext)
        source_bytes = Path(tmp.name).read_bytes()
    except Exception:
        app.logger.exception("resume parse failed")
        flash("Could not read that file. Try exporting it again or upload a DOCX.")
        return redirect(url_for("index"))
    finally:
        os.unlink(tmp.name)

    if len(resume_text.split()) < 30:
        flash("Almost no text was found. If your resume is a scanned image, ATS systems can't read it either. Use a text-based PDF or DOCX.")
        return redirect(url_for("index"))

    contact = contact_info(resume_text)
    writing = analyze_writing(resume_text)
    result = score(resume_text, job_text, contact, writing, layout=layout)
    result["tips"] = build_tips(result, contact, writing)
    result["no_metric_examples"] = writing["no_metric_examples"]

    _purge_old()
    token = uuid.uuid4().hex
    payload = {
        "result": result, "contact": contact, "writing": writing,
        "resume_text": resume_text, "file_ext": ext, "layout": layout,
    }
    (RESULT_DIR / f"{token}.source{ext}").write_bytes(source_bytes)
    (RESULT_DIR / f"{token}.json").write_text(json.dumps(payload), encoding="utf-8")
    return redirect(url_for("results", token=token))


@app.route("/results/<token>")
def results(token):
    d = _load(token)
    return render_template(
        "results.html", token=token, r=d["result"], contact=d["contact"],
        w=d["writing"], file_ext=d["file_ext"],
    )


@app.route("/download/<token>/resume", methods=["GET", "POST"])
def download_resume(token):
    d = _load(token)
    r = d["result"]
    allowed = set(r["hard_missing"])
    chosen = [x for x in request.form.getlist("add") if x in allowed]
    all_rewrites = d["writing"].get("rewrites", [])
    if request.method == "POST" and request.form.get("has_rewrite_controls") == "1":
        selected_indices = {int(i) for i in request.form.getlist("rewrite") if i.isdigit()}
        selected_rewrites = [pair for i, pair in enumerate(all_rewrites) if i in selected_indices]
    else:
        selected_rewrites = all_rewrites
    ext = d["file_ext"]
    source_path = RESULT_DIR / f"{token}.source{ext}"
    if not source_path.exists():
        abort(404)
    source = source_path.read_bytes()
    skipped_bullets = []
    try:
        if ext == ".docx":
            tailored = add_skills_to_docx(source, chosen, rewrites=selected_rewrites)
        elif ext == ".pdf":
            tailored, skipped_bullets = tailor_pdf(
                source, chosen, rewrites=selected_rewrites, strict_bullets=False
            )
        else:
            tailored = add_skills_to_text(source, chosen, rewrites=selected_rewrites)
    except ValueError as exc:
        flash(str(exc))
        return redirect(url_for("results", token=token))
    response = send_file(
        io.BytesIO(tailored),
        mimetype=mimetypes.guess_type(f"resume{ext}")[0] or "application/octet-stream",
        as_attachment=True,
        download_name=f"tailored_resume{ext}",
    )
    if skipped_bullets:
        response.headers["X-ATS-Skipped-Bullets"] = str(len(skipped_bullets))
        flash(
            f"Downloaded {ext[1:].upper()}, but {len(skipped_bullets)} bullet rewrite(s) were skipped "
            "because the PDF line or font could not be edited safely in place."
        )
    return response


@app.route("/download/<token>/report.json")
def download_report(token):
    d = _load(token)
    return app.response_class(json.dumps(d["result"], indent=2), mimetype="application/json",
                              headers={"Content-Disposition": "attachment; filename=ats_report.json"})


@app.errorhandler(413)
def too_large(_):
    flash("That file is over the 5 MB limit.")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=os.environ.get("FLASK_DEBUG") == "1")
