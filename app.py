import hmac
import io
import json
import mimetypes
import os
import re
import secrets
import tempfile
import time
import uuid
from pathlib import Path

from flask import (
    Flask,
    abort,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from werkzeug.utils import secure_filename

from ats_core.ai_editor import (
    AIEditorError,
    generate_auto_edit_plan,
    generate_gap_coaching,
    generate_summary_rewrite,
    get_ai_status,
)
from ats_core.export import (
    add_skills_to_docx,
    add_skills_to_text,
    extract_style_profile,
    generate_ats_docx,
    parse_pdf_resume_structure,
    preflight_pdf,
    tailor_pdf,
)
from ats_core.extract import ALLOWED_EXTENSIONS, contact_info, extract_text, inspect_layout
from ats_core.scoring import extract_sections, highlight_jd, score
from ats_core.skills import AVAILABLE_PACKS, PACKS, parse_custom_skills
from ats_core.structure import parse_resume_structure, plan_skill_placements
from ats_core.suggestions import analyze_writing, build_tips

app = Flask(__name__)
RESULT_DIR = Path(os.environ.get("RESULT_DIR", Path(tempfile.gettempdir()) / "ats_results"))
RESULT_DIR.mkdir(parents=True, exist_ok=True)


def _load_or_create_secret_key() -> str:
    env_key = os.environ.get("SECRET_KEY")
    if env_key:
        return env_key
    # Persist a local dev key so Flask auto-reloads don't invalidate open tabs' CSRF tokens.
    key_file = RESULT_DIR / ".secret_key"
    try:
        if key_file.exists():
            saved = key_file.read_text(encoding="utf-8").strip()
            if len(saved) >= 32:
                return saved
        generated = secrets.token_hex(32)
        key_file.write_text(generated, encoding="utf-8")
        return generated
    except OSError:
        return secrets.token_hex(32)


app.secret_key = _load_or_create_secret_key()
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024  # 5 MB uploads
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["CSRF_ENABLED"] = os.environ.get("CSRF_ENABLED", "1") != "0"

RESULT_TTL = 60 * 60  # analysis results and source resumes expire after an hour
TOKEN_RE = re.compile(r"^[0-9a-f]{32}$")
VALID_PACK_KEYS = {key for key, _ in AVAILABLE_PACKS}


def _get_csrf_token() -> str:
    token = session.get("_csrf_token")
    if not token:
        token = secrets.token_hex(16)
        session["_csrf_token"] = token
    return token


@app.context_processor
def _inject_globals():
    return {"csrf_token": _get_csrf_token, "skill_packs": AVAILABLE_PACKS}


def _verify_csrf() -> None:
    if not app.config.get("CSRF_ENABLED", True):
        return
    if app.config.get("TESTING") and not app.config.get("FORCE_CSRF_IN_TESTS"):
        return
    expected = session.get("_csrf_token", "")
    supplied = (
        request.form.get("csrf_token")
        or request.headers.get("X-CSRF-Token")
        or ""
    )
    if not expected or not hmac.compare_digest(expected, supplied):
        abort(400, description="Invalid or missing CSRF token. Please refresh the page and try again.")


@app.after_request
def _security_headers(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("Referrer-Policy", "same-origin")
    response.headers.setdefault(
        "Content-Security-Policy",
        "default-src 'self'; script-src 'self' 'unsafe-inline'; "
        "style-src 'self' 'unsafe-inline'; img-src 'self' data:; "
        "object-src 'none'; base-uri 'self'; form-action 'self'",
    )
    return response


def _purge_old():
    now = time.time()
    for f in RESULT_DIR.glob("*"):
        if f.name == ".secret_key":
            continue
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


def _clean_pack(raw: str | None) -> str:
    value = (raw or "all").strip().lower()
    return value if value in VALID_PACK_KEYS else "all"


def _selected_options(d: dict, form_or_data):
    r = d["result"]
    allowed_hard = set(r.get("hard_missing", []))
    allowed_custom = set(r.get("custom_missing", []))
    allowed = allowed_hard | allowed_custom
    if hasattr(form_or_data, "getlist"):
        raw_add = form_or_data.getlist("add")
        has_rewrite_controls = form_or_data.get("has_rewrite_controls") == "1"
        raw_rewrites = form_or_data.getlist("rewrite")
        raw_ai_rewrites = form_or_data.getlist("ai_rewrite")
        apply_ai_summary = form_or_data.get("apply_ai_summary") == "1"
        raw_mode = form_or_data.get("skill_mode")
        raw_placements = {
            k[len("placement_"):]: v
            for k, v in form_or_data.items()
            if k.startswith("placement_") and v
        }
    else:
        raw_add = list(form_or_data.get("add") or [])
        has_rewrite_controls = "rewrite" in form_or_data
        raw_rewrites = [str(x) for x in (form_or_data.get("rewrite") or [])]
        raw_ai_rewrites = [str(x) for x in (form_or_data.get("ai_rewrite") or [])]
        apply_ai_summary = bool(form_or_data.get("apply_ai_summary"))
        raw_mode = form_or_data.get("skill_mode")
        raw_placements = dict(form_or_data.get("placements") or {})

    skill_mode = raw_mode if raw_mode in ("append", "label") else "label"
    chosen = [x for x in raw_add if x in allowed]
    placements = {s: tgt for s, tgt in raw_placements.items() if s in allowed}
    all_rewrites = d["writing"].get("rewrites", [])
    if has_rewrite_controls:
        selected_indices = {int(i) for i in raw_rewrites if str(i).isdigit()}
        selected_rewrites = [pair for i, pair in enumerate(all_rewrites) if i in selected_indices]
    else:
        selected_rewrites = list(all_rewrites)

    # Merge any checked AI Automatic-mode bullet rewrites (verified strictly against server-stored ai_plan).
    ai_plan = d.get("ai_plan") or {}
    ai_rewrites_all = ai_plan.get("bullet_rewrites") or []
    if raw_ai_rewrites and ai_rewrites_all:
        ai_indices = {int(i) for i in raw_ai_rewrites if str(i).isdigit()}
        ai_pairs = [
            [item["original"], item["replacement"]]
            for i, item in enumerate(ai_rewrites_all)
            if i in ai_indices and item.get("original") and item.get("replacement")
        ]
        ai_originals = {pair[0] for pair in ai_pairs}
        selected_rewrites = [pair for pair in selected_rewrites if pair[0] not in ai_originals] + ai_pairs

    return chosen, selected_rewrites, skill_mode, (placements or None)


def _selected_summary_override(d: dict, form_or_data) -> str | None:
    if hasattr(form_or_data, "get"):
        applied = form_or_data.get("apply_ai_summary") in ("1", True, "true")
    else:
        applied = False
    if not applied:
        return None
    val = ((d.get("ai_summary") or {}).get("suggested_summary") or "").strip()
    return val or None


def _save_analysis(
    source_bytes: bytes,
    resume_text: str,
    ext: str,
    job_text: str,
    layout: dict,
    skill_pack: str = "all",
    custom_skills_raw: str = "",
    filename: str = "",
    previous_score: int | None = None,
    previous_token: str | None = None,
):
    custom_list = parse_custom_skills(custom_skills_raw)
    contact = contact_info(resume_text)
    writing = analyze_writing(resume_text)
    result = score(
        resume_text,
        job_text,
        contact,
        writing,
        layout=layout,
        skill_pack=skill_pack,
        custom_skills=custom_list,
    )
    result["tips"] = build_tips(result, contact, writing)
    result["no_metric_examples"] = writing["no_metric_examples"]

    pdf_preflight = None
    if ext == ".pdf":
        probe = result.get("hard_missing", [])[:1]
        pdf_preflight = preflight_pdf(
            source_bytes,
            rewrites=writing.get("rewrites", []),
            sample_skills=probe,
            skill_mode="append",
        )
        label_pf = preflight_pdf(source_bytes, rewrites=(), sample_skills=probe, skill_mode="label")
        pdf_preflight["modes"] = {
            "append": {"editable": pdf_preflight["skills_editable"], "reason": pdf_preflight["skills_reason"]},
            "label": {"editable": label_pf["skills_editable"], "reason": label_pf["skills_reason"]},
        }

    structure = None
    if ext == ".pdf":
        structure = parse_pdf_resume_structure(source_bytes)
    if not structure or not structure.get("has_skills_section"):
        structure = parse_resume_structure(resume_text)
    style_profile = extract_style_profile(source_bytes, ext)
    missing_all = list(dict.fromkeys(result.get("hard_missing", []) + result.get("custom_missing", [])))
    skill_placements = plan_skill_placements(structure, missing_all)

    _purge_old()
    token = uuid.uuid4().hex
    payload = {
        "result": result,
        "contact": contact,
        "writing": writing,
        "resume_text": resume_text,
        "job_text": job_text,
        "file_ext": ext,
        "filename": filename or f"resume{ext}",
        "layout": layout,
        "pdf_preflight": pdf_preflight,
        "structure": structure,
        "style_profile": style_profile,
        "skill_placements": skill_placements,
        "skill_pack": skill_pack,
        "custom_skills": custom_list,
        "previous_score": previous_score,
        "previous_token": previous_token,
    }
    (RESULT_DIR / f"{token}.source{ext}").write_bytes(source_bytes)
    (RESULT_DIR / f"{token}.json").write_text(json.dumps(payload), encoding="utf-8")
    return token, payload


def _parse_upload(file_storage):
    if not file_storage or not file_storage.filename:
        return None, "Please choose a resume file."
    safe_name = secure_filename(file_storage.filename)
    ext = os.path.splitext(safe_name)[1].lower()
    if ext not in ALLOWED_EXTENSIONS:
        return None, "Unsupported file type. Upload a PDF, DOCX or TXT resume."

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        file_storage.save(tmp.name)
    try:
        resume_text = extract_text(tmp.name, ext)
        layout = inspect_layout(tmp.name, ext)
        source_bytes = Path(tmp.name).read_bytes()
    except Exception:
        app.logger.exception("resume parse failed")
        return None, "Could not read that file. Try exporting it again or upload a DOCX."
    finally:
        if os.path.exists(tmp.name):
            os.unlink(tmp.name)

    if len(resume_text.split()) < 30:
        return None, (
            "Almost no text was found. If your resume is a scanned image, ATS systems "
            "can't read it either. Use a text-based PDF or DOCX."
        )
    return (source_bytes, resume_text, ext, layout, safe_name), None


def _build_tailored_bytes(
    d: dict,
    source: bytes,
    chosen: list[str],
    selected_rewrites,
    skill_mode: str = "label",
    placements: dict | None = None,
    summary_override: str | None = None,
):
    ext = d["file_ext"]
    skipped_bullets = []
    if ext == ".docx":
        tailored = add_skills_to_docx(
            source, chosen, rewrites=selected_rewrites, skill_mode=skill_mode,
            placements=placements, summary_override=summary_override,
        )
    elif ext == ".pdf":
        tailored, skipped_bullets = tailor_pdf(
            source, chosen, rewrites=selected_rewrites, strict_bullets=False,
            skill_mode=skill_mode, placements=placements,
            summary_override=summary_override,
        )
    else:
        tailored = add_skills_to_text(
            source, chosen, rewrites=selected_rewrites, skill_mode=skill_mode,
            placements=placements, summary_override=summary_override,
        )
    return tailored, skipped_bullets


@app.get("/healthz")
def healthz():
    return ("ok", 200, {"Content-Type": "text/plain; charset=utf-8"})


@app.route("/")
def index():
    return render_template("index.html")


@app.post("/analyze")
def analyze():
    _verify_csrf()
    f = request.files.get("resume_file")
    job_text = (request.form.get("job_description") or "").strip()
    skill_pack = _clean_pack(request.form.get("skill_pack"))
    custom_skills_raw = request.form.get("custom_skills") or ""

    if len(job_text.split()) < 20:
        flash("Paste the full job description (at least a few sentences).")
        return redirect(url_for("index"))

    parsed, error = _parse_upload(f)
    if error:
        flash(error)
        return redirect(url_for("index"))
    source_bytes, resume_text, ext, layout, safe_name = parsed

    token, _ = _save_analysis(
        source_bytes=source_bytes,
        resume_text=resume_text,
        ext=ext,
        job_text=job_text,
        layout=layout,
        skill_pack=skill_pack,
        custom_skills_raw=custom_skills_raw,
        filename=safe_name,
    )
    return redirect(url_for("results", token=token))


@app.route("/results/<token>")
def results(token):
    d = _load(token)
    r = d["result"]
    job_text = d.get("job_text", "")
    jd_segments = highlight_jd(
        job_text,
        r.get("hard_found", []),
        r.get("hard_missing", []),
        r.get("kw_found", []),
        r.get("kw_missing", []),
        found_soft=r.get("soft_found", []),
        missing_soft=r.get("soft_missing", []),
        skills_only=r.get("hard_skills_only", []),
        kw_meta=r.get("kw_meta", {}),
    ) if job_text else []
    pack_label = dict(AVAILABLE_PACKS).get(d.get("skill_pack", "all"), "All skills")
    structure = d.get("structure")
    # Recompute stale cached structures created before Skills-only boundary isolation.
    if not structure or "heading_label" not in structure:
        ext = d.get("file_ext", "")
        source_path = RESULT_DIR / f"{token}.source{ext}"
        structure = parse_pdf_resume_structure(source_path.read_bytes()) if (ext == ".pdf" and source_path.exists()) else None
        if not structure or not structure.get("has_skills_section"):
            structure = parse_resume_structure(d.get("resume_text", ""))
        missing_all = list(dict.fromkeys(r.get("hard_missing", []) + r.get("custom_missing", [])))
        skill_placements = plan_skill_placements(structure, missing_all)
    else:
        missing_all = list(dict.fromkeys(r.get("hard_missing", []) + r.get("custom_missing", [])))
        skill_placements = d.get("skill_placements") or plan_skill_placements(structure, missing_all)
    placement_map = {item["skill"]: item for item in skill_placements}
    groups = structure.get("skills_groups") or []
    if groups:
        skills_tail = (groups[-1].get("full_text") or "").strip()
    else:
        skills_body = extract_sections(d.get("resume_text", "")).get("skills", "")
        skills_tail = next((l.strip() for l in reversed(skills_body.splitlines()) if l.strip()), "")
    if len(skills_tail) > 64:
        skills_tail = "…" + skills_tail[-61:]
    return render_template(
        "results.html",
        token=token,
        r=r,
        contact=d["contact"],
        w=d["writing"],
        file_ext=d["file_ext"],
        filename=d.get("filename", f"resume{d['file_ext']}"),
        pdf_preflight=d.get("pdf_preflight"),
        jd_segments=jd_segments,
        pack_label=pack_label,
        skills_tail=skills_tail,
        structure=structure,
        style_profile=d.get("style_profile"),
        placement_map=placement_map,
        ai_status=get_ai_status(),
        ai_plan=d.get("ai_plan"),
        ai_summary=d.get("ai_summary"),
        ai_gap_coach=d.get("ai_gap_coach"),
        previous_score=d.get("previous_score"),
        previous_token=d.get("previous_token"),
    )


def _run_auto_edit_for_token(token: str, form_or_data) -> tuple[dict, int]:
    d = _load(token)
    r = d["result"]
    allowed = set(r.get("hard_missing", [])) | set(r.get("custom_missing", []))
    if hasattr(form_or_data, "getlist"):
        raw_add = form_or_data.getlist("add")
        clear_flag = form_or_data.get("clear") == "1"
    else:
        raw_add = list((form_or_data or {}).get("add") or [])
        clear_flag = bool((form_or_data or {}).get("clear"))

    json_path = RESULT_DIR / f"{token}.json"
    if clear_flag:
        d.pop("ai_plan", None)
        json_path.write_text(json.dumps(d), encoding="utf-8")
        return {"cleared": True}, 200

    chosen = [x for x in raw_add if x in allowed]
    structure = d.get("structure")
    if not structure or "heading_label" not in structure:
        ext = d.get("file_ext", "")
        source_path = RESULT_DIR / f"{token}.source{ext}"
        structure = parse_pdf_resume_structure(source_path.read_bytes()) if (ext == ".pdf" and source_path.exists()) else None
        if not structure or not structure.get("has_skills_section"):
            structure = parse_resume_structure(d.get("resume_text", ""))

    plan = generate_auto_edit_plan(
        resume_text=d.get("resume_text", ""),
        job_text=d.get("job_text", ""),
        structure=structure,
        selected_skills=chosen,
        missing_soft_skills=r.get("soft_missing", []),
        missing_keywords=r.get("kw_missing", []),
    )

    # Annotate AI bullet rewrites with PDF editability pre-flight badges when source is a PDF.
    if d.get("file_ext") == ".pdf" and plan.get("bullet_rewrites"):
        src_path = RESULT_DIR / f"{token}.source.pdf"
        if src_path.exists():
            pairs = [(item["original"], item["replacement"]) for item in plan["bullet_rewrites"]]
            pf = preflight_pdf(src_path.read_bytes(), rewrites=pairs)
            for idx, item in enumerate(plan["bullet_rewrites"]):
                if idx < len(pf.get("rewrite_status", [])):
                    item["pdf_status"] = pf["rewrite_status"][idx]

    d["ai_plan"] = plan
    json_path.write_text(json.dumps(d), encoding="utf-8")
    return plan, 200


@app.post("/results/<token>/auto-edit")
def auto_edit(token):
    """Generate a reviewable AI edit plan (placements + bullet rewrites) for Automatic mode."""
    _verify_csrf()
    try:
        payload, status = _run_auto_edit_for_token(token, request.form)
        return jsonify(payload), status
    except AIEditorError as exc:
        return jsonify({"error": str(exc)}), exc.status_code


def _run_ai_summary_for_token(token: str, form_or_data) -> tuple[dict, int]:
    d = _load(token)
    clear_flag = (
        form_or_data.get("clear") in ("1", True, "true")
        if hasattr(form_or_data, "get")
        else False
    )
    json_path = RESULT_DIR / f"{token}.json"
    if clear_flag:
        d.pop("ai_summary", None)
        json_path.write_text(json.dumps(d), encoding="utf-8")
        return {"cleared": True}, 200
    summary = generate_summary_rewrite(
        resume_text=d.get("resume_text", ""),
        job_text=d.get("job_text", ""),
    )
    d["ai_summary"] = summary
    json_path.write_text(json.dumps(d), encoding="utf-8")
    return summary, 200


def _run_ai_gap_coach_for_token(token: str, form_or_data) -> tuple[dict, int]:
    d = _load(token)
    clear_flag = (
        form_or_data.get("clear") in ("1", True, "true")
        if hasattr(form_or_data, "get")
        else False
    )
    json_path = RESULT_DIR / f"{token}.json"
    if clear_flag:
        d.pop("ai_gap_coach", None)
        json_path.write_text(json.dumps(d), encoding="utf-8")
        return {"cleared": True}, 200
    r = d["result"]
    coaching = generate_gap_coaching(
        resume_text=d.get("resume_text", ""),
        job_text=d.get("job_text", ""),
        missing_hard=list(dict.fromkeys(r.get("hard_missing", []) + r.get("custom_missing", []))),
        missing_soft=r.get("soft_missing", []),
        missing_keywords=r.get("kw_missing", []),
    )
    d["ai_gap_coach"] = coaching
    json_path.write_text(json.dumps(d), encoding="utf-8")
    return coaching, 200


@app.post("/results/<token>/ai-summary")
def ai_summary_route(token):
    _verify_csrf()
    try:
        payload, status = _run_ai_summary_for_token(token, request.form)
        return jsonify(payload), status
    except AIEditorError as exc:
        return jsonify({"error": str(exc)}), exc.status_code


@app.post("/results/<token>/ai-gap-coach")
def ai_gap_coach_route(token):
    _verify_csrf()
    try:
        payload, status = _run_ai_gap_coach_for_token(token, request.form)
        return jsonify(payload), status
    except AIEditorError as exc:
        return jsonify({"error": str(exc)}), exc.status_code


@app.post("/results/<token>/preview")
def preview_score(token):
    """Compute an exact server-side before/after re-score for checked skills & rewrites."""
    _verify_csrf()
    d = _load(token)
    job_text = d.get("job_text", "")
    if not job_text:
        return jsonify({"error": "Job description is unavailable for this analysis."}), 400

    chosen, selected_rewrites, skill_mode, placements = _selected_options(d, request.form)
    summary_override = _selected_summary_override(d, request.form)
    tailored_bytes = add_skills_to_text(
        d["resume_text"].encode("utf-8"),
        chosen,
        rewrites=selected_rewrites,
        skill_mode=skill_mode,
        placements=placements,
        summary_override=summary_override,
    )
    tailored_text = tailored_bytes.decode("utf-8", errors="replace")
    contact = contact_info(tailored_text)
    writing = analyze_writing(tailored_text)
    updated = score(
        tailored_text,
        job_text,
        contact,
        writing,
        layout=d.get("layout"),
        skill_pack=d.get("skill_pack", "all"),
        custom_skills=d.get("custom_skills", []),
    )
    base_total = d["result"]["total"]
    return jsonify({
        "base_total": base_total,
        "total": updated["total"],
        "delta": updated["total"] - base_total,
        "band": updated["band"],
        "breakdown": updated["breakdown"],
        "hard_found": updated["hard_found"],
        "hard_missing": updated["hard_missing"],
        "writing_detail": writing["quality_detail"],
    })


@app.post("/results/<token>/reanalyze")
def reanalyze_tailored(token):
    """Apply selected edits, re-score the tailored resume, and open a comparison report."""
    _verify_csrf()
    d = _load(token)
    job_text = d.get("job_text", "")
    if not job_text:
        flash("Original job description was not saved for this analysis.")
        return redirect(url_for("results", token=token))

    ext = d["file_ext"]
    source_path = RESULT_DIR / f"{token}.source{ext}"
    if not source_path.exists():
        abort(404)
    source = source_path.read_bytes()
    chosen, selected_rewrites, skill_mode, placements = _selected_options(d, request.form)
    summary_override = _selected_summary_override(d, request.form)

    try:
        tailored, skipped = _build_tailored_bytes(
            d, source, chosen, selected_rewrites, skill_mode=skill_mode,
            placements=placements, summary_override=summary_override,
        )
    except ValueError as exc:
        flash(str(exc))
        return redirect(url_for("results", token=token))

    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        tmp.write(tailored)
        tmp_path = tmp.name
    try:
        new_text = extract_text(tmp_path, ext)
        new_layout = inspect_layout(tmp_path, ext)
    finally:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)

    new_token, _ = _save_analysis(
        source_bytes=tailored,
        resume_text=new_text,
        ext=ext,
        job_text=job_text,
        layout=new_layout,
        skill_pack=d.get("skill_pack", "all"),
        custom_skills_raw=",".join(d.get("custom_skills", [])),
        filename=f"tailored_{d.get('filename', 'resume' + ext)}",
        previous_score=d["result"]["total"],
        previous_token=token,
    )
    if skipped:
        flash(f"Note: {len(skipped)} PDF bullet rewrite(s) were skipped because they did not fit safely in place.")
    return redirect(url_for("results", token=new_token))


@app.route("/download/<token>/resume", methods=["GET", "POST"])
def download_resume(token):
    if request.method == "POST":
        _verify_csrf()
    d = _load(token)
    is_fetch = request.headers.get("X-Requested-With") == "fetch"
    chosen, selected_rewrites, skill_mode, placements = _selected_options(d, request.form)
    summary_override = _selected_summary_override(d, request.form)
    ext = d["file_ext"]
    source_path = RESULT_DIR / f"{token}.source{ext}"
    if not source_path.exists():
        abort(404)
    source = source_path.read_bytes()
    try:
        tailored, skipped_bullets = _build_tailored_bytes(
            d, source, chosen, selected_rewrites, skill_mode=skill_mode,
            placements=placements, summary_override=summary_override,
        )
    except ValueError as exc:
        if is_fetch:
            return jsonify({"error": str(exc)}), 422
        flash(str(exc))
        return redirect(url_for("results", token=token))
    except Exception:
        app.logger.exception("tailored resume generation failed")
        msg = "Could not edit this PDF in place safely. Try ATS-safe DOCX for a clean formatted copy."
        if is_fetch:
            return jsonify({"error": msg}), 500
        flash(msg)
        return redirect(url_for("results", token=token))

    response = send_file(
        io.BytesIO(tailored),
        mimetype=mimetypes.guess_type(f"resume{ext}")[0] or "application/octet-stream",
        as_attachment=True,
        download_name=f"tailored_resume{ext}",
    )
    if skipped_bullets:
        warning_msg = (
            f"Downloaded {ext[1:].upper()}, but {len(skipped_bullets)} bullet rewrite(s) were skipped "
            "because the PDF line or font could not be edited safely in place."
        )
        response.headers["X-ATS-Skipped-Bullets"] = str(len(skipped_bullets))
        response.headers["X-ATS-Warning"] = warning_msg
        if not is_fetch:
            flash(warning_msg)
    return response


@app.post("/download/<token>/ats-docx")
def download_ats_docx(token):
    """Fallback clean single-column ATS-safe DOCX built from extracted resume text."""
    _verify_csrf()
    d = _load(token)
    chosen, selected_rewrites, skill_mode, placements = _selected_options(d, request.form)
    summary_override = _selected_summary_override(d, request.form)
    data = generate_ats_docx(
        d["resume_text"],
        d["contact"],
        skills=chosen,
        rewrites=selected_rewrites,
        skill_mode=skill_mode,
        placements=placements,
        style_profile=d.get("style_profile"),
        summary_override=summary_override,
    )
    return send_file(
        io.BytesIO(data),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        as_attachment=True,
        download_name="ats_safe_resume.docx",
    )


@app.route("/download/<token>/report.json")
def download_report(token):
    d = _load(token)
    return app.response_class(
        json.dumps(d["result"], indent=2),
        mimetype="application/json",
        headers={"Content-Disposition": "attachment; filename=ats_report.json"},
    )


# --- JSON API (100% offline, stateless aside from 1-hour token cache) ---

@app.get("/api/ai/status")
def api_ai_status():
    return jsonify(get_ai_status())


@app.post("/api/auto-edit/<token>")
def api_auto_edit(token):
    body = request.get_json(silent=True) if request.is_json else request.form
    try:
        payload, status = _run_auto_edit_for_token(token, body or {})
        return jsonify(payload), status
    except AIEditorError as exc:
        return jsonify({"error": str(exc)}), exc.status_code


@app.post("/api/ai/summary/<token>")
def api_ai_summary(token):
    body = request.get_json(silent=True) if request.is_json else request.form
    try:
        payload, status = _run_ai_summary_for_token(token, body or {})
        return jsonify(payload), status
    except AIEditorError as exc:
        return jsonify({"error": str(exc)}), exc.status_code


@app.post("/api/ai/gap-coach/<token>")
def api_ai_gap_coach(token):
    body = request.get_json(silent=True) if request.is_json else request.form
    try:
        payload, status = _run_ai_gap_coach_for_token(token, body or {})
        return jsonify(payload), status
    except AIEditorError as exc:
        return jsonify({"error": str(exc)}), exc.status_code


@app.get("/api/skills")
def api_skills():
    return jsonify({
        "packs": [
            {"key": key, "label": label, "count": len(PACKS[key]["skills"]) if key in PACKS else None}
            for key, label in AVAILABLE_PACKS
        ]
    })


@app.post("/api/analyze")
def api_analyze():
    f = request.files.get("resume_file")
    job_text = (request.form.get("job_description") or "").strip()
    skill_pack = _clean_pack(request.form.get("skill_pack"))
    custom_skills_raw = request.form.get("custom_skills") or ""

    if len(job_text.split()) < 20:
        return jsonify({"error": "Job description must contain at least 20 words."}), 400
    parsed, error = _parse_upload(f)
    if error:
        return jsonify({"error": error}), 400
    source_bytes, resume_text, ext, layout, safe_name = parsed

    token, payload = _save_analysis(
        source_bytes=source_bytes,
        resume_text=resume_text,
        ext=ext,
        job_text=job_text,
        layout=layout,
        skill_pack=skill_pack,
        custom_skills_raw=custom_skills_raw,
        filename=safe_name,
    )
    return jsonify({
        "token": token,
        "result": payload["result"],
        "contact": payload["contact"],
        "writing": payload["writing"],
        "layout": payload["layout"],
        "structure": payload["structure"],
        "skill_placements": payload["skill_placements"],
        "pdf_preflight": payload["pdf_preflight"],
        "urls": {
            "results": url_for("results", token=token),
            "tailor": url_for("api_tailor", token=token),
            "report": url_for("download_report", token=token),
            "ats_docx": url_for("download_ats_docx", token=token),
        },
    })


@app.post("/api/tailor/<token>")
def api_tailor(token):
    d = _load(token)
    body = request.get_json(silent=True) if request.is_json else request.form
    chosen, selected_rewrites, skill_mode, placements = _selected_options(d, body or {})
    ext = d["file_ext"]
    source_path = RESULT_DIR / f"{token}.source{ext}"
    if not source_path.exists():
        return jsonify({"error": "Source file not found or expired."}), 404
    try:
        tailored, skipped_bullets = _build_tailored_bytes(
            d, source_path.read_bytes(), chosen, selected_rewrites, skill_mode=skill_mode, placements=placements
        )
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 422
    response = send_file(
        io.BytesIO(tailored),
        mimetype=mimetypes.guess_type(f"resume{ext}")[0] or "application/octet-stream",
        as_attachment=True,
        download_name=f"tailored_resume{ext}",
    )
    if skipped_bullets:
        response.headers["X-ATS-Skipped-Bullets"] = str(len(skipped_bullets))
    return response


@app.errorhandler(400)
def bad_request(exc):
    desc = getattr(exc, "description", "Session expired — please refresh the page and try again.")
    if request.path.startswith("/api/") or request.headers.get("X-Requested-With") == "fetch":
        return jsonify({"error": desc}), 400
    flash(desc)
    return render_template("index.html"), 400


@app.errorhandler(404)
def not_found(_):
    if request.path.startswith("/api/") or request.headers.get("X-Requested-With") == "fetch":
        return jsonify({"error": "Analysis not found or expired after 1 hour. Please upload your resume again."}), 404
    return render_template("404.html"), 404


@app.errorhandler(413)
def too_large(_):
    if request.path.startswith("/api/"):
        return jsonify({"error": "That file is over the 5 MB limit."}), 413
    flash("That file is over the 5 MB limit.")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=os.environ.get("FLASK_DEBUG") == "1",
    )
