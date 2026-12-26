import io
import docx
import pytest
from docx.enum.text import WD_ALIGN_PARAGRAPH
import pymupdf

import app as appmod
from ats_core.extract import contact_info
from ats_core.skills import find_skills
from ats_core.suggestions import rewrite_bullet

JD = """We are hiring a Python backend engineer. You will build REST APIs with Flask and Django, deploy on AWS
using Docker and Kubernetes, write unit tests, and collaborate with product stakeholders. Strong communication
and problem solving required. Experience with PostgreSQL and CI/CD pipelines is a plus. Agile team."""

RESUME_LINES = [
    "Jane Doe", "jane.doe@example.com | +1 415-555-0134 | linkedin.com/in/janedoe",
    "Summary", "Backend engineer who ships reliable services.",
    "Experience",
    "- Responsible for developing Flask REST APIs serving 2M requests per day",
    "- Worked on Docker deployments to AWS",
    "- Helped the team with testing",
    "- Reduced p95 latency by 40% by adding Redis caching",
    "Education", "B.Sc. Computer Science, State University",
    "Skills", "Python, Flask, SQL, Docker, AWS, Git, communication",
    "Certifications", "AWS Certified Cloud Practitioner",
]


def make_docx():
    d = docx.Document()
    for l in RESUME_LINES:
        if l == "- Responsible for developing Flask REST APIs serving 2M requests per day":
            paragraph = d.add_paragraph()
            paragraph.add_run("- Responsible for developing ")
            paragraph.add_run("Flask REST APIs serving 2M requests per day").italic = True
        elif l == "Skills":
            d.add_paragraph(l)
        elif l.startswith("Python, Flask"):
            paragraph = d.add_paragraph()
            paragraph.add_run("Technical Skills: ").bold = True
            paragraph.add_run(l)
        else:
            d.add_paragraph(l)
    d.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    buf = io.BytesIO(); d.save(buf); buf.seek(0)
    return buf


def make_pdf():
    pdf = pymupdf.open()
    page = pdf.new_page()
    y = 80
    for line in RESUME_LINES:
        if line == "Skills":
            page.insert_text((40, y), line, fontsize=12, fontname="tiro")
        elif line.startswith("Python, Flask"):
            page.insert_text((40, y), "Technical Skills: ", fontsize=12, fontname="tibo")
            page.insert_text((145, y), line, fontsize=12, fontname="tiro")
        else:
            page.insert_text((40, y), line, fontsize=12, fontname="tiro")
        y += 18
    return io.BytesIO(pdf.tobytes())


@pytest.fixture
def client(tmp_path):
    appmod.RESULT_DIR = tmp_path
    appmod.app.config["TESTING"] = True
    return appmod.app.test_client()


def test_skills_word_boundaries():
    assert "C++" in find_skills("experience in c++ and java", "hard")
    assert "Java" in find_skills("java developer", "hard")
    assert "Java" not in find_skills("javascript developer", "hard")
    assert "R" not in find_skills("react and rust", "hard")


def test_contact():
    c = contact_info("\n".join(RESUME_LINES))
    assert c["name"] == "Jane Doe" and c["email"] == "jane.doe@example.com"
    assert c["phone"] and c["links"]


def test_contact_detects_pdf_hyperlinks_and_header_labels():
    from ats_core.extract import extract_links
    from ats_core.suggestions import build_tips

    pdf = pymupdf.open()
    pg = pdf.new_page()
    pg.insert_text((40, 60), "Dilan P", fontsize=14, fontname="tibo")
    pg.insert_text((40, 78), "+91 8778954671 | dilan@example.com | LinkedIn | GitHub", fontsize=10, fontname="tiro")
    pg.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(200, 68, 250, 82), "uri": "https://linkedin.com/in/dilanp"})
    pg.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(260, 68, 300, 82), "uri": "https://github.com/dilanp"})
    pdf_bytes = pdf.tobytes()
    pdf.close()

    links = extract_links(pdf_bytes, ".pdf")
    assert "https://linkedin.com/in/dilanp" in links
    assert "https://github.com/dilanp" in links

    plain_header = "Dilan P\n+91 8778954671 | dilan@example.com | LinkedIn | GitHub\nSummary\nAnalyst."
    c = contact_info(plain_header, extra_links=links)
    assert len(c["links"]) == 2
    tips = build_tips(
        {
            "hard_missing": [],
            "soft_missing": [],
            "hard_skills_only": [],
            "kw_missing": [],
            "sections": {"experience": True, "education": True, "skills": True, "summary": True},
            "words": 400,
        },
        c,
        {"metric_pct": 80, "strong_pct": 80, "pronouns": 0, "rewrites": [], "no_metric_examples": []},
    )
    assert not any("LinkedIn or GitHub" in t for t in tips)

    # Even without embedded annotations, plain header labels "LinkedIn | GitHub" are recognized.
    c_label = contact_info(plain_header)
    assert "LinkedIn" in c_label["links"] and "GitHub" in c_label["links"]


def test_expired_result_purged_on_load_and_history_ttl_in_templates(client, tmp_path):
    import os
    import time

    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    json_path = tmp_path / f"{token}.json"
    src_path = tmp_path / f"{token}.source.docx"
    assert json_path.exists() and src_path.exists()

    # Backdate mtime beyond 1-hour TTL -> _load() must immediately delete and return 404.
    old_ts = time.time() - (appmod.RESULT_TTL + 60)
    os.utime(json_path, (old_ts, old_ts))
    assert client.get(f"/results/{token}").status_code == 404
    assert not json_path.exists() and not src_path.exists()

    # Confirm browser history enforces the same 1-hour TTL via numeric `ts`.
    home_html = client.get("/").get_data(as_text=True)
    assert "HISTORY_TTL_MS" in home_html
    assert 'typeof item.ts === "number"' in home_html


def test_rewrite():
    assert rewrite_bullet("Responsible for developing APIs") == "Developed APIs"
    assert rewrite_bullet("Worked on Docker deployments") == "Built Docker deployments"
    assert rewrite_bullet("Built APIs") is None


def test_end_to_end(client):
    resume = make_docx()
    r = client.post("/analyze", data={"resume_file": (resume, "r.docx"), "job_description": JD},
                    content_type="multipart/form-data")
    assert r.status_code == 302
    page = client.get(r.headers["Location"])
    html = page.get_data(as_text=True)
    assert page.status_code == 200 and "Score breakdown" in html
    assert "Kubernetes" in html  # missing skill surfaced
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.get(f"/download/{token}/resume")
    assert dl.status_code == 200
    out = docx.Document(io.BytesIO(dl.data))
    text = "\n".join(p.text for p in out.paragraphs)
    assert "Developed Flask REST APIs" in text
    assert "Tailoring checklist" not in text
    assert "Professional with experience in" not in text
    assert out.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
    rewritten = next(p for p in out.paragraphs if p.text.startswith("- Developed Flask"))
    assert rewritten.runs[1].italic


def test_rejects_bad_input(client):
    r = client.post("/analyze", data={"resume_file": (io.BytesIO(b"x"), "evil.exe"), "job_description": JD},
                    content_type="multipart/form-data")
    assert r.status_code == 302
    assert client.get("/results/../../etc/passwd").status_code == 404
    assert client.get("/results/" + "0" * 32).status_code == 404


def test_add_selected_skills(client):
    r = client.post("/analyze", data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
                    content_type="multipart/form-data")
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.post(
        f"/download/{token}/resume",
        data={"add": ["Kubernetes", "stakeholders", "NotFlagged"]},
    )
    out = docx.Document(io.BytesIO(dl.data))
    text = "\n".join(p.text for p in out.paragraphs)
    assert "Additional skills: Kubernetes" in text and "NotFlagged" not in text
    assert "stakeholders" not in text
    assert "Professional with experience in" not in text
    assert "Developed Flask REST APIs" in text
    assert text.index("Additional skills: Kubernetes") < text.index("Certifications")
    added = next(p for p in out.paragraphs if p.text.startswith("Additional skills:"))
    assert added.runs[0].bold is True
    assert added.runs[1].bold is False


def test_download_pdf(client):
    r = client.post("/analyze", data={"resume_file": (make_pdf(), "r.pdf"), "job_description": JD},
                    content_type="multipart/form-data")
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.post(f"/download/{token}/resume", data={"add": ["Kubernetes", "NotFlagged"]})
    assert dl.status_code == 200
    assert dl.headers["Content-Type"].startswith("application/pdf")
    assert dl.data.startswith(b"%PDF")
    result = pymupdf.open(stream=dl.data, filetype="pdf")
    assert result.page_count == 1
    text = result[0].get_text()
    assert "Jane Doe" in text
    assert "Kubernetes" in text
    assert "NotFlagged" not in text
    assert "Developed Flask REST APIs" in text
    added = [
        span for block in result[0].get_text("dict")["blocks"]
        for line in block.get("lines", [])
        for span in line.get("spans", [])
        if "Kubernetes" in span["text"]
    ]
    assert added and all("Times" in span["font"] for span in added)
    value = next(span for span in added if "Kubernetes" in span["text"])
    assert not value["flags"] & 16


def test_download_text_keeps_original_format(client):
    source = ("\n".join(RESUME_LINES) + "\n").encode()
    r = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(source), "r.txt"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.post(f"/download/{token}/resume", data={"add": ["Kubernetes"]})
    assert dl.status_code == 200
    assert dl.headers["Content-Type"].startswith("text/plain")
    assert b"Additional skills: Kubernetes" in dl.data
    normalized = dl.data.replace(b"Additional skills: Kubernetes\n", b"", 1)
    normalized = normalized.replace(b"Developed Flask REST APIs", b"Responsible for developing Flask REST APIs")
    normalized = normalized.replace(b"Built Docker deployments", b"Worked on Docker deployments")
    normalized = normalized.replace(b"Supported the team with testing", b"Helped the team with testing")
    assert normalized == source
    assert b"Developed Flask REST APIs" in dl.data


def test_go_and_soft_skill_false_positives():
    prose = "Ready to go to market with shorter lead time and flexible hours."
    assert "Go" not in find_skills(prose, "hard")
    assert "Leadership" not in find_skills(prose, "soft")
    assert "Adaptability" not in find_skills(prose, "soft")

    tech = "Backend engineer using Go, golang, and Kubernetes. Led migrations and stays adaptable."
    assert "Go" in find_skills(tech, "hard")
    assert "Leadership" in find_skills(tech, "soft")
    assert "Adaptability" in find_skills(tech, "soft")


def test_keyword_exclusion_and_bigram_boundaries():
    from ats_core.scoring import jd_keywords, keyword_coverage

    jd = (
        "Strong security architecture and security design reviews. "
        "Drive data quality and system reliability across global services."
    )
    kws = jd_keywords(jd)
    assert "security" in kws or any("security" in k for k in kws)
    found, missing = keyword_coverage("Focused on architectural designs only.", jd)
    assert "security" not in found

    # Bigram should match whole stemmed tokens, not cross-boundary substrings.
    jd2 = "Experience with code review and code review standards across APIs."
    f2, m2 = keyword_coverage("Unicode previewer application.", jd2)
    assert "code review" not in f2
    f3, _ = keyword_coverage("Performed code reviews weekly.", jd2)
    assert "code review" in f3


def test_experience_education_and_layout_checks():
    from ats_core.scoring import score
    from ats_core.suggestions import analyze_writing, build_tips

    jd = JD + " Requires 6+ years of experience and a Master's degree in Computer Science."
    resume = "\n".join(RESUME_LINES + ["2023 - 2025 Software Engineer"])
    contact = contact_info(resume)
    writing = analyze_writing(resume)
    layout = {"pages": 1, "warnings": ["Multi-column PDF layout detected."]}
    res = score(resume, jd, contact, writing, layout=layout)

    assert res["experience_check"]["required"] == 6
    assert res["experience_check"]["estimated"] == 2
    assert res["experience_check"]["met"] is False
    assert res["education_check"]["required"] == "Master's"
    assert res["education_check"]["found"] == "Bachelor's"
    assert res["education_check"]["met"] is False
    assert res["layout_warnings"] == ["Multi-column PDF layout detected."]
    tips = build_tips(res, contact, writing)
    assert any("Multi-column" in t for t in tips)
    assert any("6+ years" in t for t in tips)

    range_res = score(
        resume,
        "3-8+ years experience in Data Analysis, BIE, or Technical Customer Advisory roles.",
        contact,
        writing,
    )
    assert range_res["experience_check"]["required"] == 3
    assert range_res["experience_check"]["estimated"] == 2
    assert range_res["experience_check"]["met"] is False


def test_toggleable_rewrites_on_download(client):
    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.post(
        f"/download/{token}/resume",
        data={"has_rewrite_controls": "1", "rewrite": ["0"], "add": ["Kubernetes"]},
    )
    assert dl.status_code == 200
    out = docx.Document(io.BytesIO(dl.data))
    text = "\n".join(p.text for p in out.paragraphs)
    assert "Developed Flask REST APIs" in text
    assert "Worked on Docker deployments" in text  # unchecked rewrite stays original
    assert "Additional skills: Kubernetes" in text


def test_pdf_skips_uneditable_bullets_gracefully(client):
    from ats_core.export import tailor_pdf

    pdf_bytes = make_pdf().getvalue()
    # Provide a rewrite that cannot be located plus a valid skill addition.
    out_bytes, skipped = tailor_pdf(
        pdf_bytes,
        ["Kubernetes"],
        rewrites=[("Nonexistent multi-span bullet line", "Built something")],
        strict_bullets=False,
    )
    assert skipped == ["Nonexistent multi-span bullet line"]
    doc = pymupdf.open(stream=out_bytes, filetype="pdf")
    assert "Kubernetes" in doc[0].get_text()
    doc.close()


def test_results_page_unified_form_and_no_legacy_score_template(client):
    from pathlib import Path

    assert not Path("templates/score.html").exists()
    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert 'form="tailor-form"' in html
    assert 'name="has_rewrite_controls"' in html
    assert 'data-base-score=' in html


def test_skills_json_packs_and_custom_skills():
    from ats_core.scoring import score
    from ats_core.skills import AVAILABLE_PACKS, find_skills
    from ats_core.suggestions import analyze_writing

    keys = {k for k, _ in AVAILABLE_PACKS}
    assert {"all", "software", "data", "product", "marketing", "finance"} <= keys

    pm_text = "Owned product strategy, roadmapping, OKRs, and user research with SQL."
    found_pm = find_skills(pm_text, "hard", pack="product")
    assert {"Product Strategy", "Roadmapping", "OKRs", "User Research", "SQL"} <= found_pm

    res = score(
        "\n".join(RESUME_LINES),
        JD + " Experience with Polars and Fastly is nice to have.",
        contact_info("\n".join(RESUME_LINES)),
        analyze_writing("\n".join(RESUME_LINES)),
        custom_skills="Polars, Fastly, Python",
    )
    assert "Python" in res["custom_found"]
    assert "Polars" in res["custom_missing"]
    assert "Fastly" in res["custom_missing"]


def test_context_weighted_skills_only_flag():
    from ats_core.scoring import score
    from ats_core.suggestions import analyze_writing, build_tips

    resume = "\n".join(RESUME_LINES)
    contact = contact_info(resume)
    writing = analyze_writing(resume)
    res = score(resume, JD, contact, writing)

    assert "Flask" in res["hard_demonstrated"]
    assert "Python" in res["hard_skills_only"]
    assert "SQL" in res["hard_skills_only"] or "Git" in res["hard_skills_only"] or "Python" in res["hard_skills_only"]
    tips = build_tips(res, contact, writing)
    assert any("Skills only" in t for t in tips)


def test_docx_merged_cells_not_duplicated(tmp_path):
    from ats_core.extract import extract_text

    doc = docx.Document()
    table = doc.add_table(rows=1, cols=2)
    merged = table.cell(0, 0).merge(table.cell(0, 1))
    merged.text = "UNIQUE_MERGED_PHRASE"
    path = tmp_path / "merged.docx"
    doc.save(path)

    extracted = extract_text(str(path), ".docx")
    assert extracted.count("UNIQUE_MERGED_PHRASE") == 1


def test_jd_highlighter_segments():
    from ats_core.scoring import highlight_jd

    text = "Build APIs with Python and Kubernetes for scalable cloud services."
    segs = highlight_jd(text, ["Python"], ["Kubernetes"], ["scalable"], ["services"])
    assert "".join(s["text"] for s in segs) == text
    statuses = {s["text"].lower(): s["status"] for s in segs if s["status"]}
    assert statuses["python"] == "ok"
    assert statuses["kubernetes"] == "bad"
    assert statuses["scalable"] == "ok"


def test_pdf_preflight_and_tinted_background():
    from ats_core.export import preflight_pdf, tailor_pdf

    pdf = pymupdf.open()
    page = pdf.new_page()
    # Draw a light tinted background behind the experience section.
    page.draw_rect(pymupdf.Rect(30, 100, 560, 260), fill=(0.9, 0.92, 0.96), color=None)
    y = 80
    for line in RESUME_LINES:
        page.insert_text((40, y), line, fontsize=11, fontname="tiro")
        y += 16
    pdf_bytes = pdf.tobytes()
    pdf.close()

    pf = preflight_pdf(
        pdf_bytes,
        rewrites=[("Responsible for developing Flask REST APIs serving 2M requests per day", "Developed Flask REST APIs serving 2M requests per day")],
        sample_skills=["Kubernetes"],
    )
    assert pf["skills_editable"] is True
    assert pf["has_tinted_bg"] is True
    assert pf["rewrite_status"][0]["editable"] is True

    out_bytes, skipped = tailor_pdf(
        pdf_bytes,
        ["Kubernetes"],
        rewrites=[("Responsible for developing Flask REST APIs serving 2M requests per day", "Developed Flask REST APIs serving 2M requests per day")],
    )
    assert skipped == []
    doc = pymupdf.open(stream=out_bytes, filetype="pdf")
    assert "Developed Flask REST APIs" in doc[0].get_text()
    assert "Kubernetes" in doc[0].get_text()
    doc.close()


def test_ats_safe_docx_export(client):
    r = client.post(
        "/analyze",
        data={"resume_file": (make_pdf(), "r.pdf"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.post(
        f"/download/{token}/ats-docx",
        data={"add": ["Kubernetes"], "has_rewrite_controls": "1", "rewrite": ["0"]},
    )
    assert dl.status_code == 200
    assert "wordprocessingml" in dl.headers["Content-Type"]
    out = docx.Document(io.BytesIO(dl.data))
    assert len(out.tables) == 0
    full_text = "\n".join(p.text for p in out.paragraphs)
    assert "Jane Doe" in full_text
    assert "Kubernetes" in full_text
    assert "Developed Flask REST APIs" in full_text


def test_server_preview_and_reanalyze_loop(client):
    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]

    prev = client.post(
        f"/results/{token}/preview",
        data={"add": ["Kubernetes", "Django", "PostgreSQL"], "has_rewrite_controls": "1", "rewrite": ["0", "1"]},
    )
    assert prev.status_code == 200
    pdata = prev.get_json()
    assert pdata["total"] > pdata["base_total"]
    assert pdata["delta"] == pdata["total"] - pdata["base_total"]

    re_resp = client.post(
        f"/results/{token}/reanalyze",
        data={"add": ["Kubernetes", "Django"], "has_rewrite_controls": "1", "rewrite": ["0"]},
    )
    assert re_resp.status_code == 302
    new_html = client.get(re_resp.headers["Location"]).get_data(as_text=True)
    assert "Before &rarr; After" in new_html
    assert "View previous report" in new_html


def test_json_api_and_security_headers(client):
    skills_resp = client.get("/api/skills")
    assert skills_resp.status_code == 200
    assert any(p["key"] == "product" for p in skills_resp.get_json()["packs"])
    assert skills_resp.headers["X-Content-Type-Options"] == "nosniff"
    assert "default-src 'self'" in skills_resp.headers["Content-Security-Policy"]

    api_resp = client.post(
        "/api/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD, "skill_pack": "software"},
        content_type="multipart/form-data",
    )
    assert api_resp.status_code == 200
    data = api_resp.get_json()
    token = data["token"]
    assert "result" in data and "urls" in data

    tailor_resp = client.post(f"/api/tailor/{token}", json={"add": ["Kubernetes"], "rewrite": [0]})
    assert tailor_resp.status_code == 200
    out = docx.Document(io.BytesIO(tailor_resp.data))
    text = "\n".join(p.text for p in out.paragraphs)
    assert "Additional skills: Kubernetes" in text
    assert "Developed Flask REST APIs" in text

    missing_api = client.get("/api/results/" + "0" * 32)
    assert missing_api.status_code == 404
    assert "expired" in missing_api.get_json()["error"].lower()

    missing_html = client.get("/results/" + "0" * 32)
    assert missing_html.status_code == 404
    assert "Analysis not found or expired" in missing_html.get_data(as_text=True)


def test_csrf_enforced_when_enabled(client):
    appmod.app.config["FORCE_CSRF_IN_TESTS"] = True
    try:
        home_html = client.get("/").get_data(as_text=True)
        assert 'name="csrf_token"' in home_html
        # Missing CSRF token is rejected.
        bad = client.post(
            "/analyze",
            data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
            content_type="multipart/form-data",
        )
        assert bad.status_code == 400

        with client.session_transaction() as sess:
            tok = sess["_csrf_token"]
        good = client.post(
            "/analyze",
            data={"csrf_token": tok, "resume_file": (make_docx(), "r.docx"), "job_description": JD},
            content_type="multipart/form-data",
        )
        assert good.status_code == 302
    finally:
        appmod.app.config.pop("FORCE_CSRF_IN_TESTS", None)


def test_pdf_fetch_error_returns_json(client):
    # Create a PDF without a Skills section so adding a skill triggers a clear ValueError.
    pdf = pymupdf.open()
    page = pdf.new_page()
    y = 80
    for line in [
        "Jane Doe", "jane@example.com | +1 415-555-0134",
        "Experience",
        "- Built backend REST APIs in Python serving 100k users daily",
        "- Deployed Docker containers on AWS cloud infrastructure",
        "Education", "B.Sc. Computer Science",
        "Additional background notes with several words to pass minimum text checks.",
    ]:
        page.insert_text((40, y), line, fontsize=11, fontname="tiro")
        y += 18
    pdf_bytes = pdf.tobytes()
    pdf.close()

    r = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(pdf_bytes), "noskills.pdf"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    err = client.post(
        f"/download/{token}/resume",
        data={"add": ["Kubernetes"]},
        headers={"X-Requested-With": "fetch"},
    )
    assert err.status_code == 422
    assert "no recognizable Skills section" in err.get_json()["error"]


def test_skill_mode_append_across_formats(client):
    # DOCX append mode
    r_docx = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    tok_docx = r_docx.headers["Location"].rsplit("/", 1)[1]
    dl_docx = client.post(
        f"/download/{tok_docx}/resume",
        data={"add": ["Kubernetes", "Django"], "skill_mode": "append"},
    )
    assert dl_docx.status_code == 200
    out_docx = docx.Document(io.BytesIO(dl_docx.data))
    txt_docx = "\n".join(p.text for p in out_docx.paragraphs)
    assert "communication, Kubernetes, Django" in txt_docx
    assert "Additional skills:" not in txt_docx

    # TXT append mode
    source = ("\n".join(RESUME_LINES) + "\n").encode()
    r_txt = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(source), "r.txt"), "job_description": JD},
        content_type="multipart/form-data",
    )
    tok_txt = r_txt.headers["Location"].rsplit("/", 1)[1]
    dl_txt = client.post(
        f"/download/{tok_txt}/resume",
        data={"add": ["Kubernetes"], "skill_mode": "append"},
    )
    assert b"communication, Kubernetes" in dl_txt.data
    assert b"Additional skills:" not in dl_txt.data

    # PDF append mode with realistic room below Skills for wrapping a long list
    pdf_doc = pymupdf.open()
    pg = pdf_doc.new_page()
    y = 80
    for line in RESUME_LINES:
        if line == "Certifications":
            y += 28  # realistic blank space after Skills section before next heading
        pg.insert_text((40, y), line, fontsize=11, fontname="tiro")
        y += 16
    pdf_with_room = io.BytesIO(pdf_doc.tobytes())
    pdf_doc.close()

    r_pdf = client.post(
        "/analyze",
        data={"resume_file": (pdf_with_room, "r.pdf"), "job_description": JD},
        content_type="multipart/form-data",
    )
    tok_pdf = r_pdf.headers["Location"].rsplit("/", 1)[1]
    dl_pdf = client.post(
        f"/download/{tok_pdf}/resume",
        data={"add": ["Kubernetes", "Django", "PostgreSQL", "CI/CD"], "skill_mode": "append"},
    )
    assert dl_pdf.status_code == 200
    doc_pdf = pymupdf.open(stream=dl_pdf.data, filetype="pdf")
    assert doc_pdf.page_count == 1
    pdf_text = doc_pdf[0].get_text()
    assert "Kubernetes" in pdf_text and "PostgreSQL" in pdf_text
    assert "Additional skills:" not in pdf_text
    doc_pdf.close()

    # ATS-safe DOCX append mode
    dl_ats = client.post(
        f"/download/{tok_pdf}/ats-docx",
        data={"add": ["Kubernetes"], "skill_mode": "append"},
    )
    out_ats = docx.Document(io.BytesIO(dl_ats.data))
    txt_ats = "\n".join(p.text for p in out_ats.paragraphs)
    assert "communication, Kubernetes" in txt_ats
    assert "Additional skills:" not in txt_ats


def test_pdf_wrapped_bullet_and_font_family_fallback():
    from ats_core.export import _standard_font_name, preflight_pdf, tailor_pdf

    # Verify expanded font family mapping covers common resume fonts.
    assert _standard_font_name("calibri", {"flags": 0}) == "helv"
    assert _standard_font_name("roboto", {"flags": 16}) == "hebo"
    assert _standard_font_name("georgia", {"flags": 0}) == "tiro"
    assert _standard_font_name("consolas", {"flags": 0}) == "cour"

    # Build a PDF with a bullet wrapped across two lines.
    pdf = pymupdf.open()
    page = pdf.new_page()
    page.insert_text((40, 80), "Experience", fontsize=11, fontname="hebo")
    page.insert_text((40, 98), "- Responsible for developing scalable", fontsize=10, fontname="helv")
    page.insert_text((48, 112), "REST APIs for millions of users", fontsize=10, fontname="helv")
    page.insert_text((40, 140), "Skills", fontsize=11, fontname="hebo")
    page.insert_text((40, 158), "Python, Flask", fontsize=10, fontname="helv")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    rewrites = [("Responsible for developing scalable REST APIs for millions of users", "Developed scalable REST APIs for millions of users")]
    pf = preflight_pdf(pdf_bytes, rewrites=rewrites, sample_skills=["Kubernetes"], skill_mode="append")
    assert pf["rewrite_status"][0]["editable"] is True
    assert pf["skills_editable"] is True

    out_bytes, skipped = tailor_pdf(pdf_bytes, ["Kubernetes"], rewrites=rewrites, skill_mode="append")
    assert skipped == []
    doc = pymupdf.open(stream=out_bytes, filetype="pdf")
    txt = doc[0].get_text()
    assert "Developed" in txt
    assert "Kubernetes" in txt
    doc.close()


def test_unified_tailor_export_bar_ui(client):
    r = client.post(
        "/analyze",
        data={"resume_file": (make_pdf(), "r.pdf"), "job_description": JD},
        content_type="multipart/form-data",
    )
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert "Report summary" in html
    assert "Tailor &amp; export your resume" in html
    assert 'name="skill_mode" value="append" checked' in html
    assert 'name="skill_mode" value="label"' in html
    assert 'class="export-bar"' in html
    assert html.count("id=\"download-primary-btn\"") == 1
    assert "data-pdf-append-ok=" in html


STRUCTURED_JD = """We are hiring a Financial Data Analyst. Required technical skills include Python, SQL, Excel,
VBA, Power BI, and AWS. You will automate financial reporting, build dashboards, work with stakeholders,
and deliver strong analytical communication across finance teams. Experience with Docker is a plus."""

STRUCTURED_RESUME = [
    "Alex Rivera",
    "alex.rivera@example.com | +1 415-555-0199 | linkedin.com/in/alexrivera",
    "Summary",
    "Analyst focused on automated reporting and scalable data workflows.",
    "Experience",
    "- Built SQL and Python reporting pipelines reducing close time by 35%",
    "- Automated monthly dashboards in Excel serving 50 finance stakeholders",
    "Education",
    "B.Sc. Finance, State University",
    "Skills",
    "Programming Languages: Python, SQL",
    "BI & Analytics: Tableau, Excel",
    "Cloud & DevOps: Git, Linux",
    "Languages: English, Spanish",
    "Certifications: AWS Certified Cloud Practitioner",
]


def test_structure_protects_certifications_and_routes_vba():
    from ats_core.structure import parse_resume_structure, plan_skill_placements

    struct = parse_resume_structure("\n".join(STRUCTURED_RESUME))
    labels = [g["label"] for g in struct["skills_groups"]]
    protected = [p["label"] for p in struct["protected_lines"]]

    assert "Programming Languages" in labels
    assert "BI & Analytics" in labels
    assert "Cloud & DevOps" in labels
    assert "Certifications" in protected
    assert "Languages" in protected  # spoken English/Spanish protected!
    assert "Certifications" not in labels

    plan = {p["skill"]: p for p in plan_skill_placements(struct, ["VBA", "Power BI", "Docker"])}
    assert plan["VBA"]["target_label"] in ("Programming Languages", "BI & Analytics")
    assert plan["Power BI"]["target_label"] == "BI & Analytics"
    assert plan["Docker"]["target_label"] == "Cloud & DevOps"


def test_category_aware_insertion_docx_txt_pdf_and_ats_docx(client):
    # TXT
    txt_bytes = ("\n".join(STRUCTURED_RESUME) + "\n").encode("utf-8")
    r_txt = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(txt_bytes), "s.txt"), "job_description": STRUCTURED_JD},
        content_type="multipart/form-data",
    )
    tok_txt = r_txt.headers["Location"].rsplit("/", 1)[1]
    dl_txt = client.post(
        f"/download/{tok_txt}/resume",
        data={"add": ["VBA", "Power BI", "Docker"], "skill_mode": "append"},
    )
    out_txt = dl_txt.data.decode("utf-8")
    assert "Certifications: AWS Certified Cloud Practitioner\n" in out_txt
    assert "VBA" not in [l for l in out_txt.splitlines() if l.startswith("Certifications:")][0]
    assert "BI & Analytics: Tableau, Excel, VBA, Power BI" in out_txt or "Programming Languages: Python, SQL, VBA" in out_txt
    assert "Cloud & DevOps: Git, Linux, Docker" in out_txt

    # DOCX with explicit user override moving VBA into Programming Languages
    d = docx.Document()
    for line in STRUCTURED_RESUME:
        d.add_paragraph(line)
    dbuf = io.BytesIO()
    d.save(dbuf)
    dbuf.seek(0)
    r_docx = client.post(
        "/analyze",
        data={"resume_file": (dbuf, "s.docx"), "job_description": STRUCTURED_JD},
        content_type="multipart/form-data",
    )
    tok_docx = r_docx.headers["Location"].rsplit("/", 1)[1]
    dl_docx = client.post(
        f"/download/{tok_docx}/resume",
        data={"add": ["VBA", "Docker"], "skill_mode": "append", "placement_VBA": "group:0"},
    )
    out_doc = docx.Document(io.BytesIO(dl_docx.data))
    lines = [p.text for p in out_doc.paragraphs]
    assert "Programming Languages: Python, SQL, VBA" in lines
    assert "Cloud & DevOps: Git, Linux, Docker" in lines
    assert "Certifications: AWS Certified Cloud Practitioner" in lines

    # PDF with category-aware placement
    pdf = pymupdf.open()
    pg = pdf.new_page()
    y = 72
    for line in STRUCTURED_RESUME:
        pg.insert_text((40, y), line, fontsize=10, fontname="helv")
        y += 18
    pbuf = io.BytesIO(pdf.tobytes())
    pdf.close()
    r_pdf = client.post(
        "/analyze",
        data={"resume_file": (pbuf, "s.pdf"), "job_description": STRUCTURED_JD},
        content_type="multipart/form-data",
    )
    tok_pdf = r_pdf.headers["Location"].rsplit("/", 1)[1]
    html_pdf = client.get(r_pdf.headers["Location"]).get_data(as_text=True)
    assert "Detected Skills layout" in html_pdf
    assert "Certifications (protected)" in html_pdf
    assert 'name="placement_VBA"' in html_pdf

    dl_pdf = client.post(
        f"/download/{tok_pdf}/resume",
        data={"add": ["VBA", "Power BI", "Docker"], "skill_mode": "append", "placement_VBA": "group:0"},
    )
    assert dl_pdf.status_code == 200
    res_pdf = pymupdf.open(stream=dl_pdf.data, filetype="pdf")
    pdf_lines = [l.strip() for l in res_pdf[0].get_text(sort=True).splitlines() if l.strip()]
    res_pdf.close()
    cert_line = next(l for l in pdf_lines if l.startswith("Certifications:"))
    prog_line = next(l for l in pdf_lines if l.startswith("Programming Languages:"))
    bi_line = next(l for l in pdf_lines if l.startswith("BI & Analytics:"))
    cloud_line = next(l for l in pdf_lines if l.startswith("Cloud & DevOps:"))
    assert "VBA" not in cert_line
    assert "VBA" in prog_line
    assert "Power BI" in bi_line
    assert "Docker" in cloud_line

    # ATS-safe DOCX keeps Certifications separate & puts VBA in matching subheading
    dl_ats = client.post(
        f"/download/{tok_pdf}/ats-docx",
        data={"add": ["VBA", "Power BI"], "skill_mode": "append", "placement_VBA": "group:0"},
    )
    ats_doc = docx.Document(io.BytesIO(dl_ats.data))
    ats_lines = [p.text for p in ats_doc.paragraphs]
    ats_cert = next(l for l in ats_lines if l.startswith("Certifications:"))
    ats_prog = next(l for l in ats_lines if l.startswith("Programming Languages:"))
    ats_bi = next(l for l in ats_lines if l.startswith("BI & Analytics:"))
    assert "VBA" not in ats_cert
    assert "VBA" in ats_prog
    assert "Power BI" in ats_bi


def test_pdf_and_ats_docx_preserve_exact_font_and_color(client):
    from ats_core.export import _pdf_font_stem, _span_is_bold, extract_style_profile, tailor_pdf

    assert _pdf_font_stem("ABCDEF+TimesNewRomanPS-BoldMT") == "timesnewroman"
    assert _span_is_bold({"font": "Roboto-Bold", "flags": 0}) is True
    assert _span_is_bold({"font": "Calibri-Regular", "flags": 0}) is False

    navy = (0x1F / 255, 0x4E / 255, 0x79 / 255)   # #1F4E79
    slate = (0x33 / 255, 0x41 / 255, 0x55 / 255)  # #334155
    gray = (0x99 / 255, 0x99 / 255, 0x99 / 255)   # #999999 (trailing space!)

    pdf = pymupdf.open()
    pg = pdf.new_page()
    pg.insert_text((40, 72), "Alex Rivera", fontsize=14, fontname="hebo", color=navy)
    pg.insert_text((40, 96), "Experience", fontsize=11, fontname="hebo", color=navy)
    pg.insert_text((40, 114), "- Built Python and SQL pipelines reducing monthly reporting time by forty percent", fontsize=10, fontname="helv", color=slate)
    pg.insert_text((40, 128), "- Automated financial dashboards in Excel serving fifty stakeholders across global teams", fontsize=10, fontname="helv", color=slate)
    pg.insert_text((40, 146), "Education", fontsize=11, fontname="hebo", color=navy)
    pg.insert_text((40, 162), "Bachelor of Science in Finance and Analytics State University", fontsize=10, fontname="helv", color=slate)
    pg.insert_text((40, 184), "Skills", fontsize=11, fontname="hebo", color=navy)
    pg.insert_text((40, 202), "Programming Languages: ", fontsize=10, fontname="hebo", color=navy)
    pg.insert_text((168, 202), "Python, SQL", fontsize=10, fontname="helv", color=slate)
    pg.insert_text((226, 202), " ", fontsize=10, fontname="helv", color=gray)
    pg.insert_text((40, 224), "Certifications: AWS Certified Cloud Practitioner", fontsize=10, fontname="helv", color=slate)
    pdf_bytes = pdf.tobytes()
    pdf.close()

    profile = extract_style_profile(pdf_bytes, ".pdf")
    assert profile["body_color"].upper() == "#334155"
    assert profile["heading_color"].upper() == "#1F4E79"
    assert profile["accent_color"].upper() == "#1F4E79"

    out_pdf, skipped = tailor_pdf(
        pdf_bytes,
        ["VBA"],
        skill_mode="append",
        placements={"VBA": "group:0"},
    )
    assert skipped == []
    doc = pymupdf.open(stream=out_pdf, filetype="pdf")
    vba_spans = [
        span
        for b in doc[0].get_text("dict")["blocks"]
        for l in b.get("lines", [])
        for span in l.get("spans", [])
        if "VBA" in span["text"]
    ]
    assert vba_spans
    vspan = vba_spans[0]
    assert not (int(vspan["flags"]) & 16)
    # Must match slate (#334155), NOT navy (#1F4E79) and NOT trailing-space gray (#999999).
    vr, vg, vb = (vspan["color"] >> 16 & 255), (vspan["color"] >> 8 & 255), (vspan["color"] & 255)
    assert (vr, vg, vb) == (0x33, 0x41, 0x55)
    doc.close()

    # Check ATS-safe DOCX inherits heading/body colors & font via /analyze -> /download/ats-docx.
    r = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(pdf_bytes), "styled.pdf"), "job_description": STRUCTURED_JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert "Matched style:" in html
    assert "#334155" in html

    ats_resp = client.post(
        f"/download/{token}/ats-docx",
        data={"add": ["VBA"], "skill_mode": "append"},
    )
    assert ats_resp.status_code == 200
    ats_doc = docx.Document(io.BytesIO(ats_resp.data))
    assert str(ats_doc.styles["Normal"].font.color.rgb).upper() == "334155"
    assert str(ats_doc.paragraphs[0].runs[0].font.color.rgb).upper() == "1F4E79"


def test_docx_skips_whitespace_runs_when_matching_style(client):
    from docx.shared import RGBColor

    d = docx.Document()
    for line in STRUCTURED_RESUME:
        if line.startswith("Programming Languages:"):
            p = d.add_paragraph()
            r_lbl = p.add_run("Programming Languages: ")
            r_lbl.bold = True
            r_lbl.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
            r_val = p.add_run("Python, SQL")
            r_val.font.name = "Georgia"
            r_val.font.color.rgb = RGBColor(0x2E, 0x40, 0x53)
            r_ws = p.add_run("   ")
            r_ws.font.name = "Courier New"
            r_ws.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)
        else:
            d.add_paragraph(line)
    buf = io.BytesIO()
    d.save(buf)
    buf.seek(0)

    r = client.post(
        "/analyze",
        data={"resume_file": (buf, "styled.docx"), "job_description": STRUCTURED_JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.post(
        f"/download/{token}/resume",
        data={"add": ["VBA"], "skill_mode": "append", "placement_VBA": "group:0"},
    )
    out = docx.Document(io.BytesIO(dl.data))
    prog_p = next(p for p in out.paragraphs if p.text.startswith("Programming Languages:"))
    added_run = prog_p.runs[-1]
    assert "VBA" in added_run.text
    assert added_run.font.name == "Georgia"
    assert str(added_run.font.color.rgb).upper() == "2E4053"
    assert added_run.bold is False


def test_pdf_latex_serif_fallback_and_trailing_period_fix():
    import pdfplumber
    from ats_core.export import _standard_font_name, tailor_pdf

    # LaTeX / Computer Modern / Latin Modern serif fonts and serifed flag must NEVER map to Helvetica.
    assert _standard_font_name("cmr10", {"flags": 0}) == "tiro"
    assert _standard_font_name("lmroman10regular", {"flags": 0}) == "tiro"
    assert _standard_font_name("sfrm1000", {"flags": 0}) == "tiro"
    assert _standard_font_name("unknowncustomfont", {"flags": 4}) == "tiro"  # TEXT_FONT_SERIFED
    assert _standard_font_name("unknownmonofont", {"flags": 8}) == "cour"    # TEXT_FONT_MONOSPACED

    # Reproduce: "Tools & Frameworks: Power BI (DAX), Excel, MySQL, PostgreSQL, Streamlit, Git, GitHub." + VBA
    pdf = pymupdf.open()
    pg = pdf.new_page()
    pg.insert_text((40, 80), "Skills", fontsize=11, fontname="tibo")
    pg.insert_text((40, 98), "Tools & Frameworks: ", fontsize=10, fontname="tibo")
    pg.insert_text((140, 98), "Power BI (DAX), Excel, MySQL, PostgreSQL, Streamlit, Git, GitHub.", fontsize=10, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    out_pdf, skipped = tailor_pdf(pdf_bytes, ["VBA"], skill_mode="append")
    assert skipped == []

    # Spatial text must read "GitHub, VBA." with NO ugly "., VBA".
    extracted = pdfplumber.open(io.BytesIO(out_pdf)).pages[0].extract_text()
    assert "GitHub., VBA" not in extracted
    assert "GitHub, VBA." in extracted

    # Inserted VBA span must stay serif (Times), never Helvetica.
    doc = pymupdf.open(stream=out_pdf, filetype="pdf")
    vba_spans = [
        span
        for b in doc[0].get_text("dict")["blocks"]
        for l in b.get("lines", [])
        for span in l.get("spans", [])
        if "VBA" in span["text"]
    ]
    assert vba_spans
    assert "helvetica" not in vba_spans[0]["font"].lower()
    assert "times" in vba_spans[0]["font"].lower()
    doc.close()


def test_pdf_custom_ttf_survives_trailing_period_redactions(client):
    from pathlib import Path
    import pdfplumber
    from ats_core.export import tailor_pdf

    times_ttf = Path(r"C:\Windows\Fonts\times.ttf")
    if not times_ttf.exists():
        pytest.skip("Windows Times TTF not present")

    pdf = pymupdf.open()
    pg = pdf.new_page()
    pg.insert_font(fontname="myserif", fontfile=str(times_ttf))
    pg.insert_text((40, 80), "Skills", fontsize=11, fontname="myserif")
    pg.insert_text((40, 98), "Tools & Frameworks: Git, GitHub.", fontsize=10, fontname="myserif")
    pg.insert_text((40, 116), "Data & Analytics: Excel, SQL.", fontsize=10, fontname="myserif")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    out_pdf, skipped = tailor_pdf(
        pdf_bytes,
        ["VBA", "Power BI"],
        skill_mode="append",
        placements={"VBA": "group:0", "Power BI": "group:1"},
    )
    assert skipped == []
    text = pdfplumber.open(io.BytesIO(out_pdf)).pages[0].extract_text()
    assert "GitHub, VBA." in text
    assert "SQL, Power BI." in text
    assert "., VBA" not in text

    # Also verify fetch 404 returns JSON instead of HTML error page.
    missing = client.post(
        "/download/" + "0" * 32 + "/resume",
        data={"add": ["VBA"]},
        headers={"X-Requested-With": "fetch"},
    )
    assert missing.status_code == 404
    assert "expired" in missing.get_json()["error"].lower()


def test_pdf_merges_split_same_baseline_skill_line():
    import pdfplumber
    from ats_core.export import tailor_pdf

    # Simulate a LaTeX/Word PDF where PyMuPDF splits one visual line into two fragments
    # separated by a 14pt gap on the exact same baseline.
    pdf = pymupdf.open()
    pg = pdf.new_page()
    pg.insert_text((40, 80), "Skills", fontsize=11, fontname="tibo")
    pg.insert_text((40, 98), "Data Analytics & Visualization: SQL ", fontsize=10, fontname="tiro")
    # Second fragment sits 14pt to the right on the exact same y=98 baseline:
    x_first_end = 40 + pymupdf.get_text_length("Data Analytics & Visualization: SQL ", fontname="tiro", fontsize=10)
    pg.insert_text((x_first_end + 14, 98), "(Joins, CTEs), Pandas, Tableau.", fontsize=10, fontname="tiro")
    pg.insert_text((40, 114), "Tools & Frameworks: Excel, Git, GitHub.", fontsize=10, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    out_pdf, skipped = tailor_pdf(
        pdf_bytes,
        ["Statistics"],
        skill_mode="append",
        placements={"Statistics": "group:0"},
    )
    assert skipped == []
    text = pdfplumber.open(io.BytesIO(out_pdf)).pages[0].extract_text()
    assert "Tableau, Statistics." in text
    assert "Tools & Frameworks: Excel, Git, GitHub." in text


def test_pdf_tight_full_line_shifts_lower_content_cleanly():
    import pdfplumber
    from ats_core.export import preflight_pdf, tailor_pdf

    # Full-width Skills line with zero blank vertical gap before the next subheading line.
    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.insert_text((40, 80), "Skills", fontsize=11, fontname="tibo")
    long_line = (
        "Data Analytics & Visualization: SQL (Joins, CTEs), Python, Pandas, NumPy, "
        "Matplotlib, Seaborn, Tableau, Power BI, Looker, Spark."
    )
    pg.insert_text((40, 98), long_line, fontsize=9.5, fontname="tiro")
    pg.insert_text((40, 111), "Tools & Frameworks: Excel, Git, GitHub.", fontsize=9.5, fontname="tiro")
    pg.insert_text((40, 128), "Certifications: AWS Certified Cloud Practitioner", fontsize=9.5, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    pf = preflight_pdf(pdf_bytes, sample_skills=["Statistics"], skill_mode="append")
    assert pf["skills_editable"] is True

    out_pdf, skipped = tailor_pdf(
        pdf_bytes,
        ["Statistics", "VBA"],
        skill_mode="append",
        placements={"Statistics": "group:0", "VBA": "group:1"},
    )
    assert skipped == []
    doc = pymupdf.open(stream=out_pdf, filetype="pdf")
    assert doc.page_count == 1
    doc.close()

    text = pdfplumber.open(io.BytesIO(out_pdf)).pages[0].extract_text()
    assert "Statistics" in text
    assert "VBA" in text
    # Statistics must appear strictly BEFORE Tools & Frameworks (not colliding or after Certifications).
    assert text.index("Data Analytics") < text.index("Statistics") < text.index("Tools & Frameworks")
    assert "GitHub, VBA." in text
    cert_line = next(l for l in text.splitlines() if l.startswith("Certifications:"))
    assert "Statistics" not in cert_line and "VBA" not in cert_line


def test_pdf_follows_unlabeled_continuation_line():
    import pdfplumber
    from ats_core.export import tailor_pdf

    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.insert_text((40, 80), "Skills", fontsize=11, fontname="tibo")
    pg.insert_text((40, 98), "Data Analytics & Visualization: SQL, Python,", fontsize=10, fontname="tiro")
    pg.insert_text((40, 112), "Pandas, Matplotlib, Tableau.", fontsize=10, fontname="tiro")
    pg.insert_text((40, 128), "Tools & Frameworks: Excel, Git.", fontsize=10, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    out_pdf, skipped = tailor_pdf(
        pdf_bytes,
        ["Statistics"],
        skill_mode="append",
        placements={"Statistics": "group:0"},
    )
    assert skipped == []
    text = pdfplumber.open(io.BytesIO(out_pdf)).pages[0].extract_text()
    assert "Tableau, Statistics." in text
    assert "Tools & Frameworks: Excel, Git." in text


def test_structure_merges_continuations_and_drops_bogus_skills_lines(client):
    from ats_core.structure import parse_resume_structure

    resume = [
        "Alex Rivera",
        "alex.rivera@example.com | +1 415-555-0199 | linkedin.com/in/alexrivera",
        "Summary",
        "Data analyst specializing in analytics, BI dashboards, and automation.",
        "Experience",
        "- Built SQL and Python reporting pipelines reducing close time by 35%",
        "Education",
        "B.Sc. Data Science, State University",
        "Skills",
        "Data Analytics & Visualization: SQL (Joins, CTEs), Python,",
        "Pandas, Matplotlib, Seaborn, Tableau.",
        "Tools & Frameworks: Power BI (DAX), Excel, MySQL, PostgreSQL, Git, GitHub.",
        "AI & Automation: LLMs, RAG, Prompt Engineering,",
        "LangChain, n8n.",
        "CERTIFICATIONS & COURSES",
        "- Google Data Analytics Professional Certificate (Coursera, 2024)",
        "- Microsoft Azure Fundamentals (2025)",
        "- Built automated reporting capstone project using Python and SQL",
        "- Completed SQL Mastery Bootcamp on Udemy",
    ]
    struct = parse_resume_structure("\n".join(resume))
    labels = [g["display_label"] for g in struct["skills_groups"]]
    assert labels == [
        "Data Analytics & Visualization",
        "Tools & Frameworks",
        "AI & Automation",
    ]
    assert "Pandas" in struct["skills_groups"][0]["items"]
    assert "LangChain" in struct["skills_groups"][2]["items"]

    # Confirm the rendered dropdown has zero "Skills line N" entries.
    jd = (
        "Hiring a Data Analyst skilled in SQL, Python, Tableau, Power BI, Statistics, "
        "Excel, Git, LLMs, and VBA for business reporting and automation across teams."
    )
    r = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(("\n".join(resume) + "\n").encode()), "r.txt"), "job_description": jd},
        content_type="multipart/form-data",
    )
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert "Skills line " not in html
    assert "Data Analytics &amp; Visualization" in html
    assert "Tools &amp; Frameworks" in html
    assert "AI &amp; Automation" in html

    # Confirm Statistics lands at the end of line 2 (Tableau.), not line 1.
    token = r.headers["Location"].rsplit("/", 1)[1]
    dl = client.post(
        f"/download/{token}/resume",
        data={"add": ["Statistics"], "skill_mode": "append", "placement_Statistics": "group:0"},
    )
    out = dl.data.decode("utf-8")
    assert "Tableau, Statistics" in out
    assert "CERTIFICATIONS & COURSES\n- Google Data Analytics" in out


def test_skills_section_strictly_excludes_education_and_invented_categories(client):
    import re
    from ats_core.structure import is_hard_section_boundary, match_top_level_section, parse_resume_structure

    # Decorated, letter-spaced, icon-prefixed, and inline Education headers must all stop Skills.
    assert match_top_level_section("EDUCATION") == "education"
    assert match_top_level_section("E D U C A T I O N") == "education"
    assert match_top_level_section("\uf19d Education & Training") == "education"
    assert match_top_level_section("03. Academic Background") == "education"
    assert is_hard_section_boundary("Education: B.Sc. Computer Science") is True
    assert is_hard_section_boundary("Academic Background: State University") is True
    assert is_hard_section_boundary("Relevant Coursework: DBMS, Operating Systems") is True

    resume_variants = [
        "Alex Rivera",
        "alex.rivera@example.com | +1 415-555-0199 | linkedin.com/in/alexrivera",
        "Summary",
        "Data analyst specializing in analytics, BI dashboards, and automation workflows.",
        "Experience",
        "- Built SQL and Python reporting pipelines reducing close time by 35%",
        "TECHNICAL SKILLS",
        "• Data Analytics & Visualization: SQL (Joins, CTEs), Python,",
        "Pandas, Matplotlib, Seaborn, Tableau.",
        "• Tools & Frameworks: Power BI (DAX), Excel, MySQL, PostgreSQL, Git, GitHub.",
        "• AI & Automation: LLMs, RAG, Prompt Engineering.",
        "\uf19d EDUCATION & CERTIFICATIONS",
        "University: State University of Technology",
        "Degree: B.Sc. in Data Science",
        "Relevant Coursework: Database Systems, Operating Systems",
        "CGPA: 8.9/10",
    ]
    struct = parse_resume_structure("\n".join(resume_variants))
    labels = [g["display_label"] for g in struct["skills_groups"]]
    assert labels == [
        "Data Analytics & Visualization",
        "Tools & Frameworks",
        "AI & Automation",
    ]
    assert struct["has_subheadings"] is True
    assert struct["heading_label"] == "Technical Skills"

    # Also verify inline "Education: ..." inside a Skills section stops immediately.
    inline_edu = [
        "Skills",
        "Languages: Python, SQL",
        "Tools: Git, Docker",
        "Education: B.Tech Computer Science, ABC Institute",
        "University: ABC Institute",
        "CGPA: 8.5",
    ]
    s_inline = parse_resume_structure("\n".join(inline_edu))
    assert [g["display_label"] for g in s_inline["skills_groups"]] == ["Languages", "Tools"]

    # Also verify "EDUCATIONAL BACKGROUND" (exact phrasing from real resumes) stops Skills.
    edu_bg = [
        "TECHNICAL SKILLS",
        "Data Analytics & Visualization: SQL, Python,",
        "ETL, JSON, Advanced Excel.",
        "Tools & Frameworks: Power BI, Excel, Git.",
        "EDUCATIONAL BACKGROUND",
        "Bachelor of Technology - Artificial Intelligence",
        "Some Institute of Technology",
    ]
    s_edu_bg = parse_resume_structure("\n".join(edu_bg))
    assert [g["display_label"] for g in s_edu_bg["skills_groups"]] == [
        "Data Analytics & Visualization",
        "Tools & Frameworks",
    ]
    assert "EDUCATIONAL BACKGROUND" not in str(s_edu_bg["skills_groups"])

    # Render results HTML and confirm the dropdown lists ONLY the real Skills subheadings.
    jd = (
        "Hiring a Data Analyst skilled in SQL, Python, Tableau, Power BI, Statistics, "
        "Excel, Git, LLMs, and VBA for business reporting and automation across teams."
    )
    r = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(("\n".join(resume_variants) + "\n").encode("utf-8")), "r.txt"), "job_description": jd},
        content_type="multipart/form-data",
    )
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    m = re.search(r'<select[^>]*name="placement_VBA"[^>]*>(.*?)</select>', html, re.S)
    assert m is not None
    options = [re.sub(r"\s+", " ", opt).strip() for opt in re.findall(r"<option[^>]*>(.*?)</option>", m.group(1), re.S)]
    assert options == [
        "Data Analytics &amp; Visualization",
        "Tools &amp; Frameworks",
        "AI &amp; Automation",
    ]
    assert "Core Technical Skills" not in html
    assert "Additional skills:&quot; line</option>" not in html


def test_pdf_visual_heading_boundary_stops_skills_at_unknown_section(client):
    import re
    from ats_core.export import parse_pdf_resume_structure

    # Build a PDF with an unknown ALL-CAPS section heading ('SCHOLASTICS') styled identically to 'TECHNICAL SKILLS'.
    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.insert_text((40, 60), "Alex Rivera", fontsize=14, fontname="tibo")
    pg.insert_text((40, 76), "alex.rivera@example.com | +1 415-555-0199", fontsize=10, fontname="tiro")
    pg.insert_text((40, 98), "EXPERIENCE", fontsize=11, fontname="tibo")
    pg.insert_text((40, 114), "- Built Python and SQL analytics pipelines reducing reporting time by 40 percent", fontsize=10, fontname="tiro")
    pg.insert_text((40, 130), "- Automated Excel and Power BI dashboards serving fifty finance stakeholders", fontsize=10, fontname="tiro")
    pg.insert_text((40, 152), "TECHNICAL SKILLS", fontsize=11, fontname="tibo")
    pg.insert_text((40, 168), "Data Analytics & Visualization: SQL, Python, Tableau.", fontsize=10, fontname="tiro")
    pg.insert_text((40, 184), "Tools & Frameworks: Power BI, Excel, Git, GitHub.", fontsize=10, fontname="tiro")
    pg.insert_text((40, 208), "SCHOLASTICS", fontsize=11, fontname="tibo")
    pg.insert_text((40, 224), "University: State Institute of Technology", fontsize=10, fontname="tiro")
    pg.insert_text((40, 240), "Degree: Bachelor of Science in Data Science", fontsize=10, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    struct = parse_pdf_resume_structure(pdf_bytes)
    assert struct is not None
    assert [g["display_label"] for g in struct["skills_groups"]] == [
        "Data Analytics & Visualization",
        "Tools & Frameworks",
    ]
    assert struct["heading_label"] == "Technical Skills"

    jd = (
        "Hiring a Data Analyst skilled in SQL, Python, Tableau, Power BI, Statistics, "
        "Excel, Git, and VBA for business reporting and automation across finance teams."
    )
    r = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(pdf_bytes), "scholastics.pdf"), "job_description": jd},
        content_type="multipart/form-data",
    )
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    m = re.search(r'<select[^>]*name="placement_VBA"[^>]*>(.*?)</select>', html, re.S)
    assert m is not None
    options = [re.sub(r"\s+", " ", opt).strip() for opt in re.findall(r"<option[^>]*>(.*?)</option>", m.group(1), re.S)]
    assert options == ["Data Analytics &amp; Visualization", "Tools &amp; Frameworks"]
    assert "University" not in m.group(1)
    assert "SCHOLASTICS" not in m.group(1)


def test_soft_skills_expansion_evidence_and_no_boilerplate_fp():
    from ats_core.scoring import score
    from ats_core.skills import find_skills
    from ats_core.suggestions import analyze_writing

    # Boilerplate words alone must no longer trigger Adaptability or Problem Solving.
    noisy_jd = "Thrives in a fast-paced environment with ambiguity and strong analytical skills."
    noisy_soft = find_skills(noisy_jd, "soft")
    assert "Adaptability" not in noisy_soft
    assert "Problem Solving" not in noisy_soft

    # New soft skills + evidence snippets + missing-skill bullet coaching tips.
    jd = (
        "Hiring a Data Analyst. Must have SQL and Python, strong attention to detail, "
        "data storytelling, documentation, and stakeholder management skills. "
        "Present insights to leadership."
    )
    resume = "\n".join([
        "Alex Rivera",
        "alex@example.com | +1 415-555-0199",
        "Experience",
        "- Built SQL and Python pipelines with rigorous data accuracy checks for finance teams",
        "- Delivered clear executive presentations summarizing monthly KPIs",
        "Education",
        "B.Sc. Data Science",
        "Skills",
        "SQL, Python",
    ])
    res = score(resume, jd, contact_info(resume), analyze_writing(resume))
    assert "Attention to Detail" in res["soft_found"]
    assert "Presentation" in res["soft_found"]
    assert "Data Storytelling" in res["soft_missing"]
    assert "Documentation" in res["soft_missing"]
    assert "Attention to Detail" in res["soft_evidence"]
    assert "Data Storytelling" in res["soft_tips"]


def test_jd_keywords_ignore_benefits_keep_adjacent_bigrams_and_stem():
    from ats_core.scoring import jd_keyword_details, keyword_coverage

    jd = (
        "Requirements\n"
        "- Design data governance and data governance policies across analytics warehouses.\n"
        "- Optimize reporting automation and automate dashboards for finance leadership.\n"
        "- Write efficient database queries and optimize query performance.\n"
        "Benefits\n"
        "- Competitive dental, vision, medical insurance, paid vacation, equal opportunity employer.\n"
    )
    details = jd_keyword_details(jd)
    terms = [d["term"] for d in details]
    meta = {d["term"]: d for d in details}

    assert "data governance" in terms
    assert meta["data governance"]["priority"] == "required"
    assert not any(bad in terms for bad in ("dental", "vision", "vacation", "medical"))

    found, missing = keyword_coverage(
        "Implemented strong data governance controls, automated financial reporting, and tuned SQL query latency.",
        jd,
    )
    assert "data governance" in found
    assert any("automat" in k for k in found)
    assert any("quer" in k for k in found)


def test_typed_jd_highlighter_ui_filters_and_tooltips(client):
    from ats_core.scoring import highlight_jd

    jd_text = (
        "Requirements\n"
        "We need Python, SQL, and Docker experience. Strong data storytelling and documentation.\n"
        "Responsible for reporting automation and reporting automation reviews."
    )
    segs = highlight_jd(
        jd_text,
        ["Python", "SQL"],
        ["Docker"],
        ["reporting automation"],
        [],
        found_soft=[],
        missing_soft=["Data Storytelling", "Documentation"],
        skills_only=["SQL"],
        kw_meta={"reporting automation": {"count": 2, "priority": "required"}},
    )
    assert "".join(s["text"] for s in segs) == jd_text

    by_term = {(s["term"] or "").lower(): s for s in segs if s["status"]}
    assert by_term["python"]["kind"] == "hard" and by_term["python"]["status"] == "ok"
    assert by_term["sql"]["kind"] == "hard" and by_term["sql"]["status"] == "warn"
    assert by_term["docker"]["kind"] == "hard" and by_term["docker"]["status"] == "bad"
    assert by_term["data storytelling"]["kind"] == "soft" and by_term["data storytelling"]["status"] == "bad"
    assert by_term["reporting automation"]["kind"] == "keyword"
    assert "Required ×2" in (by_term["reporting automation"]["tooltip"] or "")

    # Verify interactive filter pills, expand toggle, coaching tips, and click-to-jump render.
    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD + " Requires attention to detail and documentation."},
        content_type="multipart/form-data",
    )
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert 'data-hl-filter="all"' in html
    assert 'data-hl-filter="bad"' in html
    assert 'data-hl-filter="hard"' in html
    assert 'data-hl-filter="soft"' in html
    assert 'data-hl-filter="keyword"' in html
    assert 'id="jd-expand-btn"' in html
    assert "data-jump-term=" in html
    assert "How to show missing soft skills truthfully" in html


def test_ai_status_and_unconfigured_auto_edit(client, monkeypatch):
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    monkeypatch.delenv("OPENAI_API_KEY", raising=False)
    monkeypatch.delenv("OPENAI_BASE_URL", raising=False)
    monkeypatch.setenv("ATS_AI_PROVIDER", "auto")

    status_resp = client.get("/api/ai/status")
    assert status_resp.status_code == 200
    data = status_resp.get_json()
    assert data["available"] is False
    assert data["provider"] is None

    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert "Offline mode active." in html

    err = client.post(f"/results/{token}/auto-edit", data={"add": ["Kubernetes"]})
    assert err.status_code == 503
    assert "API key" in err.get_json()["error"]


def test_ai_auto_edit_gemini_mock_and_export_flow(client, monkeypatch):
    import json
    import sys
    import types
    import ats_core.ai_editor as ai_mod

    monkeypatch.setenv("ATS_AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-secret-key-never-leak")
    monkeypatch.setenv("GEMINI_MODEL", "gemini-4-hydrogen")

    captured = {}

    class FakeInteractions:
        def create(self, **kwargs):
            captured.update(kwargs)
            payload = {
                "skill_placements": [
                    {"skill": "Kubernetes", "target_key": "group:0", "reason": "Matches technical stack"},
                    {"skill": "Kubernetes", "target_key": "group:99", "reason": "Invalid target"},
                    {"skill": "FakeSkill", "target_key": "group:0", "reason": "Not requested"},
                ],
                "bullet_rewrites": [
                    {
                        "original": "Responsible for developing Flask REST APIs serving 2M requests per day",
                        "replacement": "Engineered Flask REST APIs serving 2M daily requests",
                        "reason": "Stronger action verb and tighter phrasing",
                    },
                    {
                        "original": "Hallucinated bullet not in resume at all",
                        "replacement": "Invented metric by 999%",
                        "reason": "Should be dropped by validator",
                    },
                ],
                "summary_note": "Routed Kubernetes to Technical Skills and tightened 1 bullet.",
            }
            return types.SimpleNamespace(output_text=json.dumps(payload))

    class FakeClient:
        def __init__(self, api_key=None):
            captured["api_key"] = api_key
            self.interactions = FakeInteractions()

    fake_google = types.ModuleType("google")
    fake_genai = types.ModuleType("google.genai")
    fake_genai.Client = FakeClient
    fake_google.genai = fake_genai
    monkeypatch.setitem(sys.modules, "google", fake_google)
    monkeypatch.setitem(sys.modules, "google.genai", fake_genai)

    # Status must report available without leaking the API key.
    st = client.get("/api/ai/status").get_json()
    assert st["available"] is True and st["provider"] == "gemini"
    assert "test-secret-key" not in json.dumps(st)

    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]

    plan_resp = client.post(f"/results/{token}/auto-edit", data={"add": ["Kubernetes"]})
    assert plan_resp.status_code == 200
    plan = plan_resp.get_json()
    assert captured["model"] == "gemini-4-hydrogen"
    assert captured["store"] is False
    assert captured["response_format"]["mime_type"] == "application/json"
    # Invalid target keys and hallucinated bullets must be stripped.
    assert "FakeSkill" not in plan["skill_placements"]
    assert plan["skill_placements"]["Kubernetes"] == "group:0"
    assert len(plan["bullet_rewrites"]) == 1
    assert plan["bullet_rewrites"][0]["replacement"] == "Engineered Flask REST APIs serving 2M daily requests"

    # Applying the checked AI rewrite on export must update the DOCX cleanly.
    dl = client.post(
        f"/download/{token}/resume",
        data={
            "add": ["Kubernetes"],
            "skill_mode": "append",
            "placement_Kubernetes": "group:0",
            "has_rewrite_controls": "1",
            "ai_rewrite": ["0"],
        },
    )
    assert dl.status_code == 200
    out_doc = docx.Document(io.BytesIO(dl.data))
    out_text = "\n".join(p.text for p in out_doc.paragraphs)
    assert "Engineered Flask REST APIs serving 2M daily requests" in out_text
    assert "Kubernetes" in out_text

    # Clearing removes persisted AI edits.
    clr = client.post(f"/results/{token}/auto-edit", data={"clear": "1"})
    assert clr.status_code == 200 and clr.get_json()["cleared"] is True


def test_ai_auto_edit_openai_compatible_mock(client, monkeypatch):
    import json
    import ats_core.ai_editor as ai_mod

    monkeypatch.setenv("ATS_AI_PROVIDER", "openai")
    monkeypatch.setenv("OPENAI_BASE_URL", "http://127.0.0.1:11434/v1")
    monkeypatch.delenv("OPENAI_API_KEY", raising=False)
    monkeypatch.setenv("OPENAI_MODEL", "llama3.1")

    called = {}

    def fake_post(url, payload, api_key):
        called["url"] = url
        called["model"] = payload["model"]
        called["api_key"] = api_key
        content = json.dumps({
            "skill_placements": [{"skill": "Kubernetes", "target_key": "group:0", "reason": "Core stack"}],
            "bullet_rewrites": [
                {
                    "original": "Worked on Docker deployments to AWS",
                    "replacement": "Automated Docker deployments to AWS",
                    "reason": "Action-verb lead",
                }
            ],
            "summary_note": "Updated 1 bullet via custom endpoint.",
        })
        return {"choices": [{"message": {"content": content}}]}

    monkeypatch.setattr(ai_mod, "_post_openai_json", fake_post)

    # Localhost OpenAI-compatible URL works without an API key (Ollama/LM Studio).
    st = client.get("/api/ai/status").get_json()
    assert st["available"] is True and st["provider"] == "openai" and st["model"] == "llama3.1"

    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]

    api_resp = client.post(f"/api/auto-edit/{token}", json={"add": ["Kubernetes"]})
    assert api_resp.status_code == 200
    assert called["url"] == "http://127.0.0.1:11434/v1/chat/completions"
    assert called["api_key"] is None
    plan = api_resp.get_json()
    assert plan["skill_placements"]["Kubernetes"] == "group:0"
    assert plan["bullet_rewrites"][0]["replacement"] == "Automated Docker deployments to AWS"


def test_ai_gemini_falls_back_on_503(client, monkeypatch):
    import json
    import sys
    import types
    import ats_core.ai_editor as ai_mod

    monkeypatch.setenv("ATS_AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    monkeypatch.setenv("GEMINI_MODEL", "gemini-4-hydrogen")
    monkeypatch.setenv("GEMINI_FALLBACK_MODELS", "gemini-3.5-flash-lite")
    monkeypatch.setattr(ai_mod.time, "sleep", lambda _s: None)

    tried = []

    class FakeInteractions:
        def create(self, **kwargs):
            tried.append(kwargs["model"])
            if kwargs["model"] == "gemini-4-hydrogen":
                raise RuntimeError("Error code: 503 - {'error': {'code': 'service_unavailable', 'message': 'high demand'}}")
            payload = {
                "skill_placements": [{"skill": "Kubernetes", "target_key": "group:0", "reason": "Core stack"}],
                "bullet_rewrites": [],
                "summary_note": "Placed Kubernetes using fallback model.",
            }
            return types.SimpleNamespace(output_text=json.dumps(payload))

    class FakeClient:
        def __init__(self, api_key=None):
            self.interactions = FakeInteractions()

    fake_google = types.ModuleType("google")
    fake_genai = types.ModuleType("google.genai")
    fake_genai.Client = FakeClient
    fake_google.genai = fake_genai
    monkeypatch.setitem(sys.modules, "google", fake_google)
    monkeypatch.setitem(sys.modules, "google.genai", fake_genai)

    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    resp = client.post(f"/results/{token}/auto-edit", data={"add": ["Kubernetes"]})
    assert resp.status_code == 200
    plan = resp.get_json()
    assert tried == ["gemini-4-hydrogen", "gemini-3.5-flash-lite"]
    assert plan["model"] == "gemini-3.5-flash-lite"
    assert any("fallback model gemini-3.5-flash-lite" in w for w in plan["warnings"])


def test_ai_summary_tailoring_and_gap_coaching_flow(client, monkeypatch):
    import json
    import sys
    import types

    monkeypatch.setenv("ATS_AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    monkeypatch.setenv("GEMINI_MODEL", "gemini-4-hydrogen")

    class FakeInteractions:
        def create(self, **kwargs):
            txt = kwargs["input"]
            if "professional summary" in txt.lower():
                payload = {
                    "suggested_summary": "Backend engineer experienced in Python, Flask REST APIs, and AWS Docker deployments.",
                    "reason": "Highlighted target backend stack using verified resume facts.",
                    "keywords_woven": ["Python", "Flask", "AWS", "Docker"],
                }
            else:
                payload = {
                    "overview": "Classified key gaps strictly against your resume.",
                    "items": [
                        {
                            "term": "Kubernetes",
                            "status": "truly_missing",
                            "explanation": "Container orchestration is not shown on the resume.",
                            "bullet_idea": "Add a project bullet only if you have deployed services on Kubernetes.",
                        },
                        {
                            "term": "InventedSkillNotMissing",
                            "status": "truly_missing",
                            "explanation": "Should be filtered out by validator.",
                            "bullet_idea": "",
                        },
                    ],
                }
            return types.SimpleNamespace(output_text=json.dumps(payload))

    class FakeClient:
        def __init__(self, api_key=None):
            self.interactions = FakeInteractions()

    fake_google = types.ModuleType("google")
    fake_genai = types.ModuleType("google.genai")
    fake_genai.Client = FakeClient
    fake_google.genai = fake_genai
    monkeypatch.setitem(sys.modules, "google", fake_google)
    monkeypatch.setitem(sys.modules, "google.genai", fake_genai)

    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]

    # Summary tailoring + applying on DOCX export.
    sum_resp = client.post(f"/results/{token}/ai-summary")
    assert sum_resp.status_code == 200
    sdata = sum_resp.get_json()
    assert sdata["has_original"] is True
    assert "AWS Docker" in sdata["suggested_summary"]

    dl = client.post(f"/download/{token}/resume", data={"apply_ai_summary": "1"})
    assert dl.status_code == 200
    out_doc = docx.Document(io.BytesIO(dl.data))
    out_text = "\n".join(p.text for p in out_doc.paragraphs)
    assert "Backend engineer experienced in Python, Flask REST APIs, and AWS Docker deployments." in out_text
    assert "Backend engineer who ships reliable services." not in out_text

    # Gap coaching validates terms strictly against real missing items.
    gap_resp = client.post(f"/results/{token}/ai-gap-coach")
    assert gap_resp.status_code == 200
    gdata = gap_resp.get_json()
    terms = [i["term"] for i in gdata["items"]]
    assert "Kubernetes" in terms
    assert "InventedSkillNotMissing" not in terms

    # Verify results page displays the new AI buttons and persisted panels.
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert 'id="ai-summary-btn"' in html
    assert 'id="ai-gap-btn"' in html
    assert "AI Summary Tailoring" in html
    assert "AI Gap Coaching" in html


def test_pdf_applies_longer_bullet_rewrite_and_summary_override():
    import pdfplumber
    from ats_core.export import preflight_pdf, tailor_pdf

    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.insert_text((40, 60), "Alex Rivera", fontsize=14, fontname="tibo")
    pg.insert_text((40, 76), "alex@example.com | +1 415-555-0199", fontsize=10, fontname="tiro")
    pg.insert_text((40, 100), "Summary", fontsize=11, fontname="tibo")
    pg.insert_text((40, 116), "Backend engineer who builds services.", fontsize=10, fontname="tiro")
    pg.insert_text((40, 140), "Experience", fontsize=11, fontname="tibo")
    pg.insert_text((40, 156), "- Helped team with testing", fontsize=10, fontname="tiro")
    pg.insert_text((40, 174), "- Maintained APIs serving 1M daily users", fontsize=10, fontname="tiro")
    pg.insert_text((40, 198), "Skills", fontsize=11, fontname="tibo")
    pg.insert_text((40, 214), "Python, Flask, Docker.", fontsize=10, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    long_rewrite = (
        "Automated unit and integration testing across core Flask REST APIs, "
        "improving release confidence and reducing production regressions across distributed teams."
    )
    new_summary = (
        "Backend Engineer experienced in Python, Flask REST APIs, and Docker deployments, "
        "focused on reliable high-volume services and automated testing."
    )

    pf = preflight_pdf(pdf_bytes, rewrites=[("Helped team with testing", long_rewrite)], sample_skills=["Kubernetes"])
    assert pf["rewrite_status"][0]["editable"] is True

    out_pdf, skipped = tailor_pdf(
        pdf_bytes,
        ["Kubernetes"],
        rewrites=[("Helped team with testing", long_rewrite)],
        skill_mode="append",
        summary_override=new_summary,
    )
    assert skipped == []
    with pdfplumber.open(io.BytesIO(out_pdf)) as check_pdf:
        text = check_pdf.pages[0].extract_text()
    assert "Backend engineer who builds services." not in text
    assert "Backend Engineer experienced in Python" in text
    assert "Helped team with testing" not in text
    assert "Automated unit and integration testing" in text
    assert "Maintained APIs serving 1M daily users" in text
    assert "Docker, Kubernetes." in text


def test_two_column_pdf_reflow_preserves_divider_and_other_column():
    from ats_core.export import _detect_column_divider_x, tailor_pdf

    divider_x = 215.0
    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.insert_text((36, 52), "Pooja E", fontsize=16, fontname="tibo")
    # Vertical divider line between left (Contact / Technical Skill / Education) and right (Work Experience).
    pg.draw_line((divider_x, 70), (divider_x, 760), color=(0.2, 0.2, 0.2), width=0.8)

    # Left column
    pg.insert_text((36, 90), "Technical Skill", fontsize=12, fontname="tibo")
    pg.insert_text((36, 112), "- Configured AWS SNS for messaging", fontsize=9.5, fontname="tiro")
    pg.insert_text((36, 130), "- Managed AWS IAM security policies", fontsize=9.5, fontname="tiro")
    pg.insert_text((36, 152), "Education", fontsize=12, fontname="tibo")
    pg.insert_text((36, 170), "BE Electronics - 8.39 CGPA", fontsize=9.5, fontname="tiro")

    # Right column
    pg.insert_text((232, 90), "Work Experience", fontsize=12, fontname="tibo")
    pg.insert_text((232, 112), "- Containerized internal HR apps with Docker", fontsize=9.5, fontname="tiro")
    pg.insert_text((232, 130), "- Built Terraform IaC for AWS ECS services", fontsize=9.5, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    # Confirm divider is detected automatically.
    check_doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    assert abs((_detect_column_divider_x(check_doc[0]) or 0) - divider_x) < 2.0
    check_doc.close()

    longer_left = "Configured AWS SNS topics and subscriptions for reliable real-time messaging across microservices."
    out_pdf, skipped = tailor_pdf(
        pdf_bytes,
        [],
        rewrites=[("Configured AWS SNS for messaging", longer_left)],
    )
    assert skipped == []

    doc = pymupdf.open(stream=out_pdf, filetype="pdf")
    page = doc[0]
    left_sns_x1 = 0.0
    right_y_positions = {}
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            txt = "".join(s["text"] for s in l.get("spans", [])).strip()
            bx0, by0, bx1, _ = l["bbox"]
            if "SNS" in txt or "subscriptions" in txt or "microservices" in txt:
                left_sns_x1 = max(left_sns_x1, bx1)
            if "Containerized" in txt:
                right_y_positions["first"] = by0
            if "Terraform" in txt:
                right_y_positions["second"] = by0
    doc.close()

    # Left-column rewritten text MUST stay strictly left of the divider line.
    assert 0 < left_sns_x1 < divider_x
    # Right-column bullets MUST remain tightly spaced and untouched (~18pt apart, NOT torn apart!).
    assert "first" in right_y_positions and "second" in right_y_positions
    assert abs((right_y_positions["second"] - right_y_positions["first"]) - 18.0) < 3.0


def test_ai_gemini_recovers_from_server_disconnect(client, monkeypatch):
    import json
    import sys
    import types

    monkeypatch.setenv("ATS_AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "disconnect-test-key")
    monkeypatch.setenv("GEMINI_MODEL", "gemini-3.5-flash-lite")

    clients_created = []

    class FakeInteractions:
        def __init__(self, idx):
            self.idx = idx

        def create(self, **kwargs):
            # First cached client hits an idle keep-alive disconnect; fresh client succeeds.
            if self.idx == 1:
                raise RuntimeError("Server disconnected without sending a response.")
            payload = {
                "skill_placements": [{"skill": "Kubernetes", "target_key": "group:0", "reason": "Core stack"}],
                "bullet_rewrites": [],
                "summary_note": "Recovered after reconnect.",
            }
            return types.SimpleNamespace(output_text=json.dumps(payload))

    class FakeClient:
        def __init__(self, api_key=None):
            clients_created.append(api_key)
            self.interactions = FakeInteractions(len(clients_created))

    fake_google = types.ModuleType("google")
    fake_genai = types.ModuleType("google.genai")
    fake_genai.Client = FakeClient
    fake_google.genai = fake_genai
    monkeypatch.setitem(sys.modules, "google", fake_google)
    monkeypatch.setitem(sys.modules, "google.genai", fake_genai)

    r = client.post(
        "/analyze",
        data={"resume_file": (make_docx(), "r.docx"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]
    resp = client.post(f"/results/{token}/auto-edit", data={"add": ["Kubernetes"]})
    assert resp.status_code == 200
    assert len(clients_created) == 2
    assert resp.get_json()["summary_note"] == "Recovered after reconnect."


def test_ai_edits_all_apply_in_tailored_pdf_matching_style_and_no_json_report(client, monkeypatch):
    import json
    import sys
    import types
    import pdfplumber

    monkeypatch.setenv("ATS_AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "e2e-pdf-test-key")
    monkeypatch.setenv("GEMINI_MODEL", "gemini-3.5-flash-lite")

    navy = (0x1F / 255, 0x4E / 255, 0x79 / 255)   # #1F4E79 headings
    slate = (0x2B / 255, 0x3A / 255, 0x4A / 255)  # #2B3A4A body

    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.insert_text((40, 56), "Alex Rivera", fontsize=14, fontname="tibo", color=navy)
    pg.insert_text((40, 74), "alex@example.com | +1 415-555-0199", fontsize=10, fontname="tiro", color=slate)
    pg.insert_text((40, 98), "Summary", fontsize=11, fontname="tibo", color=navy)
    pg.insert_text((40, 114), "Backend engineer who ships reliable services.", fontsize=10, fontname="tiro", color=slate)
    pg.insert_text((40, 140), "Experience", fontsize=11, fontname="tibo", color=navy)
    # Bullet with bold lead-in on line 1 to verify design analyzer preserves regular body font/color!
    pg.insert_text((40, 158), "- Responsible for developing ", fontsize=10, fontname="tibo", color=navy)
    pg.insert_text((170, 158), "Flask REST APIs serving 2M requests per day", fontsize=10, fontname="tiro", color=slate)
    pg.insert_text((40, 176), "- Worked on Docker deployments to AWS cloud infrastructure", fontsize=10, fontname="tiro", color=slate)
    pg.insert_text((40, 200), "Education", fontsize=11, fontname="tibo", color=navy)
    pg.insert_text((40, 216), "B.Sc. Computer Science, State University", fontsize=10, fontname="tiro", color=slate)
    pg.insert_text((40, 240), "Skills", fontsize=11, fontname="tibo", color=navy)
    pg.insert_text((40, 258), "Programming & Cloud: Python, Flask, SQL, Docker, AWS, Git.", fontsize=10, fontname="tiro", color=slate)
    pdf_bytes = pdf.tobytes()
    pdf.close()

    class FakeInteractions:
        def create(self, **kwargs):
            txt = kwargs["input"].lower()
            if "professional summary" in txt:
                payload = {
                    "suggested_summary": "Backend engineer specializing in Python, Flask REST APIs, AWS, and Docker deployments.",
                    "reason": "Matched backend JD.",
                    "keywords_woven": ["Python", "Flask", "AWS"],
                }
            else:
                payload = {
                    "skill_placements": [
                        {"skill": "Kubernetes", "target_key": "group:0", "reason": "Fits cloud stack"}
                    ],
                    "bullet_rewrites": [
                        {
                            "original": "Responsible for developing Flask REST APIs serving 2M requests per day",
                            "replacement": "Engineered scalable Flask REST APIs serving 2M daily requests with strong uptime",
                            "reason": "Stronger action verb",
                        }
                    ],
                    "summary_note": "Placed Kubernetes and rewrote 1 bullet.",
                }
            return types.SimpleNamespace(output_text=json.dumps(payload))

    class FakeClient:
        def __init__(self, api_key=None):
            self.interactions = FakeInteractions()

    fake_google = types.ModuleType("google")
    fake_genai = types.ModuleType("google.genai")
    fake_genai.Client = FakeClient
    fake_google.genai = fake_genai
    monkeypatch.setitem(sys.modules, "google", fake_google)
    monkeypatch.setitem(sys.modules, "google.genai", fake_genai)

    r = client.post(
        "/analyze",
        data={"resume_file": (io.BytesIO(pdf_bytes), "styled_ai.pdf"), "job_description": JD},
        content_type="multipart/form-data",
    )
    token = r.headers["Location"].rsplit("/", 1)[1]

    # Confirm Report (.json) download format is completely removed.
    html = client.get(r.headers["Location"]).get_data(as_text=True)
    assert "Report (.json)" not in html
    assert client.get(f"/download/{token}/report.json").status_code == 404

    assert client.post(f"/results/{token}/auto-edit", data={"add": ["Kubernetes"]}).status_code == 200
    assert client.post(f"/results/{token}/ai-summary").status_code == 200

    dl = client.post(
        f"/download/{token}/resume",
        data={
            "add": ["Kubernetes"],
            "skill_mode": "append",
            "placement_Kubernetes": "group:0",
            "has_rewrite_controls": "1",
            "ai_rewrite": ["0"],
            "apply_ai_summary": "1",
        },
    )
    assert dl.status_code == 200
    assert "X-ATS-Skipped-Bullets" not in dl.headers

    with pdfplumber.open(io.BytesIO(dl.data)) as check_pdf:
        text = check_pdf.pages[0].extract_text()
    assert "Backend engineer specializing in Python" in text
    assert "Engineered scalable Flask REST APIs" in text
    assert "Kubernetes" in text
    assert "Backend engineer who ships reliable services." not in text

    # Every inserted AI span must match the original resume's regular Times font & slate color (#2B3A4A).
    out_doc = pymupdf.open(stream=dl.data, filetype="pdf")
    for needle in ("specializing", "Engineered", "Kubernetes"):
        spans = [
            sp
            for b in out_doc[0].get_text("dict")["blocks"]
            for l in b.get("lines", [])
            for sp in l.get("spans", [])
            if needle in sp["text"]
        ]
        assert spans, f"Missing span for {needle}"
        sp = spans[0]
        assert "times" in sp["font"].lower()
        assert not (int(sp["flags"]) & 16), f"{needle} should not be bold"
        rgb = (sp["color"] >> 16 & 255, sp["color"] >> 8 & 255, sp["color"] & 255)
        assert rgb == (0x2B, 0x3A, 0x4A), f"{needle} color mismatch: {rgb}"
    out_doc.close()


def test_two_column_pdf_summary_override_preserves_contact_and_divider():
    """Exact regression test for two-column resume with Contact (left) beside Summary (right)."""
    from ats_core.export import _detect_column_divider_x, tailor_pdf

    divider_x = 218.0
    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.insert_text((38, 56), "Pooja E", fontsize=18, fontname="tibo")
    # Horizontal top rule + split vertical divider (top Contact/Summary segment + main body segment)
    pg.draw_line((38, 70), (555, 70), color=(0.2, 0.2, 0.2), width=0.8)
    pg.draw_line((divider_x, 70), (divider_x, 165), color=(0.2, 0.2, 0.2), width=0.8)
    pg.draw_line((divider_x, 180), (divider_x, 760), color=(0.2, 0.2, 0.2), width=0.8)

    # Left column: Contact (same baselines as right-column Summary!)
    pg.insert_text((38, 92), "Contact", fontsize=13, fontname="tibo")
    pg.insert_text((58, 114), "+91 98765 43210", fontsize=9.5, fontname="tiro")
    pg.insert_text((58, 132), "pooja.e@example.com", fontsize=9.5, fontname="tiro")
    pg.insert_text((58, 150), "Chennai, India", fontsize=9.5, fontname="tiro")
    pg.draw_line((38, 174), (206, 174), color=(0.4, 0.4, 0.4), width=0.6)
    pg.insert_text((38, 198), "Technical Skill", fontsize=12, fontname="tibo")
    pg.insert_text((38, 220), "Cloud Platform (AWS)", fontsize=9.5, fontname="tibo")
    pg.insert_text((38, 236), "* Compute: EC2, ECS", fontsize=9.5, fontname="tiro")
    pg.insert_text((38, 254), "Web Server - Nginx", fontsize=9.5, fontname="tiro")
    pg.draw_line((38, 270), (206, 270), color=(0.4, 0.4, 0.4), width=0.6)
    pg.insert_text((38, 294), "Education", fontsize=12, fontname="tibo")
    pg.insert_text((38, 314), "BE - ECE - 8.39 CGPA", fontsize=9.5, fontname="tiro")

    # Right column: Summary + Work Experience
    pg.insert_text((232, 92), "Summary", fontsize=13, fontname="tibo")
    pg.insert_text((232, 114), "Junior DevOps Engineer with AWS experience.", fontsize=9.5, fontname="tiro")
    pg.insert_text((232, 130), "Skilled in Docker and CI/CD pipelines.", fontsize=9.5, fontname="tiro")
    pg.draw_line((232, 174), (555, 174), color=(0.4, 0.4, 0.4), width=0.6)
    pg.insert_text((232, 198), "Work Experience", fontsize=12, fontname="tibo")
    pg.insert_text((232, 220), "Sedin Technologies - Junior DevOps Engineer", fontsize=9.5, fontname="tibo")
    pg.insert_text((232, 238), "- Containerized internal HR applications", fontsize=9.5, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    # Check divider detection
    chk = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    assert abs((_detect_column_divider_x(chk[0]) or 0) - divider_x) < 2.0
    chk.close()

    new_summary = (
        "Junior DevOps Engineer with hands-on experience in AWS, Docker, CI/CD, and "
        "Infrastructure as Code using Terraform. Skilled in automating deployment workflows, "
        "containerizing applications, and building scalable cloud environments to support "
        "operational efficiency and high availability across production workloads."
    )
    out_pdf, skipped = tailor_pdf(pdf_bytes, [], summary_override=new_summary)
    assert skipped == []

    doc = pymupdf.open(stream=out_pdf, filetype="pdf")
    page = doc[0]
    full_text = page.get_text("text")

    # Contact info MUST stay completely intact!
    assert "+91 98765 43210" in full_text
    assert "pooja.e@example.com" in full_text
    assert "Chennai, India" in full_text
    # Left column sections MUST stay intact!
    assert "Technical Skill" in full_text
    assert "Web Server - Nginx" in full_text
    assert "BE - ECE - 8.39 CGPA" in full_text
    # Old summary replaced, new summary present!
    flat_text = " ".join(full_text.split())
    assert "Junior DevOps Engineer with AWS experience." not in flat_text
    assert "operational efficiency" in flat_text

    # Every summary word MUST stay strictly RIGHT of the vertical divider line!
    sum_bottom = 0.0
    work_top = 999.0
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            txt = "".join(s["text"] for s in l.get("spans", [])).strip()
            bx0, by0, bx1, by1 = l["bbox"]
            if any(tok in txt for tok in ("hands-on", "Terraform", "containerizing", "operational", "production workloads")):
                assert bx0 >= divider_x, f"Summary line crossed divider ({bx0} < {divider_x}): {txt}"
                sum_bottom = max(sum_bottom, by1)
            if "Work Experience" in txt:
                work_top = min(work_top, by0)
    assert sum_bottom > 0 and work_top < 999.0
    assert work_top >= sum_bottom - 1.0, f"Summary overlapped Work Experience: {sum_bottom} > {work_top}"
    # Vertical divider line MUST survive intact!
    assert any(
        abs(((float(dr["rect"].x0) + float(dr["rect"].x1)) / 2.0) - divider_x) < 2.0
        and (float(dr["rect"].y1) - float(dr["rect"].y0)) >= 200
        for dr in page.get_drawings()
        if dr.get("rect") is not None
    ), "Vertical divider line was erased or lost"
    doc.close()


def test_borderless_and_sidebar_two_column_pdf_summary_isolation():
    """Borderless 2-column (narrow gutter) and colored-sidebar 2-column resumes keep Contact intact."""
    from ats_core.export import _detect_column_divider_x, tailor_pdf

    # Case 1: Borderless two-column with a 28pt whitespace gutter (previously < 42pt merge threshold!).
    pdf1 = pymupdf.open()
    pg1 = pdf1.new_page(width=595, height=842)
    pg1.insert_text((36, 80), "Contact", fontsize=12, fontname="tibo")
    pg1.insert_text((36, 102), "555-123-4567", fontsize=9.5, fontname="tiro")
    pg1.insert_text((36, 120), "user@domain.com", fontsize=9.5, fontname="tiro")
    pg1.insert_text((36, 150), "Skills", fontsize=12, fontname="tibo")
    pg1.insert_text((36, 170), "Python, AWS, Docker", fontsize=9.5, fontname="tiro")
    # Narrow 28pt gutter after x1 ~= 165 -> right starts at 195
    pg1.insert_text((195, 80), "Summary", fontsize=12, fontname="tibo")
    pg1.insert_text((195, 102), "Engineer building cloud services and APIs.", fontsize=9.5, fontname="tiro")
    pg1.insert_text((195, 120), "Focused on automation and uptime.", fontsize=9.5, fontname="tiro")
    pg1.insert_text((195, 150), "Experience", fontsize=12, fontname="tibo")
    pg1.insert_text((195, 170), "- Automated CI/CD deploys with GitHub Actions", fontsize=9.5, fontname="tiro")
    b1 = pdf1.tobytes()
    pdf1.close()

    out1, _ = tailor_pdf(b1, [], summary_override="Cloud Engineer automating CI/CD, Docker, and AWS platforms.")
    d1 = pymupdf.open(stream=out1, filetype="pdf")
    t1 = d1[0].get_text("text")
    assert "555-123-4567" in t1
    assert "user@domain.com" in t1
    assert "Cloud Engineer automating CI/CD" in t1
    for b in d1[0].get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            txt = "".join(s["text"] for s in l.get("spans", [])).strip()
            if "Cloud Engineer" in txt:
                assert l["bbox"][0] >= 185, f"Borderless summary drifted left: {l['bbox']}"
    d1.close()

    # Case 2: Colored left sidebar (no vertical stroke line).
    pdf2 = pymupdf.open()
    pg2 = pdf2.new_page(width=595, height=842)
    pg2.draw_rect(pymupdf.Rect(0, 0, 195, 842), fill=(0.12, 0.20, 0.32), color=None)
    pg2.insert_text((24, 80), "Contact", fontsize=12, fontname="hebo", color=(1, 1, 1))
    pg2.insert_text((24, 102), "alex@mail.com", fontsize=9.5, fontname="helv", color=(1, 1, 1))
    pg2.insert_text((220, 80), "Summary", fontsize=12, fontname="hebo")
    pg2.insert_text((220, 102), "Original short summary line.", fontsize=9.5, fontname="helv")
    pg2.insert_text((220, 140), "Experience", fontsize=12, fontname="hebo")
    pg2.insert_text((220, 162), "- Shipped cloud services reliably", fontsize=9.5, fontname="helv")
    b2 = pdf2.tobytes()
    pdf2.close()

    chk2 = pymupdf.open(stream=b2, filetype="pdf")
    assert abs((_detect_column_divider_x(chk2[0]) or 0) - 195.0) < 2.0
    chk2.close()

    out2, _ = tailor_pdf(b2, [], summary_override="Senior Engineer specializing in distributed cloud systems and automation.")
    d2 = pymupdf.open(stream=out2, filetype="pdf")
    assert "alex@mail.com" in d2[0].get_text("text")
    assert "Senior Engineer specializing" in d2[0].get_text("text")
    assert "Original short summary line." not in d2[0].get_text("text")
    d2.close()


def test_two_column_pdf_skills_not_cut_off_by_opposite_column():
    """Left-column Skills section keeps reading even when Work Experience sits beside it."""
    from ats_core.export import parse_pdf_resume_structure

    pdf = pymupdf.open()
    pg = pdf.new_page(width=595, height=842)
    pg.draw_line((215, 60), (215, 760), color=(0.2, 0.2, 0.2), width=0.8)
    # Right column heading at SAME y as left column Technical Skills!
    pg.insert_text((36, 90), "Technical Skills", fontsize=12, fontname="tibo")
    pg.insert_text((36, 112), "Cloud: AWS, EC2, S3", fontsize=9.5, fontname="tiro")
    pg.insert_text((36, 130), "Containers: Docker, Kubernetes", fontsize=9.5, fontname="tiro")
    pg.insert_text((36, 148), "CI/CD: Jenkins, GitHub Actions", fontsize=9.5, fontname="tiro")
    pg.insert_text((36, 178), "Education", fontsize=12, fontname="tibo")
    pg.insert_text((36, 198), "B.Tech CS - 2024", fontsize=9.5, fontname="tiro")
    # Right column
    pg.insert_text((232, 90), "Work Experience", fontsize=12, fontname="tibo")
    pg.insert_text((232, 112), "- Deployed microservices on ECS", fontsize=9.5, fontname="tiro")
    pdf_bytes = pdf.tobytes()
    pdf.close()

    struct = parse_pdf_resume_structure(pdf_bytes)
    assert struct is not None
    labels = [g.get("label") for g in struct.get("skills_groups", [])]
    assert "Cloud" in labels
    assert "Containers" in labels
    assert "CI/CD" in labels
    assert not any("Deployed" in (g.get("full_text") or "") for g in struct.get("skills_groups", []))


def test_docx_two_column_table_summary_override_preserves_contact_and_style():
    """DOCX resumes built with a 2-column table keep Contact cell untouched and match body style."""
    from docx import Document
    from docx.shared import Pt, RGBColor
    from ats_core.export import add_skills_to_docx

    doc = Document()
    tbl = doc.add_table(rows=1, cols=2)
    left = tbl.cell(0, 0)
    lp = left.paragraphs[0]
    lp.add_run("Contact").bold = True
    left.add_paragraph("pooja@example.com")
    left.add_paragraph("+91 98765 43210")

    right = tbl.cell(0, 1)
    rp = right.paragraphs[0]
    rp.add_run("Summary").bold = True
    sb = right.add_paragraph()
    r = sb.add_run("Old summary text.")
    r.font.name = "Georgia"
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x22, 0x33, 0x44)
    r.bold = False

    buf = io.BytesIO()
    doc.save(buf)

    out_bytes = add_skills_to_docx(
        buf.getvalue(),
        [],
        summary_override="Updated DevOps summary tailored for cloud automation.",
    )
    out_doc = Document(io.BytesIO(out_bytes))
    assert "pooja@example.com" in out_doc.tables[0].cell(0, 0).text
    assert "+91 98765 43210" in out_doc.tables[0].cell(0, 0).text
    sum_para = out_doc.tables[0].cell(0, 1).paragraphs[1]
    assert sum_para.text == "Updated DevOps summary tailored for cloud automation."
    assert sum_para.runs[0].font.name == "Georgia"
    assert sum_para.runs[0].bold is False
    assert str(sum_para.runs[0].font.color.rgb) == "223344"


def test_pdf_bullet_preserves_glyph_hanging_indent_and_sequential_os_fonts():
    """Separate-span bullets keep the original marker untouched with exact hanging-indent alignment.

    Also verifies a second sequential rewrite triggering Case B (show_pdf_page) with the same
    system font does not emit (cid:0) garbage from PyMuPDF Form XObject fontname shadowing.
    """
    import pdfplumber
    from ats_core.export import _find_system_font, tailor_pdf

    reg_font = _find_system_font("TimesNewRoman", False, False, sample_text="\u2022Applied efficiency.")
    doc = pymupdf.open()
    page = doc.new_page(width=595.28, height=841.89)
    if reg_font:
        page.insert_font(fontname="tmr", fontfile=reg_font)
        body_fn = "tmr"
        bullet_ch = "\u2022"
    else:
        body_fn = "tiro"
        bullet_ch = "\u00b7"

    page.insert_text((31.0, 90), "WORK EXPERIENCE", fontsize=11, fontname="tibo")
    page.insert_text((31.0, 114), bullet_ch, fontsize=11, fontname=body_fn)
    page.insert_text((43.7, 114), "Developed AI-powered tools to automate repetitive research tasks and streamline workflows.", fontsize=9.5, fontname=body_fn)
    page.insert_text((31.0, 132), bullet_ch, fontsize=11, fontname=body_fn)
    page.insert_text((43.7, 132), "Used AI formulas for data preparation, URL analysis, and media outlet tagging to improve dataset", fontsize=9.5, fontname=body_fn)
    page.insert_text((43.7, 144), "consistency and reliability.", fontsize=9.5, fontname=body_fn)
    page.insert_text((31.0, 162), bullet_ch, fontsize=11, fontname=body_fn)
    page.insert_text((43.7, 162), "Improved reporting consistency and reduced manual effort through automation.", fontsize=9.5, fontname=body_fn)
    page.insert_text((31.0, 186), "TECHNICAL SKILLS", fontsize=11, fontname="tibo")
    page.insert_text((31.0, 206), "Tools: Python, SQL, Power BI, Excel.", fontsize=9.5, fontname=body_fn)
    src = doc.tobytes()
    doc.close()

    rewrites = [
        (
            "Used AI formulas for data preparation, URL analysis, and media outlet tagging to improve dataset consistency and reliability.",
            "Applied AI formulas to automate data preparation, URL analysis, and media outlet tagging, improving dataset consistency and efficiency.",
        ),
        (
            "Improved reporting consistency and reduced manual effort through automation.",
            "Improved reporting consistency across five client accounts and reduced manual effort by thirty percent through automated Python and Excel validation pipelines.",
        ),
    ]
    out, skipped = tailor_pdf(src, [], rewrites=rewrites)
    assert skipped == []

    odoc = pymupdf.open(stream=out, filetype="pdf")
    spans = [
        s
        for b in odoc[0].get_text("dict")["blocks"]
        for l in b.get("lines", [])
        for s in l.get("spans", [])
        if s.get("text", "").strip()
    ]
    odoc.close()

    bullet_spans = [s for s in spans if s["text"].strip() == bullet_ch]
    assert len(bullet_spans) == 3
    for bs in bullet_spans:
        assert abs(bs["bbox"][0] - 31.0) <= 0.5

    def _find_span(fragment: str) -> dict:
        norm = fragment.replace(" ", "")
        return next(
            s for s in spans
            if norm in s["text"].replace("\u00a0", " ").replace(" ", "")
        )

    applied_s = _find_span("Applied AI")
    efficiency_s = _find_span("efficiency.")
    improved_s = _find_span("Improved reporting")
    excel_s = _find_span("Excel validation")
    skills_s = _find_span("TECHNICAL SKILLS")

    assert abs(applied_s["bbox"][0] - 43.7) <= 0.5
    assert abs(efficiency_s["bbox"][0] - 43.7) <= 0.5
    assert abs(improved_s["bbox"][0] - 43.7) <= 0.5
    assert abs(excel_s["bbox"][0] - 43.7) <= 0.5
    assert skills_s["bbox"][1] > excel_s["bbox"][3] - 0.5

    with pdfplumber.open(io.BytesIO(out)) as pdfp:
        extracted = pdfp.pages[0].extract_text() or ""
    assert "(cid:" not in extracted
    assert "Applied AI formulas" in extracted
    assert "Improved reporting consistency" in extracted
    assert "Excel validation pipelines." in extracted
