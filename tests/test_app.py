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
