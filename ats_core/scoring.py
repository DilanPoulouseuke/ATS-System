"""Offline, explainable ATS scoring: every point in the total is traceable to a visible check."""
import datetime
import re
from collections import Counter
from sklearn.feature_extraction.text import ENGLISH_STOP_WORDS, TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

from .skills import find_skills, skill_phrases, skill_words

# JD filler that survives stop-word removal but says nothing about fit.
BOILERPLATE = {
    "experience", "work", "working", "team", "teams", "ability", "strong", "years", "year", "role",
    "job", "company", "candidate", "responsibilities", "requirements", "required", "preferred",
    "skills", "knowledge", "including", "etc", "plus", "use", "using", "will", "must", "able",
    "looking", "join", "opportunity", "position", "qualifications", "excellent", "good", "great",
    "related", "within", "across", "new", "help", "make", "need", "based", "like", "well", "ensure",
    "provide", "support", "business", "environment", "equal", "employer", "benefits", "salary",
    "degree", "bachelor", "master", "understanding", "familiarity", "proficiency", "hands",
    "hiring", "build", "write", "deploy", "deploying", "building", "writing", "seeking", "responsible",
    "collaborate", "product", "engineer", "developer", "pipelines", "apis", "tests",
}
_SKILL_WORDS = skill_words()
_SKILL_PHRASES = skill_phrases()
SECTION_ALIASES = {
    "experience": [
        "experience", "work experience", "professional experience", "employment",
        "work history", "career history", "professional background",
    ],
    "education": ["education", "academic background", "qualifications"],
    "skills": [
        "skills", "technical skills", "core competencies", "technologies",
        "core skills", "tech stack", "technical competencies",
    ],
    "projects": ["projects", "personal projects", "academic projects", "key projects", "relevant projects"],
    "summary": [
        "summary", "professional summary", "profile", "objective",
        "about me", "executive summary",
    ],
}
REQUIRED_SECTIONS = ["experience", "education", "skills"]

WEIGHTS = {  # sums to 100
    "Hard skills": 35, "Keyword coverage": 25, "Text similarity": 10,
    "Soft skills": 5, "Sections": 10, "Formatting & contact": 10, "Writing quality": 5,
}

_YEARS_RE = re.compile(r"\b(\d{1,2})\s*(?:\+|plus|\s*(?:-|to|–)\s*\d{1,2})?\s*years?\b", re.I)
_YEAR_RANGE_RE = re.compile(
    r"\b((?:19|20)\d{2})\s*(?:-|–|—|to)\s*((?:19|20)\d{2}|present|current|now)\b", re.I
)
_DEGREE_LEVELS = [
    (4, "PhD", re.compile(r"\b(?:ph\.?d\.?|doctorate|doctoral)\b", re.I)),
    (3, "Master's", re.compile(r"\b(?:master'?s?|m\.?s\.?c?\.?|m\.?tech|mba|m\.?eng\.?)\b", re.I)),
    (2, "Bachelor's", re.compile(r"\b(?:bachelor'?s?|b\.?s\.?c?\.?|b\.?tech|b\.?eng\.?|b\.?a\.?|undergraduate)\b", re.I)),
    (1, "Associate", re.compile(r"\b(?:associate'?s?|a\.?s\.?|a\.?a\.?|diploma)\b", re.I)),
]


def _stem(w: str) -> str:
    for suf in ("ing", "ed", "es", "s"):
        if w.endswith(suf) and len(w) - len(suf) >= 4:
            return w[: -len(suf)]
    return w


def _tokens(text: str):
    return re.findall(r"[a-z][a-z0-9+#.\-]*[a-z0-9+#]|[a-z]", text.lower())


def jd_keywords(job_text: str, top_n: int = 25):
    """Most important non-generic JD terms (uni + bigrams) ranked by frequency."""
    toks = [t.strip(".-") for t in _tokens(job_text)]
    toks = [t for t in toks if t and t not in ENGLISH_STOP_WORDS and t not in BOILERPLATE and t not in _SKILL_WORDS and len(t) > 2]
    counts = Counter(toks)
    for a, b in zip(toks, toks[1:]):
        phrase = f"{a} {b}"
        if phrase not in _SKILL_PHRASES:
            counts[phrase] += 1
    # bigrams only count if they repeat, otherwise they just duplicate their unigrams
    ranked = [(k, v) for k, v in counts.items() if " " not in k or v >= 2]
    ranked.sort(key=lambda kv: (-kv[1], -len(kv[0])))
    out, seen = [], set()
    for term, _ in ranked:
        if any(w in seen for w in term.split()) and " " not in term:
            continue  # unigram already covered by a chosen bigram
        out.append(term)
        seen.update(term.split())
        if len(out) >= top_n:
            break
    return out


def keyword_coverage(resume_text: str, job_text: str):
    kws = jd_keywords(job_text)
    resume_stems = [_stem(t) for t in _tokens(resume_text)]
    stem_set = set(resume_stems)
    bigrams = set(zip(resume_stems, resume_stems[1:]))
    found, missing = [], []
    for k in kws:
        parts = [_stem(w) for w in k.split()]
        if len(parts) == 1:
            ok = parts[0] in stem_set
        elif len(parts) == 2:
            ok = (parts[0], parts[1]) in bigrams
        else:
            n = len(parts)
            ok = any(resume_stems[i:i + n] == parts for i in range(len(resume_stems) - n + 1))
        (found if ok else missing).append(k)
    return found, missing


def similarity(resume_text: str, job_text: str) -> float:
    try:
        vec = TfidfVectorizer(stop_words="english", ngram_range=(1, 2), sublinear_tf=True)
        m = vec.fit_transform([resume_text, job_text])
        return float(cosine_similarity(m[0], m[1])[0][0])
    except ValueError:
        return 0.0


def detect_sections(text: str) -> dict:
    heads = {}
    lines = [l.strip().lower().rstrip(":") for l in text.splitlines() if l.strip()]
    for key, aliases in SECTION_ALIASES.items():
        heads[key] = any(l in aliases or (len(l) < 40 and any(l.startswith(a) for a in aliases)) for l in lines)
    return heads


def _extract_degree(text: str):
    for rank, label, rx in _DEGREE_LEVELS:
        if rx.search(text):
            return rank, label
    return 0, None


def _experience_check(resume_text: str, job_text: str) -> dict:
    jd_matches = [int(m.group(1)) for m in _YEARS_RE.finditer(job_text) if 0 < int(m.group(1)) <= 20]
    required = max(jd_matches) if jd_matches else None

    explicit = [int(m.group(1)) for m in _YEARS_RE.finditer(resume_text) if 0 < int(m.group(1)) <= 35]
    current_year = datetime.date.today().year
    intervals = []
    for m in _YEAR_RANGE_RE.finditer(resume_text):
        start = int(m.group(1))
        end_raw = m.group(2).lower()
        end = current_year if not end_raw.isdigit() else int(end_raw)
        if 1970 <= start <= end <= current_year + 1:
            intervals.append((start, min(end, current_year)))
    # Merge overlapping date intervals so concurrent roles aren't double-counted.
    intervals.sort()
    merged = []
    for s, e in intervals:
        if merged and s <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], e))
        else:
            merged.append((s, e))
    span_years = sum(e - s for s, e in merged)
    estimated = max([span_years, *explicit]) if (span_years or explicit) else None

    met = None
    if required is not None and estimated is not None:
        met = estimated >= required
    return {"required": required, "estimated": estimated, "met": met}


def _education_check(resume_text: str, job_text: str) -> dict:
    jd_rank, jd_label = _extract_degree(job_text)
    rs_rank, rs_label = _extract_degree(resume_text)
    met = None
    if jd_rank and rs_rank:
        met = rs_rank >= jd_rank
    elif jd_rank and not rs_rank:
        met = False
    return {"required": jd_label, "found": rs_label, "met": met}


def score(resume_text: str, job_text: str, contact: dict, writing: dict, layout: dict | None = None) -> dict:
    jd_hard, rs_hard = find_skills(job_text, "hard"), find_skills(resume_text, "hard")
    jd_soft, rs_soft = find_skills(job_text, "soft"), find_skills(resume_text, "soft")
    found_kw, missing_kw = keyword_coverage(resume_text, job_text)
    sim = similarity(resume_text, job_text)
    sections = detect_sections(resume_text)
    words = len(resume_text.split())
    exp_check = _experience_check(resume_text, job_text)
    edu_check = _education_check(resume_text, job_text)
    layout_warnings = list((layout or {}).get("warnings", []))

    parts = {}  # name -> (fraction 0..1 or None if not applicable, detail)
    parts["Hard skills"] = (len(jd_hard & rs_hard) / len(jd_hard) if jd_hard else None,
                            f"{len(jd_hard & rs_hard)} of {len(jd_hard)} required tech skills found")
    total_kw = len(found_kw) + len(missing_kw)
    parts["Keyword coverage"] = (len(found_kw) / total_kw if total_kw >= 5 else None,
                                 f"{len(found_kw)} of {total_kw} top job-description terms found")
    parts["Text similarity"] = (min(sim / 0.35, 1.0), f"TF-IDF similarity {sim:.2f} (0.35+ is a strong overlap)")
    parts["Soft skills"] = (len(jd_soft & rs_soft) / len(jd_soft) if jd_soft else None,
                            f"{len(jd_soft & rs_soft)} of {len(jd_soft)} soft skills found")
    have_req = sum(sections[s] for s in REQUIRED_SECTIONS)
    parts["Sections"] = (have_req / len(REQUIRED_SECTIONS), f"{have_req} of {len(REQUIRED_SECTIONS)} core sections detected")

    fmt = 0.0
    fmt += 0.25 if contact.get("email") else 0
    fmt += 0.2 if contact.get("phone") else 0
    fmt += 0.15 if contact.get("name") else 0
    fmt += 0.1 if contact.get("links") else 0
    fmt += 0.3 if 300 <= words <= 900 else (0.15 if 200 <= words <= 1200 else 0)
    parts["Formatting & contact"] = (fmt, f"{words} words; contact details and length checked")
    parts["Writing quality"] = (writing["quality_fraction"], writing["quality_detail"])

    # Redistribute the weight of checks that don't apply (e.g. JD names no soft skills).
    active = {k: v for k, v in parts.items() if v[0] is not None}
    wsum = sum(WEIGHTS[k] for k in active)
    breakdown = []
    for k, (frac, detail) in parts.items():
        if frac is None:
            breakdown.append({"name": k, "weight": 0, "points": 0, "pct": None, "detail": "Not applicable to this job description"})
            continue
        w = WEIGHTS[k] * 100 / wsum
        breakdown.append({"name": k, "weight": round(w, 1), "points": round(w * frac, 1), "pct": round(frac * 100), "detail": detail})
    total = round(sum(b["points"] for b in breakdown))

    return {
        "total": total,
        "band": ("Strong match" if total >= 75 else "Decent match - tailor it" if total >= 55 else "Weak match - needs work"),
        "breakdown": breakdown,
        "hard_found": sorted(jd_hard & rs_hard), "hard_missing": sorted(jd_hard - rs_hard),
        "soft_found": sorted(jd_soft & rs_soft), "soft_missing": sorted(jd_soft - rs_soft),
        "kw_found": found_kw, "kw_missing": missing_kw,
        "sections": sections, "words": words,
        "experience_check": exp_check,
        "education_check": edu_check,
        "layout_warnings": layout_warnings,
    }
