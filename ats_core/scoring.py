"""Offline, explainable ATS scoring: every point in the total is traceable to a visible check."""
import datetime
import re
from collections import Counter

# Built-in English stop words (avoids importing scikit-learn/numpy/scipy at startup; saves ~9s cold start).
ENGLISH_STOP_WORDS = frozenset({
    "a", "about", "above", "across", "after", "afterwards", "again", "against", "all",
    "almost", "alone", "along", "already", "also", "although", "always", "am", "among",
    "amongst", "amoungst", "amount", "an", "and", "another", "any", "anyhow", "anyone",
    "anything", "anyway", "anywhere", "are", "around", "as", "at", "back", "be", "became",
    "because", "become", "becomes", "becoming", "been", "before", "beforehand", "behind",
    "being", "below", "beside", "besides", "between", "beyond", "bill", "both", "bottom",
    "but", "by", "call", "can", "cannot", "cant", "co", "con", "could", "couldnt", "cry",
    "de", "describe", "detail", "do", "done", "down", "due", "during", "each", "eg",
    "eight", "either", "eleven", "else", "elsewhere", "empty", "enough", "etc", "even",
    "ever", "every", "everyone", "everything", "everywhere", "except", "few", "fifteen",
    "fifty", "fill", "find", "fire", "first", "five", "for", "former", "formerly", "forty",
    "found", "four", "from", "front", "full", "further", "get", "give", "go", "had", "has",
    "hasnt", "have", "he", "hence", "her", "here", "hereafter", "hereby", "herein",
    "hereupon", "hers", "herself", "him", "himself", "his", "how", "however", "hundred",
    "i", "ie", "if", "in", "inc", "indeed", "interest", "into", "is", "it", "its",
    "itself", "keep", "last", "latter", "latterly", "least", "less", "ltd", "made", "many",
    "may", "me", "meanwhile", "might", "mill", "mine", "more", "moreover", "most", "mostly",
    "move", "much", "must", "my", "myself", "name", "namely", "neither", "never",
    "nevertheless", "next", "nine", "no", "nobody", "none", "noone", "nor", "not",
    "nothing", "now", "nowhere", "of", "off", "often", "on", "once", "one", "only", "onto",
    "or", "other", "others", "otherwise", "our", "ours", "ourselves", "out", "over", "own",
    "part", "per", "perhaps", "please", "put", "rather", "re", "same", "see", "seem",
    "seemed", "seeming", "seems", "serious", "several", "she", "should", "show", "side",
    "since", "sincere", "six", "sixty", "so", "some", "somehow", "someone", "something",
    "sometime", "sometimes", "somewhere", "still", "such", "system", "take", "ten", "than",
    "that", "the", "their", "them", "themselves", "then", "thence", "there", "thereafter",
    "thereby", "therefore", "therein", "thereupon", "these", "they", "thick", "thin",
    "third", "this", "those", "though", "three", "through", "throughout", "thru", "thus",
    "to", "together", "too", "top", "toward", "towards", "twelve", "twenty", "two", "un",
    "under", "until", "up", "upon", "us", "very", "via", "was", "we", "well", "were",
    "what", "whatever", "when", "whence", "whenever", "where", "whereafter", "whereas",
    "whereby", "wherein", "whereupon", "wherever", "whether", "which", "while", "whither",
    "who", "whoever", "whole", "whom", "whose", "why", "will", "with", "within", "without",
    "would", "yet", "you", "your", "yours", "yourself", "yourselves",
})

from .skills import (
    find_skills,
    get_soft_skill_tips,
    parse_custom_skills,
    skill_patterns_for,
    skill_phrases,
    skill_words,
)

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
    # Extra JD boilerplate (hiring/benefits/filler adjectives & adverbs)
    "ideal", "bonus", "remote", "hybrid", "onsite", "full", "time", "part", "competitive",
    "culture", "inclusive", "diverse", "diversity", "equity", "dental", "vision", "medical",
    "health", "insurance", "vacation", "pto", "paid", "apply", "please", "day", "days",
    "week", "weeks", "month", "months", "level", "senior", "junior", "staff", "lead",
    "equivalent", "relevant", "demonstrated", "proven", "track", "record", "passionate",
    "exciting", "fast", "paced", "closely", "effectively", "independently", "successfully",
    "also", "may", "can", "per", "high", "low", "end", "best", "key", "core", "real", "world",
    "who", "what", "why", "our", "your", "their", "them", "you", "we", "us", "they", "this",
    "that", "with", "from", "into", "about", "more", "most", "both", "such", "other", "all",
    "any", "non", "minimum", "basic", "nice", "have", "bring", "offer", "values", "mission",
    "benefits", "perks", "compensation", "package", "stipend", "allowance", "flexible",
    "location", "locations", "status", "disability", "veteran", "religion", "gender", "race",
    "orientation", "protected", "affirmative", "action", "eeo", "applicant", "applicants",
}
_JD_IGNORE_HEADINGS = (
    "about us", "about the company", "benefits", "what we offer", "perks",
    "compensation", "equal opportunity", "eeo", "diversity", "inclusion",
    "how to apply", "why join", "our culture", "company overview", "disclaimer",
)
_JD_REQUIRED_HEADINGS = (
    "requirements", "qualifications", "must have", "must-have", "required",
    "what you'll bring", "what you bring", "minimum qualifications",
    "basic qualifications", "responsibilities", "what you'll do", "what you will do",
    "core responsibilities", "key responsibilities",
)
_JD_PREFERRED_HEADINGS = (
    "preferred", "nice to have", "nice-to-have", "bonus", "plus",
    "preferred qualifications", "additional qualifications", "good to have",
)
_SKILL_WORDS = skill_words()
_SKILL_PHRASES = skill_phrases()
_WORD_RE = re.compile(r"[A-Za-z][A-Za-z0-9+#.\-]*[A-Za-z0-9+#]|[A-Za-z]")
_CLAUSE_SPLIT_RE = re.compile(r"[\n\r.!?;:()\[\]{}•▪●◦|]+|,\s+")
SECTION_ALIASES = {
    "experience": [
        "experience", "work experience", "professional experience", "employment",
        "work history", "career history", "professional background", "internships",
    ],
    "education": [
        "education", "educational background", "academic background", "qualifications", "academics",
        "academic qualifications", "academic credentials", "education history",
        "education details", "education & certifications", "education and certifications",
        "education & training", "education and training", "higher education",
    ],
    "skills": [
        "skills", "technical skills", "technical skill", "core competencies", "technologies",
        "core skills", "tech stack", "technical competencies", "key skills",
        "relevant skills", "skills & tools", "skills and tools",
        "skills & technologies", "skills and technologies",
        "skills & expertise", "skills and expertise",
        "technical skills & tools", "technical skills and tools",
    ],
    "projects": [
        "projects", "personal projects", "academic projects", "key projects",
        "relevant projects", "technical projects", "selected projects",
    ],
    "summary": [
        "summary", "professional summary", "career summary", "profile",
        "professional profile", "objective", "career objective", "about me",
        "about", "executive summary", "overview", "summary of qualifications",
    ],
}
REQUIRED_SECTIONS = ["experience", "education", "skills"]

WEIGHTS = {  # sums to 100
    "Hard skills": 35, "Keyword coverage": 25, "Text similarity": 10,
    "Soft skills": 5, "Sections": 10, "Formatting & contact": 10, "Writing quality": 5,
}

_YEARS_RE = re.compile(r"\b(\d{1,2})\s*(?:\+|plus|\s*(?:-|to|–)\s*\d{1,2})?\s*years?\b", re.I)
_YEARS_RANGE_RE = re.compile(r"\b(\d{1,2})\s*(?:-|–|—|to)\s*\d{1,2}\s*\+?\s*years?\b", re.I)
_YEAR_RANGE_RE = re.compile(
    r"\b((?:19|20)\d{2})\s*(?:-|–|—|to)\s*((?:19|20)\d{2}|present|current|now)\b", re.I
)
_DEGREE_LEVELS = [
    (4, "PhD", re.compile(r"\b(?:ph\.?d\.?|doctorate|doctoral)\b", re.I)),
    (3, "Master's", re.compile(r"\b(?:master'?s?|m\.?s\.?c?\.?|m\.?tech|mba|m\.?eng\.?)\b", re.I)),
    (2, "Bachelor's", re.compile(r"\b(?:bachelor'?s?|b\.?s\.?c?\.?|b\.?tech|b\.?eng\.?|b\.?a\.?|undergraduate)\b", re.I)),
    (1, "Associate", re.compile(r"\b(?:associate'?s?|a\.?s\.?|a\.?a\.?|diploma)\b", re.I)),
]


_MORPH_SUFFIXES = (
    "izations", "isations", "ization", "isation", "ational", "ication",
    "fulness", "iveness", "ements", "ations", "itions", "utions",
    "ement", "ation", "ition", "ution", "izing", "ising", "izing",
    "ators", "ators", "ments", "ances", "ences", "ables", "ibles",
    "ities", "ized", "ised", "ment", "ness", "ance", "ence", "able", "ible",
    "ator", "tion", "sion", "ing", "ers", "ied", "ies", "ed", "es", "ly", "s",
)
_ROOT_ALIASES = {
    "analy": "analy", "analys": "analy", "analyz": "analy", "analyt": "analy", "analytic": "analy", "analytics": "analy",
    "visual": "visual", "visualiz": "visual", "visualis": "visual", "visuals": "visual",
    "automat": "automat", "autom": "automat", "automatic": "automat",
    "optimiz": "optim", "optimis": "optim", "optim": "optim", "optimal": "optim",
    "collaborat": "collabor", "collabor": "collabor",
    "quer": "query", "query": "query", "queri": "query",
    "govern": "govern", "governanc": "govern",
    "reliab": "reliab", "reliabil": "reliab",
    "standard": "standard", "standardiz": "standard", "standardis": "standard",
    "architect": "architect", "architectur": "architect", "architectural": "architect",
    "strat": "strateg", "strateg": "strateg", "strategic": "strateg", "strategy": "strateg",
}


def _stem(w: str) -> str:
    w = (w or "").lower().strip(".-")
    if len(w) <= 3:
        return w
    if w.endswith("ies") and len(w) >= 5:
        w = w[:-3] + "y"
    elif w.endswith("ied") and len(w) >= 5:
        w = w[:-3] + "y"
    else:
        for suf in _MORPH_SUFFIXES:
            if w.endswith(suf) and len(w) - len(suf) >= 4:
                w = w[: -len(suf)]
                break
    return _ROOT_ALIASES.get(w, w)


def _tokens(text: str):
    return [m.group(0).lower() for m in _WORD_RE.finditer(text or "")]


def _split_jd_sections(job_text: str) -> list[tuple[str, str]]:
    """Classify JD lines into ('required' | 'preferred' | 'general' | 'ignore', text)."""
    buckets: list[tuple[str, str]] = []
    current = "general"
    for line in (job_text or "").splitlines():
        s = line.strip()
        if not s:
            continue
        low = re.sub(r"[:\-\–\—•*]+$", "", s.lower()).strip()
        low = re.sub(r"^[•*\-\–\—\s]+", "", low)
        if len(low) <= 48 and len(low.split()) <= 6:
            if any(h in low for h in _JD_IGNORE_HEADINGS):
                current = "ignore"
                continue
            if any(h in low for h in _JD_REQUIRED_HEADINGS):
                current = "required"
                continue
            if any(h in low for h in _JD_PREFERRED_HEADINGS):
                current = "preferred"
                continue
        if current != "ignore":
            buckets.append((current, s))
    return buckets


def _is_valid_unigram(tok: str) -> bool:
    return (
        len(tok) > 2
        and tok not in ENGLISH_STOP_WORDS
        and tok not in BOILERPLATE
        and tok not in _SKILL_WORDS
        and not tok.isdigit()
    )


def _is_valid_bigram_part(tok: str) -> bool:
    return (
        len(tok) > 2
        and tok not in ENGLISH_STOP_WORDS
        and tok not in BOILERPLATE
        and not tok.isdigit()
    )


def jd_keyword_details(job_text: str, top_n: int = 25) -> list[dict]:
    """Extract ranked JD keywords (adjacent bigrams + unigrams) with frequency & section priority."""
    buckets = _split_jd_sections(job_text)
    if not buckets:
        buckets = [("general", job_text or "")]

    raw_counts: Counter = Counter()
    weighted_scores: dict[str, float] = {}
    priority_seen: dict[str, str] = {}
    canonical_display: dict[str, str] = {}

    def _record(term: str, weight: float, bucket: str, display: str | None = None):
        raw_counts[term] += 1
        weighted_scores[term] = weighted_scores.get(term, 0.0) + weight
        prev = priority_seen.get(term)
        if bucket == "required" or prev is None or (prev == "preferred" and bucket == "general"):
            priority_seen[term] = bucket
        canonical_display.setdefault(term, display or term)

    for bucket, line in buckets:
        weight = 1.6 if bucket == "required" else (0.9 if bucket == "preferred" else 1.0)
        for clause in _CLAUSE_SPLIT_RE.split(line):
            raw_toks = [t.strip(".-") for t in _tokens(clause)]
            raw_toks = [t for t in raw_toks if t]
            if not raw_toks:
                continue
            for t in raw_toks:
                if _is_valid_unigram(t):
                    _record(t, weight, bucket, t)
            # Build bigrams STRICTLY from adjacent original tokens inside the same clause.
            for a, b in zip(raw_toks, raw_toks[1:]):
                if not (_is_valid_bigram_part(a) and _is_valid_bigram_part(b)):
                    continue
                if a == b:
                    continue
                phrase = f"{a} {b}"
                if phrase in _SKILL_PHRASES:
                    continue
                # Skip bigrams made solely of single-word taxonomy skills (already scored as hard/soft skills).
                if a in _SKILL_WORDS and b in _SKILL_WORDS:
                    continue
                _record(phrase, weight * 1.15, bucket, phrase)

    # Deduplicate morphological variants (keep the most frequent surface form).
    stem_groups: dict[str, list[str]] = {}
    for term in raw_counts:
        if " " not in term:
            s_key = _stem(term)
        else:
            s_key = " ".join(_stem(p) for p in term.split())
        stem_groups.setdefault(s_key, []).append(term)

    aggregated = []
    for s_key, forms in stem_groups.items():
        total_raw = sum(raw_counts[f] for f in forms)
        is_bigram = " " in s_key
        if is_bigram and total_raw < 2:
            continue
        best_form = max(forms, key=lambda f: (raw_counts[f], len(f)))
        total_weight = sum(weighted_scores[f] for f in forms)
        prio = "required" if any(priority_seen[f] == "required" for f in forms) else (
            "general" if any(priority_seen[f] == "general" for f in forms) else "preferred"
        )
        aggregated.append((best_form, total_raw, total_weight, prio, is_bigram))

    aggregated.sort(key=lambda item: (-item[2], -item[1], -int(item[4]), -len(item[0])))

    out, seen_stems = [], set()
    for term, count, _, prio, is_bigram in aggregated:
        parts = [_stem(w) for w in term.split()]
        if not is_bigram and parts[0] in seen_stems:
            continue
        out.append({"term": term, "count": count, "priority": prio, "stem": " ".join(parts)})
        seen_stems.update(parts)
        if len(out) >= top_n:
            break
    return out


def jd_keywords(job_text: str, top_n: int = 25):
    """Most important non-generic JD terms (adjacent bigrams + unigrams) ranked by priority & frequency."""
    return [item["term"] for item in jd_keyword_details(job_text, top_n=top_n)]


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
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.metrics.pairwise import cosine_similarity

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


_EXTRA_BOUNDARY_HEADINGS = {
    "certifications", "certification", "certificates", "certifications & courses",
    "certifications and courses", "licenses & certifications", "achievements",
    "awards", "awards & honors", "honors & awards", "languages", "interests",
    "hobbies", "publications", "volunteer", "volunteering", "references",
    "extracurricular", "extracurricular activities", "courses", "coursework",
    "relevant coursework", "positions of responsibility", "leadership",
    "declaration", "additional information",
}


def extract_sections(text: str) -> dict[str, str]:
    """Split resume text into recognized sections keyed by canonical section name."""
    sections: dict[str, list[str]] = {"header": []}
    current = "header"
    for line in text.splitlines():
        norm = re.sub(r"[\ue000-\uf8ff]+", " ", line).strip().lower().rstrip(":")
        norm = re.sub(r"\s+", " ", norm)
        matched = None
        if norm and len(norm) < 48 and "," not in norm:
            for key, aliases in SECTION_ALIASES.items():
                if norm in aliases or any(norm == a or norm.startswith(a + ":") for a in aliases):
                    matched = key
                    break
            if matched is None and (
                norm in _EXTRA_BOUNDARY_HEADINGS
                or any(norm.startswith(p) for p in ("education ", "education&", "educational ", "certifications ", "certifications&"))
            ):
                matched = "other"
        if matched is not None:
            current = matched
            sections.setdefault(current, [])
            continue
        sections.setdefault(current, []).append(line)
    return {k: "\n".join(v).strip() for k, v in sections.items()}


def _find_keyword_spans(job_text: str, terms, status: str, kw_meta: dict | None = None) -> list[tuple]:
    """Match keyword phrases in job_text using the exact same tokenizer & stemmer as keyword_coverage()."""
    if not terms or not job_text:
        return []
    matches = list(_WORD_RE.finditer(job_text))
    toks = [m.group(0) for m in matches]
    stems = [_stem(t) for t in toks]
    out = []
    meta_map = kw_meta or {}

    for term in terms:
        parts = [_stem(w) for w in term.split()]
        n = len(parts)
        if not n or n > len(stems):
            continue
        info = meta_map.get(term) or {}
        prio = info.get("priority", "general")
        cnt = info.get("count")
        detail = f"Keyword · {'Matched' if status == 'ok' else 'Missing'}"
        if prio == "required":
            detail += " · Required"
        elif prio == "preferred":
            detail += " · Preferred"
        if cnt and cnt > 1:
            detail += f" ×{cnt}"

        for i in range(len(stems) - n + 1):
            if stems[i:i + n] == parts:
                start = matches[i].start()
                end = matches[i + n - 1].end()
                # For multi-word keywords, ensure no sentence punctuation splits them.
                if n > 1 and re.search(r"[\n\r.!?;:]", job_text[start:end]):
                    continue
                out.append((start, end, status, "keyword", term, detail))
    return out


def highlight_jd(
    job_text: str,
    found_skills,
    missing_skills,
    found_kw,
    missing_kw,
    *,
    found_soft=None,
    missing_soft=None,
    skills_only=None,
    kw_meta=None,
) -> list[dict]:
    """Build XSS-safe, typed highlighted segments for the job description text.

    Each segment includes text, status ('ok' | 'warn' | 'bad' | None),
    kind ('hard' | 'soft' | 'keyword' | None), canonical term, and tooltip.
    """
    if not job_text:
        return []
    spans: list[tuple[int, int, str, str, str, str]] = []
    soft_found_set = set(found_soft or ())
    soft_missing_set = set(missing_soft or ())
    skills_only_set = set(skills_only or ())

    def _add_skill_matches(names, status: str, default_kind: str):
        pats_by_name = skill_patterns_for(names)
        for name, pats in pats_by_name.items():
            kind = "soft" if (name in soft_found_set or name in soft_missing_set) else default_kind
            eff_status = status
            if kind == "hard" and status == "ok" and name in skills_only_set:
                eff_status = "warn"
                tip = f"Hard skill ({name}) · Listed in Skills only — consider proving in a bullet"
            elif kind == "hard":
                tip = f"Hard skill ({name}) · {'Matched' if eff_status == 'ok' else 'Missing — add to Skills if you have it'}"
            else:
                tip = f"Soft skill ({name}) · {'Matched' if eff_status == 'ok' else 'Missing — weave into an Experience bullet'}"
            for pat in pats:
                for m in pat.finditer(job_text):
                    if m.start() < m.end():
                        spans.append((m.start(), m.end(), eff_status, kind, name, tip))

    # Separate hard vs soft if caller passed them combined in found_skills/missing_skills.
    hard_found_names = [s for s in (found_skills or ()) if s not in soft_found_set]
    hard_missing_names = [s for s in (missing_skills or ()) if s not in soft_missing_set]
    all_soft_found = list(dict.fromkeys(list(found_soft or ()) + [s for s in (found_skills or ()) if s in soft_found_set]))
    all_soft_missing = list(dict.fromkeys(list(missing_soft or ()) + [s for s in (missing_skills or ()) if s in soft_missing_set]))

    _add_skill_matches(hard_missing_names, "bad", "hard")
    _add_skill_matches(hard_found_names, "ok", "hard")
    _add_skill_matches(all_soft_missing, "bad", "soft")
    _add_skill_matches(all_soft_found, "ok", "soft")

    spans.extend(_find_keyword_spans(job_text, missing_kw, "bad", kw_meta=kw_meta))
    spans.extend(_find_keyword_spans(job_text, found_kw, "ok", kw_meta=kw_meta))

    # Prefer longer spans, then hard > soft > keyword, then ok/warn over bad.
    kind_rank = {"hard": 0, "soft": 1, "keyword": 2}
    status_rank = {"ok": 0, "warn": 1, "bad": 2}
    spans.sort(key=lambda item: (item[0], -(item[1] - item[0]), kind_rank.get(item[3], 3), status_rank.get(item[2], 3)))
    merged = []
    cursor = 0
    for start, end, status, kind, term, tip in spans:
        if start < cursor:
            continue
        merged.append((start, end, status, kind, term, tip))
        cursor = end

    segments = []
    pos = 0
    for start, end, status, kind, term, tip in merged:
        if start > pos:
            segments.append({"text": job_text[pos:start], "status": None, "kind": None, "term": None, "tooltip": None})
        segments.append({"text": job_text[start:end], "status": status, "kind": kind, "term": term, "tooltip": tip})
        pos = end
    if pos < len(job_text):
        segments.append({"text": job_text[pos:], "status": None, "kind": None, "term": None, "tooltip": None})
    return segments


def _extract_degree(text: str):
    for rank, label, rx in _DEGREE_LEVELS:
        if rx.search(text):
            return rank, label
    return 0, None


def _experience_check(resume_text: str, job_text: str) -> dict:
    range_matches = list(_YEARS_RANGE_RE.finditer(job_text))
    jd_text_without_ranges = _YEARS_RANGE_RE.sub(" ", job_text)
    jd_matches = [
        int(m.group(1)) for m in range_matches
        if 0 < int(m.group(1)) <= 20
    ]
    jd_matches.extend(
        int(m.group(1)) for m in _YEARS_RE.finditer(jd_text_without_ranges)
        if 0 < int(m.group(1)) <= 20
    )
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


def score(
    resume_text: str,
    job_text: str,
    contact: dict,
    writing: dict,
    layout: dict | None = None,
    skill_pack: str = "all",
    custom_skills=None,
) -> dict:
    custom_list = (
        parse_custom_skills(custom_skills)
        if isinstance(custom_skills, str)
        else parse_custom_skills(",".join(custom_skills or ()))
    )
    jd_hard = find_skills(job_text, "hard", pack=skill_pack, custom_skills=custom_list)
    rs_hard = find_skills(resume_text, "hard", pack=skill_pack, custom_skills=custom_list)
    jd_soft, rs_soft = find_skills(job_text, "soft"), find_skills(resume_text, "soft")
    found_kw, missing_kw = keyword_coverage(resume_text, job_text)
    kw_details = jd_keyword_details(job_text)
    kw_meta = {
        item["term"]: {"count": item["count"], "priority": item["priority"]}
        for item in kw_details
    }
    sim = similarity(resume_text, job_text)
    sections = detect_sections(resume_text)
    section_bodies = extract_sections(resume_text)
    words = len(resume_text.split())
    exp_check = _experience_check(resume_text, job_text)
    edu_check = _education_check(resume_text, job_text)
    layout_warnings = list((layout or {}).get("warnings", []))

    hard_found = sorted(jd_hard & rs_hard)
    hard_missing = sorted(jd_hard - rs_hard)

    # Context-weighted evidence: distinguish skills proven in Experience/Projects vs Skills-only.
    evidence_text = "\n".join(
        section_bodies.get(name, "") for name in ("experience", "projects")
    ).strip()
    if not evidence_text:
        evidence_text = section_bodies.get("summary", "")
    skills_text = section_bodies.get("skills", "")
    evidence_pats = skill_patterns_for(hard_found)
    hard_demonstrated = []
    hard_skills_only = []
    if evidence_text or skills_text:
        for name in hard_found:
            pats = evidence_pats[name]
            in_evidence = any(p.search(evidence_text) for p in pats) if evidence_text else False
            in_skills = any(p.search(skills_text) for p in pats) if skills_text else False
            if in_evidence:
                hard_demonstrated.append(name)
            elif in_skills:
                hard_skills_only.append(name)
            else:
                hard_demonstrated.append(name)
    else:
        hard_demonstrated = list(hard_found)

    soft_found = sorted(jd_soft & rs_soft)
    soft_missing = sorted(jd_soft - rs_soft)
    soft_pats = skill_patterns_for(soft_found)
    soft_demonstrated, soft_skills_only = [], []
    soft_evidence: dict[str, str] = {}
    resume_lines_clean = [l.strip() for l in resume_text.splitlines() if l.strip()]
    for name in soft_found:
        pats = soft_pats[name]
        in_ev = any(p.search(evidence_text) for p in pats) if evidence_text else False
        in_sk = any(p.search(skills_text) for p in pats) if skills_text else False
        if in_ev or not in_sk:
            soft_demonstrated.append(name)
        else:
            soft_skills_only.append(name)
        snippet = next((l for l in resume_lines_clean if any(p.search(l) for p in pats)), None)
        if snippet:
            soft_evidence[name] = (snippet[:110] + "…") if len(snippet) > 110 else snippet
    all_soft_tips = get_soft_skill_tips()
    soft_tips = {name: all_soft_tips[name] for name in soft_missing if name in all_soft_tips}

    custom_found = sorted(s for s in custom_list if s in rs_hard)
    custom_missing = sorted(s for s in custom_list if s not in rs_hard)

    parts = {}  # name -> (fraction 0..1 or None if not applicable, detail)
    parts["Hard skills"] = (len(hard_found) / len(jd_hard) if jd_hard else None,
                            f"{len(hard_found)} of {len(jd_hard)} required tech skills found")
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
        "hard_found": hard_found, "hard_missing": hard_missing,
        "hard_demonstrated": hard_demonstrated, "hard_skills_only": hard_skills_only,
        "soft_found": soft_found, "soft_missing": soft_missing,
        "soft_demonstrated": soft_demonstrated, "soft_skills_only": soft_skills_only,
        "soft_evidence": soft_evidence, "soft_tips": soft_tips,
        "custom_found": custom_found, "custom_missing": custom_missing,
        "skill_pack": skill_pack or "all",
        "kw_found": found_kw, "kw_missing": missing_kw,
        "kw_meta": kw_meta,
        "sections": sections, "words": words,
        "experience_check": exp_check,
        "education_check": edu_check,
        "layout_warnings": layout_warnings,
    }
