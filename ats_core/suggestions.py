"""Rule-based resume feedback and bullet rewrites (no external services)."""
import re

BULLET_RE = re.compile(r"^\s*(?:[-•*▪●◦–]|\d+[.)])\s+(.*\S)\s*$")
STRONG_VERBS = {
    "led", "built", "designed", "developed", "implemented", "created", "launched", "improved", "reduced",
    "increased", "automated", "delivered", "managed", "optimized", "architected", "engineered", "analyzed",
    "deployed", "migrated", "streamlined", "coordinated", "established", "drove", "owned", "mentored",
    "integrated", "refactored", "scaled", "trained", "negotiated", "resolved", "secured", "tested",
    "achieved", "accelerated", "authored", "consolidated", "debugged", "eliminated", "evaluated",
    "facilitated", "generated", "modernized", "orchestrated", "pioneered", "published", "revamped",
    "shipped", "simplified", "spearheaded", "standardized", "transformed", "validated",
}
GERUND_TO_PAST = {
    "developing": "Developed", "managing": "Managed", "building": "Built", "leading": "Led",
    "creating": "Created", "designing": "Designed", "maintaining": "Maintained", "testing": "Tested",
    "implementing": "Implemented", "analyzing": "Analyzed", "analysing": "Analysed", "writing": "Wrote",
    "coordinating": "Coordinated", "handling": "Handled", "delivering": "Delivered", "improving": "Improved",
    "monitoring": "Monitored", "deploying": "Deployed", "supporting": "Supported", "training": "Trained",
    "automating": "Automated", "configuring": "Configured", "debugging": "Debugged", "migrating": "Migrated",
    "optimizing": "Optimized", "refactoring": "Refactored", "resolving": "Resolved", "scaling": "Scaled",
    "securing": "Secured", "streamlining": "Streamlined", "troubleshooting": "Troubleshot",
    "validating": "Validated",
}
WEAK_STARTS = [  # (regex, fallback replacement)
    (re.compile(r"^(?:was\s+)?responsible\s+for\s+(\w+)\s+", re.I), None),
    (re.compile(r"^(?:was\s+)?in\s+charge\s+of\s+(\w+)\s+", re.I), None),
    (re.compile(r"^duties\s+(?:included|include)\s+(\w+)\s+", re.I), None),
    (re.compile(r"^tasked\s+with\s+(\w+)\s+", re.I), None),
    (re.compile(r"^(?:was\s+)?(?:responsible\s+for|in\s+charge\s+of)\s+", re.I), "Owned "),
    (re.compile(r"^worked\s+on\s+", re.I), "Built "),
    (re.compile(r"^helped\s+(?:to\s+)?", re.I), "Supported "),
    (re.compile(r"^assisted\s+(?:with|in)\s+", re.I), "Supported "),
    (re.compile(r"^(?:participated|involved)\s+in\s+", re.I), "Contributed to "),
]


def rewrite_bullet(text: str):
    """Return improved bullet text, or None if there's nothing safe to change."""
    for rx, fallback in WEAK_STARTS:
        m = rx.match(text)
        if not m:
            continue
        if fallback is None:  # gerund form: "responsible for developing X" -> "Developed X"
            past = GERUND_TO_PAST.get(m.group(1).lower())
            if past:
                return past + " " + text[m.end():]
            continue
        return fallback + text[m.end():]
    return None


def analyze_writing(resume_text: str) -> dict:
    lines = [l for l in resume_text.splitlines() if l.strip()]
    bullets = [m.group(1) for l in lines if (m := BULLET_RE.match(l))]
    # PDFs often lose bullet glyphs; fall back to long-ish lines that look like accomplishments.
    candidates = bullets or [l.strip() for l in lines if 6 <= len(l.split()) <= 40]
    first = lambda b: re.sub(r"[^a-z]", "", b.split()[0].lower()) if b.split() else ""
    strong = [b for b in candidates if first(b) in STRONG_VERBS]
    metrics = [b for b in candidates if re.search(r"\d|%|\$", b)]
    weak = [(b, rewrite_bullet(b)) for b in candidates if rewrite_bullet(b)]
    n = max(len(candidates), 1)
    quality = 0.5 * (len(strong) / n) + 0.5 * min(len(metrics) / n / 0.4, 1.0)  # 40% quantified is plenty
    no_metric = [b for b in candidates if b not in metrics][:5]
    pronouns = len(re.findall(r"\b(?:I|my|me)\b", resume_text))
    return {
        "bullet_count": len(candidates), "strong_pct": round(100 * len(strong) / n),
        "metric_pct": round(100 * len(metrics) / n), "rewrites": weak[:15], "no_metric_examples": no_metric,
        "pronouns": pronouns, "quality_fraction": min(quality, 1.0),
        "quality_detail": f"{round(100*len(strong)/n)}% bullets start with a strong verb, {round(100*len(metrics)/n)}% quantified",
    }


def build_tips(result: dict, contact: dict, writing: dict) -> list:
    tips = []  # (priority, text); lower = more urgent
    if result["hard_missing"]:
        tips.append((1, "Add these tech skills if you genuinely have them (skills section AND in a bullet showing use): "
                        + ", ".join(result["hard_missing"][:10]) + "."))
    if result["kw_missing"]:
        tips.append((2, "Mirror the job description's wording where it is truthful. Missing terms: "
                        + ", ".join(result["kw_missing"][:10]) + "."))
    for s in ("experience", "education", "skills"):
        if not result["sections"][s]:
            tips.append((1, f"No clear '{s.capitalize()}' heading detected. ATS parsers look for standard headings."))
    if not result["sections"]["summary"]:
        tips.append((3, "Add a 2-3 line summary at the top that names the target role and your strongest matching skills."))
    if not contact.get("email"): tips.append((1, "No email address detected near the top of the resume."))
    if not contact.get("phone"): tips.append((2, "No phone number detected near the top of the resume."))
    if not contact.get("links"): tips.append((3, "Add a LinkedIn or GitHub link."))
    w = result["words"]
    if w < 250: tips.append((2, f"Resume is very short ({w} words). Expand achievements with context and results."))
    elif w > 1000: tips.append((2, f"Resume is long ({w} words). Aim for one to two pages and cut older or irrelevant detail."))
    if writing["metric_pct"] < 30:
        tips.append((2, f"Only {writing['metric_pct']}% of bullets contain numbers. Quantify impact (%, $, time saved, users, volume)."))
    if writing["strong_pct"] < 50:
        tips.append((2, f"Only {writing['strong_pct']}% of bullets start with a strong action verb (Built, Led, Reduced...)."))
    if writing["pronouns"] > 2:
        tips.append((3, "Remove first-person pronouns (I, my). Resume bullets are written as implied first person."))
    if writing["rewrites"]:
        tips.append((2, f"{len(writing['rewrites'])} bullet(s) start with weak phrasing. Suggested rewrites are below."))
    for warning in result.get("layout_warnings", []):
        tips.append((2, warning))
    exp = result.get("experience_check") or {}
    if exp.get("required") and exp.get("estimated") is not None and exp.get("met") is False:
        tips.append((2, f"The job asks for {exp['required']}+ years of experience; your resume reflects roughly {exp['estimated']} year(s). Highlight relevant projects or earlier roles if applicable."))
    edu = result.get("education_check") or {}
    if edu.get("required") and edu.get("met") is False:
        if edu.get("found"):
            tips.append((3, f"The job mentions a {edu['required']} degree; your resume shows {edu['found']}. Emphasize equivalent experience if you have it."))
        else:
            tips.append((3, f"The job mentions a {edu['required']} degree, and no matching degree was detected in your resume."))
    if result.get("hard_skills_only"):
        tips.append((3, "Listed in Skills only — consider demonstrating in Experience/Projects: "
                        + ", ".join(result["hard_skills_only"][:8]) + "."))
    if result["soft_missing"]:
        tips.append((4, "The job also stresses: " + ", ".join(result["soft_missing"]) + ". Show these through examples, not adjectives."))
    return [t for _, t in sorted(tips, key=lambda x: x[0])]
