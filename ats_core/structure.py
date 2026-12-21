"""Resume layout & Skills-section structure analyzer (100% offline, deterministic)."""
import re

from .scoring import SECTION_ALIASES
from .skills import find_skills, get_skill_categories

# Headings that must NEVER receive technical skills (standalone or inline "Label: ...").
NON_SKILL_HEADINGS = {
    "certifications", "certification", "certificates", "licenses", "license",
    "licenses & certifications", "certifications & licenses", "certifications and licenses",
    "certifications & courses", "certifications and courses", "certifications & achievements",
    "credentials", "awards", "honors", "honours", "awards & honors", "honors & awards",
    "achievements", "accomplishments", "academic achievements", "key achievements",
    "interests", "hobbies", "hobbies & interests", "publications", "patents", "research",
    "volunteer", "volunteering", "volunteer experience", "community", "references",
    "activities", "extracurricular", "extracurriculars", "extracurricular activities",
    "positions of responsibility", "leadership", "leadership & activities",
    "internships", "internship", "training", "workshops", "hackathons", "competitions",
    "conferences", "declaration", "personal details", "personal information",
    "links", "social links", "profiles", "portfolio", "additional information", "other",
    "soft skills", "interpersonal skills", "personal skills", "spoken languages",
    "languages spoken", "courses", "coursework", "relevant coursework",
    "key strengths", "strengths", "technical projects", "selected projects",
    "major projects", "mini projects", "academic projects", "personal projects",
}

_SECTION_BOUNDARY_KEYWORDS = (
    "certif", "licens", "award", "honor", "honour", "achieve", "accomplish",
    "interest", "hobb", "publicat", "patent", "volunteer", "reference",
    "extracurricular", "position of responsibility", "positions of responsibility",
    "leadership", "internship", "workshop", "hackathon", "competition",
    "conference", "declaration", "coursework", "soft skill", "interpersonal",
    "strength", "project", "experience", "education", "employment", "summary",
    "objective", "profile", "additional info", "activities", "training",
    "language spoken", "spoken language", "academic", "qualification",
    "credential", "degree", "university", "college", "school", "institute",
    "cgpa", "gpa", "graduation", "major", "minor", "other",
)

# Inline labels that unequivocally belong to Education/Experience/Summary — never Skills.
_HARD_INLINE_NON_SKILL_RE = re.compile(
    r"\b(?:education|educational|academic|academics|qualification|qualifications|degree|"
    r"university|college|school|institute|b\.?tech|b\.?e\.?|b\.?sc|m\.?sc|"
    r"m\.?tech|mba|bachelor|master|cgpa|gpa|percentage|graduation|major|minor|"
    r"coursework|work experience|professional experience|employment|summary|objective|"
    r"certifications?|certificates?|licenses?|awards?|honors?|honours?|achievements?|"
    r"hobbies|interests|publications?|patents?|volunteer|references?|declaration|"
    r"extracurricular|soft skills?|interpersonal skills?|spoken languages?)\b",
    re.I,
)

# Top-level non-Skills sections whose presence immediately ends the Skills section.
_MAJOR_EXIT_SECTIONS = {"education", "experience", "projects", "summary"}

# Leading bullet / decorative symbols stripped when checking headings or subheading labels.
_LEADING_DECOR_RE = re.compile(r"^(?:[\u2022\u2023\u25aa\u25cf\u25e6\u25b8\u25ba\-\–\—\*\|•·‣▸►▪●◦]+\s*)+")
_TRAILING_DECOR_RE = re.compile(r"[\s:|\-–—•·]+$")
_PUA_GLYPH_RE = re.compile(r"[\ue000-\uf8ff]+")
_NUMBER_PREFIX_RE = re.compile(r"^\d{1,2}[.)\-]\s+")
_SPACED_LETTERS_WORD_RE = re.compile(r"\b(?:[A-Za-z]\s+){2,}[A-Za-z]\b")

# Strong signals that an unlabeled line is a certification, project, or degree — NOT a skills continuation.
_NON_SKILL_LINE_RE = re.compile(
    r"\b(?:(?:19|20)\d{2}|cgpa|gpa|b\.?tech|b\.?e\.?|b\.?sc|m\.?sc|m\.?tech|mba|"
    r"bachelor|master|university|college|institute|school|coursera|udemy|edx|nptel|"
    r"credential|certificate|certified|hackerrank|kaggle|leetcode|linkedin|github\.com|"
    r"http://|https://|www\.|issued|completed|earned|graduated|percentage)\b",
    re.I,
)

_SPOKEN_LANGUAGES = {
    "english", "spanish", "french", "german", "hindi", "mandarin", "chinese",
    "japanese", "korean", "arabic", "portuguese", "russian", "italian", "dutch",
    "tamil", "telugu", "bengali", "marathi", "kannada", "malayalam", "urdu",
    "gujarati", "punjabi", "polish", "turkish", "vietnamese", "thai", "indonesian",
    "hebrew", "swedish", "norwegian", "danish", "finnish", "greek", "fluent", "native",
}

_SUBHEADING_RE = re.compile(r"^([A-Za-z][A-Za-z0-9 &/+()'.,\-]{1,45}):\s*(.*)$")

# Subheading label keyword -> semantic category roles.
_LABEL_ROLE_HINTS: list[tuple[str, tuple[str, ...]]] = [
    ("languages", ("programming", "language", "coding", "scripting", "languages")),
    ("web", ("web", "frontend", "front-end", "front end", "backend", "back-end", "back end", "framework", "frameworks", "libraries", "api", "full stack", "fullstack")),
    ("databases", ("database", "databases", "db", "data store", "storage", "nosql")),
    ("cloud", ("cloud", "devops", "infra", "infrastructure", "ci/cd", "deployment", "container", "sre", "platform")),
    ("testing", ("testing", "test", "qa", "quality assurance", "automation testing")),
    ("security", ("security", "cyber", "infosec", "iam")),
    ("data", ("data", "analytics", "analytic", "bi", "business intelligence", "visual", "machine learning", "ml", "ai", "deep learning", "nlp", "statistics", "etl", "big data")),
    ("finance", ("finance", "financial", "accounting", "erp", "audit", "tax", "banking", "spreadsheet")),
    ("marketing", ("marketing", "growth", "seo", "sem", "crm", "digital", "campaign", "content")),
    ("product", ("product", "strategy", "agile", "scrum", "project management", "delivery")),
    ("tools", ("tool", "tools", "software", "office", "productivity", "desktop", "other", "miscellaneous", "utilities", "applications")),
    ("general_tech", ("technical", "tech", "core", "stack", "competencies", "skills", "technologies", "expertise", "proficiencies")),
]

# Compatible fallback roles when no exact role match exists in the resume.
_CATEGORY_FALLBACKS: dict[str, list[str]] = {
    "languages": ["languages", "general_tech", "tools", "data", "web"],
    "office_data": ["data", "finance", "tools", "languages", "general_tech"],
    "data": ["data", "finance", "tools", "general_tech", "databases"],
    "web": ["web", "languages", "general_tech", "tools"],
    "databases": ["databases", "data", "web", "cloud", "general_tech"],
    "cloud": ["cloud", "tools", "general_tech", "web"],
    "testing": ["testing", "tools", "web", "cloud", "general_tech"],
    "security": ["security", "cloud", "general_tech", "tools"],
    "finance": ["finance", "data", "tools", "general_tech"],
    "marketing": ["marketing", "data", "tools", "general_tech"],
    "product": ["product", "tools", "data", "general_tech"],
    "tools": ["tools", "cloud", "general_tech", "data", "web"],
    "general_tech": ["general_tech", "tools", "languages", "data", "web"],
}

# Human-friendly category labels for creating a brand-new subheading when needed.
_CATEGORY_TITLES = {
    "languages": "Programming & Languages",
    "office_data": "Data & Spreadsheet Tools",
    "data": "Data & Analytics",
    "web": "Web & Frameworks",
    "databases": "Databases",
    "cloud": "Cloud & DevOps",
    "testing": "Testing & QA",
    "security": "Security",
    "finance": "Finance & ERP",
    "marketing": "Marketing & CRM",
    "product": "Product & Agile",
    "tools": "Tools & Platforms",
    "general_tech": "Additional Technical Skills",
}


def _normalize_text(text: str) -> str:
    cleaned = (
        (text or "")
        .replace("\u00a0", " ")
        .replace("\u2009", " ")
        .replace("\u200b", "")
        .replace("\ufb01", "fi")
        .replace("\ufb02", "fl")
        .replace("\u2019", "'")
        .replace("\u2013", "-")
        .replace("\u2014", "-")
    )
    return _PUA_GLYPH_RE.sub(" ", cleaned)


def _clean_heading_candidate(line: str) -> str:
    """Strip bullets, numbers, PUA icons, trailing pipes/colons, and collapse 'E D U C A T I O N'."""
    s = _normalize_text(line).strip()
    s = _LEADING_DECOR_RE.sub("", s)
    s = _NUMBER_PREFIX_RE.sub("", s)
    s = _TRAILING_DECOR_RE.sub("", s)
    s = re.sub(r"\s+", " ", s).strip()
    # Collapse single-letter-spaced headings like 'E D U C A T I O N' -> 'EDUCATION'.
    s = _SPACED_LETTERS_WORD_RE.sub(lambda m: m.group(0).replace(" ", ""), s)
    return s.lower()


def _strip_leading_bullet(line: str) -> str:
    return _LEADING_DECOR_RE.sub("", (line or "").strip())


def _display_heading_title(raw_heading: str) -> str:
    """Human-readable label for a resume's own Skills heading (e.g. 'TECHNICAL SKILLS' -> 'Technical Skills')."""
    s = _normalize_text(raw_heading).strip()
    s = _LEADING_DECOR_RE.sub("", s)
    s = _NUMBER_PREFIX_RE.sub("", s)
    s = _TRAILING_DECOR_RE.sub("", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = _SPACED_LETTERS_WORD_RE.sub(lambda m: m.group(0).replace(" ", ""), s)
    if not s:
        return "Skills"
    return s.title() if s.isupper() else s


def match_top_level_section(line: str) -> str | None:
    """Return canonical section name ('skills', 'education', 'experience', ...) or None."""
    raw = _normalize_text(line).strip()
    if not raw:
        return None
    # Reject obvious skill-list lines with commas.
    if "," in raw:
        return None
    low = _clean_heading_candidate(raw)
    if not low or len(low) > 56:
        return None

    # Exact alias match (check non-skills sections first so 'Education & Skills' stops Skills).
    section_order = ("education", "experience", "projects", "summary", "skills")
    for key in section_order:
        if low in SECTION_ALIASES.get(key, ()):
            return key

    # Compound / decorated heading prefix (e.g. 'Education & Training', 'Work Experience (2022-2025)').
    if ":" not in raw and len(low.split()) <= 6:
        for key in section_order:
            for alias in SECTION_ALIASES.get(key, ()):
                if low.startswith(alias + " ") or low.startswith(alias + "&") or low.startswith(alias + "/") or low.startswith(alias + "("):
                    rest = low[len(alias):].lstrip(" &/|(-")
                    if key != "skills" or not find_skills(rest, "hard"):
                        return key
    # Also recognize trailing 'education' / 'experience' / 'certifications' headings like 'Higher Education'.
    if ":" not in raw and len(low.split()) <= 5:
        words = set(re.findall(r"[a-z]+", low))
        if words & {"education", "educational", "academics", "academic"} and not find_skills(raw, "hard"):
            return "education"
        if words & {"employment", "internships"} and not find_skills(raw, "hard"):
            return "experience"
    return None


def is_non_skill_label(label: str, items_text: str = "") -> bool:
    """Return True for headings like Certifications, Education, Awards, Interests, Soft Skills, or spoken Languages."""
    norm = _clean_heading_candidate(label or "")
    if not norm:
        return False
    if norm in NON_SKILL_HEADINGS:
        return True
    if _HARD_INLINE_NON_SKILL_RE.search(norm):
        return True
    for bad in _SECTION_BOUNDARY_KEYWORDS:
        if bad in norm:
            # Don't block legitimate tech subheadings like "Project Management Tools" or "Other Tools".
            if bad in ("project", "strength", "other", "profile", "training", "experience") and items_text:
                continue
            return True
    if norm == "languages":
        # Distinguish "Languages: Python, SQL" from "Languages: English, Hindi".
        words = set(re.findall(r"[a-z]+", (items_text or "").lower()))
        if words and not find_skills(items_text, "hard"):
            if words & _SPOKEN_LANGUAGES:
                return True
    return False


def _looks_like_standalone_heading(line: str) -> bool:
    """Detect section headers like 'CERTIFICATIONS & COURSES', 'EDUCATION', 'ACADEMIC BACKGROUND', etc."""
    s = _normalize_text(line).strip()
    if not s or len(s) > 54 or "," in s or s.endswith("."):
        return False
    # Allow bulleted/icon-prefixed headings only if they match a known section alias or non-skill heading.
    cleaned = _clean_heading_candidate(s)
    if not cleaned:
        return False
    matched = match_top_level_section(s)
    if matched and matched != "skills":
        return True
    if re.match(r"^[•*▪●◦–\-]\s+", s):
        return cleaned in NON_SKILL_HEADINGS
    if cleaned in NON_SKILL_HEADINGS:
        return True
    if any(k in cleaned for k in _SECTION_BOUNDARY_KEYWORDS):
        # Short phrase (1-5 words) without commas -> section heading, not skill list.
        if 1 <= len(cleaned.split()) <= 5 and not find_skills(s, "hard"):
            return True
        if _HARD_INLINE_NON_SKILL_RE.search(cleaned) and 1 <= len(cleaned.split()) <= 4 and ":" not in s:
            return True
    # Short ALL-CAPS standalone heading line (e.g. "CERTIFICATIONS", "ACHIEVEMENTS", "EDUCATION")
    alpha_text = re.sub(r"[^A-Za-z]", "", _LEADING_DECOR_RE.sub("", s))
    if len(alpha_text) >= 4 and alpha_text.isupper() and 1 <= len(s.split()) <= 4:
        if cleaned not in SECTION_ALIASES["skills"] and not find_skills(s, "hard"):
            return True
    return False


def _looks_like_non_skill_content(line: str) -> bool:
    """True for unlabeled lines that are clearly certs/education/sentences, not skills continuations."""
    s = _normalize_text(line).strip()
    if not s:
        return False
    if _NON_SKILL_LINE_RE.search(s):
        return True
    # Full accomplishment sentence (e.g. bullet or >=10 words without commas separating short skills).
    words = s.split()
    if len(words) >= 12 and s.count(",") <= 1:
        return True
    if len(words) >= 8 and re.match(r"^[•*▪●◦–\-]\s+", s) and s.count(",") == 0:
        return True
    return False


def _smart_display_label(label: str | None, items: str, role: str, idx: int, heading_label: str = "Skills") -> str:
    """Use the exact subheading label from the resume, or the Skills heading itself if flat."""
    if label:
        return label
    return heading_label or "Skills"


def is_hard_section_boundary(text: str) -> bool:
    """True for top-level non-Skills section headers (including inline 'Education: ...' / 'Certifications: ...')."""
    raw = _normalize_text(text).strip()
    if not raw:
        return False
    matched = match_top_level_section(raw)
    if matched and matched != "skills":
        return True
    lower = _clean_heading_candidate(raw)
    if lower in NON_SKILL_HEADINGS:
        return True
    if _looks_like_standalone_heading(raw):
        return True
    m = _SUBHEADING_RE.match(_strip_leading_bullet(raw))
    if m:
        label, rest = m.group(1), m.group(2)
        norm_label = _clean_heading_candidate(label)
        all_section_aliases = {a for aliases in SECTION_ALIASES.values() for a in aliases}
        if norm_label in all_section_aliases and norm_label not in SECTION_ALIASES["skills"]:
            return True
        if is_non_skill_label(label, rest):
            return True
    return False


def infer_group_role(label: str | None, items_text: str = "") -> tuple[str, set[str]]:
    """Infer the semantic role and member skill categories of a Skills subheading row."""
    roles_found = set()
    norm_label = (label or "").strip().lower()
    if norm_label:
        for role, hints in _LABEL_ROLE_HINTS:
            if any(h in norm_label for h in hints):
                roles_found.add(role)

    cats = get_skill_categories()
    existing = find_skills(items_text or "", "hard")
    item_cats = {}
    for sk in existing:
        cat = cats.get(sk, "general_tech")
        item_cats[cat] = item_cats.get(cat, 0) + 1

    # Prefer a specific label role over generic "general_tech".
    specific_roles = [r for r in roles_found if r != "general_tech"]
    if specific_roles:
        primary = specific_roles[0]
    elif item_cats:
        primary = max(item_cats.items(), key=lambda kv: kv[1])[0]
    elif "general_tech" in roles_found:
        primary = "general_tech"
    else:
        primary = "general_tech"

    return primary, set(item_cats.keys())


def parse_resume_structure(text: str) -> dict:
    """Strictly isolate the Skills section first, then extract ONLY its actual subheadings."""
    lines = [_normalize_text(l) for l in (text or "").splitlines()]
    sections = []
    skills_heading_idx = None
    skills_heading_label = "Skills"
    skills_end_idx = len(lines)
    all_section_aliases = {a for aliases in SECTION_ALIASES.values() for a in aliases}

    # Step 1: Identify top-level sections and strictly bound [skills_heading_idx + 1 : skills_end_idx].
    for i, raw in enumerate(lines):
        stripped = raw.strip()
        if not stripped:
            continue
        matched_sec = match_top_level_section(stripped)
        if matched_sec:
            sections.append({"name": matched_sec, "heading": stripped, "line_index": i})
            if matched_sec == "skills" and skills_heading_idx is None:
                skills_heading_idx = i
                skills_heading_label = _display_heading_title(stripped)
            elif skills_heading_idx is not None and skills_end_idx == len(lines) and matched_sec != "skills":
                skills_end_idx = i
        elif skills_heading_idx is not None and skills_end_idx == len(lines):
            # Stop immediately on standalone headings (e.g. EDUCATION, CERTIFICATIONS & COURSES, PROJECTS)
            # or inline major top-level sections (e.g. 'Education: B.Sc...', 'Experience: ...').
            if _looks_like_standalone_heading(stripped):
                skills_end_idx = i
                continue
            m_head = _SUBHEADING_RE.match(_strip_leading_bullet(stripped))
            if m_head:
                lbl_norm = _clean_heading_candidate(m_head.group(1))
                if lbl_norm in all_section_aliases and lbl_norm not in SECTION_ALIASES["skills"]:
                    skills_end_idx = i
                    continue
                # Stop immediately on Education / Academic / Experience / Summary inline headers.
                if any(lbl_norm == sec or lbl_norm.startswith(sec + " ") or lbl_norm.startswith(sec + "&") for sec in ("education", "academic", "academics", "work experience", "professional experience", "experience", "employment", "summary", "objective")):
                    skills_end_idx = i
                    continue

    # Step 2: Inside the isolated Skills section ONLY, collect actual labeled subheadings.
    skills_groups = []
    unlabeled_groups = []
    protected_lines = []
    if skills_heading_idx is not None:
        raw_slice = lines[skills_heading_idx + 1:skills_end_idx]
        pending_label = None
        pending_label_raw = None
        hit_protected_block = False
        for offset, raw in enumerate(raw_slice):
            line_idx = skills_heading_idx + 1 + offset
            stripped = raw.strip()
            if not stripped:
                continue
            sub_candidate = _strip_leading_bullet(stripped)
            m = _SUBHEADING_RE.match(sub_candidate)
            if m:
                label = m.group(1).strip()
                items = m.group(2).strip()
                if is_non_skill_label(label, items):
                    protected_lines.append({
                        "line_index": line_idx,
                        "label": label,
                        "text": stripped,
                    })
                    pending_label = None
                    pending_label_raw = None
                    hit_protected_block = True
                    continue
                if not items:
                    # Label on its own line; wait for next line as its items.
                    pending_label = label
                    pending_label_raw = stripped
                    hit_protected_block = False
                    continue
                role, item_cats = infer_group_role(label, items)
                skills_groups.append({
                    "key": f"group:{len(skills_groups)}",
                    "line_index": line_idx,
                    "last_line_index": line_idx,
                    "label": label,
                    "label_raw": label + ":",
                    "display_label": label,
                    "items": items,
                    "full_text": stripped,
                    "role": role,
                    "item_categories": sorted(item_cats),
                    "is_bullet": bool(re.match(r"^[•*▪●◦–\-]\s+", stripped)),
                })
                pending_label = None
                pending_label_raw = None
                hit_protected_block = False
            else:
                if is_non_skill_label(stripped, "") or _looks_like_standalone_heading(stripped):
                    protected_lines.append({
                        "line_index": line_idx,
                        "label": stripped.rstrip(":"),
                        "text": stripped,
                    })
                    pending_label = None
                    pending_label_raw = None
                    hit_protected_block = True
                    continue
                if pending_label:
                    role, item_cats = infer_group_role(pending_label, stripped)
                    skills_groups.append({
                        "key": f"group:{len(skills_groups)}",
                        "line_index": line_idx,
                        "last_line_index": line_idx,
                        "label": pending_label,
                        "label_raw": pending_label_raw,
                        "display_label": pending_label,
                        "items": stripped,
                        "full_text": stripped,
                        "role": role,
                        "item_categories": sorted(item_cats),
                        "is_bullet": bool(re.match(r"^[•*▪●◦–\-]\s+", stripped)),
                    })
                    pending_label = None
                    pending_label_raw = None
                    hit_protected_block = False
                elif hit_protected_block or _looks_like_non_skill_content(stripped):
                    # Belongs to a protected non-skill block (certs, coursework, education, sentences, dates).
                    hit_protected_block = True
                    continue
                elif skills_groups:
                    # Wrapped continuation line of the preceding real subheading.
                    prev = skills_groups[-1]
                    prev["items"] = (prev["items"].rstrip() + " " + stripped).strip()
                    prev["full_text"] = (prev["full_text"].rstrip() + " " + stripped).strip()
                    prev["last_line_index"] = line_idx
                    role, item_cats = infer_group_role(prev["label"], prev["items"])
                    prev["role"] = role
                    prev["item_categories"] = sorted(item_cats)
                elif unlabeled_groups:
                    # Merge flat Skills lines into one single target named after the Skills heading.
                    prev = unlabeled_groups[0]
                    prev["items"] = (prev["items"].rstrip() + " " + stripped).strip()
                    prev["full_text"] = (prev["full_text"].rstrip() + " " + stripped).strip()
                    prev["last_line_index"] = line_idx
                    role, item_cats = infer_group_role(None, prev["items"])
                    prev["role"] = role
                    prev["item_categories"] = sorted(item_cats)
                else:
                    role, item_cats = infer_group_role(None, stripped)
                    unlabeled_groups.append({
                        "key": "group:0",
                        "line_index": line_idx,
                        "last_line_index": line_idx,
                        "label": None,
                        "label_raw": None,
                        "display_label": _smart_display_label(None, stripped, role, 0, heading_label=skills_heading_label),
                        "items": stripped,
                        "full_text": stripped,
                        "role": role,
                        "item_categories": sorted(item_cats),
                        "is_bullet": bool(re.match(r"^[•*▪●◦–\-]\s+", stripped)),
                    })

    # If the Skills section has real labeled subheadings, expose ONLY those subheadings
    # (never invent extra "Core Technical Skills" entries from stray unlabeled lines).
    final_groups = skills_groups if skills_groups else unlabeled_groups
    for idx, g in enumerate(final_groups):
        g["key"] = f"group:{idx}"

    return {
        "sections": sections,
        "has_skills_section": skills_heading_idx is not None,
        "heading_label": skills_heading_label,
        "skills_groups": final_groups,
        "protected_lines": protected_lines,
        "has_subheadings": bool(skills_groups),
    }


def _skill_category(skill: str) -> str:
    cats = get_skill_categories()
    if skill in cats:
        return cats[skill]
    low = skill.lower()
    if low in ("vba", "macros", "excel macros"):
        return "office_data"
    return "general_tech"


def recommend_skill_target(skill: str, structure: dict) -> dict:
    """Pick the single best detected Skills subheading for a given skill."""
    groups = structure.get("skills_groups") or []
    cat = _skill_category(skill)
    if not groups:
        return {
            "skill": skill,
            "category": cat,
            "target_key": "__new__",
            "target_label": structure.get("heading_label") or "Skills",
            "reason": "No editable Skills subheading found — will add inside Skills.",
        }

    fallback_order = _CATEGORY_FALLBACKS.get(cat, ["general_tech", "tools", "data", "languages"])

    # Score every eligible skills group (protected lines & other sections are already excluded).
    best_group = None
    best_score = -1
    best_reason = ""
    for g in groups:
        score = 0
        reasons = []
        role = g["role"]
        item_cats = set(g.get("item_categories") or [])

        if role == cat:
            score += 10
            reasons.append(f"matches '{g['label']}'" if g["label"] else "matches skill group")
        elif cat == "office_data" and role in ("data", "finance", "tools", "languages"):
            score += 8 if role in ("data", "finance", "tools") else 6
            reasons.append(f"fits '{g['label']}'" if g["label"] else "fits data/office tools")
        elif cat == "languages" and role == "languages":
            score += 10
            reasons.append(f"matches '{g['label']}'")
        elif role in fallback_order:
            rank = fallback_order.index(role)
            score += max(6 - rank, 1)

        # Peer-skill affinity: if existing items in this line share the same category!
        if cat in item_cats:
            score += 5
            reasons.append("grouped with similar skills")
        elif cat == "office_data" and ({"data", "finance", "office_data"} & item_cats):
            score += 4
            reasons.append("grouped with Excel/BI/finance tools")
        elif cat == "languages" and "languages" in item_cats:
            score += 5
            reasons.append("grouped with other programming languages")

        if g["label"]:
            score += 1

        if score > best_score:
            best_score = score
            best_group = g
            best_reason = ", ".join(reasons) if reasons else (
                f"best matching section ('{g['label']}')" if g["label"] else (structure.get("heading_label") or "Skills")
            )

    label_display = best_group.get("display_label") or best_group["label"] or structure.get("heading_label") or "Skills"
    return {
        "skill": skill,
        "category": cat,
        "target_key": best_group["key"],
        "target_label": label_display,
        "target_text": best_group["full_text"],
        "reason": best_reason.capitalize(),
    }


def plan_skill_placements(structure: dict, skills) -> list[dict]:
    """Return recommended target group placements for all given skills."""
    seen, out = set(), []
    for raw in (skills or ()):
        skill = (raw or "").strip()
        if not skill or skill in seen:
            continue
        seen.add(skill)
        out.append(recommend_skill_target(skill, structure))
    return out


def group_skills_by_target(structure: dict, skills, overrides: dict | None = None) -> dict[str, list[str]]:
    """Group skills by detected Skills subheading key ('group:0', ...) honoring explicit overrides."""
    groups = structure.get("skills_groups", [])
    valid_keys = {g["key"] for g in groups} | {"__label__"}
    if not groups:
        valid_keys.add("__new__")
    grouped: dict[str, list[str]] = {}
    for item in plan_skill_placements(structure, skills):
        skill = item["skill"]
        chosen = (overrides or {}).get(skill) or item["target_key"]
        if chosen not in valid_keys:
            chosen = item["target_key"]
        grouped.setdefault(chosen, []).append(skill)
    return grouped
