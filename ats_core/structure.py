"""Resume layout & Skills-section structure analyzer (100% offline, deterministic)."""
import re

from .scoring import SECTION_ALIASES
from .skills import find_skills, get_skill_categories

# Headings that must NEVER receive technical skills (standalone or inline "Label: ...").
NON_SKILL_HEADINGS = {
    "certifications", "certification", "certificates", "licenses", "license",
    "licenses & certifications", "certifications & licenses", "certifications and licenses",
    "credentials", "awards", "honors", "honours", "achievements", "accomplishments",
    "interests", "hobbies", "publications", "patents", "volunteer", "volunteering",
    "references", "activities", "extracurricular", "extracurriculars",
    "soft skills", "interpersonal skills", "personal skills", "spoken languages",
    "languages spoken", "courses", "coursework", "relevant coursework",
}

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


def is_non_skill_label(label: str, items_text: str = "") -> bool:
    """Return True for headings like Certifications, Awards, Interests, Soft Skills, or spoken Languages."""
    norm = re.sub(r"\s+", " ", (label or "").strip().rstrip(":").lower())
    if not norm:
        return False
    if norm in NON_SKILL_HEADINGS:
        return True
    for bad in ("certif", "licens", "award", "honor", "honour", "achieve", "interest", "hobb", "publicat", "volunteer", "reference", "soft skill", "interpersonal", "coursework"):
        if bad in norm:
            return True
    if norm == "languages":
        # Distinguish "Languages: Python, SQL" from "Languages: English, Hindi".
        words = set(re.findall(r"[a-z]+", (items_text or "").lower()))
        if words and not find_skills(items_text, "hard"):
            if words & _SPOKEN_LANGUAGES:
                return True
    return False


def is_hard_section_boundary(text: str) -> bool:
    """True for top-level non-Skills section headers (including inline 'Certifications: ...')."""
    raw = (text or "").strip()
    if not raw:
        return False
    lower = raw.lower().rstrip(":")
    all_section_aliases = {a for aliases in SECTION_ALIASES.values() for a in aliases}
    if lower in all_section_aliases and lower not in SECTION_ALIASES["skills"]:
        return True
    if lower in NON_SKILL_HEADINGS:
        return True
    m = _SUBHEADING_RE.match(raw)
    if m:
        label, rest = m.group(1), m.group(2)
        norm_label = label.strip().lower()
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
    """Analyze the resume's sections and structured Skills subheadings."""
    lines = text.splitlines()
    sections = []
    skills_heading_idx = None
    skills_end_idx = len(lines)
    all_section_aliases = {a for aliases in SECTION_ALIASES.values() for a in aliases}

    for i, raw in enumerate(lines):
        stripped = raw.strip()
        if not stripped:
            continue
        low = stripped.lower().rstrip(":")
        matched_sec = None
        if len(low) < 42:
            for key, aliases in SECTION_ALIASES.items():
                if low in aliases:
                    matched_sec = key
                    break
        if matched_sec:
            sections.append({"name": matched_sec, "heading": stripped, "line_index": i})
            if matched_sec == "skills" and skills_heading_idx is None:
                skills_heading_idx = i
            elif skills_heading_idx is not None and skills_end_idx == len(lines):
                skills_end_idx = i
        elif skills_heading_idx is not None and skills_end_idx == len(lines):
            if low in NON_SKILL_HEADINGS or (
                _SUBHEADING_RE.match(stripped)
                and _SUBHEADING_RE.match(stripped).group(1).strip().lower() in all_section_aliases
            ):
                skills_end_idx = i

    skills_groups = []
    protected_lines = []
    if skills_heading_idx is not None:
        raw_slice = lines[skills_heading_idx + 1:skills_end_idx]
        pending_label = None
        pending_label_raw = None
        for offset, raw in enumerate(raw_slice):
            line_idx = skills_heading_idx + 1 + offset
            stripped = raw.strip()
            if not stripped:
                continue
            m = _SUBHEADING_RE.match(stripped)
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
                    continue
                if not items:
                    # Label on its own line; wait for next line as its items.
                    pending_label = label
                    pending_label_raw = stripped
                    continue
                role, item_cats = infer_group_role(label, items)
                skills_groups.append({
                    "key": f"group:{len(skills_groups)}",
                    "line_index": line_idx,
                    "label": label,
                    "label_raw": label + ":",
                    "items": items,
                    "full_text": stripped,
                    "role": role,
                    "item_categories": sorted(item_cats),
                    "is_bullet": bool(re.match(r"^[•*▪●◦–\-]\s+", stripped)),
                })
                pending_label = None
                pending_label_raw = None
            else:
                if is_non_skill_label(stripped, ""):
                    protected_lines.append({
                        "line_index": line_idx,
                        "label": stripped.rstrip(":"),
                        "text": stripped,
                    })
                    pending_label = None
                    pending_label_raw = None
                    continue
                if pending_label:
                    role, item_cats = infer_group_role(pending_label, stripped)
                    skills_groups.append({
                        "key": f"group:{len(skills_groups)}",
                        "line_index": line_idx,
                        "label": pending_label,
                        "label_raw": pending_label_raw,
                        "items": stripped,
                        "full_text": stripped,
                        "role": role,
                        "item_categories": sorted(item_cats),
                        "is_bullet": bool(re.match(r"^[•*▪●◦–\-]\s+", stripped)),
                    })
                    pending_label = None
                    pending_label_raw = None
                else:
                    # Unlabeled list line inside Skills (still protected against non-skill text).
                    role, item_cats = infer_group_role(None, stripped)
                    skills_groups.append({
                        "key": f"group:{len(skills_groups)}",
                        "line_index": line_idx,
                        "label": None,
                        "label_raw": None,
                        "items": stripped,
                        "full_text": stripped,
                        "role": role,
                        "item_categories": sorted(item_cats),
                        "is_bullet": bool(re.match(r"^[•*▪●◦–\-]\s+", stripped)),
                    })

    return {
        "sections": sections,
        "has_skills_section": skills_heading_idx is not None,
        "skills_groups": skills_groups,
        "protected_lines": protected_lines,
        "has_subheadings": any(g["label"] for g in skills_groups),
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
    """Pick the single best Skills subheading group for a given skill."""
    groups = structure.get("skills_groups") or []
    cat = _skill_category(skill)
    if not groups:
        return {
            "skill": skill,
            "category": cat,
            "target_key": "__new__",
            "target_label": _CATEGORY_TITLES.get(cat, "Additional Technical Skills"),
            "reason": "No editable Skills line found — will add a new labeled Skills line.",
        }

    fallback_order = _CATEGORY_FALLBACKS.get(cat, ["general_tech", "tools", "data", "languages"])

    # Score every eligible skills group (protected lines are already excluded).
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

        # Slight preference for explicitly labeled subheadings over blank fallback lines.
        if g["label"]:
            score += 1

        if score > best_score:
            best_score = score
            best_group = g
            best_reason = ", ".join(reasons) if reasons else (
                f"best matching section ('{g['label']}')" if g["label"] else "main Skills list"
            )

    label_display = best_group["label"] or "Skills list"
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
    """Group skills by target group key ('group:0', ..., or '__new__') honoring user overrides."""
    valid_keys = {g["key"] for g in structure.get("skills_groups", [])} | {"__new__", "__label__"}
    grouped: dict[str, list[str]] = {}
    for item in plan_skill_placements(structure, skills):
        skill = item["skill"]
        chosen = (overrides or {}).get(skill) or item["target_key"]
        if chosen not in valid_keys:
            chosen = item["target_key"]
        grouped.setdefault(chosen, []).append(skill)
    return grouped
