"""Skill taxonomy loaded from skills_data.json with optional role packs and custom skills."""
import json
import re
from pathlib import Path

_DATA_PATH = Path(__file__).with_name("skills_data.json")
_DATA = json.loads(_DATA_PATH.read_text(encoding="utf-8"))

_CASE_SENSITIVE_NAMES = set(_DATA.get("case_sensitive_names", []))
SOFT_SKILLS = dict(_DATA["soft_skills"])
SOFT_SKILL_TIPS = dict(_DATA.get("soft_skill_tips", {}))

# Build full hard-skills dictionary including pack-specific extra skills.
HARD_SKILLS = dict(_DATA["hard_skills"])
PACKS = {}
for _pack_key, _pack_cfg in _DATA.get("packs", {}).items():
    for _name, _aliases in _pack_cfg.get("extra_skills", {}).items():
        HARD_SKILLS.setdefault(_name, _aliases)
    PACKS[_pack_key] = {
        "label": _pack_cfg["label"],
        "skills": [s for s in _pack_cfg["skills"] if s in HARD_SKILLS],
    }

AVAILABLE_PACKS = [("all", "All skills")] + [(k, v["label"]) for k, v in PACKS.items()]

# Semantic categories for routing missing skills to the right Skills subheading.
_SKILL_CATEGORY_MAP = {
    # Programming & scripting languages
    **{k: "languages" for k in (
        "Python", "Java", "JavaScript", "TypeScript", "C++", "C#", "C", "Go", "Rust",
        "Kotlin", "Swift", "PHP", "Ruby", "R", "Scala", "Bash", "SQL",
    )},
    # Spreadsheet / Office / BI crossover (e.g. VBA belongs with Excel/BI or Languages)
    **{k: "office_data" for k in ("VBA", "Excel", "Power BI", "Tableau")},
    # Web & frameworks
    **{k: "web" for k in (
        "HTML", "CSS", "Tailwind CSS", "React", "Next.js", "Angular", "Vue", "Svelte",
        "Node.js", "Express.js", "Flask", "Django", "FastAPI", "Spring Boot",
        "Ruby on Rails", "ASP.NET", "REST APIs", "GraphQL", "gRPC", "WebSockets",
        "OpenAPI", "SQLAlchemy", "Prisma",
    )},
    # Data / AI / ML
    **{k: "data" for k in (
        "Machine Learning", "Deep Learning", "NLP", "Computer Vision", "TensorFlow",
        "PyTorch", "scikit-learn", "XGBoost", "Pandas", "NumPy", "Matplotlib",
        "Seaborn", "Data Analysis", "Data Visualization", "Spark", "Hadoop", "Kafka",
        "Airflow", "dbt", "Snowflake", "BigQuery", "Big Data", "ETL", "Statistics",
        "LLMs", "Generative AI", "RAG", "Prompt Engineering", "LangChain",
        "Hugging Face", "MLOps", "Data Structures",
    )},
    # Databases
    **{k: "databases" for k in (
        "PostgreSQL", "MySQL", "SQLite", "SQL Server", "Oracle", "MongoDB", "Redis",
        "DynamoDB", "Cassandra", "NoSQL", "Elasticsearch", "Supabase",
    )},
    # Cloud / DevOps
    **{k: "cloud" for k in (
        "AWS", "Azure", "GCP", "AWS Lambda", "S3", "EKS", "Cloud Computing", "Docker",
        "Kubernetes", "Terraform", "Ansible", "Serverless", "CI/CD", "Jenkins",
        "GitHub Actions", "GitLab CI", "Prometheus", "Grafana", "Datadog", "Nginx",
        "Linux", "Git", "Microservices", "DevOps", "System Design",
    )},
    # Testing / QA
    **{k: "testing" for k in (
        "Unit Testing", "Playwright", "Cypress", "Selenium", "TDD", "Postman",
    )},
    # Security
    **{k: "security" for k in ("Cybersecurity", "OAuth", "JWT")},
    # Finance & ERP
    **{k: "finance" for k in (
        "Financial Modeling", "FP&A", "GAAP", "Forecasting", "Valuation",
        "SAP", "QuickBooks", "NetSuite", "Audit",
    )},
    # Product & Agile
    **{k: "product" for k in (
        "Product Strategy", "Roadmapping", "PRD", "User Research", "A/B Testing",
        "OKRs", "KPIs", "Go-to-Market", "Product Analytics", "Wireframing",
        "Backlog Management", "Agile", "SDLC",
    )},
    # Marketing & CRM
    **{k: "marketing" for k in (
        "SEO", "SEM", "Google Analytics", "HubSpot", "Salesforce", "Email Marketing",
        "Content Marketing", "Social Media", "CRM", "Conversion Optimization",
        "Marketing Automation",
    )},
    # Tools
    **{k: "tools" for k in ("Jira", "Confluence", "Figma")},
}


def get_skill_categories() -> dict[str, str]:
    """Return canonical skill -> category role mapping."""
    return dict(_SKILL_CATEGORY_MAP)


def get_soft_skill_tips() -> dict[str, str]:
    """Return concise resume-bullet coaching hints for soft skills."""
    return dict(SOFT_SKILL_TIPS)


def _pattern(alias: str, case_sensitive: bool = False) -> re.Pattern:
    # custom boundaries so c++, c#, node.js, ci/cd match without bleeding into other words
    target = alias if case_sensitive else alias.lower()
    flags = 0 if case_sensitive else re.IGNORECASE
    return re.compile(r"(?<![A-Za-z0-9+#])" + re.escape(target) + r"(?![A-Za-z0-9+#])", flags)


def _compile(table):
    out = {}
    for name, aliases in table.items():
        patterns = []
        if name in _CASE_SENSITIVE_NAMES:
            patterns.append(_pattern(name, case_sensitive=True))
            seen = {name}
        else:
            patterns.append(_pattern(name.lower()))
            seen = {name.lower()}
        for alias in aliases:
            key = alias.lower()
            if key not in seen:
                patterns.append(_pattern(key))
                seen.add(key)
        out[name] = patterns
    return out


_HARD = _compile(HARD_SKILLS)
_SOFT = _compile(SOFT_SKILLS)


def parse_custom_skills(raw: str | None) -> list[str]:
    """Parse comma- or newline-separated custom skills, deduplicated while preserving case."""
    if not raw:
        return []
    seen, out = set(), []
    for part in re.split(r"[,;\n]+", raw):
        clean = part.strip()
        if not clean or len(clean) > 60:
            continue
        key = clean.lower()
        if key not in seen:
            seen.add(key)
            out.append(clean)
        if len(out) >= 30:
            break
    return out


def skill_patterns_for(names) -> dict[str, list[re.Pattern]]:
    """Return compiled regex patterns for a list of canonical or custom skill names."""
    out = {}
    for name in names:
        if name in _HARD:
            out[name] = _HARD[name]
        elif name in _SOFT:
            out[name] = _SOFT[name]
        else:
            out[name] = [_pattern(name, case_sensitive=name in _CASE_SENSITIVE_NAMES)]
    return out


def get_pack_names(pack: str = "all") -> set[str]:
    if not pack or pack == "all" or pack not in PACKS:
        return set(_HARD.keys())
    return set(PACKS[pack]["skills"])


def find_skills(text: str, kind: str = "hard", pack: str = "all", custom_skills=None) -> set:
    if kind == "soft":
        table = _SOFT
        return {name for name, pats in table.items() if any(p.search(text) for p in pats)}

    allowed = get_pack_names(pack)
    found = {name for name in allowed if any(p.search(text) for p in _HARD[name])}
    for custom in (custom_skills or ()):
        clean = custom.strip()
        if clean and _pattern(clean).search(text):
            found.add(clean)
    return found


def skill_words() -> set:
    """Single-token taxonomy terms so keyword scoring avoids double-counting without hiding generic words."""
    words = set()
    for table in (HARD_SKILLS, SOFT_SKILLS):
        for name, aliases in table.items():
            for a in (name.lower(), *aliases):
                tokens = re.findall(r"[a-z0-9+#.]+", a)
                if len(tokens) == 1:
                    words.add(tokens[0])
    return words


def skill_phrases() -> set:
    """Multi-word taxonomy phrases so exact skill bigrams aren't double-counted as keywords."""
    phrases = set()
    for table in (HARD_SKILLS, SOFT_SKILLS):
        for name, aliases in table.items():
            for a in (name.lower(), *aliases):
                tokens = re.findall(r"[a-z0-9+#.]+", a)
                if len(tokens) >= 2:
                    phrases.add(" ".join(tokens))
    return phrases
