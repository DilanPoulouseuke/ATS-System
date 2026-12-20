"""Skill taxonomy: canonical name -> aliases. Matching is whole-word, mostly case-insensitive."""
import re

HARD_SKILLS = {
    # languages
    "Python": ["python"], "Java": ["java"], "JavaScript": ["javascript", "js", "ecmascript"],
    "TypeScript": ["typescript"], "C++": ["c++"], "C#": ["c#"],
    "C": ["c language", "c programming", "ansi c"],
    "Go": ["golang", "go lang", "go language"],
    "Rust": ["rust"], "Kotlin": ["kotlin"], "Swift": ["swift"], "PHP": ["php"], "Ruby": ["ruby"],
    "R": ["r language", "r programming", "rstudio"],
    "Scala": ["scala"], "Bash": ["bash", "shell scripting"], "SQL": ["sql"],
    # web
    "HTML": ["html", "html5"], "CSS": ["css", "css3"], "Tailwind CSS": ["tailwind", "tailwindcss", "tailwind css"],
    "React": ["react", "react.js", "reactjs"], "Next.js": ["next.js", "nextjs"],
    "Angular": ["angular", "angularjs"], "Vue": ["vue", "vue.js"], "Svelte": ["svelte", "sveltekit"],
    "Node.js": ["node.js", "nodejs", "node"], "Express.js": ["express.js", "expressjs"],
    "Flask": ["flask"], "Django": ["django"], "FastAPI": ["fastapi"],
    "Spring Boot": ["spring boot", "spring"], "Ruby on Rails": ["ruby on rails", "rails"],
    "ASP.NET": ["asp.net", "dotnet", ".net core"],
    "REST APIs": ["rest", "restful", "rest api", "rest apis"], "GraphQL": ["graphql"],
    "gRPC": ["grpc"], "WebSockets": ["websocket", "websockets"], "OpenAPI": ["openapi", "swagger"],
    "OAuth": ["oauth", "oauth2"], "JWT": ["jwt", "json web token"],
    "SQLAlchemy": ["sqlalchemy"], "Prisma": ["prisma"],
    # data / ml / ai
    "Machine Learning": ["machine learning", "ml"], "Deep Learning": ["deep learning"],
    "NLP": ["nlp", "natural language processing"], "Computer Vision": ["computer vision"],
    "TensorFlow": ["tensorflow"], "PyTorch": ["pytorch"], "scikit-learn": ["scikit-learn", "sklearn"],
    "XGBoost": ["xgboost"], "Pandas": ["pandas"], "NumPy": ["numpy"],
    "Matplotlib": ["matplotlib"], "Seaborn": ["seaborn"],
    "Data Analysis": ["data analysis", "data analytics"],
    "Data Visualization": ["data visualization", "data visualisation"], "Tableau": ["tableau"],
    "Power BI": ["power bi", "powerbi"], "Excel": ["excel"], "Spark": ["spark", "pyspark"],
    "Hadoop": ["hadoop"], "Kafka": ["kafka", "apache kafka"], "Airflow": ["airflow", "apache airflow"],
    "dbt": ["dbt"], "Snowflake": ["snowflake"], "BigQuery": ["bigquery"],
    "Big Data": ["big data"], "ETL": ["etl", "elt"], "Statistics": ["statistics", "statistical"],
    "LLMs": ["llm", "llms", "large language models"], "Generative AI": ["generative ai", "genai"],
    "RAG": ["rag", "retrieval-augmented generation", "retrieval augmented generation"],
    "Prompt Engineering": ["prompt engineering"], "LangChain": ["langchain"],
    "Hugging Face": ["hugging face", "huggingface"], "MLOps": ["mlops"],
    # databases
    "PostgreSQL": ["postgresql", "postgres"], "MySQL": ["mysql"], "SQLite": ["sqlite"],
    "SQL Server": ["sql server", "mssql"], "Oracle": ["oracle db", "oracle database"],
    "MongoDB": ["mongodb", "mongo"], "Redis": ["redis"], "DynamoDB": ["dynamodb"],
    "Cassandra": ["cassandra"], "NoSQL": ["nosql"], "Elasticsearch": ["elasticsearch"],
    "Supabase": ["supabase"],
    # cloud / devops
    "AWS": ["aws", "amazon web services"], "Azure": ["azure"], "GCP": ["gcp", "google cloud"],
    "AWS Lambda": ["aws lambda"], "S3": ["aws s3", "amazon s3"], "EKS": ["eks", "amazon eks"],
    "Cloud Computing": ["cloud computing", "cloud"], "Docker": ["docker"], "Kubernetes": ["kubernetes", "k8s"],
    "Terraform": ["terraform"], "Ansible": ["ansible"], "Serverless": ["serverless"],
    "CI/CD": ["ci/cd", "cicd", "continuous integration", "continuous delivery"],
    "Jenkins": ["jenkins"], "GitHub Actions": ["github actions"], "GitLab CI": ["gitlab ci"],
    "Prometheus": ["prometheus"], "Grafana": ["grafana"], "Datadog": ["datadog"], "Nginx": ["nginx"],
    "Linux": ["linux", "unix"], "Git": ["git", "github", "gitlab"],
    "Microservices": ["microservices", "microservice"],
    # practice / testing / tooling
    "Agile": ["agile", "scrum", "kanban"], "SDLC": ["sdlc"],
    "Unit Testing": ["unit testing", "pytest", "junit", "unit tests"],
    "Playwright": ["playwright"], "Cypress": ["cypress"], "Selenium": ["selenium"],
    "TDD": ["tdd", "test-driven development", "test driven development"],
    "Postman": ["postman"], "Jira": ["jira"], "Confluence": ["confluence"], "Figma": ["figma"],
    "Cybersecurity": ["cybersecurity", "information security", "infosec"],
    "DevOps": ["devops"], "System Design": ["system design"], "Data Structures": ["data structures", "algorithms"],
}

# Short names that collide with common lowercase words (e.g. "go", "c", "r").
_CASE_SENSITIVE_NAMES = {"C", "Go", "R"}

SOFT_SKILLS = {
    "Communication": ["communication", "communicate", "communicator"],
    "Teamwork": ["teamwork", "team player", "collaboration", "collaborate", "collaborative"],
    "Leadership": ["leadership", "led", "mentoring", "mentor", "team lead", "tech lead"],
    "Problem Solving": ["problem solving", "problem-solving", "troubleshooting", "analytical"],
    "Adaptability": ["adaptability", "adaptable", "fast-paced", "adapt quickly", "ambiguity"],
    "Time Management": ["time management", "prioritization", "prioritisation", "deadlines"],
    "Critical Thinking": ["critical thinking"],
    "Creativity": ["creativity", "creative", "innovative", "innovation"],
    "Ownership": ["ownership", "self-starter", "proactive", "initiative"],
    "Stakeholder Management": ["stakeholder", "stakeholders", "cross-functional"],
}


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


def find_skills(text: str, kind: str = "hard") -> set:
    table = _HARD if kind == "hard" else _SOFT
    return {name for name, pats in table.items() if any(p.search(text) for p in pats)}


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
