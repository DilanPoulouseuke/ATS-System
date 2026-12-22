FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PORT=5000

WORKDIR /app

# Install metric-compatible fonts (Latin Modern for LaTeX resumes, Liberation, Carlito/Caladea for Calibri/Cambria)
RUN apt-get update && apt-get install -y --no-install-recommends \
    fonts-lmodern fonts-liberation2 fonts-crosextra-carlito fonts-crosextra-caladea \
    && rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py Procfile ./
COPY ats_core/ ats_core/
COPY templates/ templates/
COPY static/ static/

EXPOSE 5000

CMD ["sh", "-c", "gunicorn app:app --bind 0.0.0.0:${PORT} --workers 1 --threads 4 --timeout 120"]
