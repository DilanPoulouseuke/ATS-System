"""Optional AI-powered Automatic resume editing (Gemini default + OpenAI-compatible endpoint).

100% opt-in: reads credentials strictly from environment variables / local `.env`.
When no provider is configured, the app stays fully offline with deterministic editing.
"""
from __future__ import annotations

import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

from .scoring import extract_sections
from .suggestions import BULLET_RE

DEFAULT_GEMINI_MODEL = "gemini-3.5-flash-lite"
DEFAULT_GEMINI_FALLBACKS = ("gemini-3.1-flash-lite", "gemini-4-hydrogen")
DEFAULT_OPENAI_MODEL = "gpt-4o-mini"
DEFAULT_OPENAI_BASE_URL = "https://api.openai.com/v1"
_ENV_LOADED = False
_PROJECT_ENV_PATH = Path(__file__).resolve().parent.parent / ".env"
_GEMINI_CLIENT_CACHE: dict[tuple[str, int], object] = {}

_PLAN_SCHEMA = {
    "type": "object",
    "properties": {
        "skill_placements": {
            "type": "array",
            "description": "Best detected Skills subheading key for each confirmed missing skill.",
            "items": {
                "type": "object",
                "properties": {
                    "skill": {"type": "string"},
                    "target_key": {"type": "string"},
                    "reason": {"type": "string"},
                },
                "required": ["skill", "target_key", "reason"],
            },
        },
        "bullet_rewrites": {
            "type": "array",
            "description": "Factual ATS-focused rewrites of existing resume bullets only.",
            "items": {
                "type": "object",
                "properties": {
                    "original": {"type": "string"},
                    "replacement": {"type": "string"},
                    "reason": {"type": "string"},
                },
                "required": ["original", "replacement", "reason"],
            },
        },
        "summary_note": {
            "type": "string",
            "description": "Short 1-2 sentence overview of the edits made.",
        },
    },
    "required": ["skill_placements", "bullet_rewrites", "summary_note"],
}

_SYSTEM_INSTRUCTION = """You are a careful, factual ATS resume editor.
Rules (mandatory):
1. NEVER fabricate employers, job titles, dates, degrees, certifications, numbers, or metrics.
2. Only assign each provided missing skill to one of the EXACT provided `target_key` values under the Skills section. Never invent new subheadings and never target Education, Projects, Experience, or Certifications.
3. Only rewrite bullet lines that appear verbatim in `candidate_bullets`. Keep each `original` string copied EXACTLY character-for-character from `candidate_bullets` (without adding a leading bullet symbol).
4. Make rewrites crisp, ATS-friendly, and action-verb-led. Preserve every real number/fact from the original bullet. You may naturally weave relevant job-description keywords or missing soft skills ONLY where truthfully supported by that bullet's existing work.
5. Keep each rewritten bullet concise (ideally similar length or shorter than the original) so it fits cleanly when exported back to PDF/DOCX.
6. Skip bullets that are already strong and well-quantified.
7. Return strictly valid JSON matching the requested schema."""


class AIEditorError(RuntimeError):
    """User-facing error raised when Automatic AI editing cannot complete."""

    def __init__(self, message: str, status_code: int = 502):
        super().__init__(message)
        self.status_code = status_code


def load_local_env(force: bool = False) -> None:
    """Load key=value pairs from project-root `.env` into os.environ without overriding existing vars."""
    global _ENV_LOADED
    if _ENV_LOADED and not force:
        return
    _ENV_LOADED = True
    path = _PROJECT_ENV_PATH
    if not path.exists():
        return
    try:
        for raw_line in path.read_text(encoding="utf-8", errors="ignore").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            if line.startswith("export "):
                line = line[len("export "):].strip()
            key, val = line.split("=", 1)
            key = key.strip()
            val = val.strip()
            if not key or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", key):
                continue
            if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
                val = val[1:-1]
            os.environ.setdefault(key, val)
    except OSError:
        return


def _is_local_url(url: str) -> bool:
    try:
        host = (urllib.parse.urlparse(url).hostname or "").lower()
    except ValueError:
        return False
    return host in ("localhost", "127.0.0.1", "::1")


def _resolve_config() -> dict:
    load_local_env()
    pref = (os.environ.get("ATS_AI_PROVIDER") or "auto").strip().lower()
    gemini_key = (os.environ.get("GEMINI_API_KEY") or "").strip()
    gemini_model = (os.environ.get("GEMINI_MODEL") or DEFAULT_GEMINI_MODEL).strip() or DEFAULT_GEMINI_MODEL
    openai_base = (os.environ.get("OPENAI_BASE_URL") or "").strip().rstrip("/")
    openai_key = (os.environ.get("OPENAI_API_KEY") or "").strip()
    openai_model = (os.environ.get("OPENAI_MODEL") or DEFAULT_OPENAI_MODEL).strip() or DEFAULT_OPENAI_MODEL

    if pref in ("off", "none", "disabled", "0", "false"):
        return {
            "available": False,
            "provider": None,
            "model": None,
            "base_url": None,
            "api_key": None,
            "label": "Offline mode",
            "reason": "Automatic AI mode is disabled (ATS_AI_PROVIDER=off).",
        }

    def _gemini_cfg():
        if not gemini_key:
            return None
        return {
            "available": True,
            "provider": "gemini",
            "model": gemini_model,
            "base_url": None,
            "api_key": gemini_key,
            "label": f"Gemini · {gemini_model}",
            "reason": None,
        }

    def _openai_cfg():
        effective_base = openai_base or DEFAULT_OPENAI_BASE_URL
        if not openai_key and not (openai_base and _is_local_url(openai_base)):
            return None
        parsed = urllib.parse.urlparse(effective_base)
        if parsed.scheme not in ("http", "https") or not parsed.netloc:
            return {
                "available": False,
                "provider": "openai",
                "model": openai_model,
                "base_url": effective_base,
                "api_key": None,
                "label": "OpenAI-compatible (misconfigured)",
                "reason": "OPENAI_BASE_URL must start with http:// or https://.",
            }
        return {
            "available": True,
            "provider": "openai",
            "model": openai_model,
            "base_url": effective_base,
            "api_key": openai_key or None,
            "label": f"OpenAI-compatible · {openai_model}",
            "reason": None,
        }

    if pref == "gemini":
        return _gemini_cfg() or {
            "available": False,
            "provider": None,
            "model": None,
            "base_url": None,
            "api_key": None,
            "label": "Offline mode",
            "reason": "Set GEMINI_API_KEY in your environment or .env file to enable Gemini.",
        }
    if pref in ("openai", "openai-compatible", "custom"):
        return _openai_cfg() or {
            "available": False,
            "provider": None,
            "model": None,
            "base_url": None,
            "api_key": None,
            "label": "Offline mode",
            "reason": "Set OPENAI_API_KEY (or a local OPENAI_BASE_URL) in .env to enable the custom endpoint.",
        }

    # auto: prefer Gemini, fall back to OpenAI-compatible if configured.
    chosen = _gemini_cfg() or _openai_cfg()
    if chosen:
        return chosen
    return {
        "available": False,
        "provider": None,
        "model": None,
        "base_url": None,
        "api_key": None,
        "label": "Offline mode",
        "reason": "No API key configured. Add GEMINI_API_KEY (or OPENAI_BASE_URL/OPENAI_API_KEY) to .env to enable Automatic AI editing.",
    }


def get_ai_status() -> dict:
    """Return non-sensitive availability info for UI & API endpoints (never exposes keys)."""
    cfg = _resolve_config()
    return {
        "available": bool(cfg["available"]),
        "provider": cfg["provider"],
        "model": cfg["model"],
        "label": cfg["label"],
        "reason": cfg["reason"],
    }


def extract_candidate_bullets(resume_text: str, max_bullets: int = 18) -> list[str]:
    """Collect real Experience/Project bullet lines (without leading bullet glyphs) safe for rewriting."""
    sections = extract_sections(resume_text or "")
    target_text = "\n".join(
        sections.get(name, "") for name in ("experience", "projects")
    ).strip()
    if not target_text:
        target_text = resume_text or ""

    seen, bullets = set(), []
    for raw_line in target_text.splitlines():
        m = BULLET_RE.match(raw_line)
        if not m:
            continue
        inner = m.group(1).strip()
        if len(inner.split()) < 4 or inner in seen:
            continue
        seen.add(inner)
        bullets.append(inner)
        if len(bullets) >= max_bullets:
            break
    return bullets


def _strip_json_fences(raw_text: str) -> str:
    txt = (raw_text or "").strip()
    if txt.startswith("```"):
        txt = re.sub(r"^```(?:json)?\s*", "", txt, flags=re.I)
        txt = re.sub(r"\s*```$", "", txt)
    return txt.strip()


def _gemini_model_candidates(primary: str) -> list[str]:
    raw_fb = (os.environ.get("GEMINI_FALLBACK_MODELS") or "").strip()
    extras = (
        [m.strip() for m in raw_fb.split(",") if m.strip()]
        if raw_fb
        else list(DEFAULT_GEMINI_FALLBACKS)
    )
    return list(dict.fromkeys([primary, *extras]))


def _is_connection_error(exc: Exception) -> bool:
    msg = f"{type(exc).__name__} {exc}".lower()
    return any(
        tok in msg
        for tok in (
            "server disconnected",
            "remoteprotocol",
            "connection reset",
            "connection closed",
            "connection aborted",
            "broken pipe",
            "unexpected eof",
            "readerror",
            "connecterror",
            "protocol error",
            "timed out",
            "timeout",
        )
    )


def _is_transient_gemini_error(exc: Exception) -> bool:
    if _is_connection_error(exc):
        return True
    msg = str(exc).lower()
    return any(
        tok in msg
        for tok in (
            "503",
            "429",
            "service_unavailable",
            "unavailable",
            "high demand",
            "overloaded",
            "temporarily",
            "resource_exhausted",
            "rate limit",
        )
    )


def _get_gemini_client(genai_mod, api_key: str):
    """Reuse genai.Client per (api_key, Client class) to keep HTTP/TLS connections warm."""
    cache_key = (api_key, id(genai_mod.Client))
    client = _GEMINI_CLIENT_CACHE.get(cache_key)
    if client is None:
        client = genai_mod.Client(api_key=api_key)
        _GEMINI_CLIENT_CACHE[cache_key] = client
    return client


def _drop_gemini_client(genai_mod, api_key: str) -> None:
    """Evict a stale cached client (e.g. after an idle keep-alive socket disconnect)."""
    cache_key = (api_key, id(genai_mod.Client))
    stale = _GEMINI_CLIENT_CACHE.pop(cache_key, None)
    if stale is not None and hasattr(stale, "close"):
        try:
            stale.close()
        except Exception:
            pass


def _call_gemini(cfg: dict, prompt: str) -> tuple[dict, str, list[str]]:
    return _call_structured(cfg, _SYSTEM_INSTRUCTION, prompt, _PLAN_SCHEMA)


def _post_openai_json(url: str, payload: dict, api_key: str | None) -> dict:
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=data, headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=60) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def _call_openai_compatible(cfg: dict, prompt: str) -> dict:
    endpoint = f"{cfg['base_url']}/chat/completions"
    base_payload = {
        "model": cfg["model"],
        "temperature": 0.2,
        "messages": [
            {"role": "system", "content": _SYSTEM_INSTRUCTION},
            {"role": "user", "content": prompt + "\n\nRespond with ONLY valid JSON matching the schema."},
        ],
        "response_format": {"type": "json_object"},
    }
    try:
        try:
            body = _post_openai_json(endpoint, base_payload, cfg["api_key"])
        except urllib.error.HTTPError as http_err:
            # Some local/custom OpenAI-compatible servers reject response_format="json_object".
            if http_err.code == 400:
                retry_payload = dict(base_payload)
                retry_payload.pop("response_format", None)
                body = _post_openai_json(endpoint, retry_payload, cfg["api_key"])
            else:
                detail = ""
                try:
                    detail = http_err.read().decode("utf-8", errors="ignore")[:240]
                except Exception:
                    pass
                raise AIEditorError(
                    f"Custom AI endpoint returned HTTP {http_err.code}{(': ' + detail) if detail else ''}.",
                    status_code=502,
                ) from http_err
    except AIEditorError:
        raise
    except urllib.error.URLError as exc:
        raise AIEditorError(f"Could not reach custom AI endpoint: {exc.reason}", status_code=502) from exc
    except Exception as exc:
        raise AIEditorError(f"Custom AI endpoint request failed: {exc}", status_code=502) from exc

    try:
        content = body["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError) as exc:
        raise AIEditorError("Custom AI endpoint returned an unexpected response format.", status_code=502) from exc
    if isinstance(content, list):
        content = "".join(part.get("text", "") for part in content if isinstance(part, dict))
    raw_text = _strip_json_fences(str(content or ""))
    if not raw_text:
        raise AIEditorError("Custom AI endpoint returned an empty response.", status_code=502)
    try:
        return json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise AIEditorError("Custom AI endpoint did not return valid JSON.", status_code=502) from exc


def _norm_ws(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def _validate_plan(
    raw: dict,
    *,
    allowed_skills: list[str],
    valid_target_keys: set[str],
    candidate_bullets: list[str],
    provider: str,
    model: str,
) -> dict:
    """Strictly validate AI output so it can never target Education or invent bullets/skills."""
    warnings: list[str] = []
    allowed_skill_map = {s.lower(): s for s in allowed_skills}
    bullet_map = {_norm_ws(b): b for b in candidate_bullets}

    placements: dict[str, str] = {}
    placement_reasons: dict[str, str] = {}
    for item in (raw.get("skill_placements") or []):
        if not isinstance(item, dict):
            continue
        sk_raw = str(item.get("skill") or "").strip()
        canon = allowed_skill_map.get(sk_raw.lower())
        tkey = str(item.get("target_key") or "").strip()
        if not canon or tkey not in valid_target_keys:
            continue
        placements[canon] = tkey
        reason = _norm_ws(str(item.get("reason") or ""))[:140]
        if reason:
            placement_reasons[canon] = reason

    rewrites: list[dict] = []
    seen_orig = set()
    for item in (raw.get("bullet_rewrites") or []):
        if not isinstance(item, dict):
            continue
        orig_raw = str(item.get("original") or "").strip()
        # Strip accidental leading bullet glyph if the model echoed one.
        orig_match = BULLET_RE.match(orig_raw)
        orig_clean = orig_match.group(1).strip() if orig_match else orig_raw
        canon_orig = bullet_map.get(_norm_ws(orig_clean))
        if not canon_orig or canon_orig in seen_orig:
            continue
        repl_raw = str(item.get("replacement") or "").strip()
        repl_match = BULLET_RE.match(repl_raw)
        repl_clean = (repl_match.group(1).strip() if repl_match else repl_raw).strip()
        if not repl_clean or _norm_ws(repl_clean) == _norm_ws(canon_orig):
            continue
        if len(repl_clean) > max(int(len(canon_orig) * 1.65), len(canon_orig) + 65):
            warnings.append(f"Skipped an overly long rewrite for: {canon_orig[:48]}…")
            continue
        reason = _norm_ws(str(item.get("reason") or ""))[:160]
        rewrites.append({
            "original": canon_orig,
            "replacement": repl_clean,
            "reason": reason or "Tightened phrasing for ATS clarity.",
        })
        seen_orig.add(canon_orig)
        if len(rewrites) >= 12:
            break

    summary_note = _norm_ws(str(raw.get("summary_note") or ""))[:260]
    if not summary_note:
        summary_note = (
            f"Placed {len(placements)} skill(s) and suggested {len(rewrites)} bullet rewrite(s)."
        )

    return {
        "provider": provider,
        "model": model,
        "skill_placements": placements,
        "placement_reasons": placement_reasons,
        "bullet_rewrites": rewrites,
        "summary_note": summary_note,
        "warnings": warnings,
    }


def generate_auto_edit_plan(
    *,
    resume_text: str,
    job_text: str,
    structure: dict,
    selected_skills: list[str],
    missing_soft_skills: list[str] | None = None,
    missing_keywords: list[str] | None = None,
) -> dict:
    """Call the configured AI provider and return a validated, reviewable edit plan."""
    cfg = _resolve_config()
    if not cfg["available"]:
        raise AIEditorError(cfg["reason"] or "Automatic AI mode is not configured.", status_code=503)

    groups = structure.get("skills_groups") or []
    skills_targets = [
        {
            "target_key": g["key"],
            "label": g.get("display_label") or g.get("label") or structure.get("heading_label") or "Skills",
            "existing_items": (g.get("items") or g.get("full_text") or "")[:240],
        }
        for g in groups
    ]
    valid_target_keys = {g["key"] for g in groups}
    if not valid_target_keys:
        valid_target_keys.add("__label__")

    candidate_bullets = extract_candidate_bullets(resume_text)
    clean_skills = list(dict.fromkeys(s.strip() for s in (selected_skills or []) if s and s.strip()))

    if not clean_skills and not candidate_bullets:
        raise AIEditorError(
            "No missing skills selected and no bullet points found to rewrite.",
            status_code=400,
        )

    request_data = {
        "confirmed_missing_skills_to_place": clean_skills,
        "allowed_skill_targets": skills_targets,
        "missing_soft_skills_context_only": list(missing_soft_skills or [])[:10],
        "missing_jd_keywords_context_only": list(missing_keywords or [])[:12],
        "candidate_bullets": candidate_bullets,
        "job_description_excerpt": (job_text or "")[:2400],
        "resume_excerpt": (resume_text or "")[:3200],
    }
    prompt = (
        "Analyze the structured data below and return a JSON edit plan with:\n"
        "- `skill_placements`: place each skill in `confirmed_missing_skills_to_place` into its best `target_key` from `allowed_skill_targets`.\n"
        "- `bullet_rewrites`: rewrite weak/unfocused bullets from `candidate_bullets` (copy `original` verbatim) to be concise, action-verb-led, and aligned to the JD without inventing any facts or numbers.\n"
        "- `summary_note`: 1-2 sentence summary of changes.\n\n"
        + json.dumps(request_data, ensure_ascii=False, separators=(",", ":"))
    )

    used_model = cfg["model"]
    fallback_notes: list[str] = []
    if cfg["provider"] == "gemini":
        raw, used_model, fallback_notes = _call_gemini(cfg, prompt)
    else:
        raw = _call_openai_compatible(cfg, prompt)

    plan = _validate_plan(
        raw,
        allowed_skills=clean_skills,
        valid_target_keys=valid_target_keys,
        candidate_bullets=candidate_bullets,
        provider=cfg["provider"],
        model=used_model,
    )
    if fallback_notes:
        plan["warnings"] = fallback_notes + plan["warnings"]
    return plan


_SUMMARY_SCHEMA = {
    "type": "object",
    "properties": {
        "suggested_summary": {"type": "string"},
        "reason": {"type": "string"},
        "keywords_woven": {
            "type": "array",
            "items": {"type": "string"},
        },
    },
    "required": ["suggested_summary", "reason", "keywords_woven"],
}

_SUMMARY_SYSTEM = """You are a factual ATS resume editor.
Rewrite (or concisely draft if absent) a 2-3 sentence Professional Summary tailored to the job description.
Rules (mandatory):
1. NEVER invent employers, degrees, dates, years of experience, metrics, or unverified skills.
2. Use only facts, tools, and strengths actually present in the resume excerpt.
3. Keep it crisp, natural, and under 65 words. No buzzword fluff, no first-person pronouns ("I", "my").
4. Return strictly valid JSON matching the schema."""

_GAP_COACH_SCHEMA = {
    "type": "object",
    "properties": {
        "overview": {"type": "string"},
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "term": {"type": "string"},
                    "status": {
                        "type": "string",
                        "enum": ["phrased_differently", "truly_missing", "nice_to_have"],
                    },
                    "explanation": {"type": "string"},
                    "bullet_idea": {"type": "string"},
                },
                "required": ["term", "status", "explanation", "bullet_idea"],
            },
        },
    },
    "required": ["overview", "items"],
}

_GAP_COACH_SYSTEM = """You are a practical, honest ATS career coach.
For each missing skill/keyword provided, compare it carefully against the resume excerpt and classify it as:
- `phrased_differently`: the candidate already demonstrates the concept under different wording in the resume.
- `truly_missing`: core requirement not evidenced in the resume (do NOT tell the candidate to lie or add it if untrue).
- `nice_to_have`: helpful or secondary term.
Give a concise 1-sentence `explanation` and a short truthful `bullet_idea` (or a learning/framing suggestion if truly missing).
Return strictly valid JSON matching the schema."""


def _call_structured(cfg: dict, system_instruction: str, prompt: str, schema: dict) -> tuple[dict, str, list[str]]:
    """Call Gemini (with retry + fallback models) or OpenAI-compatible endpoint with a custom JSON schema."""
    if cfg["provider"] == "gemini":
        try:
            from google import genai
        except ImportError as exc:
            raise AIEditorError(
                "GEMINI_API_KEY is set, but google-genai is not installed. Run: pip install -U google-genai",
                status_code=503,
            ) from exc

        client = _get_gemini_client(genai, cfg["api_key"])
        candidates = _gemini_model_candidates(cfg["model"])
        last_exc = None
        used_model = cfg["model"]
        raw_text = ""
        notes: list[str] = []
        reset_done = False
        for idx, model_name in enumerate(candidates):
            # Fail over immediately on 503/429; reconnect once if an idle keep-alive socket dropped.
            attempts = 2 if (idx == 0 or len(candidates) == 1) else 1
            for attempt in range(attempts):
                try:
                    interaction = client.interactions.create(
                        model=model_name,
                        system_instruction=system_instruction,
                        input=prompt,
                        store=False,
                        response_format={
                            "type": "text",
                            "mime_type": "application/json",
                            "schema": schema,
                        },
                    )
                    raw_text = _strip_json_fences(interaction.output_text or "")
                    used_model = model_name
                    if idx > 0:
                        notes.append(f"Used fallback model {model_name} because {cfg['model']} was temporarily busy.")
                    last_exc = None
                    break
                except Exception as exc:
                    last_exc = exc
                    if not _is_transient_gemini_error(exc):
                        raise AIEditorError(f"Gemini API request failed: {exc}", status_code=502) from exc
                    if _is_connection_error(exc) and not reset_done and attempt + 1 < attempts:
                        reset_done = True
                        _drop_gemini_client(genai, cfg["api_key"])
                        client = _get_gemini_client(genai, cfg["api_key"])
                        continue
                    if _is_connection_error(exc):
                        _drop_gemini_client(genai, cfg["api_key"])
                        client = _get_gemini_client(genai, cfg["api_key"])
                    # Capacity 503/429 -> skip straight to the next fallback model.
                    if len(candidates) > 1 and not _is_connection_error(exc):
                        break
                    if attempt + 1 < attempts:
                        time.sleep(0.3)
            if last_exc is None:
                break
        if last_exc is not None:
            if _is_transient_gemini_error(last_exc):
                raise AIEditorError(
                    f"Gemini is temporarily overloaded across {', '.join(candidates)}. "
                    "Please wait a moment and try again, or set GEMINI_MODEL in .env.",
                    status_code=503,
                ) from last_exc
            raise AIEditorError(f"Gemini API request failed: {last_exc}", status_code=502) from last_exc
        if not raw_text:
            raise AIEditorError("Gemini returned an empty response. Please try again.", status_code=502)
        try:
            return json.loads(raw_text), used_model, notes
        except json.JSONDecodeError as exc:
            raise AIEditorError("Gemini returned malformed JSON. Please try again.", status_code=502) from exc

    # OpenAI-compatible fallback
    endpoint = f"{cfg['base_url']}/chat/completions"
    base_payload = {
        "model": cfg["model"],
        "temperature": 0.2,
        "messages": [
            {"role": "system", "content": system_instruction},
            {"role": "user", "content": prompt + "\n\nRespond with ONLY valid JSON matching the schema."},
        ],
        "response_format": {"type": "json_object"},
    }
    try:
        try:
            body = _post_openai_json(endpoint, base_payload, cfg["api_key"])
        except urllib.error.HTTPError as http_err:
            if http_err.code == 400:
                retry = dict(base_payload)
                retry.pop("response_format", None)
                body = _post_openai_json(endpoint, retry, cfg["api_key"])
            else:
                raise AIEditorError(f"Custom AI endpoint returned HTTP {http_err.code}.", status_code=502) from http_err
        content = body["choices"][0]["message"]["content"]
        if isinstance(content, list):
            content = "".join(part.get("text", "") for part in content if isinstance(part, dict))
        return json.loads(_strip_json_fences(str(content or ""))), cfg["model"], []
    except AIEditorError:
        raise
    except Exception as exc:
        raise AIEditorError(f"Custom AI endpoint request failed: {exc}", status_code=502) from exc


def extract_summary_text(resume_text: str) -> str:
    """Return the existing Summary / Objective / Profile body text, or '' if absent."""
    return (extract_sections(resume_text or "").get("summary") or "").strip()


def generate_summary_rewrite(*, resume_text: str, job_text: str) -> dict:
    """Tailor an existing Summary/Objective to the target JD (or draft one strictly from resume facts)."""
    cfg = _resolve_config()
    if not cfg["available"]:
        raise AIEditorError(cfg["reason"] or "Automatic AI mode is not configured.", status_code=503)

    original = extract_summary_text(resume_text)
    payload = {
        "existing_summary": original[:1200] if original else "",
        "resume_excerpt": (resume_text or "")[:4500],
        "job_description_excerpt": (job_text or "")[:3000],
    }
    prompt = (
        "Tailor the candidate's professional summary for the job description below using ONLY factual details from the resume.\n\n"
        + json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    )
    raw, used_model, notes = _call_structured(cfg, _SUMMARY_SYSTEM, prompt, _SUMMARY_SCHEMA)
    suggested = _norm_ws(str(raw.get("suggested_summary") or ""))[:650]
    if not suggested:
        raise AIEditorError("AI did not return a summary suggestion. Please try again.", status_code=502)
    woven = [
        _norm_ws(str(k))[:40]
        for k in (raw.get("keywords_woven") or [])
        if str(k).strip()
    ][:10]
    return {
        "provider": cfg["provider"],
        "model": used_model,
        "has_original": bool(original),
        "original_summary": original,
        "suggested_summary": suggested,
        "reason": _norm_ws(str(raw.get("reason") or ""))[:220] or "Aligned summary wording with the target role.",
        "keywords_woven": woven,
        "warnings": notes,
    }


def generate_gap_coaching(
    *,
    resume_text: str,
    job_text: str,
    missing_hard: list[str] | None = None,
    missing_soft: list[str] | None = None,
    missing_keywords: list[str] | None = None,
) -> dict:
    """Classify missing skills/keywords as phrased differently vs truly missing vs nice to have."""
    cfg = _resolve_config()
    if not cfg["available"]:
        raise AIEditorError(cfg["reason"] or "Automatic AI mode is not configured.", status_code=503)

    hard = list(dict.fromkeys(s.strip() for s in (missing_hard or []) if s and s.strip()))[:10]
    soft = list(dict.fromkeys(s.strip() for s in (missing_soft or []) if s and s.strip()))[:6]
    kws = list(dict.fromkeys(s.strip() for s in (missing_keywords or []) if s and s.strip()))[:10]
    if not (hard or soft or kws):
        return {
            "provider": cfg["provider"],
            "model": cfg["model"],
            "overview": "No missing skills or keywords were detected to coach.",
            "items": [],
            "warnings": [],
        }

    term_category: dict[str, tuple[str, str]] = {}
    for t in hard:
        term_category[t.lower()] = (t, "hard")
    for t in soft:
        term_category.setdefault(t.lower(), (t, "soft"))
    for t in kws:
        term_category.setdefault(t.lower(), (t, "keyword"))

    payload = {
        "missing_hard_skills": hard,
        "missing_soft_skills": soft,
        "missing_jd_keywords": kws,
        "resume_excerpt": (resume_text or "")[:4500],
        "job_description_excerpt": (job_text or "")[:2800],
    }
    prompt = (
        "Review each missing item against the resume and classify it as `phrased_differently`, `truly_missing`, or `nice_to_have`. "
        "Copy each `term` exactly from the provided missing lists.\n\n"
        + json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    )
    raw, used_model, notes = _call_structured(cfg, _GAP_COACH_SYSTEM, prompt, _GAP_COACH_SCHEMA)

    valid_statuses = {"phrased_differently", "truly_missing", "nice_to_have"}
    items = []
    seen = set()
    for entry in (raw.get("items") or []):
        if not isinstance(entry, dict):
            continue
        t_raw = str(entry.get("term") or "").strip().lower()
        match = term_category.get(t_raw)
        if not match or t_raw in seen:
            continue
        canon, cat = match
        status = str(entry.get("status") or "truly_missing").strip().lower()
        if status not in valid_statuses:
            status = "truly_missing"
        seen.add(t_raw)
        items.append({
            "term": canon,
            "category": cat,
            "status": status,
            "explanation": _norm_ws(str(entry.get("explanation") or ""))[:240],
            "bullet_idea": _norm_ws(str(entry.get("bullet_idea") or ""))[:260],
        })
        if len(items) >= 18:
            break

    return {
        "provider": cfg["provider"],
        "model": used_model,
        "overview": _norm_ws(str(raw.get("overview") or ""))[:300] or f"Reviewed {len(items)} gap item(s) against your resume.",
        "items": items,
        "warnings": notes,
    }
