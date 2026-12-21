"""Tailor uploaded resumes in place while preserving their original formats."""
import os
import re
from copy import deepcopy
from functools import lru_cache
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph as DocxParagraph
import pymupdf

from .scoring import SECTION_ALIASES, extract_sections
from .structure import (
    group_skills_by_target,
    is_hard_section_boundary,
    is_non_skill_label,
    parse_resume_structure,
)
from .suggestions import BULLET_RE, rewrite_bullet


def _selected_skills(skills) -> list[str]:
    return list(dict.fromkeys(skill.strip() for skill in skills if skill and skill.strip()))


def _is_section_boundary(text: str) -> bool:
    return is_hard_section_boundary(text)


def _rewrite_bullet_line(text: str, allowed_map=None) -> str:
    match = BULLET_RE.match(text)
    if match:
        inner = match.group(1)
        if allowed_map is not None:
            rewritten = allowed_map.get(inner)
        else:
            rewritten = rewrite_bullet(inner)
        return text[:match.start(1)] + rewritten if rewritten else text
    stripped = text.strip()
    if allowed_map is not None:
        rewritten = allowed_map.get(stripped)
        if not rewritten:
            return text
        lead = text[:len(text) - len(text.lstrip())]
        trail = text[len(text.rstrip()):]
        return lead + rewritten + trail
    return rewrite_bullet(text) or text


def _rewrites_map(rewrites):
    if rewrites is None:
        return None
    return {old: new for old, new in rewrites}


def _replace_paragraph_prefix(paragraph, original: str, replacement: str) -> None:
    suffix_length = 0
    while (
        suffix_length < len(original)
        and suffix_length < len(replacement)
        and original[-suffix_length - 1] == replacement[-suffix_length - 1]
    ):
        suffix_length += 1

    original_prefix_length = len(original) - suffix_length
    replacement_prefix = replacement[:len(replacement) - suffix_length]
    remaining = original_prefix_length
    runs = paragraph.runs
    for run in runs:
        text = run.text
        if remaining > len(text):
            run.text = ""
            remaining -= len(text)
            continue
        run.text = replacement_prefix + text[remaining:]
        remaining = 0
        return

    if runs:
        runs[0].text = replacement_prefix
    else:
        paragraph.add_run(replacement_prefix)


_BOLD_HINTS = ("bold", "semibold", "demibold", "extrabold", "ultrabold", "heavy", "black", "medium")
_ITALIC_HINTS = ("italic", "oblique", "slant")


def _pdf_font_key(name: str) -> str:
    return "".join(char for char in (name or "").split("+")[-1].lower() if char.isalnum())


def _pdf_font_stem(name: str) -> str:
    """Normalize PDF font names like 'ABCDEF+TimesNewRomanPS-BoldMT' -> 'timesnewroman'."""
    raw = (name or "").split("+")[-1].lower()
    # Split on separators first so trailing style tokens don't mangle words like 'timesnewroman'.
    tokens = [t for t in re.split(r"[\s,_\-]+", raw) if t]
    cleaned = []
    drop_tokens = {
        "regular", "normal", "roman", "book", "text", "psmt", "mt", "ps",
        "extrabold", "ultrabold", "semibold", "demibold", "bolditalic",
        "boldoblique", "bold", "italic", "oblique", "light", "thin", "medium",
        "heavy", "black", "condensed", "narrow", "std", "pro", "webfont",
    }
    for tok in tokens:
        if tok in drop_tokens:
            continue
        tok = re.sub(r"(?:psmt|mt|ps)$", "", tok)
        if tok in drop_tokens or not tok:
            continue
        cleaned.append(tok)
    joined = "".join(cleaned) or "".join(ch for ch in raw if ch.isalnum())
    return re.sub(r"[^a-z0-9]", "", joined)


def _exact_base14_name(base_name: str, span: dict) -> str | None:
    """Return built-in base-14 code ONLY when the PDF literally uses a standard-14 font."""
    norm = _pdf_font_key(base_name)
    if norm in ("timesroman", "timesbold", "timesitalic", "timesbolditalic"):
        return _standard_font_name("times", span)
    if norm in ("helvetica", "helveticabold", "helveticaoblique", "helveticaboldoblique"):
        return _standard_font_name("helvetica", span)
    if norm in ("courier", "courierbold", "courieroblique", "courierboldoblique"):
        return _standard_font_name("courier", span)
    return None


def _measure_text(text: str, fontname: str, fontsize: float, font_obj=None) -> float:
    """Measure exact pixel width for built-in, embedded, or OS TTF/OTF fonts."""
    if font_obj is not None:
        try:
            return float(font_obj.text_length(text, fontsize=fontsize))
        except Exception:
            pass
    try:
        return float(pymupdf.get_text_length(text, fontname=fontname, fontsize=fontsize))
    except Exception:
        return float(pymupdf.get_text_length(text, fontname="helv", fontsize=fontsize))


def _span_is_bold(span: dict) -> bool:
    flags = int(span.get("flags", 0))
    if flags & 16:
        return True
    fk = _pdf_font_key(span.get("font", ""))
    return any(h in fk for h in _BOLD_HINTS)


def _span_is_italic(span: dict) -> bool:
    flags = int(span.get("flags", 0))
    if flags & 2:
        return True
    fk = _pdf_font_key(span.get("font", ""))
    return any(h in fk for h in _ITALIC_HINTS)


def _span_has_text(span: dict) -> bool:
    """True when span contains actual alphanumeric text (skips trailing spaces / separators)."""
    return any(ch.isalnum() for ch in (span.get("text") or ""))


def _pick_regular_span(spans: list[dict]) -> dict:
    """Pick the best content span for appended regular text (font, size, color)."""
    text_spans = [s for s in spans if _span_has_text(s)]
    pool = text_spans or [s for s in spans if (s.get("text") or "").strip()] or spans
    if not pool:
        return {}
    # Prefer the last non-bold text span (skips bold labels like "Languages:").
    return next((s for s in reversed(pool) if not _span_is_bold(s)), pool[-1])


def _pick_bold_span(spans: list[dict], fallback: dict | None = None) -> dict:
    text_spans = [s for s in spans if _span_has_text(s)]
    pool = text_spans or spans
    bold = next((s for s in pool if _span_is_bold(s)), None)
    if bold is not None:
        return bold
    return fallback if fallback is not None else (pool[0] if pool else {})


_SERIF_HINTS = (
    "times", "tiro", "georgia", "garamond", "cambria", "palatino",
    "minion", "merriweather", "lora", "baskerville", "century", "serif",
    # LaTeX / Overleaf / academic serif fonts (Computer Modern, Latin Modern, etc.)
    "cmr", "cmbx", "cmti", "cmsl", "cmcsc", "lmr", "lmbx", "lmti", "lmsl",
    "sfrm", "sfbx", "sfti", "sfsl", "ecrm", "ecbx", "ecti",
    "latinmodern", "computermodern", "cmuserif", "cmu", "charter",
    "libertine", "nimbusrom", "palladio", "paladio", "utopia", "fourier",
    "stix", "kpfonts", "ebgaramond", "sourceserif", "ptserif", "notoserif",
    "liberationserif", "dejavuserif", "texgyretermes", "texgyrepagella",
    "texgyreschola", "texgyrebonum", "cochineal", "crimson", "spectral",
    "bookman", "bodoni", "didot", "caslon", "sabon", "jenson", "fbb",
)
_MONO_HINTS = (
    "courier", "cour", "consolas", "monaco", "menlo", "firacode",
    "sourcecode", "dejavusansmono", "liberationmono", "inconsolata",
    "jetbrains", "cmtt", "lmtt", "sftt", "ectt", "mono",
)
_SANS_HINTS = (
    "helvetica", "arial", "helv", "calibri", "roboto", "inter", "lato",
    "opensans", "sourcesans", "segoe", "verdana", "tahoma", "ubuntu",
    "montserrat", "poppins", "notosans", "avenir", "proxima", "dejavusans",
    "liberationsans", "gillsans", "trebuchet", "cmss", "lmss", "sfss", "sans",
)


def _standard_font_name(base_name: str, span):
    flags = int(span.get("flags", 0))
    if any(h in base_name for h in _SERIF_HINTS):
        regular, bold, italic, bold_italic = "tiro", "tibo", "tiit", "tibi"
    elif any(h in base_name for h in _MONO_HINTS):
        regular, bold, italic, bold_italic = "cour", "cobo", "coit", "cobi"
    elif any(h in base_name for h in _SANS_HINTS):
        regular, bold, italic, bold_italic = "helv", "hebo", "heit", "hebi"
    elif flags & 8:  # PyMuPDF TEXT_FONT_MONOSPACED
        regular, bold, italic, bold_italic = "cour", "cobo", "coit", "cobi"
    elif flags & 4:  # PyMuPDF TEXT_FONT_SERIFED
        regular, bold, italic, bold_italic = "tiro", "tibo", "tiit", "tibi"
    else:
        regular, bold, italic, bold_italic = "helv", "hebo", "heit", "hebi"
    is_bold, is_italic = _span_is_bold(span), _span_is_italic(span)
    if is_bold and is_italic:
        return bold_italic
    if is_bold:
        return bold
    if is_italic:
        return italic
    return regular


# Common Windows/Linux font filename aliases (normalized stem -> filename prefixes).
_SYSTEM_FONT_ALIASES = {
    "timesnewroman": ("times", "timesnewroman", "liberationserif", "dejavuserif"),
    "times": ("times", "timesnewroman", "liberationserif"),
    "arial": ("arial", "liberationsans", "dejavusans"),
    "helvetica": ("arial", "helvetica", "liberationsans", "dejavusans"),
    "calibri": ("calibri", "carlito"),
    "cambria": ("cambria", "caladea"),
    "georgia": ("georgia",),
    "garamond": ("gara", "garamond", "ebgaramond"),
    "palatino": ("pala", "palatino"),
    "segoeui": ("segoeui", "segoe"),
    "verdana": ("verdana",),
    "tahoma": ("tahoma",),
    "trebuchet": ("trebuc", "trebuchet"),
    "consolas": ("consola", "consolas"),
    "couriernew": ("cour", "courier"),
    "courier": ("cour", "courier"),
    "roboto": ("roboto",),
    "opensans": ("opensans",),
    "lato": ("lato",),
    "inter": ("inter",),
    "sourcesans": ("sourcesans",),
    "ubuntu": ("ubuntu",),
    "montserrat": ("montserrat",),
    "poppins": ("poppins",),
    "notosans": ("notosans",),
    # LaTeX serif families -> Computer Modern Unicode if installed, else Times/Liberation Serif
    "cmr": ("cmunrm", "lmroman", "times", "liberationserif", "dejavuserif"),
    "lmr": ("lmroman", "cmunrm", "times", "liberationserif", "dejavuserif"),
    "sfrm": ("cmunrm", "lmroman", "times", "liberationserif", "dejavuserif"),
    "ecrm": ("cmunrm", "lmroman", "times", "liberationserif", "dejavuserif"),
    "latinmodern": ("lmroman", "cmunrm", "times", "liberationserif"),
    "computermodern": ("cmunrm", "lmroman", "times", "liberationserif"),
}


@lru_cache(maxsize=1)
def _index_system_fonts() -> list[tuple[str, str, bool, bool]]:
    """Index local OS .ttf/.otf files once: (stem_key, filepath, is_bold, is_italic)."""
    dirs = [
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
        Path("/usr/share/fonts"),
        Path("/usr/local/share/fonts"),
        Path("/Library/Fonts"),
        Path("/System/Library/Fonts"),
    ]
    found = []
    for d in dirs:
        if not d.exists():
            continue
        try:
            files = d.rglob("*.[to]tf")
        except OSError:
            continue
        for p in files:
            name_low = p.stem.lower()
            alnum = re.sub(r"[^a-z0-9]", "", name_low)
            is_bold = bool(
                any(h in name_low for h in ("bold", "bd", "heavy", "black", "semibold", "demibold"))
                and not name_low.endswith("bask")
            )
            # Handle common Windows short suffixes like arialbd, calibrib, timesbd, georgiaz.
            if not is_bold and alnum.endswith(("bd", "bi", "b", "z")) and len(alnum) >= 5:
                if alnum.endswith(("bd", "bi", "z")) or alnum in ("calibrib", "georgia b", "timesbd", "courbd", "verdanab", "tahomabd", "trebucbd", "segoeuib", "consolab"):
                    is_bold = True
            is_italic = bool(
                any(h in name_low for h in ("italic", "oblique", "slant"))
                or (alnum.endswith(("bi", "i", "z")) and len(alnum) >= 5)
            )
            stem = _pdf_font_stem(name_low)
            if stem.endswith("bd") or stem.endswith("bi"):
                stem = stem[:-2]
            elif stem.endswith(("b", "i", "z")) and stem in ("calibrib", "calibrii", "calibriz", "verdanab", "verdanai", "verdanaz", "tahomab", "segoeuib", "segoeuii", "segoeuiz", "georgiab", "georgiai", "georgiaz", "consolab", "consolai", "consolaz", "trebucb", "trebuci", "trebucit", "garab", "garai", "palab", "palai", "palabi"):
                stem = stem[:-1]
            # Normalize Windows short stems (times -> timesnewroman, cour -> couriernew, etc.)
            if stem == "consola":
                stem = "consolas"
            elif stem == "trebuc":
                stem = "trebuchet"
            elif stem == "gara":
                stem = "garamond"
            elif stem == "pala":
                stem = "palatino"
            found.append((stem, str(p), is_bold, is_italic))
    return found


def _find_system_font(source_name: str, is_bold: bool, is_italic: bool, sample_text: str = "") -> str | None:
    stem = _pdf_font_stem(source_name)
    if not stem:
        return None
    candidates_keys = [stem]
    for alias_key, targets in _SYSTEM_FONT_ALIASES.items():
        if stem == alias_key or alias_key in stem or stem in alias_key:
            candidates_keys.extend(targets)
    index = _index_system_fonts()
    ranked = []
    for fstem, path, fb, fi in index:
        if not fstem:
            continue
        exact_match = fstem == stem
        alias_match = any(fstem == k or fstem.startswith(k) for k in candidates_keys)
        if not (exact_match or alias_match):
            continue
        # Score exact family + exact bold/italic match highest.
        score = (10 if exact_match else 5)
        score += 4 if (fb == is_bold) else 0
        score += 4 if (fi == is_italic) else 0
        ranked.append((score, path))
    ranked.sort(key=lambda kv: -kv[0])
    for _, path in ranked[:6]:
        try:
            font = pymupdf.Font(fontfile=path)
            if not sample_text or all(ch.isspace() or font.has_glyph(ord(ch)) > 0 for ch in sample_text):
                return path
        except Exception:
            continue
    return None


def _font_supports_text(font_data: bytes, sample_text: str) -> bool:
    if not sample_text:
        return True
    try:
        font = pymupdf.Font(fontbuffer=font_data)
    except Exception:
        return False
    return all(ch.isspace() or font.has_glyph(ord(ch)) > 0 for ch in sample_text)


def _pdf_font_info(document, page, span, sample_text: str = "") -> tuple[str, bool, object, dict | None]:
    """Return (fontname, used_fallback, pymupdf_font_or_None, font_source_or_None).

    font_source carries fontfile/fontbuffer so fonts can be re-registered after apply_redactions(),
    which strips not-yet-used font entries from the page's /Resources/Font dict.
    """
    raw_font = span.get("font", "")
    source_name = _pdf_font_key(raw_font)
    source_stem = _pdf_font_stem(raw_font)
    is_bold = _span_is_bold(span)
    is_italic = _span_is_italic(span)
    matched_base = None

    # 1. Exact built-in standard-14 font (native, zero embedding overhead).
    b14 = _exact_base14_name(raw_font, span)
    if b14:
        return b14, False, None, None

    # 2. Exact embedded PDF font (matching normalized stem + style).
    for xref, _, _, basefont, _, _, _ in page.get_fonts(full=True):
        base_name = _pdf_font_key(basefont)
        base_stem = _pdf_font_stem(basefont)
        exact = source_name in (base_name, base_name.replace("regular", ""))
        stem_style = (
            bool(source_stem)
            and source_stem == base_stem
            and is_bold == any(h in base_name for h in _BOLD_HINTS)
            and is_italic == any(h in base_name for h in _ITALIC_HINTS)
        )
        if not (exact or stem_style):
            continue
        matched_base = base_name
        font_data = document.extract_font(xref)[3]
        if font_data and _font_supports_text(font_data, sample_text):
            fontname = f"resume_font_{xref}"
            try:
                fobj = pymupdf.Font(fontbuffer=font_data)
            except Exception:
                fobj = None
            return fontname, False, fobj, {"fontbuffer": font_data}
        if not font_data:
            b14_m = _exact_base14_name(basefont, span)
            if b14_m:
                return b14_m, False, None, None

    # 3. Matching installed OS TTF/OTF font (100% offline — Calibri, Roboto, Georgia, etc.).
    hint = matched_base or raw_font
    sys_path = _find_system_font(hint, is_bold, is_italic, sample_text=sample_text)
    if sys_path:
        safe_tag = re.sub(r"[^a-z0-9]", "", Path(sys_path).stem.lower())[:20]
        fontname = f"sys_{safe_tag}_{'b' if is_bold else 'r'}{'i' if is_italic else ''}"
        try:
            fobj = pymupdf.Font(fontfile=sys_path)
            return fontname, False, fobj, {"fontfile": sys_path}
        except Exception:
            pass

    # 4. Last resort: closest built-in base-14 font family (serif/sans/mono).
    return _standard_font_name(_pdf_font_key(hint), span), True, None, None


def _ensure_page_font(page, fontname: str, font_source: dict | None) -> None:
    """Register fontname on page right before drawing (safe after apply_redactions())."""
    if not font_source:
        return
    if "fontfile" in font_source:
        page.insert_font(fontname=fontname, fontfile=font_source["fontfile"])
    elif "fontbuffer" in font_source:
        page.insert_font(fontname=fontname, fontbuffer=font_source["fontbuffer"])


def _pdf_font(document, page, span, sample_text: str = ""):
    fontname, _, _, font_source = _pdf_font_info(document, page, span, sample_text=sample_text)
    _ensure_page_font(page, fontname, font_source)
    return fontname


def _pdf_color(span):
    value = int(span.get("color", 0))
    return (
        (value >> 16 & 255) / 255,
        (value >> 8 & 255) / 255,
        (value & 255) / 255,
    )


def _color_to_hex(rgb_tuple) -> str:
    r, g, b = (max(0, min(255, round(c * 255))) for c in rgb_tuple)
    return f"#{r:02X}{g:02X}{b:02X}"


def extract_style_profile(source: bytes, ext: str) -> dict:
    """Extract body font, size, body color, and heading/accent color from the source resume."""
    profile = {
        "body_font": "Calibri",
        "body_size": 10.5,
        "body_color": "#1C2230",
        "heading_color": "#1C2230",
        "accent_color": "#4F46E5",
    }
    ext = (ext or "").lower()
    if ext == ".pdf":
        try:
            doc = pymupdf.open(stream=source, filetype="pdf")
        except Exception:
            return profile
        try:
            font_counts: dict[str, int] = {}
            size_counts: dict[float, int] = {}
            body_colors: dict[str, int] = {}
            heading_colors: dict[str, int] = {}
            for page in doc:
                for block in page.get_text("dict")["blocks"]:
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            txt = (span.get("text") or "").strip()
                            if not txt or not _span_has_text(span):
                                continue
                            w = len(txt)
                            hex_c = _color_to_hex(_pdf_color(span))
                            sz = round(float(span.get("size", 10.5)) * 2) / 2
                            fname = (span.get("font") or "").split("+")[-1].split("-")[0].split(",")[0].strip()
                            if fname:
                                font_counts[fname] = font_counts.get(fname, 0) + w
                            size_counts[sz] = size_counts.get(sz, 0) + w
                            if _span_is_bold(span) or txt.isupper():
                                heading_colors[hex_c] = heading_colors.get(hex_c, 0) + w
                            else:
                                body_colors[hex_c] = body_colors.get(hex_c, 0) + w
            if font_counts:
                profile["body_font"] = max(font_counts.items(), key=lambda kv: kv[1])[0]
            if size_counts:
                profile["body_size"] = max(size_counts.items(), key=lambda kv: kv[1])[0]
            if body_colors:
                profile["body_color"] = max(body_colors.items(), key=lambda kv: kv[1])[0]
            if heading_colors:
                top_h = max(heading_colors.items(), key=lambda kv: kv[1])[0]
                profile["heading_color"] = top_h
                if top_h.upper() not in ("#000000", "#111111", "#222222", "#333333"):
                    profile["accent_color"] = top_h
                else:
                    profile["accent_color"] = profile["heading_color"]
        finally:
            doc.close()
    elif ext == ".docx":
        try:
            d = Document(BytesIO(source))
            for p in d.paragraphs:
                for run in p.runs:
                    if not (run.text or "").strip():
                        continue
                    if run.font.name:
                        profile["body_font"] = run.font.name
                    if run.font.size:
                        profile["body_size"] = round(run.font.size.pt, 1)
                    if run.font.color and run.font.color.rgb:
                        hc = f"#{run.font.color.rgb}"
                        if run.bold:
                            profile["heading_color"] = hc
                            profile["accent_color"] = hc
                        else:
                            profile["body_color"] = hc
                    if run.font.name and run.font.color and run.font.color.rgb:
                        break
        except Exception:
            pass
    return profile


def _sample_background_color(page, rect):
    """Find the fill color behind rect from vector drawings, defaulting to white."""
    center = pymupdf.Point((rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2)
    try:
        drawings = page.get_drawings()
    except Exception:
        return (1, 1, 1)
    for drawing in reversed(drawings):
        fill = drawing.get("fill")
        drect = drawing.get("rect")
        if fill and len(fill) == 3 and drect and pymupdf.Rect(drect).contains(center):
            return tuple(float(c) for c in fill)
    return (1, 1, 1)


def _is_tinted(color) -> bool:
    return any(c < 0.97 for c in color)


def _diff_prefix(original: str, replacement: str) -> tuple[str, str]:
    suffix_length = 0
    while (
        suffix_length < len(original)
        and suffix_length < len(replacement)
        and original[-suffix_length - 1] == replacement[-suffix_length - 1]
    ):
        suffix_length += 1
    return original[:len(original) - suffix_length], replacement[:len(replacement) - suffix_length]


def _copy_run_properties(target, source) -> None:
    if source and source._r.rPr is not None:
        target._r.insert(0, deepcopy(source._r.rPr))


def _normalize_pdf_text(text: str) -> str:
    return (
        text.replace("\u00a0", " ")
        .replace("\ufb01", "fi")
        .replace("\ufb02", "fl")
        .replace("\u2019", "'")
        .replace("\u2013", "-")
        .replace("\u2014", "-")
    )


def _skill_line_separator(existing_text: str) -> str:
    stripped = existing_text.rstrip()
    if stripped.endswith((",", ";", "|", "•", "·")):
        return " "
    if stripped.endswith("."):
        return ", "
    return ", "


def _wrap_tokens_to_lines(tokens: list[str], first_max_width: float, cont_max_width: float, fontname: str, fontsize: float, first_prefix: str = "", font_obj=None) -> list[str]:
    """Wrap comma-separated skill tokens cleanly across lines within pixel widths."""
    lines = []
    current = first_prefix
    limit = first_max_width
    for idx, token in enumerate(tokens):
        sep = "" if (current == "" or current.endswith((" ", ", ", ": "))) else ", "
        if current == first_prefix and first_prefix and not first_prefix.endswith((" ", ", ", ": ")):
            sep = ", "
        candidate = current + sep + token
        if idx > 0 and sep and _measure_text(candidate, fontname, fontsize, font_obj) > limit:
            lines.append(current.rstrip())
            current = token
            limit = cont_max_width
        else:
            if not current and _measure_text(token, fontname, fontsize, font_obj) > limit:
                lines.append(token)
                current = ""
                limit = cont_max_width
            else:
                current = candidate
    if current:
        lines.append(current)
    return lines


def _column_right_limit(page, line_box, baseline: float) -> float:
    """Detect the right edge of the current column (handles 2-column layouts)."""
    max_x = page.rect.width - 30
    for block in page.get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            for other in line.get("spans", []):
                other_box = pymupdf.Rect(other["bbox"])
                same_band = other_box.y0 - 4 <= baseline <= other_box.y1 + 4
                if same_band and other_box.x0 >= line_box.x1 + 8:
                    max_x = min(max_x, other_box.x0 - 8)
    return max_x


def _pick_docx_run(runs, prefer_bold: bool = False):
    """Pick a run containing actual alphanumeric text matching desired boldness."""
    alnum = [r for r in runs if any(ch.isalnum() for ch in (r.text or ""))]
    pool = alnum or [r for r in runs if (r.text or "").strip()] or runs
    if not pool:
        return None
    if prefer_bold:
        return next((r for r in pool if r.bold is True), None)
    return next((r for r in reversed(pool) if r.bold is not True), pool[-1])


def _append_skills_to_docx_paragraph(paragraph, skills: list[str]) -> None:
    """Append skills inline to an existing DOCX Skills paragraph, matching its regular run style."""
    runs = [r for r in paragraph.runs if r.text]
    regular_ref = _pick_docx_run(runs, prefer_bold=False)
    if runs and runs[-1].text.rstrip().endswith("."):
        runs[-1].text = runs[-1].text.rstrip()[:-1]
    sep = _skill_line_separator(paragraph.text)
    val_run = paragraph.add_run(sep + ", ".join(skills))
    _copy_run_properties(val_run, regular_ref)
    val_run.bold = False
    val_run.italic = bool(regular_ref and regular_ref.italic)


def add_skills_to_docx(
    source: bytes,
    skills,
    rewrites=None,
    skill_mode: str = "label",
    placements: dict | None = None,
) -> bytes:
    skills = _selected_skills(skills)
    allowed_map = _rewrites_map(rewrites)
    doc = Document(BytesIO(source))
    paragraphs = [
        DocxParagraph(element, doc)
        for element in doc._element.body.iter(qn("w:p"))
    ]

    for paragraph in paragraphs:
        original = paragraph.text
        improved = _rewrite_bullet_line(original, allowed_map)
        if improved != original:
            _replace_paragraph_prefix(paragraph, original, improved)

    if skills:
        heading_index = next(
            (i for i, paragraph in enumerate(paragraphs)
             if paragraph.text.strip().rstrip(":").lower() in SECTION_ALIASES["skills"]),
            None,
        )
        skill_text = ", ".join(skills)
        if heading_index is None:
            doc.add_heading("Skills", level=1)
            doc.add_paragraph(skill_text if skill_mode == "append" else f"Additional skills: {skill_text}")
        else:
            next_heading_index = next(
                (i for i in range(heading_index + 1, len(paragraphs))
                 if _is_section_boundary(paragraphs[i].text)),
                len(paragraphs),
            )
            section_paras = [
                paragraph for paragraph in paragraphs[heading_index + 1:next_heading_index]
                if paragraph.text.strip()
            ]
            # Parse structure strictly from this DOCX's own paragraphs so group indices align exactly.
            full_text = "\n".join(p.text for p in paragraphs)
            structure = parse_resume_structure(full_text)
            groups = structure.get("skills_groups") or []
            use_routing = bool(placements) or (skill_mode == "append" and bool(groups))

            def _insert_labeled_para(reference, label_txt: str | None, value_txt: str, content_pool):
                element = OxmlElement("w:p")
                reference._p.addnext(element)
                new_p = DocxParagraph(element, reference._parent)
                new_p.style = reference.style if content_pool else doc.styles["Normal"]
                for attribute in (
                    "alignment", "left_indent", "right_indent", "first_line_indent",
                    "space_before", "space_after", "line_spacing",
                ):
                    setattr(
                        new_p.paragraph_format,
                        attribute,
                        getattr(reference.paragraph_format, attribute),
                    )
                skill_runs = [run for item in content_pool for run in item.runs if run.text.strip()]
                bold_ref = _pick_docx_run(skill_runs, prefer_bold=True)
                reg_ref = _pick_docx_run(skill_runs, prefer_bold=False)
                if label_txt:
                    label_run = new_p.add_run(label_txt)
                    _copy_run_properties(label_run, bold_ref or reg_ref)
                    label_run.bold = True
                    val_run = new_p.add_run(" " + value_txt)
                    _copy_run_properties(val_run, reg_ref)
                    val_run.bold = False
                    val_run.italic = bool(reg_ref and reg_ref.italic)
                else:
                    val_run = new_p.add_run(value_txt)
                    _copy_run_properties(val_run, reg_ref)
                    val_run.bold = False
                    val_run.italic = bool(reg_ref and reg_ref.italic)
                return new_p

            if use_routing and skill_mode == "append":
                grouped = group_skills_by_target(structure, skills, overrides=placements)
                last_ref = section_paras[-1] if section_paras else paragraphs[heading_index]
                for target_key, group_skills in grouped.items():
                    if target_key.startswith("group:"):
                        g_idx = int(target_key.split(":", 1)[1])
                        target_group = groups[g_idx] if g_idx < len(groups) else None
                        if target_group and target_group["line_index"] < len(paragraphs):
                            target_p = paragraphs[target_group["line_index"]]
                            _append_skills_to_docx_paragraph(target_p, group_skills)
                            last_ref = target_p
                            continue
                    if target_key == "__label__":
                        last_ref = _insert_labeled_para(last_ref, "Additional skills:", ", ".join(group_skills), section_paras)
                    elif section_paras:
                        _append_skills_to_docx_paragraph(section_paras[-1], group_skills)
                    else:
                        last_ref = _insert_labeled_para(last_ref, None, ", ".join(group_skills), section_paras)
            elif skill_mode == "append" and section_paras:
                _append_skills_to_docx_paragraph(section_paras[-1], skills)
            else:
                reference = section_paras[-1] if section_paras else paragraphs[heading_index]
                if skill_mode == "append":
                    _insert_labeled_para(reference, None, skill_text, section_paras)
                else:
                    _insert_labeled_para(reference, "Additional skills:", skill_text, section_paras)

    output = BytesIO()
    doc.save(output)
    return output.getvalue()


def _locate_pdf_bullet_target(document, page, original: str, improved: str, dry_run: bool = False):
    """Locate a PDF bullet (single-span, multi-span line, or wrapped bullet prefix).

    Returns (plan_dict, error_message).
    """
    orig_prefix, repl_prefix = _diff_prefix(original, improved)
    blocks = page.get_text("dict")["blocks"]
    norm_original = _normalize_pdf_text(original)
    norm_prefix = _normalize_pdf_text(orig_prefix).strip()

    matches = page.search_for(original)
    style = None
    target_bounds = None
    replace_text = improved
    max_x = page.rect.width - 30
    multi_span_prefix = False

    if matches:
        bounds = pymupdf.Rect(matches[0])
        for match in matches[1:]:
            bounds |= match
        style = next(
            (span for block in blocks
             for line in block.get("lines", [])
             for span in line.get("spans", [])
             if original in span.get("text", "")),
            None,
        )
        if style:
            target_bounds = bounds

    # Fallback: match the changed prefix on line 1 (handles multi-span AND wrapped multi-line bullets).
    if not style and norm_prefix:
        orig_words = original.split()
        prefix_word_count = len(orig_prefix.strip().split())
        anchor_words = orig_words[:min(len(orig_words), max(prefix_word_count + 1, 2))]
        norm_anchor = _normalize_pdf_text(" ".join(anchor_words))
        for block in blocks:
            for line in block.get("lines", []):
                spans = line.get("spans", [])
                raw_line = "".join(s.get("text", "") for s in spans)
                norm_line = _normalize_pdf_text(raw_line)
                if norm_original not in norm_line and norm_anchor not in norm_line:
                    continue
                pos = norm_line.find(norm_prefix)
                if pos == -1:
                    continue
                cursor = 0
                for s in spans:
                    stext = _normalize_pdf_text(s.get("text", ""))
                    s_end = cursor + len(stext)
                    if cursor <= pos and pos + len(norm_prefix) <= s_end:
                        sbox = pymupdf.Rect(s["bbox"])
                        p_matches = page.search_for(orig_prefix.strip(), clip=sbox)
                        if not p_matches:
                            p_matches = page.search_for(norm_prefix, clip=sbox)
                        if p_matches:
                            pbox = pymupdf.Rect(p_matches[0])
                            for pm in p_matches[1:]:
                                pbox |= pm
                            style = s
                            target_bounds = pbox
                            replace_text = repl_prefix.strip()
                            max_x = pbox.x1 + 3
                            multi_span_prefix = True
                            break
                    cursor = s_end
                if style:
                    break
            if style:
                break

    if not style or target_bounds is None:
        if not matches:
            return None, None
        return None, (
            "A suggested PDF bullet spans multiple styles or lines and could not be matched safely."
        )

    size = float(style.get("size", 9))
    fontname, used_fallback, font_obj, font_source = _pdf_font_info(document, page, style, sample_text=replace_text)

    color = _pdf_color(style)
    baseline = style.get("origin", (target_bounds.x0, target_bounds.y1 - 2))[1]
    if not multi_span_prefix:
        for block in blocks:
            for line in block.get("lines", []):
                for other in line.get("spans", []):
                    other_box = pymupdf.Rect(other["bbox"])
                    same_line = other_box.y0 <= baseline <= other_box.y1
                    if same_line and other_box.x0 >= target_bounds.x1:
                        max_x = min(max_x, other_box.x0 - 2)

    needed = _measure_text(replace_text, fontname, size, font_obj)
    if needed > max_x - target_bounds.x0:
        return None, (
            "A suggested PDF bullet rewrite does not fit on its original line."
        )

    bg_color = _sample_background_color(page, target_bounds)
    return {
        "bounds": target_bounds,
        "baseline": baseline,
        "text": replace_text,
        "fontname": fontname,
        "font_source": font_source,
        "fontsize": size,
        "color": color,
        "bg_color": bg_color,
        "tinted": _is_tinted(bg_color),
        "fallback_font": used_fallback,
        "prefix_only": multi_span_prefix,
    }, None


def _replace_pdf_bullets(document, rewrites, strict: bool = False) -> list[str]:
    skipped = []
    for original, improved in rewrites:
        found = False
        failure = None
        for page in document:
            plan, err = _locate_pdf_bullet_target(document, page, original, improved)
            if err:
                failure = err
                break
            if plan is None:
                continue
            bounds = pymupdf.Rect(plan["bounds"])
            bounds.x0 -= 0.5
            bounds.x1 += 0.5
            bounds.y0 -= 0.5
            bounds.y1 += 0.5
            page.add_redact_annot(bounds, fill=plan["bg_color"], cross_out=False)
            page.apply_redactions(images=0, graphics=0)
            _ensure_page_font(page, plan["fontname"], plan.get("font_source"))
            page.insert_text(
                (bounds.x0 + 0.5, plan["baseline"]),
                plan["text"],
                fontname=plan["fontname"],
                fontsize=plan["fontsize"],
                color=plan["color"],
            )
            found = True
            break
        if not found:
            msg = failure or (
                "A suggested PDF bullet could not be located exactly; "
                "the original PDF was left unchanged."
            )
            if strict:
                raise ValueError(msg)
            skipped.append(original)
    return skipped


def _collect_pdf_skills_section(document):
    """Return (skill_heading, section_lines, next_heading) for the PDF Skills section."""
    section_lines = []
    skill_heading = None
    next_heading = None
    active = False
    for page_number, page in enumerate(document):
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                spans = line.get("spans", [])
                text = "".join(span["text"] for span in spans).strip()
                if not text:
                    continue
                heading = text.rstrip(":").lower()
                if heading in SECTION_ALIASES["skills"]:
                    if active:
                        section_lines.append((page_number, line, spans))
                    else:
                        skill_heading = (page_number, line)
                        active = True
                    continue
                if active and _is_section_boundary(text):
                    next_heading = (page_number, line)
                    active = False
                    break
                if active:
                    section_lines.append((page_number, line, spans))
            if next_heading:
                break
        if next_heading:
            break
    return skill_heading, section_lines, next_heading


def _plan_pdf_insert_at_line(document, page_number, target_line, spans, skill_heading, next_heading, skills, skill_mode="append", next_line_y0=None):
    """Plan inserting skills into a specific PDF line (never crossing onto the next line/heading)."""
    last_text = "".join(span["text"] for span in spans)
    page = document[page_number]
    line_box = pymupdf.Rect(target_line["bbox"])
    heading_box = pymupdf.Rect(skill_heading[1]["bbox"])
    regular_span = _pick_regular_span(spans)
    bold_span = _pick_bold_span(spans, fallback=regular_span)
    fontsize = float(regular_span.get("size", 9))
    label_size = float(bold_span.get("size", fontsize))
    regular_color = _pdf_color(regular_span)
    bold_color = _pdf_color(bold_span)
    matched_font_display = (regular_span.get("font") or "").split("+")[-1]
    matched_color_hex = _color_to_hex(regular_color)
    baseline = regular_span.get("origin", spans[-1].get("origin", (line_box.x1, line_box.y1 - 1)))[1]
    max_x = _column_right_limit(page, line_box, baseline)
    x0 = min(line_box.x0, heading_box.x0)
    line_height = max(fontsize * 1.25, fontsize + 2)
    if next_line_y0 is not None:
        bottom = next_line_y0 - 2
    elif next_heading and next_heading[0] == page_number:
        bottom = pymupdf.Rect(next_heading[1]["bbox"]).y0 - 2
    else:
        bottom = page.rect.height - 24

    skill_list = ", ".join(skills)
    trimmed_last = last_text.rstrip()
    ends_with_period = trimmed_last.endswith(".")
    redact_period_rect = None
    period_x0 = None
    if ends_with_period and skill_mode == "append":
        search_clip = pymupdf.Rect(max(line_box.x1 - fontsize * 1.2, line_box.x0), line_box.y0, line_box.x1 + 1.5, line_box.y1)
        dot_matches = page.search_for(".", clip=search_clip)
        if dot_matches:
            redact_period_rect = max(dot_matches, key=lambda r: r.x1)
            period_x0 = redact_period_rect.x0

    if ends_with_period and redact_period_rect is not None:
        sep = ", "
        inline_sample = sep + skill_list + "."
        start_x = period_x0
        bg_color = _sample_background_color(page, redact_period_rect)
    else:
        sep = _skill_line_separator(last_text)
        inline_sample = sep + skill_list
        start_x = line_box.x1 + (0 if sep.startswith(",") else 3)
        bg_color = (1, 1, 1)

    regular_font, reg_fallback, reg_fobj, reg_source = _pdf_font_info(document, page, regular_span, sample_text=inline_sample)

    inline_width = _measure_text(inline_sample, regular_font, fontsize, reg_fobj)
    if start_x + inline_width <= max_x:
        return {
            "mode": "inline",
            "page": page,
            "pos": (start_x, baseline),
            "text": inline_sample,
            "fontname": regular_font,
            "font_source": reg_source,
            "fontsize": fontsize,
            "color": regular_color,
            "fallback_font": reg_fallback,
            "matched_font": matched_font_display,
            "matched_color": matched_color_hex,
            "redact_rect": redact_period_rect,
            "bg_color": bg_color,
        }

    cont_width = max(max_x - x0, 60)
    if skill_mode == "append":
        trail_dot = "." if (ends_with_period and redact_period_rect is not None) else ""
        first_room = max(max_x - start_x, 0)
        first_token_width = _measure_text(sep + skills[0], regular_font, fontsize, reg_fobj)
        ops = []
        y = baseline + line_height
        wrap_tokens = list(skills)
        if trail_dot:
            wrap_tokens[-1] = wrap_tokens[-1] + "."
        if first_room >= first_token_width:
            wrapped = _wrap_tokens_to_lines(wrap_tokens, first_room, cont_width, regular_font, fontsize, first_prefix=sep, font_obj=reg_fobj)
            ops.append(((start_x, baseline), wrapped[0], regular_font, fontsize, regular_color))
            extra_lines = wrapped[1:]
        else:
            extra_lines = _wrap_tokens_to_lines(wrap_tokens, cont_width, cont_width, regular_font, fontsize, font_obj=reg_fobj)
        for text_line in extra_lines:
            if y + fontsize * 0.25 > bottom:
                raise ValueError(
                    f"Not enough room on '{last_text.strip()[:36]}' in the PDF to add {', '.join(skills)} safely. "
                    "Use ATS-safe DOCX for a clean multi-line version."
                )
            ops.append(((x0, y), text_line, regular_font, fontsize, regular_color))
            y += line_height
        return {
            "mode": "multi",
            "page": page,
            "ops": ops,
            "font_sources": {regular_font: reg_source} if reg_source else {},
            "fallback_font": reg_fallback,
            "matched_font": matched_font_display,
            "matched_color": matched_color_hex,
            "redact_rect": redact_period_rect,
            "bg_color": bg_color,
        }

    label = "Additional skills:"
    bold_font, bold_fallback, bold_fobj, bold_source = _pdf_font_info(document, page, bold_span, sample_text=label)
    label_width = _measure_text(label, bold_font, label_size, bold_fobj)
    first_val_width = cont_width - label_width - 3
    if first_val_width < 40:
        raise ValueError(
            "There is not enough horizontal room in the PDF Skills section "
            "for the 'Additional skills:' label. Try 'Append inline' instead."
        )
    wrapped = _wrap_tokens_to_lines(skills, first_val_width, cont_width, regular_font, fontsize, first_prefix=" ", font_obj=reg_fobj)
    ops = []
    y = baseline + line_height
    if y + fontsize * 0.25 > bottom:
        raise ValueError(
            "There is not enough room in the existing PDF Skills section "
            "to add these terms without a new page."
        )
    ops.append(((x0, y), label, bold_font, label_size, bold_color))
    ops.append(((x0 + label_width, y), wrapped[0], regular_font, fontsize, regular_color))
    y += line_height
    for text_line in wrapped[1:]:
        if y + fontsize * 0.25 > bottom:
            raise ValueError(
                "There is not enough room in the existing PDF Skills section "
                "to add these terms without a new page."
            )
        ops.append(((x0, y), text_line, regular_font, fontsize, regular_color))
        y += line_height
    font_sources = {}
    if reg_source:
        font_sources[regular_font] = reg_source
    if bold_source:
        font_sources[bold_font] = bold_source
    return {
        "mode": "multi",
        "page": page,
        "ops": ops,
        "font_sources": font_sources,
        "fallback_font": reg_fallback or bold_fallback,
        "matched_font": matched_font_display,
        "matched_color": matched_color_hex,
    }


def _apply_pdf_plan(plan: dict) -> None:
    page = plan["page"]
    redact_rect = plan.get("redact_rect")
    if redact_rect is not None:
        pad = pymupdf.Rect(redact_rect.x0 - 0.3, redact_rect.y0 - 0.3, redact_rect.x1 + 0.3, redact_rect.y1 + 0.3)
        page.add_redact_annot(pad, fill=plan.get("bg_color", (1, 1, 1)), cross_out=False)
        page.apply_redactions(images=0, graphics=0)
    if plan["mode"] == "inline":
        _ensure_page_font(page, plan["fontname"], plan.get("font_source"))
        page.insert_text(
            plan["pos"], plan["text"],
            fontname=plan["fontname"], fontsize=plan["fontsize"], color=plan["color"],
        )
    elif plan["mode"] == "multi":
        sources = plan.get("font_sources") or {}
        for fname, fsrc in sources.items():
            _ensure_page_font(page, fname, fsrc)
        for pos, text_line, fname, fsize, fcolor in plan["ops"]:
            page.insert_text(pos, text_line, fontname=fname, fontsize=fsize, color=fcolor)
    else:
        _ensure_page_font(page, plan["bold_font"], plan.get("bold_source"))
        _ensure_page_font(page, plan["regular_font"], plan.get("regular_source"))
        page.insert_text(
            plan["label_pos"], plan["label"],
            fontname=plan["bold_font"], fontsize=plan["label_size"], color=plan["bold_color"],
        )
        page.insert_text(
            plan["value_pos"], plan["values"],
            fontname=plan["regular_font"], fontsize=plan["fontsize"], color=plan["regular_color"],
        )


def _locate_pdf_skills_insertion(document, skills, skill_mode: str = "label"):
    """Find where new skills would be inserted in a PDF (legacy single-target helper)."""
    skill_heading, section_lines, next_heading = _collect_pdf_skills_section(document)
    if skill_heading is None:
        raise ValueError("This PDF has no recognizable Skills section to update.")
    if not section_lines:
        raise ValueError("The PDF Skills section is empty, so additions cannot be placed in its existing layout.")
    last_page_number, last_line, spans = section_lines[-1]
    return _plan_pdf_insert_at_line(
        document, last_page_number, last_line, spans, skill_heading, next_heading, skills, skill_mode=skill_mode
    )


def _match_pdf_line_for_group(section_lines, group: dict):
    """Find (index_in_section_lines, entry) matching a parsed Skills subheading row."""
    target_norm = _normalize_pdf_text(group.get("full_text") or "").strip().lower()
    label_norm = ((group.get("label") or "").strip().lower() + ":") if group.get("label") else ""
    for i, entry in enumerate(section_lines):
        _, _, spans = entry
        line_text = _normalize_pdf_text("".join(s["text"] for s in spans)).strip().lower()
        if target_norm and (line_text == target_norm or target_norm in line_text):
            return i, entry
    if label_norm:
        for i, entry in enumerate(section_lines):
            _, _, spans = entry
            line_text = _normalize_pdf_text("".join(s["text"] for s in spans)).strip().lower()
            if line_text.startswith(label_norm):
                return i, entry
    return None, None


def _plan_pdf_grouped_insertions(document, skills, skill_mode: str = "append", placements: dict | None = None):
    """Return list of insertion plans routing each skill to its matching PDF subheading line."""
    skill_heading, section_lines, next_heading = _collect_pdf_skills_section(document)
    if skill_heading is None:
        raise ValueError("This PDF has no recognizable Skills section to update.")
    if not section_lines:
        raise ValueError("The PDF Skills section is empty, so additions cannot be placed in its existing layout.")

    # Build a synthetic text block from the PDF's own Skills lines so group indices match 1-to-1.
    pdf_lines = ["Skills"] + ["".join(s["text"] for s in spans).strip() for _, _, spans in section_lines]
    structure = parse_resume_structure("\n".join(pdf_lines))
    groups = structure.get("skills_groups") or []
    use_routing = bool(placements) or (skill_mode == "append" and bool(groups))
    if not use_routing:
        return [_locate_pdf_skills_insertion(document, skills, skill_mode=skill_mode)]

    grouped = group_skills_by_target(structure, skills, overrides=placements)
    plans = []
    for target_key, group_skills in grouped.items():
        if target_key.startswith("group:"):
            g_idx = int(target_key.split(":", 1)[1])
            target_group = groups[g_idx] if g_idx < len(groups) else None
            match_i, match_entry = _match_pdf_line_for_group(section_lines, target_group) if target_group else (None, None)
            if match_entry is not None:
                pno, line, spans = match_entry
                next_y0 = None
                if match_i + 1 < len(section_lines) and section_lines[match_i + 1][0] == pno:
                    next_y0 = pymupdf.Rect(section_lines[match_i + 1][1]["bbox"]).y0
                plans.append(_plan_pdf_insert_at_line(
                    document, pno, line, spans, skill_heading, next_heading, group_skills,
                    skill_mode="append", next_line_y0=next_y0,
                ))
                continue
        if target_key == "__label__" or skill_mode == "label":
            last_pno, last_line, last_spans = section_lines[-1]
            plans.append(_plan_pdf_insert_at_line(
                document, last_pno, last_line, last_spans, skill_heading, next_heading, group_skills,
                skill_mode="label",
            ))
        else:
            last_pno, last_line, last_spans = section_lines[-1]
            plans.append(_plan_pdf_insert_at_line(
                document, last_pno, last_line, last_spans, skill_heading, next_heading, group_skills,
                skill_mode="append",
            ))
    return plans


def preflight_pdf(source: bytes, rewrites=(), sample_skills=(), skill_mode: str = "append") -> dict:
    """Dry-run PDF editability check without modifying the source bytes."""
    result = {
        "skills_editable": True,
        "skills_reason": None,
        "skills_fallback_font": False,
        "rewrite_status": [],
        "has_tinted_bg": False,
        "has_fallback_font": False,
        "matched_font": None,
        "matched_color": None,
    }
    try:
        document = pymupdf.open(stream=source, filetype="pdf")
    except Exception:
        result["skills_editable"] = False
        result["skills_reason"] = "PDF could not be opened for in-place editing."
        result["rewrite_status"] = [
            {"index": i, "editable": False, "reason": "PDF could not be opened.", "fallback_font": False}
            for i in range(len(rewrites))
        ]
        return result

    try:
        probe_skills = _selected_skills(sample_skills) or ["Docker"]
        try:
            plan = _locate_pdf_skills_insertion(document, probe_skills, skill_mode=skill_mode)
            result["skills_fallback_font"] = bool(plan.get("fallback_font"))
            result["matched_font"] = plan.get("matched_font")
            result["matched_color"] = plan.get("matched_color")
            if result["skills_fallback_font"]:
                result["has_fallback_font"] = True
        except ValueError as exc:
            result["skills_editable"] = False
            result["skills_reason"] = str(exc)

        for i, (original, improved) in enumerate(rewrites):
            editable = False
            fallback = False
            reason = "Bullet could not be located safely."
            for page in document:
                plan, err = _locate_pdf_bullet_target(document, page, original, improved, dry_run=True)
                if err:
                    reason = err
                    break
                if plan is not None:
                    editable = True
                    reason = None
                    fallback = bool(plan.get("fallback_font"))
                    if fallback:
                        result["has_fallback_font"] = True
                    if plan.get("tinted"):
                        result["has_tinted_bg"] = True
                    break
            result["rewrite_status"].append({
                "index": i,
                "editable": editable,
                "reason": reason,
                "fallback_font": fallback,
            })
    finally:
        document.close()
    return result


def tailor_pdf(
    source: bytes,
    skills,
    rewrites=(),
    strict_bullets: bool = False,
    skill_mode: str = "label",
    placements: dict | None = None,
) -> tuple[bytes, list[str]]:
    """Tailor a PDF in place and return (pdf_bytes, skipped_bullet_originals)."""
    skills = _selected_skills(skills)
    if not skills and not rewrites:
        return source, []

    document = pymupdf.open(stream=source, filetype="pdf")
    try:
        skipped = _replace_pdf_bullets(document, rewrites, strict=strict_bullets)
        if not skills:
            return document.tobytes(), skipped

        plans = _plan_pdf_grouped_insertions(document, skills, skill_mode=skill_mode, placements=placements)
        # Apply all trailing-period redactions FIRST so apply_redactions() never drops a font we just inserted.
        redacted_pages = {}
        for plan in plans:
            redact_rect = plan.pop("redact_rect", None)
            if redact_rect is not None:
                p = plan["page"]
                pad = pymupdf.Rect(redact_rect.x0 - 0.3, redact_rect.y0 - 0.3, redact_rect.x1 + 0.3, redact_rect.y1 + 0.3)
                p.add_redact_annot(pad, fill=plan.get("bg_color", (1, 1, 1)), cross_out=False)
                redacted_pages[p.number] = p
        for p in redacted_pages.values():
            p.apply_redactions(images=0, graphics=0)
        for plan in plans:
            _apply_pdf_plan(plan)

        return document.tobytes(), skipped
    finally:
        document.close()


def _add_bottom_border(paragraph, color_hex: str = "4F46E5") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def _hex_to_docx_rgb(hex_color: str | None, default=(0x1C, 0x22, 0x30)) -> RGBColor:
    if hex_color and re.fullmatch(r"#[0-9A-Fa-f]{6}", hex_color):
        return RGBColor(int(hex_color[1:3], 16), int(hex_color[3:5], 16), int(hex_color[5:7], 16))
    return RGBColor(*default)


def generate_ats_docx(
    resume_text: str,
    contact: dict,
    skills=(),
    rewrites=None,
    skill_mode: str = "label",
    placements: dict | None = None,
    style_profile: dict | None = None,
) -> bytes:
    """Build a clean single-column ATS-safe DOCX inheriting the source resume's font & colors."""
    skills = _selected_skills(skills)
    allowed_map = _rewrites_map(rewrites)
    prof = style_profile or {}
    body_font = (prof.get("body_font") or "Calibri").strip()
    body_size = float(prof.get("body_size") or 10.5)
    body_size = max(8.5, min(body_size, 12.0))
    body_rgb = _hex_to_docx_rgb(prof.get("body_color"), (0x1C, 0x22, 0x30))
    heading_rgb = _hex_to_docx_rgb(prof.get("heading_color"), (0x1C, 0x22, 0x30))
    accent_hex = (prof.get("accent_color") or prof.get("heading_color") or "#4F46E5").lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", accent_hex):
        accent_hex = "4F46E5"

    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)

    normal = doc.styles["Normal"]
    normal.font.name = body_font
    normal.font.size = Pt(body_size)
    normal.font.color.rgb = body_rgb
    normal.paragraph_format.space_after = Pt(3)
    normal.paragraph_format.line_spacing = 1.15

    name = (contact or {}).get("name") or "Candidate Resume"
    heading = doc.add_paragraph()
    heading.paragraph_format.space_after = Pt(2)
    name_run = heading.add_run(name)
    name_run.bold = True
    name_run.font.name = body_font
    name_run.font.size = Pt(18)
    name_run.font.color.rgb = heading_rgb

    contact_parts = []
    if (contact or {}).get("email"):
        contact_parts.append(contact["email"])
    if (contact or {}).get("phone"):
        contact_parts.append(contact["phone"])
    contact_parts.extend((contact or {}).get("links", [])[:3])
    if contact_parts:
        cp = doc.add_paragraph(" | ".join(contact_parts))
        cp.paragraph_format.space_after = Pt(8)
        for run in cp.runs:
            run.font.name = body_font
            run.font.size = Pt(max(body_size - 1.0, 8.5))
            run.font.color.rgb = body_rgb

    parsed = extract_sections(resume_text)
    section_order = [
        ("summary", "Summary"),
        ("experience", "Experience"),
        ("projects", "Projects"),
        ("education", "Education"),
        ("skills", "Skills"),
        ("other", "Additional Information"),
    ]

    wrote_skills = False
    for key, title in section_order:
        body = (parsed.get(key) or "").strip()
        if not body and not (key == "skills" and skills):
            continue
        sec_p = doc.add_paragraph()
        sec_p.paragraph_format.space_before = Pt(8)
        sec_p.paragraph_format.space_after = Pt(3)
        sec_run = sec_p.add_run(title.upper())
        sec_run.bold = True
        sec_run.font.name = body_font
        sec_run.font.size = Pt(body_size)
        sec_run.font.color.rgb = heading_rgb
        _add_bottom_border(sec_p, color_hex=accent_hex)

        skill_lines = []
        if body:
            for raw_line in body.splitlines():
                line = raw_line.strip()
                if not line:
                    continue
                improved = _rewrite_bullet_line(line, allowed_map)
                if key == "skills":
                    skill_lines.append(improved)
                    continue
                bullet_match = BULLET_RE.match(improved)
                if bullet_match:
                    p = doc.add_paragraph(bullet_match.group(1), style="List Bullet")
                    p.paragraph_format.space_after = Pt(2)
                else:
                    p = doc.add_paragraph(improved)
                    p.paragraph_format.space_after = Pt(2)

        if key == "skills":
            # Separate any inline non-skill rows (e.g. Certifications:) so tech skills never land there.
            real_skill_lines = []
            protected_skill_lines = []
            for sline in skill_lines:
                if is_hard_section_boundary(sline):
                    protected_skill_lines.append(sline)
                else:
                    real_skill_lines.append(sline)

            if skill_mode == "append" and skills and real_skill_lines:
                synth_text = "\n".join(["Skills"] + real_skill_lines)
                struct = parse_resume_structure(synth_text)
                groups = struct.get("skills_groups") or []
                grouped = group_skills_by_target(struct, skills, overrides=placements)
                for target_key, gskills in grouped.items():
                    if target_key.startswith("group:"):
                        g_idx = int(target_key.split(":", 1)[1])
                        if g_idx < len(groups):
                            line_pos = groups[g_idx]["line_index"] - 1
                            if 0 <= line_pos < len(real_skill_lines):
                                base = real_skill_lines[line_pos].rstrip()
                                if base.endswith("."):
                                    base = base[:-1]
                                real_skill_lines[line_pos] = base + _skill_line_separator(base) + ", ".join(gskills)
                                wrote_skills = True
                                continue
                    if target_key == "__label__":
                        real_skill_lines.append("Additional skills: " + ", ".join(gskills))
                        wrote_skills = True
                    else:
                        base = real_skill_lines[-1].rstrip()
                        if base.endswith("."):
                            base = base[:-1]
                        real_skill_lines[-1] = base + _skill_line_separator(base) + ", ".join(gskills)
                        wrote_skills = True

            for sline in real_skill_lines:
                bullet_match = BULLET_RE.match(sline)
                if bullet_match:
                    p = doc.add_paragraph(bullet_match.group(1), style="List Bullet")
                elif ":" in sline and not is_non_skill_label(sline.split(":", 1)[0]):
                    lbl, val = sline.split(":", 1)
                    p = doc.add_paragraph()
                    lr = p.add_run(lbl.strip() + ": ")
                    lr.bold = True
                    p.add_run(val.strip())
                else:
                    p = doc.add_paragraph(sline)
                p.paragraph_format.space_after = Pt(2)

            if skills and not wrote_skills:
                wrote_skills = True
                sp = doc.add_paragraph()
                if skill_mode == "append":
                    sp.add_run(", ".join(skills))
                else:
                    lr = sp.add_run("Additional skills: ")
                    lr.bold = True
                    sp.add_run(", ".join(skills))

            if protected_skill_lines:
                prot_p = doc.add_paragraph()
                prot_p.paragraph_format.space_before = Pt(8)
                prot_p.paragraph_format.space_after = Pt(3)
                pr = prot_p.add_run("CERTIFICATIONS & ADDITIONAL")
                pr.bold = True
                pr.font.name = body_font
                pr.font.size = Pt(body_size)
                pr.font.color.rgb = heading_rgb
                _add_bottom_border(prot_p, color_hex=accent_hex)
                for pline in protected_skill_lines:
                    p = doc.add_paragraph(pline)
                    p.paragraph_format.space_after = Pt(2)

    if skills and not wrote_skills:
        sec_p = doc.add_paragraph()
        sec_p.paragraph_format.space_before = Pt(8)
        sec_p.paragraph_format.space_after = Pt(3)
        sec_run = sec_p.add_run("SKILLS")
        sec_run.bold = True
        sec_run.font.name = body_font
        sec_run.font.size = Pt(body_size)
        sec_run.font.color.rgb = heading_rgb
        _add_bottom_border(sec_p, color_hex=accent_hex)
        sp = doc.add_paragraph()
        if skill_mode == "append":
            sp.add_run(", ".join(skills))
        else:
            lr = sp.add_run("Additional skills: ")
            lr.bold = True
            sp.add_run(", ".join(skills))

    output = BytesIO()
    doc.save(output)
    return output.getvalue()


def add_skills_to_pdf(source: bytes, skills, rewrites=(), skill_mode: str = "label", placements: dict | None = None) -> bytes:
    output, _ = tailor_pdf(source, skills, rewrites=rewrites, strict_bullets=True, skill_mode=skill_mode, placements=placements)
    return output


def add_skills_to_text(
    source: bytes,
    skills,
    rewrites=None,
    skill_mode: str = "label",
    placements: dict | None = None,
) -> bytes:
    skills = _selected_skills(skills)
    allowed_map = _rewrites_map(rewrites)
    text = source.decode("utf-8", errors="replace")
    newline = "\r\n" if "\r\n" in text else "\n"
    had_trailing_newline = text.endswith(("\n", "\r"))
    lines = [_rewrite_bullet_line(line, allowed_map) for line in text.splitlines()]

    if skills:
        heading_index = next(
            (i for i, line in enumerate(lines)
             if line.strip().rstrip(":").lower() in SECTION_ALIASES["skills"]),
            None,
        )
        skill_text = ", ".join(skills)
        if heading_index is None:
            lines.append(skill_text if skill_mode == "append" else f"Additional skills: {skill_text}")
        else:
            insertion_index = next(
                (i for i in range(heading_index + 1, len(lines))
                 if _is_section_boundary(lines[i])),
                len(lines),
            )
            structure = parse_resume_structure("\n".join(lines))
            groups = structure.get("skills_groups") or []
            use_routing = bool(placements) or (skill_mode == "append" and bool(groups))
            if use_routing and skill_mode == "append":
                grouped = group_skills_by_target(structure, skills, overrides=placements)
                extra_labeled = []
                for target_key, gskills in grouped.items():
                    if target_key.startswith("group:"):
                        g_idx = int(target_key.split(":", 1)[1])
                        if g_idx < len(groups):
                            lidx = groups[g_idx]["line_index"]
                            base = lines[lidx].rstrip()
                            if base.endswith("."):
                                base = base[:-1]
                            lines[lidx] = base + _skill_line_separator(base) + ", ".join(gskills)
                            continue
                    if target_key == "__label__":
                        extra_labeled.append("Additional skills: " + ", ".join(gskills))
                    else:
                        last_content_idx = next(
                            (i for i in range(insertion_index - 1, heading_index, -1) if lines[i].strip()),
                            None,
                        )
                        if last_content_idx is not None:
                            base = lines[last_content_idx].rstrip()
                            if base.endswith("."):
                                base = base[:-1]
                            lines[last_content_idx] = base + _skill_line_separator(base) + ", ".join(gskills)
                        else:
                            extra_labeled.append(", ".join(gskills))
                for offset, extra in enumerate(extra_labeled):
                    lines.insert(insertion_index + offset, extra)
            elif skill_mode == "append":
                last_content_idx = next(
                    (i for i in range(insertion_index - 1, heading_index, -1) if lines[i].strip()),
                    None,
                )
                if last_content_idx is not None:
                    base = lines[last_content_idx].rstrip()
                    if base.endswith("."):
                        base = base[:-1]
                    lines[last_content_idx] = base + _skill_line_separator(base) + skill_text
                else:
                    lines.insert(insertion_index, skill_text)
            else:
                lines.insert(insertion_index, "Additional skills: " + skill_text)

    result = newline.join(lines)
    if had_trailing_newline:
        result += newline
    return result.encode("utf-8")
