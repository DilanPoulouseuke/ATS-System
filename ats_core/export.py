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
    _display_heading_title,
    _normalize_text,
    group_skills_by_target,
    is_hard_section_boundary,
    is_non_skill_label,
    match_top_level_section,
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
    # LaTeX serif families -> Computer Modern Unicode / Latin Modern if installed, else Times/Liberation Serif
    "cmr": ("cmunrm", "lmroman", "times", "liberationserif", "dejavuserif"),
    "cmbx": ("cmunbx", "lmroman", "times", "liberationserif", "dejavuserif"),
    "cmti": ("cmunti", "lmroman", "times", "liberationserif", "dejavuserif"),
    "lmr": ("lmroman", "cmunrm", "times", "liberationserif", "dejavuserif"),
    "lmbx": ("lmroman", "cmunbx", "times", "liberationserif", "dejavuserif"),
    "lmti": ("lmroman", "cmunti", "times", "liberationserif", "dejavuserif"),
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
                any(h in name_low for h in ("bold", "heavy", "black", "semibold", "demibold"))
                and not name_low.endswith("bask")
            )
            # Handle common Windows short suffixes like arialbd, calibrib, timesbd, georgiaz.
            if not is_bold and len(alnum) >= 5:
                if alnum.endswith(("bd", "bi", "z")) or alnum in (
                    "calibrib", "georgiab", "timesbd", "courbd", "verdanab",
                    "tahomabd", "trebucbd", "segoeuib", "consolab", "garab", "palab",
                ):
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
        # Strictly enforce weight & slant so regular text NEVER gets a bold font file!
        if fb != is_bold or fi != is_italic:
            continue
        exact_match = fstem == stem
        alias_match = any(fstem == k or fstem.startswith(k) for k in candidates_keys)
        if not (exact_match or alias_match):
            continue
        score = 10 if exact_match else 5
        pl = Path(path).stem.lower()
        if "regular" in pl or "normal" in pl:
            score += 2
        if any(tok in pl for tok in ("light", "thin", "hairline", "condensed", "narrow", "compressed", "display", "mono")):
            score -= 3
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


def _ascii_punct_fallback(text: str) -> str:
    return (
        (text or "")
        .replace("\u00a0", " ")
        .replace("\u2018", "'").replace("\u2019", "'")
        .replace("\u201c", '"').replace("\u201d", '"')
        .replace("\u2013", "-").replace("\u2014", "-")
        .replace("\u2026", "...")
    )


def _font_supports_text(font_data: bytes, sample_text: str) -> bool:
    if not sample_text:
        return True
    try:
        font = pymupdf.Font(fontbuffer=font_data)
    except Exception:
        return False
    # Check every non-space glyph; spaces on subsetted Type1 fonts lacking /space
    # are rendered cleanly via exact cursor advances in _draw_text_safe().
    return all(ch.isspace() or font.has_glyph(ord(ch)) > 0 for ch in sample_text)


def _sanitize_text_for_font(text: str, font_obj, font_source: dict | None = None) -> str:
    """Replace curly quotes/dashes with ASCII ONLY when the chosen font lacks those glyphs."""
    if not text or font_obj is None:
        return text
    if all(ch.isspace() or font_obj.has_glyph(ord(ch)) > 0 for ch in text):
        return text
    sanitized = _ascii_punct_fallback(text)
    if all(ch.isspace() or font_obj.has_glyph(ord(ch)) > 0 for ch in sanitized):
        return sanitized
    return text


def _draw_text_safe(page, pos, text: str, fontname: str, fontsize: float, color, font_source: dict | None = None) -> None:
    """Draw text preserving embedded fonts even when a subsetted Type1 font omits /space."""
    if not text:
        return
    if font_source and font_source.get("font_obj") is not None:
        text = _sanitize_text_for_font(text, font_source.get("font_obj"), font_source)
    if not (font_source and font_source.get("no_space_glyph")):
        page.insert_text(pos, text, fontname=fontname, fontsize=fontsize, color=color)
        return
    x, y = float(pos[0]), float(pos[1])
    fobj = font_source.get("font_obj")
    space_ratio = float(font_source.get("space_ratio") or 0.34)
    space_w = space_ratio * fontsize
    for chunk in re.findall(r"\S+|\s+", text):
        if chunk.isspace():
            x += space_w * len(chunk)
        else:
            page.insert_text((x, y), chunk, fontname=fontname, fontsize=fontsize, color=color)
            if fobj is not None:
                try:
                    x += float(fobj.text_length(chunk, fontsize=fontsize))
                except Exception:
                    x += float(pymupdf.get_text_length(chunk, fontname="tiro", fontsize=fontsize))
            else:
                x += float(pymupdf.get_text_length(chunk, fontname="tiro", fontsize=fontsize))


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
        sanitized_sample = _ascii_punct_fallback(sample_text) if sample_text else ""
        # Raw Type1 (.pfa) subsets re-embedded via PyMuPDF become Type0/Identity-H without valid
        # /ToUnicode maps under pdfplumber/pdfminer/ATS parsers (producing (cid:0) garbage!).
        # Skip raw Type1 buffers so we use a real TTF/OTF match (e.g. lmroman10.otf / times.ttf)
        # or standard-14 font — always 100% readable by every ATS parser.
        is_type1 = bool(font_data and font_data[:20].startswith(b"%!PS-AdobeFont"))
        if font_data and not is_type1 and (_font_supports_text(font_data, sample_text) or _font_supports_text(font_data, sanitized_sample)):
            fontname = f"resume_font_{xref}"
            try:
                fobj = pymupdf.Font(fontbuffer=font_data)
            except Exception:
                fobj = None
            return fontname, False, fobj, {
                "fontbuffer": font_data,
                "no_space_glyph": False,
                "space_ratio": 0.34,
                "font_obj": fobj,
            }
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
            return fontname, False, fobj, {"fontfile": sys_path, "font_obj": fobj}
        except Exception:
            pass

    # 4. Last resort: closest built-in base-14 font family (serif/sans/mono).
    return _standard_font_name(_pdf_font_key(hint), span), True, None, None


def _ensure_page_font(page, fontname: str, font_source: dict | None) -> str:
    """Register fontname on page right before drawing (safe after apply_redactions() / show_pdf_page()).

    Returns the effective fontname owned directly by page's /Resources/Font dict.
    PyMuPDF silently skips insert_font() when a nested Form XObject (from show_pdf_page())
    already contains the same fontname, which otherwise emits raw CID bytes with no font!
    """
    if not font_source:
        return fontname
    try:
        fonts = page.get_fonts(full=True)
    except Exception:
        fonts = []
    if any(f[4] == fontname and f[6] == 0 for f in fonts):
        return fontname
    existing_names = {f[4] for f in fonts}
    effective = fontname
    if effective in existing_names:
        idx = 1
        while f"{fontname}_p{idx}" in existing_names:
            idx += 1
        effective = f"{fontname}_p{idx}"
    if "fontfile" in font_source:
        page.insert_font(fontname=effective, fontfile=font_source["fontfile"])
    elif "fontbuffer" in font_source:
        page.insert_font(fontname=effective, fontbuffer=font_source["fontbuffer"])
    return effective


def _pdf_font(document, page, span, sample_text: str = ""):
    fontname, _, _, font_source = _pdf_font_info(document, page, span, sample_text=sample_text)
    return _ensure_page_font(page, fontname, font_source)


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


def _analyze_pdf_design(document) -> dict:
    """Analyze the entire PDF BEFORE editing: dominant body/heading font, size, color, and column layout."""
    body_buckets: dict[tuple, list] = {}
    heading_buckets: dict[tuple, list] = {}
    first_divider = None
    for pno, page in enumerate(document):
        if pno == 0:
            first_divider = _detect_column_divider_x(page)
        for block in page.get_text("dict")["blocks"]:
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    txt = (span.get("text") or "").strip()
                    if not txt or not _span_has_text(span):
                        continue
                    key = (
                        (span.get("font") or "").split("+")[-1],
                        round(float(span.get("size", 10.0)) * 2) / 2,
                        int(span.get("color", 0)),
                        int(span.get("flags", 0)) & 28,  # preserve serif/mono/bold bits
                    )
                    bucket = heading_buckets if _span_is_bold(span) else body_buckets
                    entry = bucket.get(key)
                    if entry is None:
                        bucket[key] = [len(txt), span]
                    else:
                        entry[0] += len(txt)

    best_body_span = max(body_buckets.values(), key=lambda v: v[0])[1] if body_buckets else None
    best_heading_span = max(heading_buckets.values(), key=lambda v: v[0])[1] if heading_buckets else best_body_span
    return {
        "body_span": best_body_span,
        "heading_span": best_heading_span,
        "body_size": float(best_body_span.get("size", 10.0)) if best_body_span else 10.0,
        "body_color": _pdf_color(best_body_span) if best_body_span else (0.11, 0.13, 0.19),
        "body_color_hex": _color_to_hex(_pdf_color(best_body_span)) if best_body_span else "#1C2230",
        "heading_color": _pdf_color(best_heading_span) if best_heading_span else (0.11, 0.13, 0.19),
        "heading_color_hex": _color_to_hex(_pdf_color(best_heading_span)) if best_heading_span else "#1C2230",
        "divider_x": first_divider,
        "is_two_col": first_divider is not None,
    }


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
        if fill and len(fill) == 3 and drect:
            dr = pymupdf.Rect(drect)
            # Ignore thin divider rules/lines so redaction never samples a dark border stroke as page background.
            if dr.height < 4.0 or dr.width < 10.0:
                continue
            if dr.contains(center):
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


def _detect_column_divider_x(page) -> float | None:
    """Detect the x-coordinate dividing a two-column PDF page (vector line, sidebar fill, or text gutter)."""
    w, h = page.rect.width, page.rect.height
    # 1. Prefer an explicit tall thin vertical divider line/rect between columns.
    best_line = None
    best_height = 0.0
    best_sidebar = None
    best_sidebar_h = 0.0
    try:
        for dr in page.get_drawings():
            r = dr.get("rect")
            if r is None:
                continue
            rx0, ry0, rx1, ry1 = float(r.x0), float(r.y0), float(r.x1), float(r.y1)
            rw, rh = rx1 - rx0, ry1 - ry0
            cx = (rx0 + rx1) / 2.0
            if rw <= 4.0 and rh >= h * 0.22 and (w * 0.22 <= cx <= w * 0.65):
                if rh > best_height:
                    best_height = rh
                    best_line = cx
            # Detect colored sidebar panel (common in Canva/Word/Overleaf two-column resumes).
            fill = dr.get("fill")
            if fill and len(fill) == 3 and _is_tinted(fill) and rh >= h * 0.45 and (w * 0.20 <= rw <= w * 0.46):
                if rx0 <= w * 0.08 and rh > best_sidebar_h:
                    best_sidebar_h = rh
                    best_sidebar = rx1
                elif rx1 >= w * 0.92 and rh > best_sidebar_h:
                    best_sidebar_h = rh
                    best_sidebar = rx0
    except Exception:
        pass
    if best_line is not None:
        return best_line
    if best_sidebar is not None:
        return best_sidebar

    # 2. Fall back to text-block gutter geometry (handles borderless 2-column resumes).
    left_blocks, right_blocks = [], []
    for block in page.get_text("blocks"):
        if len(block) < 5:
            continue
        x0, y0, x1, y1, text = float(block[0]), float(block[1]), float(block[2]), float(block[3]), str(block[4])
        if not text.strip() or len(text.split()) < 2:
            continue
        if x1 < w * 0.56 and x0 < w * 0.25:
            left_blocks.append((x0, y0, x1, y1))
        elif x0 > w * 0.30:
            right_blocks.append((x0, y0, x1, y1))
    overlaps = 0
    best_left_max = 0.0
    best_right_min = w
    for lx0, ly0, lx1, ly1 in left_blocks:
        for rx0, ry0, rx1, ry1 in right_blocks:
            if min(ly1, ry1) - max(ly0, ry0) > 10 and rx0 - lx1 >= 6.0:
                overlaps += 1
                best_left_max = max(best_left_max, lx1)
                best_right_min = min(best_right_min, rx0)
    if overlaps >= 2 and best_right_min - best_left_max >= 6.0:
        return (best_left_max + best_right_min) / 2.0
    return None


def _column_band_for_rect(page, rect: pymupdf.Rect) -> tuple[float, float, bool]:
    """Return (col_x0, col_x1, is_two_col) clamping edits safely away from any vertical divider."""
    w = page.rect.width
    divider_x = _detect_column_divider_x(page)
    if divider_x is None:
        return 0.0, w, False
    # If the rect clearly starts in the right column:
    if rect.x0 >= divider_x - 4.0:
        return divider_x + 1.5, w, True
    # If the rect starts in the left column and doesn't span far across the page (not a full-width header):
    if rect.x0 < divider_x and (rect.x1 <= divider_x + 28.0 or rect.width < w * 0.58):
        return 0.0, divider_x - 1.5, True
    return 0.0, w, False


def _line_belongs_to_column(box: pymupdf.Rect, col_x0: float, col_x1: float, is_two_col: bool, divider_x: float | None = None) -> bool:
    """Return True when a visual line bbox lies strictly inside [col_x0, col_x1]."""
    if not is_two_col:
        return True
    cx = (box.x0 + box.x1) / 2.0
    if divider_x is not None:
        # Reject full-width headers/lines that clearly cross the divider.
        if box.x0 < divider_x - 10.0 and box.x1 > divider_x + 10.0:
            return False
        if col_x0 >= divider_x - 2.0:
            return box.x0 >= divider_x - 6.0 and cx > divider_x
        if col_x1 <= divider_x + 2.0:
            return box.x1 <= divider_x + 12.0 and cx < divider_x
    return cx >= col_x0 and cx <= col_x1


def _find_horizontal_rule_y_between(page, y_top: float, y_bot: float, x0: float, x1: float) -> float | None:
    """Return the lowest thin horizontal rule y coordinate between y_top and y_bot overlapping [x0, x1]."""
    best_y = None
    try:
        for dr in page.get_drawings():
            r = dr.get("rect")
            if r is None:
                continue
            rx0, ry0, rx1, ry1 = float(r.x0), float(r.y0), float(r.x1), float(r.y1)
            if (ry1 - ry0) <= 3.0 and (rx1 - rx0) >= 20.0:
                if y_top <= ry0 and ry1 <= y_bot and rx1 > x0 + 6.0 and rx0 < x1 - 6.0:
                    if best_y is None or ry1 > best_y:
                        best_y = ry1
    except Exception:
        pass
    return best_y


def _column_content_bottom(page, col_x0: float, col_x1: float) -> float:
    """Lowest y coordinate occupied by visible text inside [col_x0, col_x1]."""
    bottom = 0.0
    for block in page.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            if not any((s.get("text") or "").strip() for s in spans):
                continue
            bx0, _, bx1, by1 = line["bbox"]
            if bx1 > col_x0 + 2.0 and bx0 < col_x1 - 2.0:
                bottom = max(bottom, float(by1))
    return bottom


def _column_right_limit(page, line_box, baseline: float) -> float:
    """Detect the right edge of the current column (respects vertical divider lines & 2-col gutters)."""
    max_x = page.rect.width - 30
    _, col_x1, is_two_col = _column_band_for_rect(page, line_box)
    if is_two_col and col_x1 < page.rect.width - 10:
        max_x = min(max_x, col_x1 - 7.0)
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
    summary_override: str | None = None,
) -> bytes:
    skills = _selected_skills(skills)
    allowed_map = _rewrites_map(rewrites)
    doc = Document(BytesIO(source))
    paragraphs = [
        DocxParagraph(element, doc)
        for element in doc._element.body.iter(qn("w:p"))
    ]

    if summary_override and summary_override.strip():
        new_summary = summary_override.strip()
        sum_idx = next(
            (i for i, p in enumerate(paragraphs) if match_top_level_section(p.text) == "summary"),
            None,
        )
        if sum_idx is not None:
            sum_end = next(
                (i for i in range(sum_idx + 1, len(paragraphs)) if match_top_level_section(paragraphs[i].text) or _is_section_boundary(paragraphs[i].text)),
                len(paragraphs),
            )
            body_paras = [
                p for p in paragraphs[sum_idx + 1:sum_end]
                if p.text.strip() and p._p.getparent() == paragraphs[sum_idx]._p.getparent()
            ]
            if body_paras:
                first_p = body_paras[0]
                ref_run = _pick_docx_run([r for r in first_p.runs if r.text], prefer_bold=False)
                for r in list(first_p.runs):
                    first_p._p.remove(r._r)
                nr = first_p.add_run(new_summary)
                _copy_run_properties(nr, ref_run)
                if ref_run is not None:
                    nr.bold = bool(ref_run.bold)
                    nr.italic = bool(ref_run.italic)
                for extra_p in body_paras[1:]:
                    extra_p._p.getparent().remove(extra_p._p)
            else:
                el = OxmlElement("w:p")
                paragraphs[sum_idx]._p.addnext(el)
                DocxParagraph(el, paragraphs[sum_idx]._parent).add_run(new_summary)
            paragraphs = [DocxParagraph(element, doc) for element in doc._element.body.iter(qn("w:p"))]
        else:
            first_sec = next(
                (i for i, p in enumerate(paragraphs) if match_top_level_section(p.text) in ("experience", "projects", "education", "skills")),
                None,
            )
            if first_sec is not None:
                anchor = paragraphs[first_sec]
                h_ref = _pick_docx_run([r for r in anchor.runs if r.text], prefer_bold=True) or _pick_docx_run([r for r in anchor.runs if r.text], prefer_bold=False)
                b_ref = next(
                    (_pick_docx_run([r for r in p.runs if r.text], prefer_bold=False) for p in paragraphs[first_sec + 1:] if p.text.strip() and _pick_docx_run([r for r in p.runs if r.text], prefer_bold=False) is not None),
                    None,
                )
                h_el = OxmlElement("w:p")
                s_el = OxmlElement("w:p")
                anchor._p.addprevious(h_el)
                anchor._p.addprevious(s_el)
                hp = DocxParagraph(h_el, anchor._parent)
                h_run = hp.add_run("Summary")
                _copy_run_properties(h_run, h_ref)
                h_run.bold = True
                sp = DocxParagraph(s_el, anchor._parent)
                s_run = sp.add_run(new_summary)
                _copy_run_properties(s_run, b_ref)
                s_run.bold = False
                paragraphs = [DocxParagraph(element, doc) for element in doc._element.body.iter(qn("w:p"))]

    for paragraph in paragraphs:
        original = paragraph.text
        improved = _rewrite_bullet_line(original, allowed_map)
        if improved != original:
            _replace_paragraph_prefix(paragraph, original, improved)

    if skills:
        heading_index = next(
            (i for i, paragraph in enumerate(paragraphs)
             if match_top_level_section(paragraph.text) == "skills"),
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
                        if target_group:
                            target_idx = target_group.get("last_line_index", target_group["line_index"])
                            if target_idx < len(paragraphs):
                                target_p = paragraphs[target_idx]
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
    # Only accept whole-word prefix diffs (never slice inside a word like 'Manag' -> 'Direct').
    prefix_is_whole_word = (
        len(orig_prefix) == len(original)
        or not orig_prefix
        or orig_prefix[-1].isspace()
        or original[len(orig_prefix)].isspace()
    )
    if not style and norm_prefix and prefix_is_whole_word:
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


def _wrap_words_to_lines(
    text: str,
    first_max_width: float,
    cont_max_width: float,
    fontname: str,
    fontsize: float,
    font_obj=None,
) -> list[str]:
    """Wrap prose (bullets or summary) by words within exact pixel widths."""
    words = (text or "").split()
    if not words:
        return []
    lines: list[str] = []
    current = ""
    limit = max(first_max_width, 40.0)
    for w in words:
        candidate = w if not current else (current + " " + w)
        if current and _measure_text(candidate, fontname, fontsize, font_obj) > limit:
            lines.append(current)
            current = w
            limit = max(cont_max_width, 40.0)
        else:
            current = candidate
    if current:
        lines.append(current)
    return lines


_BULLET_MARKER_CHARS = set("•*▪●◦‣▸►–·\uf0b7\uf0a7\uf0d8-")
_BULLET_PREFIX_RE = re.compile(r"^([•*▪●◦‣▸►–·\uf0b7\uf0a7\uf0d8]\s*|-\s+)")
_STRIP_LEADING_BULLET_RE = re.compile(r"^(?:[•*▪●◦‣▸►·\uf0b7\uf0a7\uf0d8]\s*|[-–]\s+)")


def _find_bullet_marker_geometry(page, first_box: pymupdf.Rect, first_spans: list[dict], bullet_prefix: str):
    """Locate (bullet_end_x, text_x0, text_span) so the original bullet glyph stays untouched.

    Works for both separate-span bullets (e.g. LaTeX '•' at x=31 + 'Applied' at x=43.7)
    and single-span bullets (e.g. '- Responsible for...'). Returns None if inseparable.
    """
    if not bullet_prefix or not first_spans:
        return None

    # Pass 1: separate leading bullet-glyph span(s) followed by text span.
    saw_bullet = False
    bullet_end_x = 0.0
    bullet_bbox = None
    first_text_span = None
    for sp in first_spans:
        raw_t = _normalize_pdf_text(sp.get("text") or "")
        stripped = raw_t.strip()
        if not stripped:
            continue
        if not saw_bullet and len(stripped) <= 2 and all(ch in _BULLET_MARKER_CHARS for ch in stripped):
            saw_bullet = True
            sb = pymupdf.Rect(sp["bbox"])
            bullet_end_x = max(bullet_end_x, float(sb.x1))
            bullet_bbox = sb if bullet_bbox is None else (bullet_bbox | sb)
            continue
        first_text_span = sp
        break

    if saw_bullet and first_text_span is not None:
        sbox = pymupdf.Rect(first_text_span["bbox"])
        text_x0 = float(sbox.x0)
        # If the text span starts with leading whitespace, jump to the first real word's x0.
        if (first_text_span.get("text") or "").startswith((" ", "\t", "\u00a0")):
            y_mid = (first_box.y0 + first_box.y1) / 2.0
            try:
                words = [
                    w for w in page.get_text("words", clip=sbox)
                    if w[1] <= y_mid <= w[3] and w[0] >= bullet_end_x - 1.5
                ]
                words.sort(key=lambda w: w[0])
                if words:
                    text_x0 = float(words[0][0])
            except Exception:
                pass
        if bullet_end_x - 1.5 <= text_x0 < first_box.x1 - 2.0:
            return bullet_end_x, text_x0, first_text_span

    # Pass 2: single-span bullet where marker and first word share the same span.
    y_mid = (first_box.y0 + first_box.y1) / 2.0
    try:
        words = [
            w for w in page.get_text("words", clip=first_box)
            if w[1] <= y_mid <= w[3] and w[0] >= first_box.x0 - 1.0
        ]
        words.sort(key=lambda w: w[0])
    except Exception:
        words = []
    if (
        len(words) >= 2
        and len(words[0][4]) <= 2
        and all(ch in _BULLET_MARKER_CHARS for ch in words[0][4])
    ):
        b_end = float(words[0][2])
        t_x0 = float(words[1][0])
        if b_end <= t_x0 + 0.5 and t_x0 < first_box.x1 - 2.0:
            t_span = first_text_span or next((sp for sp in first_spans if _span_has_text(sp)), first_spans[0])
            return b_end, t_x0, t_span

    return None


def _locate_pdf_bullet_block(document, page, original: str, improved: str, design: dict | None = None):
    """Locate a single-line OR wrapped multi-line/multi-span PDF bullet block for reflow replacement."""
    divider_x = _detect_column_divider_x(page)
    page_lines = [
        (page.number, line, line.get("spans", []))
        for block in page.get_text("dict")["blocks"]
        for line in block.get("lines", [])
        if _normalize_text("".join(s.get("text", "") for s in line.get("spans", []))).strip()
    ]
    page_lines = _merge_pdf_visual_lines(page_lines, divider_by_page={page.number: divider_x})
    if not page_lines:
        return None

    norm_orig = re.sub(r"\s+", " ", _normalize_pdf_text(original).strip()).lower()
    orig_words = norm_orig.split()
    if len(orig_words) < 2:
        return None
    anchor_3 = " ".join(orig_words[:min(3, len(orig_words))])
    anchor_2 = " ".join(orig_words[:2])
    orig_word_set = {w.strip(".,;:") for w in orig_words if len(w) > 2}

    # Score ALL candidate starting lines so bullets sharing the same first 2 words never collide.
    best_candidate = None
    best_overlap = 0.0
    for idx, (_, line, spans) in enumerate(page_lines):
        raw_line = _normalize_pdf_text("".join(s.get("text", "") for s in spans)).strip()
        low_line = re.sub(r"\s+", " ", raw_line).lower()
        stripped_low = _STRIP_LEADING_BULLET_RE.sub("", low_line)
        if not (norm_orig in stripped_low or stripped_low.startswith(anchor_3) or (len(anchor_2) >= 10 and stripped_low.startswith(anchor_2))):
            continue
        fbox = pymupdf.Rect(line["bbox"])
        b_col_x0, b_col_x1, b_is_two_col = _column_band_for_rect(page, fbox)
        reg_cand = _pick_regular_span(spans)
        fs_cand = float(reg_cand.get("size", 9.5))
        lh_cand = max(fs_cand * 1.22, fbox.height)
        blines = [(line, spans)]
        cbox = pymupdf.Rect(fbox)
        cnorm = stripped_low
        for _, nline, nspans in page_lines[idx + 1:]:
            if len(cnorm) >= len(norm_orig) + 4 and norm_orig in cnorm:
                break
            nbox = pymupdf.Rect(nline["bbox"])
            if not _line_belongs_to_column(nbox, b_col_x0, b_col_x1, b_is_two_col, divider_x):
                continue
            nraw = _normalize_pdf_text("".join(s.get("text", "") for s in nspans)).strip()
            if not nraw or (nbox.y0 - cbox.y1 > max(lh_cand * 0.65, 6.0)):
                break
            if _BULLET_PREFIX_RE.match(nraw) or match_top_level_section(nraw) or _is_section_boundary(nraw):
                break
            if nbox.x0 > fbox.x0 + 48 or nbox.x0 < fbox.x0 - 20:
                break
            blines.append((nline, nspans))
            cnorm = (cnorm + " " + re.sub(r"\s+", " ", nraw).lower()).strip()
            cbox = nbox
        found_set = {w.strip(".,;:") for w in cnorm.split() if len(w) > 2}
        overlap = (len(orig_word_set & found_set) / len(orig_word_set)) if orig_word_set else 1.0
        if overlap >= 0.6 and overlap > best_overlap:
            best_overlap = overlap
            best_candidate = (idx, blines)

    if best_candidate is None:
        return None

    _, block_lines = best_candidate
    first_line, first_spans = block_lines[0]
    first_box = pymupdf.Rect(first_line["bbox"])
    first_raw = _normalize_pdf_text("".join(s.get("text", "") for s in first_spans)).strip()
    bm = _BULLET_PREFIX_RE.match(first_raw)
    bullet_prefix = bm.group(1) if bm else ""

    # Preserve the template's original bullet marker pixel-identically whenever separable
    # so font, glyph size, bullet-to-text gap, and hanging indent match adjacent bullets 100%.
    bullet_geo = _find_bullet_marker_geometry(page, first_box, first_spans, bullet_prefix) if bullet_prefix else None
    preserve_bullet = bullet_geo is not None
    if preserve_bullet:
        bullet_end_x, text_x0, geo_text_span = bullet_geo
    else:
        bullet_end_x, text_x0, geo_text_span = 0.0, first_box.x0, None

    # Pick a regular (non-bold) content span across ALL lines of the bullet block,
    # preferring Line 1 so font/size/color match cleanly.
    all_block_spans = [sp for _, sps in block_lines for sp in sps]
    first_line_non_bold = [sp for sp in first_spans if _span_has_text(sp) and not _span_is_bold(sp)]
    non_bold_block = first_line_non_bold or [sp for sp in all_block_spans if _span_has_text(sp) and not _span_is_bold(sp)]
    if non_bold_block:
        reg_span = non_bold_block[0]
    elif design and design.get("body_span"):
        reg_span = dict(design["body_span"])
    else:
        reg_span = _pick_regular_span(all_block_spans)

    # CRITICAL: always take first_baseline from LINE 1 (first_spans), never from a continuation line!
    first_alnum = geo_text_span or next((sp for sp in first_spans if _span_has_text(sp)), None) or (first_spans[0] if first_spans else None)
    if first_alnum and first_alnum.get("origin"):
        first_baseline = float(first_alnum["origin"][1])
    else:
        first_baseline = float(first_box.y1 - 2.0)

    fontsize = float(reg_span.get("size", 9.5))
    # Match the resume's own measured baseline pitch when the original bullet spans 2+ lines.
    baselines = []
    for _, bsps in block_lines:
        fa = next((sp for sp in bsps if _span_has_text(sp)), None) or (bsps[0] if bsps else None)
        if fa and fa.get("origin"):
            baselines.append(float(fa["origin"][1]))
    measured_dys = [b2 - b1 for b1, b2 in zip(baselines, baselines[1:]) if fontsize * 0.9 <= (b2 - b1) <= fontsize * 2.0]
    if measured_dys:
        measured_dys.sort()
        line_height = max(min(measured_dys[len(measured_dys) // 2], fontsize * 1.55), fontsize * 1.08)
    else:
        line_height = max(fontsize * 1.22, min(first_box.height, fontsize * 1.45))

    union_rect = pymupdf.Rect(first_box)
    for bline, _ in block_lines[1:]:
        union_rect |= pymupdf.Rect(bline["bbox"])

    col_x0, col_x1, is_two_col = _column_band_for_rect(page, union_rect)
    # Clamp union_rect strictly inside its column so redaction never erases the divider or neighbor column.
    if is_two_col:
        union_rect.x0 = max(union_rect.x0, col_x0 + 0.5)
        union_rect.x1 = min(union_rect.x1, col_x1 - 0.5)

    right_limit = _column_right_limit(page, union_rect, first_baseline)
    if is_two_col:
        right_limit = min(right_limit, col_x1 - 7.0)
    elif right_limit < first_box.x0 + 180 and _page_is_single_column_below(page, union_rect.y1):
        right_limit = page.rect.width - 36

    cleaned_improved = improved.strip()
    if bullet_prefix:
        cleaned_improved = _STRIP_LEADING_BULLET_RE.sub("", cleaned_improved).strip() or cleaned_improved
    new_text = cleaned_improved if preserve_bullet else ((bullet_prefix + cleaned_improved) if bullet_prefix else cleaned_improved)
    fontname, used_fallback, font_obj, font_source = _pdf_font_info(document, page, reg_span, sample_text=new_text)
    new_text = _sanitize_text_for_font(new_text, font_obj, font_source)

    if len(block_lines) > 1:
        cont_spans = block_lines[1][1]
        cont_text_sp = next((sp for sp in cont_spans if _span_has_text(sp)), None) or cont_spans[0]
        cont_x0 = float(cont_text_sp["bbox"][0])
        line2_y0 = float(pymupdf.Rect(block_lines[1][0]["bbox"]).y0)
    elif preserve_bullet:
        # Exact hanging indent: wrapped continuation lines align directly under line 1's first word.
        cont_x0 = text_x0
        line2_y0 = None
    elif bullet_prefix:
        cont_x0 = first_box.x0 + _measure_text(bullet_prefix, fontname, fontsize, font_obj)
        line2_y0 = None
    else:
        cont_x0 = first_box.x0
        line2_y0 = None

    first_x0 = text_x0 if preserve_bullet else first_box.x0
    if is_two_col:
        first_x0 = max(first_x0, col_x0 + 1.0)
        cont_x0 = max(cont_x0, col_x0 + 1.0)

    # Guard: if the computed redaction start would leave no text width, fall back to full-line replacement.
    if preserve_bullet:
        text_redact_x0 = max(first_x0 - 0.6, bullet_end_x + 0.3)
        if text_redact_x0 >= union_rect.x1 - 2.0:
            preserve_bullet = False
            new_text = bullet_prefix + cleaned_improved
            first_x0 = max(first_box.x0, col_x0 + 1.0) if is_two_col else first_box.x0
            if len(block_lines) == 1:
                cont_x0 = first_x0 + _measure_text(bullet_prefix, fontname, fontsize, font_obj)

    bg_color = _sample_background_color(page, union_rect)
    plan = {
        "mode": "block_reflow",
        "block_rect": union_rect,
        "col_x0": col_x0,
        "col_x1": col_x1,
        "is_two_col": is_two_col,
        "first_x0": first_x0,
        "cont_x0": cont_x0,
        "right_limit": right_limit,
        "first_baseline": first_baseline,
        "new_text": new_text,
        "fontname": fontname,
        "font_obj": font_obj,
        "font_source": font_source,
        "fontsize": fontsize,
        "line_height": line_height,
        "color": _pdf_color(reg_span),
        "bg_color": bg_color,
        "tinted": _is_tinted(bg_color),
        "fallback_font": used_fallback,
    }
    if preserve_bullet:
        plan["preserve_bullet"] = True
        plan["bullet_redact_x0"] = max(first_x0 - 0.6, bullet_end_x + 0.3)
        plan["first_line_y1"] = float(first_box.y1)
        plan["line2_y0"] = line2_y0
    return plan


def _apply_pdf_block_reflow(document, page_number: int, plan: dict) -> None:
    """Replace a PDF text block (bullet or summary), shifting ONLY that column downward when taller."""
    page = document[page_number]
    w, h = page.rect.width, page.rect.height
    rect = pymupdf.Rect(plan["block_rect"])
    if "col_x0" in plan and "col_x1" in plan:
        col_x0, col_x1, is_two_col = float(plan["col_x0"]), float(plan["col_x1"]), bool(plan.get("is_two_col"))
    else:
        col_x0, col_x1, is_two_col = _column_band_for_rect(page, rect)
    first_x0 = float(plan["first_x0"])
    cont_x0 = float(plan["cont_x0"])
    right_limit = min(float(plan["right_limit"]), col_x1 - 7.0) if is_two_col else float(plan["right_limit"])
    first_baseline = float(plan["first_baseline"])
    fontname = plan["fontname"]
    font_obj = plan.get("font_obj")
    font_source = plan.get("font_source")
    fontsize = float(plan["fontsize"])
    line_height = float(plan["line_height"])
    color = plan["color"]
    bg_color = plan.get("bg_color", (1, 1, 1))
    new_text = plan["new_text"]

    first_max = max(right_limit - first_x0, 50.0)
    cont_max = max(right_limit - cont_x0, 50.0)
    lines = _wrap_words_to_lines(new_text, first_max, cont_max, fontname, fontsize, font_obj=font_obj)
    if not lines:
        return

    pad_rect = pymupdf.Rect(
        max(rect.x0 - 0.6, col_x0 + 1.0 if is_two_col else 0.0),
        max(rect.y0 - 0.5, 0.0),
        min(rect.x1 + 0.6, col_x1 - 1.0 if is_two_col else w),
        min(rect.y1 + 0.6, h),
    )
    if plan.get("min_redact_y0") is not None:
        pad_rect.y0 = max(pad_rect.y0, float(plan["min_redact_y0"]))

    # Keep the original bullet glyph strictly outside the redaction rect(s) when separable.
    redact_rects = [pad_rect]
    keep_bullet_rect = None
    if plan.get("preserve_bullet") and plan.get("bullet_redact_x0") is not None:
        bx0 = min(max(float(plan["bullet_redact_x0"]), pad_rect.x0), pad_rect.x1 - 1.0)
        line2_y0 = plan.get("line2_y0")
        if line2_y0 is None or cont_x0 >= bx0 - 0.5:
            # Hanging indent (or single line): bullet gutter is clear for the full block height.
            redact_rects = [pymupdf.Rect(bx0, pad_rect.y0, pad_rect.x1, pad_rect.y1)]
            keep_bullet_rect = pymupdf.Rect(col_x0, pad_rect.y0, bx0, pad_rect.y1)
        else:
            # Non-hanging bullet: preserve bullet on line 1, redact full width on lines 2+.
            split_y12 = min(max(float(plan.get("first_line_y1", pad_rect.y1)), float(line2_y0) - 0.3), float(line2_y0))
            split_y12 = max(pad_rect.y0 + 1.0, min(split_y12, pad_rect.y1))
            redact_rects = [
                pymupdf.Rect(bx0, pad_rect.y0, pad_rect.x1, split_y12),
                pymupdf.Rect(pad_rect.x0, split_y12, pad_rect.x1, pad_rect.y1),
            ]
            keep_bullet_rect = pymupdf.Rect(col_x0, pad_rect.y0, bx0, split_y12)

    def _apply_block_redactions(target_page) -> None:
        for rr in redact_rects:
            if rr.width > 0.2 and rr.height > 0.2:
                target_page.add_redact_annot(rr, fill=bg_color, cross_out=False)
        target_page.apply_redactions(images=0, graphics=0)

    drawn_bottom = first_baseline + (len(lines) - 1) * line_height + fontsize * 0.28
    needed_height = len(lines) * line_height
    old_height = max(pad_rect.height, line_height)
    extra_needed = max(needed_height - old_height, drawn_bottom - pad_rect.y1)

    # Case A: fits inside existing block height — clean in-place redact + redraw strictly inside column.
    if extra_needed <= 2.5:
        _apply_block_redactions(page)
        eff_font = _ensure_page_font(page, fontname, font_source)
        y = first_baseline
        for idx, tline in enumerate(lines):
            lx = first_x0 if idx == 0 else cont_x0
            _draw_text_safe(page, (lx, y), tline, fontname=eff_font, fontsize=fontsize, color=color, font_source=font_source)
            y += line_height
        return

    # Case B: taller than original — shift ONLY this column's lower content downward.
    # On two-column pages, the vertical divider and opposite column stay 100% untouched!
    shift_pt = max(extra_needed + 2.0, drawn_bottom - pad_rect.y1 + 2.5)
    col_bottom = _column_content_bottom(page, col_x0, col_x1) if is_two_col else _page_content_bottom(page)
    can_shift = (col_bottom + shift_pt <= h - 14) and (is_two_col or _page_is_single_column_below(page, pad_rect.y1))
    if can_shift:
        # Redact ONLY the old text inside this column on the snapshot copy (bullet marker stays untouched).
        _apply_block_redactions(page)
        src_bytes = document.tobytes()
        orig_links = list(page.get_links())
        new_page = document.new_page(pno=page_number, width=w, height=h)

        def _paste_region(src_rect: pymupdf.Rect, dst_rect: pymupdf.Rect) -> None:
            if src_rect.width <= 0.5 or src_rect.height <= 0.5:
                return
            sdoc = pymupdf.open(stream=src_bytes, filetype="pdf")
            try:
                sp = sdoc[page_number]
                if src_rect.y0 > 0.5:
                    sp.add_redact_annot(pymupdf.Rect(0, 0, w, src_rect.y0), fill=False, cross_out=False)
                if src_rect.y1 < h - 0.5:
                    sp.add_redact_annot(pymupdf.Rect(0, src_rect.y1, w, h), fill=False, cross_out=False)
                if src_rect.x0 > 0.5:
                    sp.add_redact_annot(pymupdf.Rect(0, 0, src_rect.x0, h), fill=False, cross_out=False)
                if src_rect.x1 < w - 0.5:
                    sp.add_redact_annot(pymupdf.Rect(src_rect.x1, 0, w, h), fill=False, cross_out=False)
                if src_rect.y0 > 0.5 or src_rect.y1 < h - 0.5 or src_rect.x0 > 0.5 or src_rect.x1 < w - 0.5:
                    sp.apply_redactions(images=0, graphics=0)
                new_page.show_pdf_page(dst_rect, sdoc, page_number, clip=src_rect)
            finally:
                sdoc.close()

        split_top = pad_rect.y0
        split_bot = pad_rect.y1

        # Keep the opposite column and vertical divider 100% untouched.
        if is_two_col:
            if col_x0 > 0.5:
                _paste_region(pymupdf.Rect(0, 0, col_x0, h), pymupdf.Rect(0, 0, col_x0, h))
            if col_x1 < w - 0.5:
                _paste_region(pymupdf.Rect(col_x1, 0, w, h), pymupdf.Rect(col_x1, 0, w, h))

        # Copy the upper part of the edited column cleanly.
        if split_top > 0.5:
            _paste_region(pymupdf.Rect(col_x0, 0, col_x1, split_top), pymupdf.Rect(col_x0, 0, col_x1, split_top))

        # Copy the preserved original bullet glyph band seamlessly at exact original coordinates.
        if keep_bullet_rect is not None and keep_bullet_rect.width > 0.5 and keep_bullet_rect.height > 0.5:
            kb = pymupdf.Rect(
                keep_bullet_rect.x0,
                max(keep_bullet_rect.y0, split_top),
                keep_bullet_rect.x1,
                min(keep_bullet_rect.y1, split_bot),
            )
            _paste_region(kb, kb)

        # Draw wrapped replacement block strictly inside the edited column.
        eff_font = _ensure_page_font(new_page, fontname, font_source)
        y = first_baseline
        for idx, tline in enumerate(lines):
            lx = first_x0 if idx == 0 else cont_x0
            _draw_text_safe(new_page, (lx, y), tline, fontname=eff_font, fontsize=fontsize, color=color, font_source=font_source)
            y += line_height

        # Shift ONLY this column's lower slice downward.
        tail_src_end = max(split_bot, h - shift_pt)
        if tail_src_end > split_bot:
            _paste_region(
                pymupdf.Rect(col_x0, split_bot, col_x1, tail_src_end),
                pymupdf.Rect(col_x0, split_bot + shift_pt, col_x1, tail_src_end + shift_pt),
            )

        for link in orig_links:
            fr = link.get("from")
            if fr is None:
                continue
            r = pymupdf.Rect(fr)
            in_col = (not is_two_col) or (r.x1 > col_x0 + 2 and r.x0 < col_x1 - 2)
            lc = dict(link)
            if in_col and r.y0 >= split_bot - 1:
                lc["from"] = pymupdf.Rect(r.x0, r.y0 + shift_pt, r.x1, r.y1 + shift_pt)
            try:
                new_page.insert_link(lc)
            except Exception:
                pass

        document.delete_page(page_number + 1)
        return

    # Case C: this column is full to the bottom — gently scale down strictly inside the column.
    chosen_size = fontsize
    chosen_lh = line_height
    chosen_lines = lines
    for scale in (0.94, 0.88, 0.84, 0.80, 0.76):
        cand_size = max(round(fontsize * scale, 2), 7.5)
        cand_lh = max(cand_size * 1.12, cand_size + 0.8)
        cand_lines = _wrap_words_to_lines(new_text, first_max, cont_max, fontname, cand_size, font_obj=font_obj)
        chosen_size, chosen_lh, chosen_lines = cand_size, cand_lh, cand_lines
        if len(cand_lines) * cand_lh <= old_height + 2.5:
            break

    _apply_block_redactions(page)
    eff_font = _ensure_page_font(page, fontname, font_source)
    y = first_baseline
    for idx, tline in enumerate(chosen_lines):
        lx = first_x0 if idx == 0 else cont_x0
        _draw_text_safe(page, (lx, y), tline, fontname=eff_font, fontsize=chosen_size, color=color, font_source=font_source)
        y += chosen_lh


def _apply_pdf_summary_override(document, summary_override: str, design: dict | None = None) -> None:
    """Replace an existing PDF Summary/Objective section (or insert above first section)."""
    text = (summary_override or "").strip()
    if not text:
        return

    summary_heading = None
    summary_col = None  # (col_x0, col_x1, is_two_col, divider_x)
    first_section = None
    body_lines = []
    in_summary = False

    for page_number, page in enumerate(document):
        divider_x = _detect_column_divider_x(page)
        page_lines = [
            (page_number, line, line.get("spans", []))
            for block in page.get_text("dict")["blocks"]
            for line in block.get("lines", [])
            if _normalize_text("".join(s.get("text", "") for s in line.get("spans", []))).strip()
        ]
        page_lines = _merge_pdf_visual_lines(page_lines, divider_by_page={page_number: divider_x})
        for _, line, spans in page_lines:
            lbox = pymupdf.Rect(line["bbox"])
            ltext = _normalize_text("".join(s.get("text", "") for s in spans)).strip()
            sec = match_top_level_section(ltext)
            if first_section is None and sec in ("experience", "projects", "education", "skills"):
                first_section = (page_number, line, spans)
            if sec == "summary" and summary_heading is None:
                summary_heading = (page_number, line, spans)
                sc_x0, sc_x1, sc_two = _column_band_for_rect(page, lbox)
                summary_col = (sc_x0, sc_x1, sc_two, divider_x)
                in_summary = True
                continue
            if in_summary and summary_heading is not None:
                hpno, hline, _ = summary_heading
                hbox = pymupdf.Rect(hline["bbox"])
                sc_x0, sc_x1, sc_two, sdiv = summary_col
                # Stay strictly inside the Summary heading's own column on two-column resumes!
                if page_number == hpno:
                    if not _line_belongs_to_column(lbox, sc_x0, sc_x1, sc_two, sdiv):
                        continue
                    # Never pull lines positioned above the Summary heading (e.g. Contact rows in a sidebar).
                    if lbox.y0 < hbox.y1 - 4.0:
                        continue
                    # Even without a detected divider, ignore lines clearly offset in another column.
                    if not sc_two and (lbox.x1 < hbox.x0 - 12.0 or lbox.x0 > hbox.x1 + 140.0):
                        continue
                    # Stop if there is a large vertical gap after we've already collected body lines.
                    if body_lines and body_lines[-1][0] == page_number:
                        prev_box = pymupdf.Rect(body_lines[-1][1]["bbox"])
                        if lbox.y0 - prev_box.y1 > max(prev_box.height * 1.9, 26.0):
                            in_summary = False
                            break
                if (sec and sec != "summary") or (
                    len(ltext.split()) <= 6 and "," not in ltext and _is_section_boundary(ltext)
                ):
                    in_summary = False
                    break
                body_lines.append((page_number, line, spans))
        if summary_heading and not in_summary:
            break

    if summary_heading and body_lines:
        hpno, hline, _ = summary_heading
        hbox = pymupdf.Rect(hline["bbox"])
        pno = body_lines[0][0]
        same_page_body = [(bpno, bline, bsps) for bpno, bline, bsps in body_lines if bpno == pno]
        first_box = pymupdf.Rect(same_page_body[0][1]["bbox"])
        union = pymupdf.Rect(first_box)
        for _, bline, _ in same_page_body[1:]:
            union |= pymupdf.Rect(bline["bbox"])
        page = document[pno]
        divider_x = _detect_column_divider_x(page)
        col_x0, col_x1, is_two_col = (
            summary_col[:3] if (summary_col and pno == hpno) else _column_band_for_rect(page, hbox if pno == hpno else union)
        )
        # Re-clamp union strictly inside the Summary's column so Contact & vertical divider are never touched!
        if is_two_col:
            union.x0 = max(union.x0, col_x0 + 1.0)
            union.x1 = min(union.x1, col_x1 - 1.0)
        all_sum_spans = [sp for _, _, sps in same_page_body for sp in sps]
        non_bold_sum = [sp for sp in all_sum_spans if _span_has_text(sp) and not _span_is_bold(sp)]
        if non_bold_sum:
            reg_span = non_bold_sum[0]
        elif design and design.get("body_span"):
            reg_span = dict(design["body_span"])
            reg_span["origin"] = same_page_body[0][2][0].get("origin", (first_box.x0, first_box.y1 - 2))
        else:
            reg_span = _pick_regular_span(same_page_body[0][2])
        fontsize = float(reg_span.get("size", 9.5))
        # Match the resume's own measured line pitch when the existing summary spans 2+ lines.
        baselines = []
        for _, bline, bsps in same_page_body:
            fa = next((sp for sp in bsps if _span_has_text(sp)), None) or (bsps[0] if bsps else None)
            if fa and fa.get("origin"):
                baselines.append(float(fa["origin"][1]))
        measured_dys = [b2 - b1 for b1, b2 in zip(baselines, baselines[1:]) if fontsize * 0.9 <= (b2 - b1) <= fontsize * 2.1]
        if measured_dys:
            measured_dys.sort()
            lh = max(min(measured_dys[len(measured_dys) // 2], fontsize * 1.55), fontsize * 1.12)
        else:
            lh = max(fontsize * 1.24, first_box.height)

        fontname, used_fb, fobj, fsrc = _pdf_font_info(document, page, reg_span, sample_text=text)
        text = _sanitize_text_for_font(text, fobj, fsrc)
        bg = _sample_background_color(page, union)
        start_x = max(first_box.x0, col_x0 + 1.5) if is_two_col else first_box.x0
        right_lim = (col_x1 - 7.0) if is_two_col else (page.rect.width - max(36.0, first_box.x0))
        if divider_x is not None and not is_two_col:
            # Guard in case a full-width summary starts near the left edge above a divider.
            if union.y1 <= hbox.y1 + 2.0:
                right_lim = page.rect.width - max(36.0, first_box.x0)
        first_sum_alnum = next((sp for sp in same_page_body[0][2] if _span_has_text(sp)), None) or same_page_body[0][2][0]
        sum_baseline = float(first_sum_alnum.get("origin", (start_x, first_box.y1 - 2))[1])
        # Never let the redaction fill paint over a horizontal rule separating the Summary heading from its body.
        min_redact_y0 = None
        if pno == hpno:
            hrule_y = _find_horizontal_rule_y_between(page, hbox.y0, first_box.y0 + 3.0, col_x0 if is_two_col else hbox.x0, col_x1 if is_two_col else page.rect.width)
            if hrule_y is not None:
                min_redact_y0 = hrule_y + 1.2
        plan = {
            "block_rect": union,
            "col_x0": col_x0,
            "col_x1": col_x1,
            "is_two_col": is_two_col,
            "first_x0": start_x,
            "cont_x0": start_x,
            "right_limit": right_lim,
            "first_baseline": sum_baseline,
            "min_redact_y0": min_redact_y0,
            "new_text": text,
            "fontname": fontname,
            "font_obj": fobj,
            "font_source": fsrc,
            "fontsize": fontsize,
            "line_height": lh,
            "color": _pdf_color(reg_span),
            "bg_color": bg,
            "fallback_font": used_fb,
        }
        _apply_pdf_block_reflow(document, pno, plan)
        return

    # No Summary section found: insert compact SUMMARY heading + paragraph above the first major section.
    if first_section is not None:
        pno, fline, fspans = first_section
        page = document[pno]
        w, h = page.rect.width, page.rect.height
        fbox = pymupdf.Rect(fline["bbox"])
        bold_span = (design.get("heading_span") if design else None) or _pick_bold_span(fspans)
        reg_span = (design.get("body_span") if design else None) or _pick_regular_span(fspans)
        h_size = float(bold_span.get("size", 10.5))
        b_size = min(float(reg_span.get("size", 9.5)), h_size - 0.5) if h_size > 9 else 9.0
        b_size = max(b_size, 8.5)
        b_lh = max(b_size * 1.22, 10.5)
        h_font, _, _, h_src = _pdf_font_info(document, page, bold_span, sample_text="SUMMARY")
        b_font, _, b_fobj, b_src = _pdf_font_info(document, page, reg_span, sample_text=text)
        x0 = fbox.x0
        right_lim = w - max(36.0, x0)
        lines = _wrap_words_to_lines(text, right_lim - x0, right_lim - x0, b_font, b_size, font_obj=b_fobj)
        insert_height = h_size + 5.0 + len(lines) * b_lh + 8.0
        col_x0, col_x1, is_two_col = _column_band_for_rect(page, fbox)
        if is_two_col:
            x0 = max(fbox.x0, col_x0 + 1.5)
            right_lim = col_x1 - 7.0
            lines = _wrap_words_to_lines(text, right_lim - x0, right_lim - x0, b_font, b_size, font_obj=b_fobj)
            insert_height = h_size + 5.0 + len(lines) * b_lh + 8.0
            col_bottom = _column_content_bottom(page, col_x0, col_x1)
            if col_bottom + insert_height > h - 14:
                return
        else:
            content_bottom = _page_content_bottom(page)
            if not (_page_is_single_column_below(page, fbox.y0) and content_bottom + insert_height <= h - 14):
                return

        src_bytes = document.tobytes()
        orig_links = list(page.get_links())
        new_page = document.new_page(pno=pno, width=w, height=h)

        def _paste_band(src_rect: pymupdf.Rect, dst_rect: pymupdf.Rect) -> None:
            if src_rect.width <= 0.5 or src_rect.height <= 0.5:
                return
            sdoc = pymupdf.open(stream=src_bytes, filetype="pdf")
            try:
                sp = sdoc[pno]
                if src_rect.y0 > 0.5:
                    sp.add_redact_annot(pymupdf.Rect(0, 0, w, src_rect.y0), fill=False, cross_out=False)
                if src_rect.y1 < h - 0.5:
                    sp.add_redact_annot(pymupdf.Rect(0, src_rect.y1, w, h), fill=False, cross_out=False)
                if src_rect.x0 > 0.5:
                    sp.add_redact_annot(pymupdf.Rect(0, 0, src_rect.x0, h), fill=False, cross_out=False)
                if src_rect.x1 < w - 0.5:
                    sp.add_redact_annot(pymupdf.Rect(src_rect.x1, 0, w, h), fill=False, cross_out=False)
                if src_rect.y0 > 0.5 or src_rect.y1 < h - 0.5 or src_rect.x0 > 0.5 or src_rect.x1 < w - 0.5:
                    sp.apply_redactions(images=0, graphics=0)
                new_page.show_pdf_page(dst_rect, sdoc, pno, clip=src_rect)
            finally:
                sdoc.close()

        split_y = max(fbox.y0 - 4.0, 0.0)
        if is_two_col:
            if col_x0 > 0.5:
                _paste_band(pymupdf.Rect(0, 0, col_x0, h), pymupdf.Rect(0, 0, col_x0, h))
            if col_x1 < w - 0.5:
                _paste_band(pymupdf.Rect(col_x1, 0, w, h), pymupdf.Rect(col_x1, 0, w, h))
        if split_y > 0.5:
            _paste_band(pymupdf.Rect(col_x0, 0, col_x1, split_y), pymupdf.Rect(col_x0, 0, col_x1, split_y))

        eff_h_font = _ensure_page_font(new_page, h_font, h_src)
        eff_b_font = _ensure_page_font(new_page, b_font, b_src)
        hy = split_y + h_size + 1.0
        _draw_text_safe(new_page, (x0, hy), "SUMMARY", fontname=eff_h_font, fontsize=h_size, color=_pdf_color(bold_span), font_source=h_src)
        by = hy + b_lh + 2.0
        for tline in lines:
            _draw_text_safe(new_page, (x0, by), tline, fontname=eff_b_font, fontsize=b_size, color=_pdf_color(reg_span), font_source=b_src)
            by += b_lh

        tail_end = max(split_y, h - insert_height)
        if tail_end > split_y:
            _paste_band(
                pymupdf.Rect(col_x0, split_y, col_x1, tail_end),
                pymupdf.Rect(col_x0, split_y + insert_height, col_x1, tail_end + insert_height),
            )
        for link in orig_links:
            fr = link.get("from")
            if fr is None:
                continue
            r = pymupdf.Rect(fr)
            in_col = (not is_two_col) or (r.x1 > col_x0 + 2 and r.x0 < col_x1 - 2)
            lc = dict(link)
            if in_col and r.y0 >= split_y - 1:
                lc["from"] = pymupdf.Rect(r.x0, r.y0 + insert_height, r.x1, r.y1 + insert_height)
            try:
                new_page.insert_link(lc)
            except Exception:
                pass
        document.delete_page(pno + 1)


def _replace_pdf_bullets(document, rewrites, strict: bool = False, design: dict | None = None) -> list[str]:
    skipped = []
    for original, improved in rewrites:
        found = False
        failure = None
        for page_index in range(len(document)):
            page = document[page_index]
            # 1. Fast exact single-line in-place replacement (preserves inline mixed spans when it fits).
            plan, err = _locate_pdf_bullet_target(document, page, original, improved)
            if plan is not None:
                bounds = pymupdf.Rect(plan["bounds"])
                bounds.x0 -= 0.5
                bounds.x1 += 0.5
                bounds.y0 -= 0.5
                bounds.y1 += 0.5
                page.add_redact_annot(bounds, fill=plan["bg_color"], cross_out=False)
                page.apply_redactions(images=0, graphics=0)
                eff_font = _ensure_page_font(page, plan["fontname"], plan.get("font_source"))
                _draw_text_safe(
                    page,
                    (bounds.x0 + 0.5, plan["baseline"]),
                    plan["text"],
                    fontname=eff_font,
                    fontsize=plan["fontsize"],
                    color=plan["color"],
                    font_source=plan.get("font_source"),
                )
                found = True
                break

            # 2. Fallback: wrapped/longer/multi-span bullet block replacement with vector reflow.
            block_plan = _locate_pdf_bullet_block(document, page, original, improved, design=design)
            if block_plan is not None:
                _apply_pdf_block_reflow(document, page_index, block_plan)
                found = True
                break

            if err and not failure:
                failure = err
        if not found:
            msg = failure or (
                "A suggested PDF bullet could not be located exactly; "
                "the original PDF was left unchanged."
            )
            if strict:
                raise ValueError(msg)
            skipped.append(original)
    return skipped


def _merge_pdf_visual_lines(raw_lines, divider_by_page: dict[int, float | None] | None = None):
    """Merge PDF line fragments that share the same visual baseline within a single column.

    LaTeX/Word PDFs often split one line (e.g. 'Data Analytics: SQL ' | 'Pandas, Tableau.')
    into separate line dicts when kerning, bolding, or font changes occur. Merging fragments
    with small horizontal gaps (while NEVER crossing a detected 2-column divider or wide
    gutter) restores the true visual line so placement, column width, and wrapping match
    what the reader sees.
    """
    if len(raw_lines) <= 1:
        return raw_lines
    by_page: dict[int, list] = {}
    for entry in raw_lines:
        by_page.setdefault(entry[0], []).append(entry)

    merged_all = []
    for page_number, entries in by_page.items():
        divider_x = divider_by_page.get(page_number) if divider_by_page else None

        # Sort top-to-bottom by baseline, then left-to-right by x0.
        def _baseline(e):
            _, line, spans = e
            if spans and spans[0].get("origin"):
                return float(spans[0]["origin"][1])
            return (float(line["bbox"][1]) + float(line["bbox"][3])) / 2

        entries.sort(key=lambda e: (round(_baseline(e), 1), float(e[1]["bbox"][0])))
        groups: list[list] = []
        for entry in entries:
            by = _baseline(entry)
            if groups and abs(by - _baseline(groups[-1][0])) <= 3.0:
                groups[-1].append(entry)
            else:
                groups.append([entry])

        for row in groups:
            row.sort(key=lambda e: float(e[1]["bbox"][0]))
            cur_pno, cur_line, cur_spans = row[0]
            cur_box = pymupdf.Rect(cur_line["bbox"])
            cur_spans = list(cur_spans)
            for nxt_pno, nxt_line, nxt_spans in row[1:]:
                nxt_box = pymupdf.Rect(nxt_line["bbox"])
                fs = float(cur_spans[-1].get("size", 10)) if cur_spans else 10.0
                gap = nxt_box.x0 - cur_box.x1
                crosses_divider = (
                    divider_x is not None
                    and cur_box.x1 <= divider_x + 4.0
                    and nxt_box.x0 >= divider_x - 4.0
                )
                # Merge same-line fragments (small gap); NEVER cross a 2-column divider or wide gutter.
                if (not crosses_divider) and gap <= max(fs * 2.2, 24.0):
                    cur_box |= nxt_box
                    cur_spans.extend(nxt_spans)
                else:
                    merged_all.append((cur_pno, {"bbox": tuple(cur_box)}, cur_spans))
                    cur_pno, cur_box, cur_spans = nxt_pno, nxt_box, list(nxt_spans)
            merged_all.append((cur_pno, {"bbox": tuple(cur_box)}, cur_spans))
    return merged_all


def _pdf_heading_style(spans) -> dict:
    """Capture a PDF heading's visual style (max font size, bold, ALL-CAPS)."""
    text_spans = [s for s in spans if _span_has_text(s)]
    raw = _normalize_text("".join(s.get("text", "") for s in spans)).strip()
    alpha = re.sub(r"[^A-Za-z]", "", raw)
    return {
        "size": max((float(s.get("size", 0)) for s in text_spans), default=0.0),
        "bold": bool(text_spans) and all(_span_is_bold(s) for s in text_spans),
        "upper": len(alpha) >= 4 and alpha.isupper(),
    }


def _looks_like_pdf_peer_heading(spans, text: str, skill_heading_style: dict | None, seen_body_size: float | None = None) -> bool:
    """Detect a new top-level section heading in a PDF by matching the Skills heading's typography."""
    if not skill_heading_style or not text or "," in text or text.endswith(".") or ":" in text:
        return False
    words = text.split()
    if not (1 <= len(words) <= 5):
        return False
    cur = _pdf_heading_style(spans)
    h_size = skill_heading_style["size"]
    h_bold = skill_heading_style["bold"]
    h_upper = skill_heading_style["upper"]
    if h_upper and not cur["upper"]:
        return False
    if h_bold and not cur["bold"]:
        return False
    if cur["size"] + 0.5 < h_size:
        return False
    # Avoid falsely tripping on a plain un-coloned subheading line unless heading is ALL-CAPS
    # or clearly larger than the body text inside Skills.
    if cur["upper"] and h_upper:
        return True
    if seen_body_size is not None and h_size >= seen_body_size + 0.6 and cur["size"] >= h_size - 0.5:
        return True
    return False


def _collect_pdf_skills_section(document):
    """Return (skill_heading, section_lines, next_heading) for the PDF Skills section."""
    raw_lines = []
    skill_heading = None
    skill_col = None  # (col_x0, col_x1, is_two_col, divider_x)
    skill_heading_style = None
    seen_body_size = None
    next_heading = None
    active = False
    for page_number, page in enumerate(document):
        divider_x = _detect_column_divider_x(page)
        # Collect all text lines on the page and sort visually so fragments stay in order.
        page_lines = [
            (page_number, line, line.get("spans", []))
            for block in page.get_text("dict")["blocks"]
            for line in block.get("lines", [])
            if _normalize_text("".join(span["text"] for span in line.get("spans", []))).strip()
        ]
        page_lines = _merge_pdf_visual_lines(page_lines, divider_by_page={page_number: divider_x})
        for _, line, spans in page_lines:
            lbox = pymupdf.Rect(line["bbox"])
            text = _normalize_text("".join(span["text"] for span in spans)).strip()
            if not text:
                continue
            matched_sec = match_top_level_section(text)
            if matched_sec == "skills":
                if active:
                    hpno, _ = skill_heading
                    if page_number == hpno and skill_col and not _line_belongs_to_column(lbox, *skill_col):
                        continue
                    raw_lines.append((page_number, line, spans))
                else:
                    skill_heading = (page_number, line)
                    sc_x0, sc_x1, sc_two = _column_band_for_rect(page, lbox)
                    skill_col = (sc_x0, sc_x1, sc_two, divider_x)
                    skill_heading_style = _pdf_heading_style(spans)
                    active = True
                continue
            if active:
                hpno, hline = skill_heading
                if page_number == hpno and skill_col:
                    if not _line_belongs_to_column(lbox, *skill_col):
                        continue
                    if lbox.y0 < pymupdf.Rect(hline["bbox"]).y1 - 3.0:
                        continue
                if (
                    (matched_sec and matched_sec != "skills")
                    or _is_section_boundary(text)
                    or _looks_like_pdf_peer_heading(spans, text, skill_heading_style, seen_body_size)
                ):
                    next_heading = (page_number, line)
                    active = False
                    break
                reg_s = _pick_regular_span(spans)
                if reg_s and reg_s.get("size"):
                    sz = float(reg_s["size"])
                    seen_body_size = sz if seen_body_size is None else min(seen_body_size, sz)
                raw_lines.append((page_number, line, spans))
        if next_heading:
            break
    return skill_heading, raw_lines, next_heading


def parse_pdf_resume_structure(source: bytes) -> dict | None:
    """Analyze a PDF's Skills section directly with PyMuPDF visual heading boundaries.

    Guarantees the UI layout chips & dropdowns match tailor_pdf() 1-to-1 and never
    leak Education or other non-Skills sections into the Skills subheading list.
    """
    try:
        document = pymupdf.open(stream=source, filetype="pdf")
    except Exception:
        return None
    try:
        skill_heading, section_lines, next_heading = _collect_pdf_skills_section(document)
        if skill_heading is None:
            return None
        # Recover the exact visual heading label from the PDF page.
        hpno, hline = skill_heading
        hbox = pymupdf.Rect(hline["bbox"])
        heading_raw = _normalize_text(document[hpno].get_text("text", clip=hbox)).strip() or "Skills"
        heading_title = _display_heading_title(heading_raw)

        synth_lines = [heading_raw] + [
            _normalize_text("".join(s["text"] for s in spans)).strip()
            for _, _, spans in section_lines
        ]
        # Peek at the boundary line ONLY if it's an inline non-major protected row
        # (e.g. 'Certifications: AWS...' or 'Languages: English, Spanish') so the UI
        # still shows the protected badge without ever exposing Education/Experience.
        if next_heading is not None:
            npno, nline = next_heading
            nbox = pymupdf.Rect(nline["bbox"])
            next_text = _normalize_text(document[npno].get_text("text", clip=nbox)).strip()
            next_sec = match_top_level_section(next_text)
            if next_text and next_sec not in ("education", "experience", "projects", "summary"):
                # Scan inline protected rows (e.g., Languages:, Certifications:) until a real major section.
                ndiv = _detect_column_divider_x(document[npno])
                page_lines = _merge_pdf_visual_lines([
                    (npno, line, line.get("spans", []))
                    for block in document[npno].get_text("dict")["blocks"]
                    for line in block.get("lines", [])
                    if _normalize_text("".join(span["text"] for span in line.get("spans", []))).strip()
                ], divider_by_page={npno: ndiv})
                started = False
                for _, cand_line, cand_spans in page_lines:
                    cbox = pymupdf.Rect(cand_line["bbox"])
                    ctext = _normalize_text("".join(s["text"] for s in cand_spans)).strip()
                    if not started:
                        if abs(cbox.y0 - nbox.y0) <= 2.5 and abs(cbox.x0 - nbox.x0) <= 6.0:
                            started = True
                        else:
                            continue
                    csec = match_top_level_section(ctext)
                    if csec in ("education", "experience", "projects", "summary"):
                        break
                    if ":" in ctext and is_non_skill_label(ctext.split(":", 1)[0], ctext.split(":", 1)[1]):
                        synth_lines.append(ctext)
                    else:
                        break
        struct = parse_resume_structure("\n".join(synth_lines))
        struct["heading_label"] = heading_title
        return struct
    finally:
        document.close()


def _page_content_bottom(page) -> float:
    """Lowest y coordinate occupied by visible text on the page."""
    bottom = 0.0
    for block in page.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        bbox = block.get("bbox")
        if bbox:
            for line in block.get("lines", []):
                if any((s.get("text") or "").strip() for s in line.get("spans", [])):
                    bottom = max(bottom, float(line["bbox"][3]))
    return bottom


def _page_is_single_column_below(page, split_y: float) -> bool:
    """Return True if the region below split_y has no significant side-by-side columns."""
    mid = page.rect.width * 0.48
    left_blocks, right_blocks = [], []
    for block in page.get_text("blocks"):
        x0, y0, x1, y1, text = block[0], block[1], block[2], block[3], str(block[4])
        if not text.strip() or y1 <= split_y:
            continue
        if len(text.split()) < 2:
            continue
        if x1 < page.rect.width * 0.55 and x0 < mid * 0.65:
            left_blocks.append((y0, y1))
        elif x0 > page.rect.width * 0.48:
            right_blocks.append((y0, y1))
    overlaps = sum(
        1 for ly0, ly1 in left_blocks
        for ry0, ry1 in right_blocks
        if min(ly1, ry1) - max(ly0, ry0) > 12
    )
    return overlaps < 2


def _plan_pdf_insert_at_line(
    document,
    page_number,
    target_line,
    spans,
    skill_heading,
    next_heading,
    skills,
    skill_mode="append",
    next_line_y0=None,
    reserved_shift: float = 0.0,
):
    """Plan inserting skills into a specific PDF line with safe wrap / slice-shift / condense fallbacks."""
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

    # Tier 1: fits cleanly inline on the existing line.
    inline_width = _measure_text(inline_sample, regular_font, fontsize, reg_fobj)
    if start_x + inline_width <= max_x:
        return {
            "mode": "inline",
            "page": page,
            "page_number": page_number,
            "ref_y": baseline,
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
    font_sources = {regular_font: reg_source} if reg_source else {}
    if skill_mode == "append":
        trail_dot = "." if (ends_with_period and redact_period_rect is not None) else ""
        first_room = max(max_x - start_x, 0)
        first_token_width = _measure_text(sep + skills[0], regular_font, fontsize, reg_fobj)
        wrap_tokens = list(skills)
        if trail_dot:
            wrap_tokens[-1] = wrap_tokens[-1] + "."
        if first_room >= first_token_width:
            wrapped = _wrap_tokens_to_lines(wrap_tokens, first_room, cont_width, regular_font, fontsize, first_prefix=sep, font_obj=reg_fobj)
            inline_first = wrapped[0]
            extra_lines = wrapped[1:]
        else:
            # Leave a trailing comma at the end of the original line so the wrapped line reads cleanly.
            inline_first = "," if sep.strip() == "," else None
            extra_lines = _wrap_tokens_to_lines(wrap_tokens, cont_width, cont_width, regular_font, fontsize, font_obj=reg_fobj)

        # Tier 2: fits inside the existing blank space directly below this line.
        ops = []
        if inline_first is not None:
            ops.append(((start_x, baseline), inline_first, regular_font, fontsize, regular_color))
        y = baseline + line_height
        fits_in_gap = True
        for text_line in extra_lines:
            if y + fontsize * 0.25 > bottom:
                fits_in_gap = False
                break
            ops.append(((x0, y), text_line, regular_font, fontsize, regular_color))
            y += line_height
        if fits_in_gap:
            return {
                "mode": "multi",
                "page": page,
                "page_number": page_number,
                "ref_y": baseline,
                "ops": ops,
                "font_sources": font_sources,
                "fallback_font": reg_fallback,
                "matched_font": matched_font_display,
                "matched_color": matched_color_hex,
                "redact_rect": redact_period_rect,
                "bg_color": bg_color,
            }

        # Tier 3: vector slice-shift lower content down to open clean wrapped line(s) right below.
        if next_line_y0 is not None:
            split_y = (line_box.y1 + next_line_y0) / 2.0
        elif next_heading and next_heading[0] == page_number:
            split_y = (line_box.y1 + pymupdf.Rect(next_heading[1]["bbox"]).y0) / 2.0
        else:
            split_y = line_box.y1 + 2.0
        shift_pt = len(extra_lines) * line_height + 2.0
        content_bottom = _page_content_bottom(page)
        can_shift = (
            _page_is_single_column_below(page, split_y)
            and (content_bottom + reserved_shift + shift_pt <= page.rect.height - 14)
        )
        if can_shift and extra_lines:
            # Make sure continuation line has clean spacing below split_y.
            first_extra_y = max(split_y + fontsize * 0.95, baseline + line_height)
            shift_ops_inline = []
            if inline_first is not None:
                shift_ops_inline.append(((start_x, baseline), inline_first, regular_font, fontsize, regular_color))
            shift_ops_extra = []
            cy = first_extra_y
            for text_line in extra_lines:
                shift_ops_extra.append(((x0, cy), text_line, regular_font, fontsize, regular_color))
                cy += line_height
            # Guarantee the shifted lower slice clears the lowest newly drawn text line.
            lowest_drawn = (cy - line_height) + fontsize * 0.3
            target_next_y = next_line_y0 if next_line_y0 is not None else split_y
            needed_shift = max(shift_pt, lowest_drawn - target_next_y + 3.0)
            if content_bottom + reserved_shift + needed_shift <= page.rect.height - 14:
                return {
                    "mode": "shift_wrap",
                    "page": page,
                    "page_number": page_number,
                    "ref_y": baseline,
                    "split_y": split_y,
                    "shift_pt": needed_shift,
                    "inline_ops": shift_ops_inline,
                    "extra_ops": shift_ops_extra,
                    "font_sources": font_sources,
                    "fallback_font": reg_fallback,
                    "matched_font": matched_font_display,
                    "matched_color": matched_color_hex,
                    "redact_rect": redact_period_rect,
                    "bg_color": bg_color,
                }

        # Tier 4: gentle right-margin / font-scale condensation when the page is 100% full vertically.
        relaxed_max_x = page.rect.width - 16 if max_x >= page.rect.width - 32 else max_x
        available = max(relaxed_max_x - start_x, 0)
        if available > 12:
            compact_sample = sep.replace(", ", ",") + ", ".join(skills) + trail_dot
            compact_width = _measure_text(compact_sample, regular_font, fontsize, reg_fobj)
            chosen_text = inline_sample if inline_width <= available else compact_sample
            chosen_width = inline_width if inline_width <= available else compact_width
            if chosen_width <= available:
                return {
                    "mode": "inline",
                    "page": page,
                    "page_number": page_number,
                    "ref_y": baseline,
                    "pos": (start_x, baseline),
                    "text": chosen_text,
                    "fontname": regular_font,
                    "font_source": reg_source,
                    "fontsize": fontsize,
                    "color": regular_color,
                    "fallback_font": reg_fallback,
                    "matched_font": matched_font_display,
                    "matched_color": matched_color_hex,
                    "redact_rect": redact_period_rect,
                    "bg_color": bg_color,
                    "condensed": True,
                }
            scale = available / max(chosen_width, 1.0)
            if scale >= 0.72:
                return {
                    "mode": "inline",
                    "page": page,
                    "page_number": page_number,
                    "ref_y": baseline,
                    "pos": (start_x, baseline),
                    "text": chosen_text,
                    "fontname": regular_font,
                    "font_source": reg_source,
                    "fontsize": round(fontsize * scale, 2),
                    "color": regular_color,
                    "fallback_font": reg_fallback,
                    "matched_font": matched_font_display,
                    "matched_color": matched_color_hex,
                    "redact_rect": redact_period_rect,
                    "bg_color": bg_color,
                    "condensed": True,
                }

        # Tier 5: ultimate safety net — stay cleanly inside the column and never overwrite the next line.
        col_x0, col_x1, is_two_col = _column_band_for_rect(page, line_box)
        safe_max = (col_x1 - 6.0) if is_two_col else (page.rect.width - 16)
        fallback_size = max(round(fontsize * 0.80, 2), 7.0)
        line_room = max(safe_max - x0, 40.0)
        compact_fb = ", ".join(skills) + trail_dot
        while fallback_size > 6.5 and _measure_text(compact_fb, regular_font, fallback_size, reg_fobj) > line_room:
            fallback_size = round(fallback_size - 0.5, 2)
        tight_y = min(baseline + max(fallback_size * 1.1, 8.5), page.rect.height - 10)
        if next_line_y0 is not None and tight_y > next_line_y0 - 2.0:
            # No vertical room below — append tightly on the original baseline instead of colliding with the next line.
            avail_same = max(safe_max - start_x, 20.0)
            same_size = max(round(fontsize * 0.72, 2), 6.5)
            same_text = ", ".join(skills) + trail_dot
            if _measure_text(sep + same_text, regular_font, same_size, reg_fobj) <= avail_same:
                return {
                    "mode": "inline",
                    "page": page,
                    "page_number": page_number,
                    "ref_y": baseline,
                    "pos": (start_x, baseline),
                    "text": sep + same_text,
                    "fontname": regular_font,
                    "font_source": reg_source,
                    "fontsize": same_size,
                    "color": regular_color,
                    "fallback_font": reg_fallback,
                    "matched_font": matched_font_display,
                    "matched_color": matched_color_hex,
                    "redact_rect": redact_period_rect,
                    "bg_color": bg_color,
                    "condensed": True,
                }
        return {
            "mode": "inline",
            "page": page,
            "page_number": page_number,
            "ref_y": baseline,
            "pos": (x0, tight_y),
            "text": compact_fb,
            "fontname": regular_font,
            "font_source": reg_source,
            "fontsize": fallback_size,
            "color": regular_color,
            "fallback_font": reg_fallback,
            "matched_font": matched_font_display,
            "matched_color": matched_color_hex,
            "redact_rect": redact_period_rect,
            "bg_color": bg_color,
            "condensed": True,
        }

    # label mode ("Additional skills: ...")
    label = "Additional skills:"
    bold_font, bold_fallback, bold_fobj, bold_source = _pdf_font_info(document, page, bold_span, sample_text=label)
    label_width = _measure_text(label, bold_font, label_size, bold_fobj)
    first_val_width = max(cont_width - label_width - 3, 40)
    wrapped = _wrap_tokens_to_lines(skills, first_val_width, cont_width, regular_font, fontsize, first_prefix=" ", font_obj=reg_fobj)
    ops = []
    y = baseline + line_height
    fits_in_gap = (y + fontsize * 0.25 <= bottom)
    ops.append(((x0, y), label, bold_font, label_size, bold_color))
    ops.append(((x0 + label_width, y), wrapped[0], regular_font, fontsize, regular_color))
    y += line_height
    for text_line in wrapped[1:]:
        if y + fontsize * 0.25 > bottom:
            fits_in_gap = False
        ops.append(((x0, y), text_line, regular_font, fontsize, regular_color))
        y += line_height
    if reg_source:
        font_sources[regular_font] = reg_source
    if bold_source:
        font_sources[bold_font] = bold_source

    if not fits_in_gap:
        split_y = (line_box.y1 + next_line_y0) / 2.0 if next_line_y0 is not None else (line_box.y1 + 2.0)
        shift_pt = len(wrapped) * line_height + 3.0
        content_bottom = _page_content_bottom(page)
        if _page_is_single_column_below(page, split_y) and content_bottom + reserved_shift + shift_pt <= page.rect.height - 14:
            first_extra_y = max(split_y + fontsize * 0.95, baseline + line_height)
            shifted_ops = [
                ((x0, first_extra_y), label, bold_font, label_size, bold_color),
                ((x0 + label_width, first_extra_y), wrapped[0], regular_font, fontsize, regular_color),
            ]
            cy = first_extra_y + line_height
            for text_line in wrapped[1:]:
                shifted_ops.append(((x0, cy), text_line, regular_font, fontsize, regular_color))
                cy += line_height
            return {
                "mode": "shift_wrap",
                "page": page,
                "page_number": page_number,
                "ref_y": baseline,
                "split_y": split_y,
                "shift_pt": shift_pt,
                "inline_ops": [],
                "extra_ops": shifted_ops,
                "font_sources": font_sources,
                "fallback_font": reg_fallback or bold_fallback,
                "matched_font": matched_font_display,
                "matched_color": matched_color_hex,
            }

    return {
        "mode": "multi",
        "page": page,
        "page_number": page_number,
        "ref_y": baseline,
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
        eff_font = _ensure_page_font(page, plan["fontname"], plan.get("font_source"))
        _draw_text_safe(
            page, plan["pos"], plan["text"],
            fontname=eff_font, fontsize=plan["fontsize"], color=plan["color"],
            font_source=plan.get("font_source"),
        )
    elif plan["mode"] == "multi":
        sources = plan.get("font_sources") or {}
        eff_map = {fname: _ensure_page_font(page, fname, fsrc) for fname, fsrc in sources.items()}
        for pos, text_line, fname, fsize, fcolor in plan["ops"]:
            _draw_text_safe(page, pos, text_line, fontname=eff_map.get(fname, fname), fontsize=fsize, color=fcolor, font_source=sources.get(fname))
    else:
        eff_bold = _ensure_page_font(page, plan["bold_font"], plan.get("bold_source"))
        eff_reg = _ensure_page_font(page, plan["regular_font"], plan.get("regular_source"))
        _draw_text_safe(
            page, plan["label_pos"], plan["label"],
            fontname=eff_bold, fontsize=plan["label_size"], color=plan["bold_color"],
            font_source=plan.get("bold_source"),
        )
        _draw_text_safe(
            page, plan["value_pos"], plan["values"],
            fontname=eff_reg, fontsize=plan["fontsize"], color=plan["regular_color"],
            font_source=plan.get("regular_source"),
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
    reserved_by_page: dict[int, float] = {}
    for target_key, group_skills in grouped.items():
        if target_key.startswith("group:"):
            g_idx = int(target_key.split(":", 1)[1])
            target_group = groups[g_idx] if g_idx < len(groups) else None
            match_i, match_entry = _match_pdf_line_for_group(section_lines, target_group) if target_group else (None, None)
            if match_entry is not None:
                # Follow unlabeled continuation line(s) right underneath a labeled subheading
                # so skills land at the real end of a wrapped multi-line category.
                if target_group and target_group.get("label"):
                    cur_i = match_i
                    cur_pno = match_entry[0]
                    while cur_i + 1 < len(section_lines):
                        npno, nline, nspans = section_lines[cur_i + 1]
                        if npno != cur_pno:
                            break
                        ntext = "".join(s["text"] for s in nspans).strip()
                        if not ntext or ":" in ntext or _is_section_boundary(ntext) or is_non_skill_label(ntext):
                            break
                        cur_i += 1
                    match_i = cur_i
                    match_entry = section_lines[match_i]

                pno, line, spans = match_entry
                line_box = pymupdf.Rect(line["bbox"])
                line_fs = float(_pick_regular_span(spans).get("size", 9))
                # Only treat a subsequent line strictly below this one as the vertical ceiling.
                next_y0 = None
                for cand_pno, cand_line, _ in section_lines[match_i + 1:]:
                    if cand_pno != pno:
                        break
                    cand_box = pymupdf.Rect(cand_line["bbox"])
                    if cand_box.y0 > line_box.y0 + line_fs * 0.5:
                        next_y0 = cand_box.y0
                        break
                plan = _plan_pdf_insert_at_line(
                    document, pno, line, spans, skill_heading, next_heading, group_skills,
                    skill_mode="append", next_line_y0=next_y0,
                    reserved_shift=reserved_by_page.get(pno, 0.0),
                )
                if plan["mode"] == "shift_wrap":
                    reserved_by_page[pno] = reserved_by_page.get(pno, 0.0) + plan["shift_pt"]
                plans.append(plan)
                continue
        last_pno, last_line, last_spans = section_lines[-1]
        mode_to_use = "label" if (target_key == "__label__" or skill_mode == "label") else "append"
        plan = _plan_pdf_insert_at_line(
            document, last_pno, last_line, last_spans, skill_heading, next_heading, group_skills,
            skill_mode=mode_to_use, reserved_shift=reserved_by_page.get(last_pno, 0.0),
        )
        if plan["mode"] == "shift_wrap":
            reserved_by_page[last_pno] = reserved_by_page.get(last_pno, 0.0) + plan["shift_pt"]
        plans.append(plan)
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
        design = _analyze_pdf_design(document)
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
                if plan is not None:
                    editable = True
                    reason = None
                    fallback = bool(plan.get("fallback_font"))
                    if fallback:
                        result["has_fallback_font"] = True
                    if plan.get("tinted"):
                        result["has_tinted_bg"] = True
                    break
                block_plan = _locate_pdf_bullet_block(document, page, original, improved, design=design)
                if block_plan is not None:
                    editable = True
                    reason = None
                    fallback = bool(block_plan.get("fallback_font"))
                    if fallback:
                        result["has_fallback_font"] = True
                    if block_plan.get("tinted"):
                        result["has_tinted_bg"] = True
                    break
                if err:
                    reason = err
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
    summary_override: str | None = None,
) -> tuple[bytes, list[str]]:
    """Tailor a PDF in place and return (pdf_bytes, skipped_bullet_originals)."""
    skills = _selected_skills(skills)
    if not skills and not rewrites and not (summary_override and summary_override.strip()):
        return source, []

    document = pymupdf.open(stream=source, filetype="pdf")
    try:
        # 1. Analyze the resume's format, font, size, color, and column layout FIRST.
        design = _analyze_pdf_design(document)
        if summary_override and summary_override.strip():
            _apply_pdf_summary_override(document, summary_override, design=design)
        skipped = _replace_pdf_bullets(document, rewrites, strict=strict_bullets, design=design)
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

        # Group plans by page so any shift_wrap plans reflow cleanly using vector slice copies.
        plans_by_page: dict[int, list[dict]] = {}
        for plan in plans:
            pno = plan.get("page_number", plan["page"].number)
            plans_by_page.setdefault(pno, []).append(plan)

        shift_pages = {pno for pno, plist in plans_by_page.items() if any(pl["mode"] == "shift_wrap" for pl in plist)}
        if not shift_pages:
            for plan in plans:
                _apply_pdf_plan(plan)
            return document.tobytes(), skipped

        src_bytes = document.tobytes()
        src_doc = pymupdf.open(stream=src_bytes, filetype="pdf")

        def _paste_clean_slice(dst_page, pno: int, src_rect: pymupdf.Rect, dst_rect: pymupdf.Rect, pw: float, ph: float) -> None:
            """Copy a vertical band while stripping out-of-band text so clip-ignoring ATS parsers see no duplicates."""
            slice_doc = pymupdf.open(stream=src_bytes, filetype="pdf")
            try:
                spage = slice_doc[pno]
                if src_rect.y0 > 0.5:
                    spage.add_redact_annot(pymupdf.Rect(0, 0, pw, src_rect.y0), fill=False, cross_out=False)
                if src_rect.y1 < ph - 0.5:
                    spage.add_redact_annot(pymupdf.Rect(0, src_rect.y1, pw, ph), fill=False, cross_out=False)
                if src_rect.y0 > 0.5 or src_rect.y1 < ph - 0.5:
                    spage.apply_redactions(images=0, graphics=0)
                dst_page.show_pdf_page(dst_rect, slice_doc, pno, clip=src_rect)
            finally:
                slice_doc.close()

        try:
            for pno, plist in sorted(plans_by_page.items()):
                if pno not in shift_pages:
                    for plan in plist:
                        plan["page"] = document[pno]
                        _apply_pdf_plan(plan)
                    continue

                src_page = src_doc[pno]
                w, h = src_page.rect.width, src_page.rect.height
                shift_plans = sorted([pl for pl in plist if pl["mode"] == "shift_wrap"], key=lambda pl: pl["split_y"])
                other_plans = [pl for pl in plist if pl["mode"] != "shift_wrap"]
                orig_links = list(src_page.get_links())

                # Create a new blank page with identical dimensions and paste horizontal vector bands.
                new_page = document.new_page(pno=pno, width=w, height=h)
                cumulative = 0.0
                src_cursor = 0.0
                shift_offsets: list[tuple[float, float]] = []  # (split_y, shift_pt)

                for sp in shift_plans:
                    sy = float(sp["split_y"])
                    sh = float(sp["shift_pt"])
                    if sy > src_cursor:
                        src_rect = pymupdf.Rect(0, src_cursor, w, sy)
                        dst_rect = pymupdf.Rect(0, src_cursor + cumulative, w, sy + cumulative)
                        _paste_clean_slice(new_page, pno, src_rect, dst_rect, w, h)

                    # Draw any inline portion on the original baseline + extra wrapped lines in the opened gap.
                    sp_sources = sp.get("font_sources") or {}
                    eff_map = {fname: _ensure_page_font(new_page, fname, fsrc) for fname, fsrc in sp_sources.items()}
                    for pos, text_line, fname, fsize, fcolor in sp.get("inline_ops", []):
                        _draw_text_safe(new_page, (pos[0], pos[1] + cumulative), text_line, fontname=eff_map.get(fname, fname), fontsize=fsize, color=fcolor, font_source=sp_sources.get(fname))
                    for pos, text_line, fname, fsize, fcolor in sp.get("extra_ops", []):
                        _draw_text_safe(new_page, (pos[0], pos[1] + cumulative), text_line, fontname=eff_map.get(fname, fname), fontsize=fsize, color=fcolor, font_source=sp_sources.get(fname))

                    cumulative += sh
                    src_cursor = sy
                    shift_offsets.append((sy, sh))

                # Copy remaining bottom slice shifted down by total cumulative height.
                tail_src_end = max(src_cursor, h - cumulative)
                if tail_src_end > src_cursor:
                    src_rect = pymupdf.Rect(0, src_cursor, w, tail_src_end)
                    dst_rect = pymupdf.Rect(0, src_cursor + cumulative, w, tail_src_end + cumulative)
                    _paste_clean_slice(new_page, pno, src_rect, dst_rect, w, h)

                # Restore clickable links (shifted downward when below a split line).
                for link in orig_links:
                    from_rect = link.get("from")
                    if from_rect is None:
                        continue
                    r = pymupdf.Rect(from_rect)
                    dy = sum(sh for sy, sh in shift_offsets if r.y0 >= sy - 1)
                    link_copy = dict(link)
                    link_copy["from"] = pymupdf.Rect(r.x0, r.y0 + dy, r.x1, r.y1 + dy)
                    try:
                        new_page.insert_link(link_copy)
                    except Exception:
                        pass

                # Apply any non-shift sibling plans on the same page with cumulative y offset.
                for opl in other_plans:
                    ref_y = float(opl.get("ref_y", 0.0))
                    dy = sum(sh for sy, sh in shift_offsets if ref_y >= sy - 1)
                    opl["page"] = new_page
                    if opl["mode"] == "inline":
                        opl["pos"] = (opl["pos"][0], opl["pos"][1] + dy)
                    elif opl["mode"] == "multi":
                        opl["ops"] = [((px, py + dy), tl, fn, fs, fc) for (px, py), tl, fn, fs, fc in opl["ops"]]
                    _apply_pdf_plan(opl)

                # Delete the old unshifted page (now shifted to index pno + 1).
                document.delete_page(pno + 1)
        finally:
            src_doc.close()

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
    summary_override: str | None = None,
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
    if "List Bullet" in doc.styles:
        lb = doc.styles["List Bullet"]
        lb.font.name = body_font
        lb.font.size = Pt(body_size)
        lb.font.color.rgb = body_rgb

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
    if summary_override and summary_override.strip():
        parsed["summary"] = summary_override.strip()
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
                            line_pos = groups[g_idx].get("last_line_index", groups[g_idx]["line_index"]) - 1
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
    summary_override: str | None = None,
) -> bytes:
    skills = _selected_skills(skills)
    allowed_map = _rewrites_map(rewrites)
    text = source.decode("utf-8", errors="replace")
    newline = "\r\n" if "\r\n" in text else "\n"
    had_trailing_newline = text.endswith(("\n", "\r"))
    lines = [_rewrite_bullet_line(line, allowed_map) for line in text.splitlines()]

    if summary_override and summary_override.strip():
        new_summary = summary_override.strip()
        sum_idx = next(
            (i for i, line in enumerate(lines) if match_top_level_section(line) == "summary"),
            None,
        )
        if sum_idx is not None:
            sum_end = next(
                (i for i in range(sum_idx + 1, len(lines)) if match_top_level_section(lines[i]) or _is_section_boundary(lines[i])),
                len(lines),
            )
            lines[sum_idx + 1:sum_end] = [new_summary, ""] if sum_end < len(lines) else [new_summary]
        else:
            first_sec = next(
                (i for i, line in enumerate(lines) if match_top_level_section(line) in ("experience", "projects", "education", "skills")),
                len(lines),
            )
            lines[first_sec:first_sec] = ["Summary", new_summary, ""]

    if skills:
        heading_index = next(
            (i for i, line in enumerate(lines)
             if match_top_level_section(line) == "skills"),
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
                            lidx = groups[g_idx].get("last_line_index", groups[g_idx]["line_index"])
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
