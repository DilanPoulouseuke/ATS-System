"""Tailor uploaded resumes in place while preserving their original formats."""
from copy import deepcopy
from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph as DocxParagraph
import pymupdf

from .scoring import SECTION_ALIASES
from .suggestions import BULLET_RE, rewrite_bullet

_HEADINGS = {
    alias for aliases in SECTION_ALIASES.values() for alias in aliases
} | {"certifications", "achievements", "awards", "languages", "interests"}


def _selected_skills(skills) -> list[str]:
    return list(dict.fromkeys(skill.strip() for skill in skills if skill and skill.strip()))


def _is_section_boundary(text: str) -> bool:
    heading = text.strip().rstrip(":").lower()
    return heading in _HEADINGS and heading not in SECTION_ALIASES["skills"]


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


def _pdf_font_key(name: str) -> str:
    return "".join(char for char in name.split("+")[-1].lower() if char.isalnum())


def _standard_font_name(base_name: str, span):
    if "times" in base_name or base_name.startswith("tiro"):
        regular, bold, italic, bold_italic = "tiro", "tibo", "tiit", "tibi"
    elif "courier" in base_name or base_name.startswith("cour"):
        regular, bold, italic, bold_italic = "cour", "cobo", "coit", "cobi"
    elif "helvetica" in base_name or "arial" in base_name or base_name.startswith("helv"):
        regular, bold, italic, bold_italic = "helv", "hebo", "heit", "hebi"
    else:
        return None
    flags = int(span.get("flags", 0))
    is_bold, is_italic = bool(flags & 16), bool(flags & 2)
    if is_bold and is_italic:
        return bold_italic
    if is_bold:
        return bold
    if is_italic:
        return italic
    return regular


def _font_supports_text(font_data: bytes, sample_text: str) -> bool:
    if not sample_text:
        return True
    try:
        font = pymupdf.Font(fontbuffer=font_data)
    except Exception:
        return False
    return all(ch.isspace() or font.has_glyph(ord(ch)) > 0 for ch in sample_text)


def _pdf_font(document, page, span, sample_text: str = ""):
    source_name = _pdf_font_key(span.get("font", ""))
    for xref, _, _, basefont, _, _, _ in page.get_fonts(full=True):
        base_name = _pdf_font_key(basefont)
        if source_name not in (base_name, base_name.replace("regular", "")):
            continue
        font_data = document.extract_font(xref)[3]
        if font_data and _font_supports_text(font_data, sample_text):
            fontname = f"resume_font_{xref}"
            page.insert_font(fontname=fontname, fontbuffer=font_data)
            return fontname
        standard = _standard_font_name(base_name, span)
        if standard:
            return standard
        if font_data:
            raise ValueError(
                "The PDF uses a subsetted font missing characters needed for the edits. "
                "Please upload a DOCX version to preserve the resume's typography."
            )
    raise ValueError(
        "The PDF uses a font that cannot be matched for in-place editing. "
        "Please upload a DOCX version to preserve the resume's typography."
    )


def _pdf_color(span):
    value = int(span.get("color", 0))
    return (
        (value >> 16 & 255) / 255,
        (value >> 8 & 255) / 255,
        (value & 255) / 255,
    )


def _copy_run_properties(target, source) -> None:
    if source and source._r.rPr is not None:
        target._r.insert(0, deepcopy(source._r.rPr))


def add_skills_to_docx(source: bytes, skills, rewrites=None) -> bytes:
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
        addition = "Additional skills: " + ", ".join(skills)
        if heading_index is None:
            doc.add_heading("Skills", level=1)
            doc.add_paragraph(addition)
        else:
            next_heading_index = next(
                (i for i in range(heading_index + 1, len(paragraphs))
                 if _is_section_boundary(paragraphs[i].text)),
                len(paragraphs),
            )
            content = [
                paragraph for paragraph in paragraphs[heading_index + 1:next_heading_index]
                if paragraph.text.strip()
            ]
            reference = content[-1] if content else paragraphs[heading_index]
            element = OxmlElement("w:p")
            reference._p.addnext(element)
            paragraph = DocxParagraph(element, reference._parent)
            paragraph.style = reference.style if content else doc.styles["Normal"]
            for attribute in (
                "alignment", "left_indent", "right_indent", "first_line_indent",
                "space_before", "space_after", "line_spacing",
            ):
                setattr(
                    paragraph.paragraph_format,
                    attribute,
                    getattr(reference.paragraph_format, attribute),
                )
            skill_runs = [run for item in content for run in item.runs if run.text.strip()]
            bold_reference = next((run for run in skill_runs if run.bold is True), None)
            regular_reference = next((run for run in skill_runs if run.bold is not True), None)
            label_run = paragraph.add_run("Additional skills:")
            _copy_run_properties(label_run, bold_reference)
            label_run.bold = True
            value_run = paragraph.add_run(" " + ", ".join(skills))
            _copy_run_properties(value_run, regular_reference)
            value_run.bold = False

    output = BytesIO()
    doc.save(output)
    return output.getvalue()


def _replace_pdf_bullets(document, rewrites, strict: bool = False) -> list[str]:
    skipped = []
    for original, improved in rewrites:
        found = False
        failure = None
        for page in document:
            matches = page.search_for(original)
            if not matches:
                continue
            bounds = pymupdf.Rect(matches[0])
            for match in matches[1:]:
                bounds |= match
            style = next(
                (span for block in page.get_text("dict")["blocks"]
                 for line in block.get("lines", [])
                 for span in line.get("spans", [])
                 if original in span.get("text", "")),
                {},
            )
            if not style:
                failure = (
                    "A suggested PDF bullet's original font could not be found; "
                    "the original PDF was left unchanged."
                )
                break
            size = float(style.get("size", 9))
            try:
                fontname = _pdf_font(document, page, style, sample_text=improved)
            except ValueError as exc:
                failure = str(exc)
                break
            color = _pdf_color(style)
            baseline = style.get("origin", (bounds.x0, bounds.y1 - 2))[1]
            max_x = page.rect.width - 30
            for block in page.get_text("dict")["blocks"]:
                for line in block.get("lines", []):
                    for other in line.get("spans", []):
                        other_box = pymupdf.Rect(other["bbox"])
                        same_line = other_box.y0 <= baseline <= other_box.y1
                        if same_line and other_box.x0 >= bounds.x1:
                            max_x = min(max_x, other_box.x0 - 2)
            if pymupdf.get_text_length(
                improved, fontname=fontname, fontsize=size,
            ) > max_x - bounds.x0:
                failure = (
                    "A suggested PDF bullet rewrite does not fit on its original line; "
                    "the original PDF was left unchanged."
                )
                break

            bounds.x0 -= 0.5
            bounds.x1 += 0.5
            bounds.y0 -= 0.5
            bounds.y1 += 0.5
            page.add_redact_annot(bounds, fill=(1, 1, 1), cross_out=False)
            page.apply_redactions(images=0, graphics=0)
            page.insert_text(
                (bounds.x0 + 0.5, baseline),
                improved,
                fontname=fontname,
                fontsize=size,
                color=color,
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


def tailor_pdf(source: bytes, skills, rewrites=(), strict_bullets: bool = False) -> tuple[bytes, list[str]]:
    """Tailor a PDF in place and return (pdf_bytes, skipped_bullet_originals)."""
    skills = _selected_skills(skills)
    if not skills and not rewrites:
        return source, []

    document = pymupdf.open(stream=source, filetype="pdf")
    try:
        skipped = _replace_pdf_bullets(document, rewrites, strict=strict_bullets)
        if not skills:
            return document.tobytes(), skipped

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

        if skill_heading is None:
            raise ValueError("This PDF has no recognizable Skills section to update.")
        if not section_lines:
            raise ValueError("The PDF Skills section is empty, so additions cannot be placed in its existing layout.")

        last_page_number, last_line, spans = section_lines[-1]
        page = document[last_page_number]
        line_box = pymupdf.Rect(last_line["bbox"])
        heading_box = pymupdf.Rect(skill_heading[1]["bbox"])
        skill_spans = [span for _, _, line_spans in section_lines for span in line_spans]
        regular_span = next(
            (span for span in reversed(skill_spans) if not int(span.get("flags", 0)) & 16),
            skill_spans[-1] if skill_spans else {},
        )
        bold_span = next(
            (span for span in reversed(skill_spans) if int(span.get("flags", 0)) & 16),
            regular_span,
        )
        label = "Additional skills:"
        skill_list = ", ".join(skills)
        inline_values = ", " + skill_list
        labeled_values = " " + skill_list
        regular_font = _pdf_font(document, page, regular_span, sample_text=inline_values)
        bold_font = _pdf_font(document, page, bold_span, sample_text=label)
        fontsize = float(regular_span.get("size", 9))
        label_size = float(bold_span.get("size", fontsize))
        regular_color = _pdf_color(regular_span)
        bold_color = _pdf_color(bold_span)
        label_width = pymupdf.get_text_length(label, fontname=bold_font, fontsize=label_size)
        inline_width = pymupdf.get_text_length(inline_values, fontname=regular_font, fontsize=fontsize)
        labeled_width = pymupdf.get_text_length(labeled_values, fontname=regular_font, fontsize=fontsize)
        span_box = pymupdf.Rect(last_line["bbox"])
        baseline = spans[-1].get("origin", (span_box.x1, span_box.y1 - 1))[1]
        max_x = page.rect.width - 30
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                for other in line.get("spans", []):
                    other_box = pymupdf.Rect(other["bbox"])
                    if other_box.y0 <= baseline <= other_box.y1 and other_box.x0 >= span_box.x1:
                        max_x = min(max_x, other_box.x0 - 2)

        if span_box.x1 + inline_width + 3 <= max_x:
            start_x = span_box.x1 + 3
            page.insert_text(
                (start_x, baseline), inline_values,
                fontname=regular_font, fontsize=fontsize, color=regular_color,
            )
        else:
            if next_heading and next_heading[0] == last_page_number:
                bottom = pymupdf.Rect(next_heading[1]["bbox"]).y0 - 2
            else:
                bottom = page.rect.height - 24
            new_baseline = line_box.y1 + fontsize + 2
            x0 = min(line_box.x0, heading_box.x0)
            if new_baseline + fontsize * 0.25 > bottom or page.rect.width - 30 - x0 < label_width + labeled_width:
                raise ValueError(
                    "There is not enough room in the existing PDF Skills section "
                    "to add these terms without a new page."
                )
            page.insert_text(
                (x0, new_baseline), label,
                fontname=bold_font, fontsize=label_size, color=bold_color,
            )
            page.insert_text(
                (x0 + label_width, new_baseline), labeled_values,
                fontname=regular_font, fontsize=fontsize, color=regular_color,
            )

        return document.tobytes(), skipped
    finally:
        document.close()


def add_skills_to_pdf(source: bytes, skills, rewrites=()) -> bytes:
    output, _ = tailor_pdf(source, skills, rewrites=rewrites, strict_bullets=True)
    return output


def add_skills_to_text(source: bytes, skills, rewrites=None) -> bytes:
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
        if heading_index is None:
            insertion_index = len(lines)
        else:
            insertion_index = next(
                (i for i in range(heading_index + 1, len(lines))
                 if _is_section_boundary(lines[i])),
                len(lines),
            )
        lines.insert(insertion_index, "Additional skills: " + ", ".join(skills))

    result = newline.join(lines)
    if had_trailing_newline:
        result += newline
    return result.encode("utf-8")
