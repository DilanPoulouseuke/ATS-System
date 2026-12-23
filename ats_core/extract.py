"""Text extraction from uploaded resumes (PDF / DOCX / TXT), layout checks, and basic contact parsing."""
import re
import pdfplumber
import docx
import pymupdf

ALLOWED_EXTENSIONS = {".pdf", ".docx", ".txt"}


def extract_text(path: str, ext: str) -> str:
    ext = ext.lower()
    if ext == ".pdf":
        with pdfplumber.open(path) as pdf:
            pages = [(p.extract_text() or "") for p in pdf.pages]
        return "\n".join(pages).strip()
    if ext == ".docx":
        d = docx.Document(path)
        parts = []
        for section in d.sections:
            for p in section.header.paragraphs:
                if p.text.strip():
                    parts.append(p.text)
        parts.extend(p.text for p in d.paragraphs)
        seen_cells = set()
        for t in d.tables:  # resumes often hide content in tables
            for row in t.rows:
                for c in row.cells:
                    tc = c._tc
                    if tc in seen_cells:  # merged cells repeat across row.cells
                        continue
                    seen_cells.add(tc)
                    if c.text.strip():
                        parts.append(c.text)
        for section in d.sections:
            for p in section.footer.paragraphs:
                if p.text.strip():
                    parts.append(p.text)
        return "\n".join(parts).strip()
    if ext == ".txt":
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read().strip()
    raise ValueError(f"Unsupported file type: {ext}")


def inspect_layout(path: str, ext: str) -> dict:
    """Inspect uploaded resume for common ATS parsing pitfalls (non-blocking warnings)."""
    ext = ext.lower()
    info = {"pages": 1, "warnings": []}
    if ext == ".pdf":
        try:
            doc = pymupdf.open(path)
        except Exception:
            return info
        try:
            info["pages"] = doc.page_count
            if doc.page_count > 2:
                info["warnings"].append(
                    f"PDF has {doc.page_count} pages; most recruiters prefer 1-2 pages."
                )
            image_count = sum(len(page.get_images(full=False)) for page in doc)
            if image_count >= 2:
                info["warnings"].append(
                    f"PDF contains {image_count} embedded images. Avoid putting text inside graphics."
                )
            has_multi_col = False
            for page in doc:
                mid = page.rect.width * 0.48
                left_blocks = []
                right_blocks = []
                for b in page.get_text("blocks"):
                    x0, y0, x1, y1, text = b[0], b[1], b[2], b[3], b[4]
                    if not str(text).strip() or len(str(text).split()) < 4:
                        continue
                    if x1 < page.rect.width * 0.55 and x0 < mid * 0.6:
                        left_blocks.append((y0, y1))
                    elif x0 > page.rect.width * 0.45:
                        right_blocks.append((y0, y1))
                overlaps = sum(
                    1 for ly0, ly1 in left_blocks
                    for ry0, ry1 in right_blocks
                    if min(ly1, ry1) - max(ly0, ry0) > 18
                )
                if overlaps >= 2:
                    has_multi_col = True
                    break
            if has_multi_col:
                info["warnings"].append(
                    "Multi-column PDF layout detected. Some older ATS parsers read columns out of order."
                )
        finally:
            doc.close()
    elif ext == ".docx":
        try:
            d = docx.Document(path)
        except Exception:
            return info
        if d.tables:
            info["warnings"].append(
                f"DOCX contains {len(d.tables)} table(s). Layout tables can scramble text in older ATS parsers."
            )
        header_has_contact = any(
            EMAIL_RE.search(p.text) or PHONE_RE.search(p.text)
            for s in d.sections for p in s.header.paragraphs
        )
        if header_has_contact:
            info["warnings"].append(
                "Contact info appears in the DOCX header; some ATS parsers skip document headers."
            )
    return info


EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?<!\d)(?:\+?\d{1,3}[\s.-]?)?(?:\(?\d{2,4}\)?[\s.-]?)?\d{3,4}[\s.-]?\d{3,4}(?!\d)")
LINK_RE = re.compile(r"(?:https?://)?(?:www\.)?(?:linkedin\.com/in/|github\.com/|gitlab\.com/)[\w\-./]+", re.I)
_PROFILE_LABEL_RE = re.compile(r"\b(linkedin|github|gitlab)\b", re.I)


def extract_links(source_bytes: bytes, ext: str) -> list[str]:
    """Extract embedded hyperlink URLs (PDF link annotations & DOCX hyperlink relationships)."""
    if not source_bytes:
        return []
    ext = (ext or "").lower()
    raw_urls: list[str] = []
    if ext == ".pdf":
        try:
            doc = pymupdf.open(stream=source_bytes, filetype="pdf")
            try:
                for page in doc:
                    for link in page.get_links():
                        uri = (link.get("uri") or "").strip()
                        if uri and LINK_RE.search(uri):
                            raw_urls.append(uri)
            finally:
                doc.close()
        except Exception:
            return []
    elif ext == ".docx":
        try:
            import io
            d = docx.Document(io.BytesIO(source_bytes))
            parts = [d.part]
            for sec in d.sections:
                parts.extend([sec.header.part, sec.footer.part])
            for part in parts:
                for rel in part.rels.values():
                    if getattr(rel, "is_external", False) and "hyperlink" in (getattr(rel, "reltype", "") or "").lower():
                        target = (getattr(rel, "target_ref", "") or "").strip()
                        if target and LINK_RE.search(target):
                            raw_urls.append(target)
        except Exception:
            return []

    seen: list[str] = []
    for url in raw_urls:
        clean = url.rstrip(".,;")
        if clean.lower() not in {x.lower() for x in seen}:
            seen.append(clean)
        if len(seen) >= 4:
            break
    return seen


def contact_info(text: str, extra_links=None) -> dict:
    head = text[:1000]
    phones = [m.group().strip() for m in PHONE_RE.finditer(head)
              if 9 <= len(re.sub(r"\D", "", m.group())) <= 14]
    if not phones:
        phones = [m.group().strip() for m in PHONE_RE.finditer(text)
                  if 9 <= len(re.sub(r"\D", "", m.group())) <= 14]
    emails = EMAIL_RE.findall(head) or EMAIL_RE.findall(text)
    lines = [l.strip() for l in text.splitlines() if l.strip()][:5]
    name = next((l for l in lines
                 if 2 <= len(l.split()) <= 4 and not re.search(r"[\d@:/]", l)
                 and all(w[:1].isalpha() for w in l.split())), None)
    seen_links = []
    for raw in list(extra_links or ()) + [m.group() for m in LINK_RE.finditer(text)]:
        url = (raw or "").strip().rstrip(".,;")
        if not url:
            continue
        if url.lower() not in {x.lower() for x in seen_links}:
            seen_links.append(url)
        if len(seen_links) >= 4:
            break
    # Fallback: detect clickable-style labels ("LinkedIn | GitHub") in the top header lines.
    if not seen_links:
        header_text = "\n".join(lines)
        for m in _PROFILE_LABEL_RE.finditer(header_text):
            label = m.group(1)
            if label.lower() not in {x.lower() for x in seen_links}:
                seen_links.append(label)
            if len(seen_links) >= 4:
                break
    return {
        "name": name,
        "email": emails[0] if emails else None,
        "phone": phones[0] if phones else None,
        "links": seen_links,
    }
