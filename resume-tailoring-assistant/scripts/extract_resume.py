#!/usr/bin/env python3
"""Read a resume (.pdf or .docx) and print its text with structure hints.

Usage:
    python extract_resume.py resume.pdf|resume.docx [--text-out plain.txt]

Output has two parts:
  1. LAYOUT FACTS  - page size, margins, dominant font and size, section-heading
                     candidates in order, and warnings (tables, text boxes,
                     scanned pages...). Use these to preserve the user's structure.
  2. ANNOTATED TEXT - one line per paragraph, tagged:
                     [H] probable section heading, [B] bullet, [ ] normal line.

--text-out also writes the untagged text, which check_resume.py uses as the
"source of truth" for the integrity check.

Exit codes: 0 ok, 2 unsupported/unreadable file, 3 no extractable text (scanned).
"""
import re
import sys
from collections import Counter
from pathlib import Path

BULLET_RE = re.compile(r"^\s*([\u2022\u25cf\u25aa\u25e6\u2023\u2043\-\*\u2013\u2014o])\s+")
KNOWN_HEADINGS = {
    "summary", "professional summary", "profile", "objective", "career objective", "about me",
    "experience", "work experience", "professional experience", "employment", "internships",
    "projects", "academic projects", "personal projects", "key projects",
    "skills", "technical skills", "core competencies", "technologies",
    "education", "academic background", "certifications", "certificates", "courses",
    "achievements", "awards", "honors", "publications", "research", "languages",
    "volunteering", "volunteer experience", "leadership", "activities", "interests",
    "references", "contact", "contact information",
}


def fail(code, msg):
    print(f"ERROR: {msg}", file=sys.stderr)
    sys.exit(code)


def looks_like_heading(text, bold=False, big=False):
    t = text.strip().rstrip(":")
    if not t or len(t) > 45 or len(t.split()) > 5:
        return False
    if t.lower() in KNOWN_HEADINGS:
        return True
    return (t.isupper() and len(t) > 3) or (bold and big)


def read_docx(path):
    from docx import Document
    try:
        doc = Document(path)
    except Exception as exc:  # corrupt, password-protected, not really a docx
        fail(2, f"Cannot open {path.name} as .docx ({exc}). Ask the user to re-save it or upload a PDF.")

    sec = doc.sections[0]
    facts = {
        "format": "docx",
        "page": f"{sec.page_width.inches:.2f} x {sec.page_height.inches:.2f} in",
        "margins_in": f"L{sec.left_margin.inches:.2f} R{sec.right_margin.inches:.2f} "
                      f"T{sec.top_margin.inches:.2f} B{sec.bottom_margin.inches:.2f}",
    }
    warnings = []
    if doc.tables:
        warnings.append(f"{len(doc.tables)} table(s): text inside tables is listed after the body text; "
                        "layout may be two-column.")
    body_xml = doc.element.body.xml
    if "w:txbxContent" in body_xml:
        warnings.append("text box(es) present: their text may be missing or out of order below.")
    if "<w:drawing" in body_xml or "<w:pict" in body_xml:
        warnings.append("image(s)/shapes present (photo, logo, icons?). The tailored resume will omit them.")
    hdr_text = " ".join(p.text for s in doc.sections for p in s.header.paragraphs).strip()
    if hdr_text:
        warnings.append(f"page header contains text: {hdr_text[:80]!r} (check it isn't contact info).")

    fonts, sizes, lines = Counter(), Counter(), []
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        runs = [r for r in p.runs if r.text.strip()]
        bold = bool(runs) and all(r.bold or (p.style.font and p.style.font.bold) for r in runs)
        size = next((r.font.size.pt for r in runs if r.font.size), None)
        if size is None:
            st_size = p.style.font.size or doc.styles["Normal"].font.size
            size = st_size.pt if st_size else None
        font = next((r.font.name for r in runs if r.font.name), None) or p.style.font.name
        if font:
            fonts[font] += len(text)
        if size:
            sizes[size] += len(text)
        has_num = p._p.pPr is not None and p._p.pPr.numPr is not None
        is_bullet = has_num or "List" in p.style.name or bool(BULLET_RE.match(text))
        lines.append({"text": BULLET_RE.sub("", text) if is_bullet else text,
                      "bullet": is_bullet, "bold": bold, "size": size,
                      "style": p.style.name})
    # table text, appended
    for t in doc.tables:
        for row in t.rows:
            cells = []
            for c in row.cells:
                if c.text.strip() and c.text.strip() not in cells:
                    cells.append(c.text.strip())
            if cells:
                lines.append({"text": " | ".join(cells), "bullet": False, "bold": False,
                              "size": None, "style": "table"})
    base = (sizes.most_common(1) or [(None, 0)])[0][0]
    facts["body_font"] = (fonts.most_common(1) or [("(theme default)", 0)])[0][0]
    facts["body_size_pt"] = base
    for ln in lines:
        big = bool(base and ln["size"] and ln["size"] > base)
        ln["heading"] = (ln["style"].startswith("Heading")
                         or looks_like_heading(ln["text"], ln["bold"], big)) and not ln["bullet"]
    return facts, warnings, lines


def read_pdf(path):
    import pdfplumber
    try:
        pdf = pdfplumber.open(path)
    except Exception as exc:
        fail(2, f"Cannot open {path.name} ({exc}). It may be corrupt or password-protected; "
                "ask the user to re-export it or upload a .docx.")
    facts = {"format": "pdf", "pages": len(pdf.pages)}
    p0 = pdf.pages[0]
    facts["page"] = f"{p0.width / 72:.2f} x {p0.height / 72:.2f} in"
    warnings, lines, sizes, fonts = [], [], Counter(), Counter()
    empty_pages = 0
    for page in pdf.pages:
        words = page.extract_words(extra_attrs=["fontname", "size"], keep_blank_chars=False)
        if not words:
            empty_pages += 1
            continue
        rows = {}
        for w in words:
            rows.setdefault(round(w["top"] / 3), []).append(w)
        for key in sorted(rows):
            ws = sorted(rows[key], key=lambda w: w["x0"])
            text = " ".join(w["text"] for w in ws).strip()
            if not text:
                continue
            size = round(max(w["size"] for w in ws), 1)
            font = ws[0]["fontname"].split("+")[-1]
            bold = all("bold" in w["fontname"].lower() or "black" in w["fontname"].lower() for w in ws)
            sizes[size] += len(text)
            fonts[font] += len(text)
            is_bullet = bool(BULLET_RE.match(text))
            lines.append({"text": BULLET_RE.sub("", text) if is_bullet else text,
                          "bullet": is_bullet, "bold": bold, "size": size, "style": ""})
        if page.images:
            warnings.append(f"page {page.page_number} contains image(s) (photo/logo/icons?).")
    if empty_pages == len(pdf.pages):
        fail(3, "No selectable text: this looks like a scanned/image-only PDF. Try OCR "
                "(pytesseract + pdf2image) if installed; otherwise ask the user to paste the text "
                "or upload a .docx.")
    if empty_pages:
        warnings.append(f"{empty_pages} page(s) had no selectable text (scanned?). Content may be missing.")
    base = (sizes.most_common(1) or [(None, 0)])[0][0]
    facts["body_font"] = (fonts.most_common(1) or [("unknown", 0)])[0][0]
    facts["body_size_pt"] = base
    for ln in lines:
        big = bool(base and ln["size"] and ln["size"] > base + 0.4)
        ln["heading"] = looks_like_heading(ln["text"], ln["bold"], big) and not ln["bullet"]
    warnings.append("PDF layout is inferred from text positions; two-column resumes may interleave lines.")
    return facts, warnings, lines


def main():
    args = [a for a in sys.argv[1:]]
    text_out = None
    if "--text-out" in args:
        i = args.index("--text-out")
        text_out = args[i + 1]
        del args[i:i + 2]
    if len(args) != 1:
        sys.exit(__doc__)
    path = Path(args[0])
    if not path.exists():
        fail(2, f"File not found: {path}")
    ext = path.suffix.lower()
    if ext == ".docx":
        facts, warnings, lines = read_docx(path)
    elif ext == ".pdf":
        facts, warnings, lines = read_pdf(path)
    elif ext == ".doc":
        fail(2, "Legacy .doc: convert first with `soffice --headless --convert-to docx file.doc`, "
                "or ask the user for a .docx/.pdf.")
    else:
        fail(2, f"Unsupported file type {ext!r}. Accepted: .pdf, .docx (or pasted text).")

    if not lines:
        fail(3, "The file opened but contains no text.")

    lines[0]["heading"] = False  # first line is the candidate's name, not a section
    headings = [l["text"].rstrip(":") for l in lines if l["heading"]]
    print("=== LAYOUT FACTS ===")
    for k, v in facts.items():
        print(f"{k}: {v}")
    print("section headings (in order):", " > ".join(headings) if headings else "(none detected)")
    for w in warnings:
        print("WARNING:", w)
    print("\n=== ANNOTATED TEXT ===")
    for l in lines:
        tag = "[H]" if l["heading"] else "[B]" if l["bullet"] else "[ ]"
        print(f"{tag} {l['text']}")

    if text_out:
        Path(text_out).write_text("\n".join(l["text"] for l in lines), encoding="utf-8")
        # heading list lets check_resume.py confirm the section order was preserved
        Path(text_out + ".headings.txt").write_text("\n".join(headings), encoding="utf-8")


if __name__ == "__main__":
    main()
