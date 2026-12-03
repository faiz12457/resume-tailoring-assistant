#!/usr/bin/env python3
"""Validate a tailored resume .docx against the user's original resume.

Usage:
    python check_resume.py tailored.docx --source source.txt \
        [--extra extra.txt] [--source-headings source.txt.headings.txt | --default-structure] [--pages]

  --source            plain text of the ORIGINAL resume (from extract_resume.py --text-out)
  --extra             plain text of facts the user added in chat (skills, projects...), if any
  --source-headings   heading list written beside --text-out; checks section order is preserved
  --default-structure checks the default order: Summary, Projects, Technical Skills, Education
  --pages             also render to PDF and report the page count (needs LibreOffice)

Severity:
  ERROR   must be fixed (exit code 1): contact info changed, email/link not clickable, ATS-hostile structure, section order broken
  REVIEW  a human-judgement flag: a number or skill that is not traceable to the source. Either
          the user supplied it (re-run with --extra) or it was invented and must be removed.
"""
import re
import sys
from pathlib import Path

from docx import Document

EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
URL_RE = re.compile(r"(?:https?://|www\.)\S+|(?:linkedin\.com|github\.com)/\S+", re.I)
PHONE_RE = re.compile(r"\+?\d[\d\s\-().]{7,}\d")
NUM_RE = re.compile(r"[$\u00a3\u20ac]?\d[\d,]*(?:\.\d+)?(?:\s?%|[kKmMbB]\b|x\b)?\+?")


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower())


def digits(s):
    return re.sub(r"\D", "", s)


def read_arg(args, flag):
    if flag in args:
        i = args.index(flag)
        val = args[i + 1]
        del args[i:i + 2]
        return val
    return None


def docx_text_parts(doc):
    """Return (full_text, heading_list, skills_text)."""
    paras = [p for p in doc.paragraphs if p.text.strip()]
    full = "\n".join(p.text for p in paras)
    headings, skills, in_skills = [], [], False
    for p in paras:
        if p.style.name == "Heading 1":
            headings.append(p.text.strip())
            in_skills = "skill" in p.text.lower() or "technolog" in p.text.lower()
        elif in_skills:
            skills.append(p.text)
    return full, headings, "\n".join(skills)


def structure_errors(doc, path):
    errs = []
    body = doc.element.body.xml
    if doc.tables:
        errs.append(f"{len(doc.tables)} table(s) found: use plain paragraphs (ATS often scrambles tables).")
    if "w:txbxContent" in body:
        errs.append("text box found: ATS parsers frequently skip text boxes.")
    if "<w:drawing" in body or "<w:pict" in body:
        errs.append("image/shape found: remove graphics for ATS compatibility.")
    if re.search(r'<w:cols[^>]*w:num="([2-9])"', body):
        errs.append("multi-column layout found: use a single column.")
    for s in doc.sections:
        txt = " ".join(p.text for p in list(s.header.paragraphs) + list(s.footer.paragraphs)).strip()
        if txt:
            errs.append(f"text in page header/footer ({txt[:40]!r}): ATS may ignore it; move into the body.")
    return errs


def main():
    args = sys.argv[1:]
    source_file = read_arg(args, "--source")
    extra_file = read_arg(args, "--extra")
    src_heads_file = read_arg(args, "--source-headings")
    default_structure = "--default-structure" in args
    want_pages = "--pages" in args
    args = [a for a in args if not a.startswith("--")]
    if len(args) != 1 or not source_file:
        sys.exit(__doc__)
    out_path = Path(args[0])

    errors, reviews, notes = [], [], []
    try:
        doc = Document(out_path)
    except Exception as exc:
        sys.exit(f"ERROR: cannot open {out_path} as .docx ({exc}). Do not tell the user a file was produced.")

    source = Path(source_file).read_text(encoding="utf-8")
    extra = Path(extra_file).read_text(encoding="utf-8") if extra_file else ""
    truth = source + "\n" + extra
    out_text, headings, skills_text = docx_text_parts(doc)

    errors += structure_errors(doc, out_path)

    # 1. Contact details must survive untouched
    out_digits, out_norm = digits(out_text), norm(out_text)
    for email in sorted(set(EMAIL_RE.findall(source))):
        if email.lower() not in out_text.lower():
            errors.append(f"contact email missing or altered: {email}")
    for url in sorted(set(u.rstrip(".,;)") for u in URL_RE.findall(source))):
        if norm(re.sub(r"^https?://(www\.)?", "", url, flags=re.I)) not in out_norm:
            errors.append(f"link missing or altered: {url}")
    for ph in sorted(set(PHONE_RE.findall(source))):
        d = digits(ph)
        if len(d) >= 9 and d not in out_digits:
            errors.append(f"phone number missing or altered: {ph.strip()}")

    # 1b. Every email/link must be clickable, and point somewhere real
    from docx.oxml.ns import qn
    linked_text, bad_targets = "", []
    for h in doc.element.body.iter(qn("w:hyperlink")):
        linked_text += "".join(t.text or "" for t in h.iter(qn("w:t")))
        rid = h.get(qn("r:id"))
        target = doc.part.rels[rid].target_ref if rid in doc.part.rels else ""
        if not re.match(r"(https?://|mailto:)\S+", target):
            bad_targets.append(target or "(empty)")
    linked_norm = norm(linked_text)
    in_output = set(EMAIL_RE.findall(out_text)) | {u.rstrip(".,;)") for u in URL_RE.findall(out_text)}
    for item in sorted(in_output):
        bare = re.sub(r"^https?://(www\.)?", "", item, flags=re.I)
        if norm(bare) not in linked_norm:
            errors.append(f"not clickable (no hyperlink): {item}")
    if bad_targets:
        errors.append(f"hyperlink with invalid target: {', '.join(bad_targets)}")
    notes.append(f"clickable links: {len(list(doc.element.body.iter(qn('w:hyperlink'))))}")

    # 2. Numbers that cannot be traced to the source (possible invented metrics)
    def numbers(text):
        scrubbed = EMAIL_RE.sub(" ", text)
        scrubbed = URL_RE.sub(" ", scrubbed)
        scrubbed = PHONE_RE.sub(" ", scrubbed)
        return {re.sub(r"[,\s]", "", n).lower() for n in NUM_RE.findall(scrubbed)}
    new_nums = sorted(numbers(out_text) - numbers(truth))
    if new_nums:
        reviews.append("numbers not found in the original resume or user-supplied facts "
                       f"(invented metrics?): {', '.join(new_nums)}")

    # 3. Skills not traceable to the source
    truth_norm = norm(truth)
    unknown = []
    for line in skills_text.splitlines():
        line = line.split(":", 1)[1] if ":" in line else line
        for item in re.split(r"[,;|/\u2022]", line):
            item = item.strip(" .")
            if len(item) > 1 and norm(item) and norm(item) not in truth_norm:
                unknown.append(item)
    if unknown:
        reviews.append("skills listed that are not in the original resume or user-supplied facts: "
                       f"{', '.join(sorted(set(unknown)))}")

    # 4. Section order
    notes.append("sections in output: " + " > ".join(headings))
    if src_heads_file:
        src_heads = [h.strip() for h in Path(src_heads_file).read_text(encoding="utf-8").splitlines() if h.strip()]
        src_n = [norm(h) for h in src_heads]
        out_n = [norm(h) for h in headings]
        common_src = [h for h in src_n if h in out_n]
        common_out = [h for h in out_n if h in src_n]
        if common_src != common_out:
            errors.append("section order differs from the uploaded resume "
                          f"(original: {' > '.join(src_heads)}).")
        dropped = [h for h in src_heads if norm(h) not in out_n]
        added = [h for h in headings if norm(h) not in src_n]
        if dropped:
            reviews.append(f"sections in the original but not in the output: {', '.join(dropped)}")
        if added:
            reviews.append(f"sections in the output but not in the original: {', '.join(added)}")
    if default_structure:
        order = {"summary": None, "projects": None, "skills": None, "education": None}
        for i, h in enumerate(headings):
            low = h.lower()
            for key in order:
                if key in low and order[key] is None:
                    order[key] = i
        missing = [k for k, v in order.items() if v is None]
        if missing:
            errors.append(f"default structure is missing section(s): {', '.join(missing)}")
        elif not (order["summary"] < order["projects"] < order["skills"] < order["education"]):
            errors.append("default order must be Summary > Projects > Technical Skills > Education.")

    # 5. Length
    words = len(out_text.split())
    notes.append(f"word count: {words}")
    if want_pages:
        sys.path.insert(0, str(Path(__file__).parent))
        from build_resume import to_pdf
        pdf = to_pdf(str(out_path))
        if pdf:
            import pdfplumber
            with pdfplumber.open(pdf) as p:
                n = len(p.pages)
            notes.append(f"rendered length: {n} page(s)")
            if n > 2:
                reviews.append(f"resume runs {n} pages; trim low-relevance content (do not shrink the font).")
        else:
            notes.append("page count unavailable (LibreOffice not usable here)")

    for n in notes:
        print("INFO  ", n)
    for r in reviews:
        print("REVIEW", r)
    for e in errors:
        print("ERROR ", e)
    print("RESULT:", "FAIL" if errors else ("PASS with review items" if reviews else "PASS"))
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
