#!/usr/bin/env python3
"""Build an editable, ATS-friendly resume .docx from a JSON spec.

Usage:
    python build_resume.py spec.json output.docx [--pdf]

The spec format is documented in references/resume-spec.md. Only real Word
constructs are used (paragraph styles, true bullet lists, tab stops, a
paragraph border under headings): no tables, text boxes, images or columns,
so ATS parsers and Word's own editing tools both behave.
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

PAGES = {"letter": (8.5, 11.0), "a4": (8.27, 11.69)}
DEFAULT_STYLE = {
    "font": "Calibri",
    "body_size": 10.5,
    "name_size": 20,
    "heading_size": 11.5,
    "margins_in": 0.75,
    "page": "a4",
    "heading_case": "upper",   # upper | title | as_is
    "heading_rule": True,       # thin line under section headings
    "accent": None,             # hex like "1F3864", applied to name + headings
    "line_spacing": 1.0,
    "link_color": "0563C1",     # clickable links: standard blue + underline
}
LINK_RE = re.compile(
    r"(https?://[^\s,;|)]+|www\.[^\s,;|)]+"
    r"|(?:linkedin\.com|github\.com|gitlab\.com|behance\.net|medium\.com)/[^\s,;|)]+"
    r"|[\w.+-]+@[\w-]+(?:\.[\w-]+)+)", re.I)
DOMAIN_ONLY_RE = re.compile(
    r"^[\w-]+(?:\.[\w-]+)*\.(?:com|io|dev|me|net|org|pk|app|tech|site|co|ai|xyz)(?:/\S*)?$", re.I)


def set_font(style, font, size, bold=None, color=None):
    style.font.name = font
    style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if color:
        style.font.color.rgb = RGBColor.from_string(color)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), font)
    # drop theme font overrides so the chosen font really applies
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]


def bottom_border(paragraph, color="808080", size=6):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    ppr.append(pbdr)


def link_target(text):
    if re.match(r"https?://", text, re.I):
        return text
    if "@" in text:
        return "mailto:" + text
    return "https://" + text


def add_hyperlink(paragraph, text, url, st, bold=None, italic=None):
    """Clickable link whose visible text is exactly `text` (contact info is never altered)."""
    part = paragraph.part
    r_id = part.relate_to(
        url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), st["font"])
    rpr.append(rfonts)
    if bold:
        rpr.append(OxmlElement("w:b"))
    if italic:
        rpr.append(OxmlElement("w:i"))
    color = OxmlElement("w:color")
    color.set(qn("w:val"), st["link_color"])
    rpr.append(color)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(st["body_size"] * 2)))
    rpr.append(sz)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def add_runs(paragraph, text, st, bold=None, italic=None):
    """Add text, turning any URL or email inside it into a clickable link (visible text unchanged)."""
    pos = 0
    for m in LINK_RE.finditer(text):
        raw = m.group(0)
        shown = raw.rstrip(".:!?")          # trailing sentence punctuation is not part of the link
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.bold, r.italic = bold, italic
        add_hyperlink(paragraph, shown, link_target(shown), st, bold, italic)
        pos = m.start() + len(shown)
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.bold, r.italic = bold, italic


def para(doc, text, st, style=None, bold=None, italic=None):
    p = doc.add_paragraph(style=style)
    add_runs(p, text, st, bold, italic)
    return p


def make_styles(doc, st):
    styles = doc.styles
    set_font(styles["Normal"], st["font"], st["body_size"])
    normal = styles["Normal"].paragraph_format
    normal.space_before = Pt(0)
    normal.space_after = Pt(0)
    normal.line_spacing = st["line_spacing"]

    accent = st["accent"]
    set_font(styles["Title"], st["font"], st["name_size"], bold=True, color=accent or "000000")
    tp = styles["Title"].paragraph_format
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp.space_before, tp.space_after = Pt(0), Pt(2)
    # Title style ships with a decorative bottom border; remove it
    ppr = styles["Title"].element.get_or_add_pPr()
    for el in ppr.findall(qn("w:pBdr")):
        ppr.remove(el)

    set_font(styles["Heading 1"], st["font"], st["heading_size"], bold=True, color=accent or "000000")
    hp = styles["Heading 1"].paragraph_format
    hp.space_before, hp.space_after = Pt(9), Pt(3)
    hp.keep_with_next = True

    set_font(styles["List Bullet"], st["font"], st["body_size"])
    lb = styles["List Bullet"].paragraph_format
    lb.left_indent = Inches(0.25)
    lb.first_line_indent = Inches(-0.18)
    lb.space_after = Pt(1.5)

    if "Entry Title" not in [s.name for s in styles]:
        et = styles.add_style("Entry Title", WD_STYLE_TYPE.PARAGRAPH)
        et.base_style = styles["Normal"]
    set_font(styles["Entry Title"], st["font"], st["body_size"], bold=True)
    ep = styles["Entry Title"].paragraph_format
    ep.space_before, ep.space_after = Pt(4), Pt(0)
    ep.keep_with_next = True


def heading_text(text, case):
    if case == "upper":
        return text.upper()
    if case == "title":
        return text.title() if text.isupper() else text
    return text


def right_tab_line(doc, st, left, right, style, left_bold=False):
    p = doc.add_paragraph(style=style)
    width = PAGES[st["page"]][0] - 2 * st["margins_in"]
    p.paragraph_format.tab_stops.add_tab_stop(Inches(width), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run(left)
    r.bold = left_bold or None
    if right:
        p.add_run("\t" + right)
    return p


def add_header(doc, st, header):
    doc.add_paragraph(header["name"], style="Title")
    items = header.get("contact", [])
    if not items:
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    for i, item in enumerate(items):
        if isinstance(item, str):
            item = {"text": item}
        if i:
            p.add_run("  |  ")
        text = item["text"]
        url = item.get("url")
        if not url and (LINK_RE.fullmatch(text) or DOMAIN_ONLY_RE.match(text)):
            url = link_target(text)         # portfolio like "sara.dev" is linked too
        if url:
            add_hyperlink(p, text, url, st)
        else:
            add_runs(p, text, st)


def add_section(doc, st, sec):
    h = doc.add_paragraph(heading_text(sec["heading"], st["heading_case"]), style="Heading 1")
    if st["heading_rule"]:
        bottom_border(h)
    kind = sec.get("type", "paragraph")

    if kind == "paragraph":
        para(doc, sec["text"], st)
    elif kind == "bullets":
        for b in sec["bullets"]:
            para(doc, b, st, style="List Bullet")
    elif kind == "skills":
        for item in sec["items"]:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1.5)
            if item.get("label"):
                p.add_run(item["label"] + ": ").bold = True
            add_runs(p, item["value"], st)
    elif kind == "entries":
        for e in sec["entries"]:
            right_tab_line(doc, st, e["title"], e.get("date") or "", "Entry Title", left_bold=True)
            sub = " | ".join(x for x in (e.get("subtitle"), e.get("location")) if x)
            if sub:
                p = para(doc, sub, st, italic=True)
                p.paragraph_format.keep_with_next = True
            if e.get("description"):
                para(doc, e["description"], st)
            for b in e.get("bullets", []):
                para(doc, b, st, style="List Bullet")
            if e.get("tech"):
                p = doc.add_paragraph()
                p.add_run("Technologies: ").bold = True
                add_runs(p, e["tech"], st)
    else:
        raise ValueError(f"Unknown section type: {kind!r}")


def build(spec, out_path):
    st = {**DEFAULT_STYLE, **spec.get("style", {})}
    if st["page"] not in PAGES:
        raise ValueError("style.page must be 'letter' or 'a4'")
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = (Inches(x) for x in PAGES[st["page"]])
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Inches(st["margins_in"]))
    make_styles(doc, st)

    add_header(doc, st, spec["header"])
    for s in spec["sections"]:
        add_section(doc, st, s)

    doc.core_properties.title = f"{spec['header']['name']} - Resume"
    doc.core_properties.author = spec["header"]["name"]
    doc.save(out_path)


def to_pdf(docx_path):
    """Best-effort PDF export via LibreOffice. Returns the PDF path or None."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    outdir = Path(docx_path).resolve().parent
    with tempfile.TemporaryDirectory() as profile:
        cmd = [soffice, f"-env:UserInstallation=file://{profile}", "--headless",
               "--convert-to", "pdf", "--outdir", str(outdir), str(docx_path)]
        try:
            subprocess.run(cmd, check=True, capture_output=True, timeout=120)
        except Exception:
            return None
    pdf = Path(docx_path).with_suffix(".pdf")
    return str(pdf) if pdf.exists() else None


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if len(args) != 2:
        sys.exit(__doc__)
    spec_path, out_path = args
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)
    build(spec, out_path)
    if not Path(out_path).exists() or Path(out_path).stat().st_size == 0:
        sys.exit("ERROR: .docx was not created")
    Document(out_path)  # re-open to prove the file is valid
    print(f"OK: wrote {out_path}")
    if "--pdf" in sys.argv:
        pdf = to_pdf(out_path)
        print(f"OK: wrote {pdf}" if pdf else "WARN: PDF export unavailable; deliver the .docx only")


if __name__ == "__main__":
    main()
