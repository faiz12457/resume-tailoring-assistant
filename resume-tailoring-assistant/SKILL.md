---
name: resume-tailoring-assistant
description: Tailor a user's existing resume/CV to a specific job description and deliver an editable, ATS-friendly Word (.docx) file. Use this skill whenever the user shares a job description, job posting or JD (pasted, uploaded or linked) together with a resume or CV, or asks to tailor, customize, adapt, optimize, rewrite or improve their resume or CV for a role, an application, an internship or ATS screening, even if they never say "tailor". Also use it when they upload a resume and ask what is missing for a job, or ask to build a resume from the projects, skills and education they describe in chat. Do not use it for cover letters, interview prep, LinkedIn profile rewrites, or editing a .docx that is not a resume.
---

# Resume Tailoring Assistant

Turn the user's real resume plus a target job description into a resume that reads as relevant to
that job, as an editable Word file. The skill improves **presentation and emphasis**, never the
facts. A resume that overstates gets people rejected in interviews or background checks, so every
claim in the output must trace back to something the user gave you.

Bundled tools (paths relative to this skill's folder; run them with `python3`):

| Script | Purpose |
|---|---|
| `scripts/extract_resume.py` | Read a .pdf/.docx resume; print text, layout facts, section-heading order, warnings |
| `scripts/build_resume.py` | JSON spec -> editable .docx (and optional PDF). Spec format: `references/resume-spec.md` |
| `scripts/check_resume.py` | Verify the result: contact info intact, no invented numbers/skills, ATS-safe, section order |

## 1. Pick the scenario first

Look at what the user actually provided before doing any work.

| They gave | Do this |
|---|---|
| Resume **and** JD | Full workflow below |
| Resume only | Read it, preserve its structure, summarise its strengths in 3-4 lines, and ask for the JD (a pasted posting or a link). Do not guess a target role and do not produce a "tailored" file. If they only want a general clean-up, do it with a summary that names no target job |
| JD only | Ask them to upload or paste their resume. Do not draft a resume from the JD: there is nothing true to say yet |
| Neither | Ask for both, in one short message |

A resume pasted as text counts as a resume. A user who describes their background in chat without a
resume ("I did these three projects, I know Python and SQL...") counts as providing information:
use only what they said, and use the default structure (section 4).

Ask at most one short question per message, and only when you cannot proceed without the answer.

## 2. Workflow (resume + JD present)

### Step 1: Read the resume
```bash
python3 scripts/extract_resume.py /mnt/user-data/uploads/<file> --text-out /tmp/source.txt
```
Read the layout facts and annotated text. Note the **section headings in order**, the page size,
font and body size, and any warnings. If the script exits non-zero, go to Error handling.

### Step 2: Analyse the JD
Fetch a linked JD with `web_fetch`. Extract and keep as working notes:
- **Required** vs **preferred** skills, tools and qualifications (postings usually separate them;
  "must", "required", "X+ years" mean required, "nice to have", "plus" mean preferred)
- Core responsibilities, domain, seniority, and the exact role title
- Keywords: use the posting's own wording for technologies and concepts (PostgreSQL, CI/CD, REST APIs)

### Step 3: Match and find gaps
For each required and preferred item, find the evidence in the resume (which project, which section)
and rate it **strong / partial / absent**. This table drives everything. Items rated absent are
reported to the user, never papered over. Partial matches can be strengthened by wording the
existing evidence closer to the JD's language, but only as far as the evidence supports. Example:
the resume says "built a REST backend in Flask" and the JD wants "REST API development": say
"built REST APIs in Flask". It does not support "designed microservices".

### Step 4: Rewrite within the integrity rules
Apply these to every line (the reasons matter, so judge unlisted cases by them):
- **Facts are fixed.** Do not add roles, projects, certifications, tools, degrees, dates, grades or
  responsibilities that are not in the resume or something the user told you in chat.
- **No invented numbers.** No percentages, user counts, speedups or team sizes the user did not
  state. If a bullet would be stronger with a metric, say so in your reply and ask the user for
  the real figure; do not estimate one.
- **Contact details are untouched**: name, email, phone, location, LinkedIn, GitHub, portfolio exactly
  as written. Include the ones that exist; never add one that doesn't.
- **Education is copied faithfully** (institution, degree, dates, grade as stated). A final-year student
  is not a graduate; an expected date stays "expected".
- **Missing requirements stay missing.** Do not slip a JD keyword into the skills list unless the resume
  evidences it. Related-but-different tools are not the same tool (using Express does not mean the
  user knows Django).
- **Seniority honesty.** Don't write "experienced" or "X+ years" unless the dates support it.

What you *should* do, boldly:
- **Summary**: rewrite as 2-4 plain sentences aimed at this role, built from the user's real strengths
  that best match the JD. No first-person pronouns, no clichés ("hard-working team player").
- **Order**: put the most relevant projects/experience first *within* a section, and trim or compress
  the least relevant. Keep every entry that the original had unless the user asks to cut.
- **Bullets**: start with a strong, specific verb (Built, Designed, Implemented, Automated, Analysed,
  Deployed); say what, how (the tech) and the outcome only if real. One idea per bullet, usually under
  two lines. Remove repetition and filler across bullets and entries.
- **Skills**: group them (Languages, Frameworks, Databases, Tools...) and list the JD-relevant ones first.
  Use the JD's spelling for a skill the user demonstrably has ("Postgres" -> "PostgreSQL").
- **Keywords**: weave them into summary and bullets where they are true and natural, each a few times at
  most. A recruiter reading it should never notice keyword-hunting.

### Step 5: Build, check, look
1. Write the content as a JSON spec (format in `references/resume-spec.md`), in the section order from
   section 3 or 4. Save it to `/tmp/spec.json`.
2. Build: `python3 scripts/build_resume.py /tmp/spec.json /mnt/user-data/outputs/<Name>_Resume_<Role>.docx`
   (use the person's name and the target role or company in the filename, no spaces problems).
3. Check:
   ```bash
   python3 scripts/check_resume.py <output.docx> --source /tmp/source.txt \
       --source-headings /tmp/source.txt.headings.txt --pages        # uploaded-resume case
   python3 scripts/check_resume.py <output.docx> --source /tmp/source.txt --default-structure --pages  # default case
   ```
   If the user gave you extra facts in chat, save them to `/tmp/extra.txt` and add `--extra /tmp/extra.txt`.
   Fix every `ERROR` (including any email or link that is not clickable). For each `REVIEW` item, either remove the invented number/skill or confirm the user
   supplied it. Re-run until it passes.
4. Look at it once: `python3 scripts/build_resume.py ... --pdf`, then `pdftoppm -jpeg -r 70 file.pdf /tmp/page`
   and view the image. Confirm nothing is cramped, cut off or split awkwardly. Aim for one page for
   students and early-career, two at most for anyone else. If too long, cut low-relevance words; do not
   shrink the font below 10 pt or the margins below 0.7 in.

### Step 6: Deliver
Only after `build_resume.py` printed `OK` and the check passed:
- Call `present_files` with the .docx. The Word file is always the primary deliverable. Offer a PDF
  copy afterwards (or produce it with `--pdf` if the user asked).
- Reply briefly (no long narration): what you emphasised, the **gaps** (required/preferred items the
  resume doesn't show) with an honest note such as "if you have used X, even in a course project, tell me
  and I'll add it", and any `REVIEW` item you need them to confirm. Mention anything flattened for ATS
  (photo, columns, icons) so it isn't a surprise.

Never say a file was created unless the script succeeded and the file exists. If a step failed, say which
one and what you can still do.

## 3. Preserve an uploaded resume's structure

When the user supplied a resume, its structure is theirs. Reproduce its **section order and heading
wording** (e.g. Education before Projects, "Academic Projects", an "Achievements" section), its
page size, and its font/size when ATS-safe. Do not swap in the default layout. You may reorder entries
*inside* a section by relevance and may rewrite text, but sections stay where the user put them.
Sections the user has that you can't classify (Hobbies, References) stay too unless the user asks to
drop them; mention anything non-standard that hurts ATS parsing (e.g. a CNIC/ID number, date of birth,
photo) so they can decide, rather than silently deleting it.

## 4. Default structure (no resume supplied, user described their background)

Use exactly this order, with these standard headings:
1. **Contact Information**: name plus email, phone, LinkedIn, GitHub, portfolio, only those given
2. **Professional Summary**
3. **Projects**: before skills, because for students and early-career developers projects are the proof
4. **Technical Skills**
5. **Education**

Contact Information is rendered as the header block at the top (name, then one contact line), which is
how parsers expect it; it needs no heading text. If the user also has experience, certifications or
awards, add them after Projects or Education respectively, and say where you put them.

## 5. ATS and formatting rules

The builder enforces these; follow them in your content too:
- Standard headings (Professional Summary, Projects, Technical Skills, Education, Experience,
  Certifications) unless preserving an uploaded resume's wording
- Single column; no tables, text boxes, images, icons, charts or coloured blocks
- Standard font (Calibri by default), 10-11 pt body, real Word bullets, consistent date format
- **Clickable links**: every email, LinkedIn, GitHub, portfolio and project URL is a working hyperlink (mailto: for
  email) whose visible text is exactly what the user wrote. The builder links them automatically, in the .docx
  and in the PDF; `check_resume.py` fails the build if any is plain text. Give links as written, e.g.
  `linkedin.com/in/handle`; add a `url` field only when the visible text should differ from the target
- Spell out a term once with its acronym if the JD uses both ("Continuous Integration (CI/CD)")

## 6. Error handling

| Situation | Response |
|---|---|
| Scanned/image-only PDF (exit 3) | Say it has no selectable text. Try OCR only if available; otherwise ask for a .docx or pasted text |
| Corrupt/password-protected file, or `.doc` | Say what failed; for `.doc` convert with `soffice --headless --convert-to docx`; otherwise ask for a re-export |
| Resume given as a photo/screenshot | Read it visually, show the user the transcribed key facts to confirm before building |
| Unsupported type (.pages, .odt, .rtf, .zip) | Ask for .pdf, .docx or pasted text |
| Extraction garbled (two-column PDF interleaving lines) | Rebuild entries carefully from context; list anything you're unsure of for the user to confirm |
| JD link fails to load or is login-walled | Ask the user to paste the text |
| JD is only a title or two lines | Say a fuller posting gives better tailoring; proceed only if they insist, and say the match is shallow |
| Resume is very sparse | Tailor what exists, don't pad; tell them what additional real details would help (projects, tools, coursework) |
| Several JDs | Build one file per JD, named by role/company; keep the gap notes separate |
| Resume and JD in different languages | Ask which language the output should be in |
| `check_resume.py` keeps flagging a number or skill | Remove it unless the user confirms it is real |

---