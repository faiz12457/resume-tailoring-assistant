# Resume spec (input to `scripts/build_resume.py`)

The builder turns one JSON file into an editable .docx. Sections are rendered **in the order
given**, which is how an uploaded resume's structure is preserved: list the user's sections in
their order, with their heading wording.

```json
{
  "style": {
    "page": "a4",
    "font": "Calibri",
    "body_size": 10.5,
    "heading_size": 11.5,
    "name_size": 20,
    "margins_in": 0.75,
    "heading_case": "upper",
    "heading_rule": true,
    "accent": null
  },
  "header": {
    "name": "Full Name",
    "contact": [
      "City, Country",
      "name@example.com",
      "+92 300 0000000",
      "linkedin.com/in/handle",
      "github.com/handle"
    ]
  },
  "sections": [
    {"heading": "Professional Summary", "type": "paragraph", "text": "..."},
    {"heading": "Projects", "type": "entries", "entries": [
      {"title": "Project name", "subtitle": "Role or one-line context", "date": "Jan 2025 - May 2025",
       "location": null, "description": null,
       "bullets": ["Action verb + what + how + result (only if real)"],
       "tech": "Python, FastAPI, PostgreSQL"}
    ]},
    {"heading": "Technical Skills", "type": "skills", "items": [
      {"label": "Languages", "value": "Python, Java, SQL"}
    ]},
    {"heading": "Education", "type": "entries", "entries": [
      {"title": "BS Computer Science", "subtitle": "University name", "date": "2022 - 2026",
       "bullets": []}
    ]},
    {"heading": "Certifications", "type": "bullets", "bullets": ["..."]}
  ]
}
```

## Section types

| type | fields | use for |
|---|---|---|
| `paragraph` | `text` | summary, objective, profile |
| `entries` | `title`, optional `subtitle`, `date`, `location`, `description`, `bullets`, `tech` | projects, experience, education |
| `skills` | `items[]` of `{label, value}` (label optional) | technical skills, languages, tools |
| `bullets` | `bullets[]` | certifications, awards, activities, anything list-like |

All fields except `title`/`text`/`value`/`bullets` are optional; omit rather than leaving empty text.

## Style choices

- `page`: `a4` or `letter`. Match the uploaded resume's page size; with no upload, use `letter`
  for US/Canada roles and `a4` elsewhere.
- Match the uploaded resume's font and approximate sizes where it is a standard ATS-safe font
  (Calibri, Arial, Times New Roman, Cambria, Garamond, Georgia). Otherwise use Calibri.
- `heading_case`: `upper` for default structure. For an uploaded resume use whatever it uses
  (`title` when headings are "Title Case", `as_is` to keep the exact wording and casing).
- Keep body text 10-11 pt and margins 0.7-1 in. If content is too long, cut words, not size.

## Contact line

Copy every contact value exactly as the user wrote it. Emails, LinkedIn/GitHub/GitLab/Behance/Medium
links, `http(s)://` and `www.` URLs, and portfolio domains in the contact line (e.g. `sara.dev`) are turned
into clickable hyperlinks automatically, in the contact line and in any bullet or description. The visible
text never changes. Add a `url` to a contact item only when the target must differ from the text. Links
are blue and underlined (`style.link_color`, default `0563C1`) so people can tell they are clickable. Include only the items that exist in the source (name, email,
phone, location, LinkedIn, GitHub, portfolio). Never add or "fix" one.

## What the builder will not do

No tables, columns, text boxes, images, icons or colours beyond an optional single accent. That
is deliberate: it keeps the file machine-readable. If the user's original resume used any of
those, tell them the tailored version flattens them for ATS reasons.
