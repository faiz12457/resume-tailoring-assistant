# Resume Tailoring Assistant

A reusable Claude Skill that tailors a user's resume to a target job description (JD) and generates an editable, ATS-friendly Microsoft Word (`.docx`) resume.

## What it does

- Analyzes job descriptions to identify required and preferred skills, responsibilities, qualifications, and relevant keywords.
- Reads PDF and Word resumes and extracts their content and layout hints.
- Compares the candidate's evidence against the job requirements and identifies strong, partial, and missing matches.
- Rewrites the professional summary, project bullets, and skills emphasis to make relevant experience clearer.
- Preserves the uploaded resume's existing section order and structure as closely as possible.
- When no existing resume is supplied, uses this default order:
  1. Contact Information
  2. Professional Summary
  3. Projects
  4. Technical Skills
  5. Education
- Generates an editable `.docx` file and validates key content and ATS-friendly structure.

## Accuracy principles

The skill must not invent experience, projects, certifications, skills, dates, qualifications, metrics, or achievements. Missing job requirements are reported as gaps rather than added as claims. Contact details and education information are preserved faithfully.

## Install in Claude

1. Download `resume-tailoring-assistant.skill` from this repository.
2. In Claude, open **Customize → Skills**.
3. Choose the option to create or upload a skill.
4. Upload the downloaded `.skill` file and enable the skill if prompted.
5. Start a conversation with a resume and a target job description.

Each Claude account must install its own copy unless the skill is distributed through an eligible shared workspace.

## Repository structure

```text
resume-tailoring-assistant/
├── evals/                      # Evaluation resources
├── references/
│   └── resume-spec.md          # JSON format and styling rules for generated resumes
├── scripts/
│   ├── extract_resume.py       # Extract resume text and layout information (PDF/DOCX)
│   ├── build_resume.py         # Generate an editable ATS-friendly DOCX from a JSON spec
│   └── check_resume.py         # Validate resume content and formatting
├── SKILL.md                    # Claude Skill instructions and workflow
└── README.md                   # Project documentation
```

## Local script dependencies

The document-generation and validation scripts use `python-docx`. PDF extraction may require the PDF library imported by `scripts/extract_resume.py`. Install the dependencies required by the scripts in your Python environment before running them.

## Usage

Provide Claude with:
- Your current resume (PDF or DOCX), and
- The job description you want to target.

The skill analyzes both, tailors the resume using only supported facts, and creates an editable Word document.

## Notes

- The generated Word document is the primary deliverable.
- PDF export is optional and depends on the available local PDF conversion capability.
- This repository contains the skill instructions and supporting scripts. Review them before using the skill with sensitive personal documents.
