---
name: resume-tailoring-assistant
description: Tailor a user's resume to a specific job description and deliver an editable, ATS-friendly Word document. Use when a user provides a resume and job posting together, asks to customize a CV for a role, or asks what their resume is missing for a job.
---

# Resume Tailoring Assistant

Create a targeted, editable Microsoft Word resume using only facts the user has supplied. Improve presentation and relevance, never the underlying facts.

## Inputs and scenarios
- Resume + job description: complete the tailoring workflow.
- Resume only: review the resume, summarize its strengths briefly, and ask for the target job description. Do not guess a role.
- Job description only: ask for the resume. Do not invent a candidate profile.
- Neither: ask for both in one concise message.
- A resume pasted into chat or background details explicitly supplied by the user count as source information.
- Ask no more than one short clarification question at a time.

## Workflow
1. Read the resume carefully. Preserve its section order, heading wording, contact details, education details, and overall structure where ATS-safe. Extract text from PDF/DOCX if tools are available.
2. Analyze the job description: identify the exact role title, seniority, domain, responsibilities, qualifications; separate required from preferred qualifications; capture relevant keywords using the employer's wording.
3. Build a match matrix for each requirement: strong, partial, or absent, with evidence from the resume.
4. Tailor the content:
   - Rewrite the professional summary in 2–4 concise sentences aimed at the role.
   - Prioritize the most relevant existing projects and experience within each section.
   - Rewrite bullets with clear action verbs and explain what was done and which tools were used.
   - Group technical skills and order evidenced, JD-relevant skills first.
   - Integrate keywords naturally, only where supported by the candidate's evidence.
   - Keep all original entries unless the user asks to remove them; trim repetition and filler rather than inventing content.
5. Create an editable .docx as the primary deliverable. Use a clean, single-column, ATS-friendly layout with standard headings and readable typography. Use the uploaded resume's section order and style where practical.
6. Validate the result against the original resume: contact details, education, dates, links, skills, numbers, and section order. Check that the document opens and is readable. If document-generation tools or validation are unavailable, disclose that limitation rather than claiming a file was created.
7. Deliver the Word document and briefly summarize what was emphasized, the important gaps, and any details that need confirmation.

## Default structure when no resume is supplied
When the user describes their background in chat but has no resume file, use this order:
1. Contact Information
2. Professional Summary
3. Projects
4. Technical Skills
5. Education

Include only contact fields the user actually provided. Add other genuine sections only when supported by supplied information.

## Non-negotiable integrity rules
- Never invent skills, tools, experience, job titles, projects, certifications, degrees, dates, grades, responsibilities, achievements, metrics, or contact details.
- Never add a JD keyword to the skills list unless the resume or user-provided facts demonstrate that skill.
- Do not turn a partial match into an unsupported claim. Building a REST backend does not prove microservices experience.
- Do not estimate numbers. If a metric would strengthen a bullet, ask the user for the real figure.
- Preserve names, email addresses, phone numbers, locations, LinkedIn/GitHub/portfolio URLs, institution names, degree titles, dates, and grades exactly as supplied.
- Do not describe a current student as a graduate. Preserve expected graduation dates as expected.
- Do not claim years of experience unless the dates support the claim.
- Missing job requirements remain gaps; report them honestly instead of disguising them.

## ATS and formatting
- Prefer a single-column layout, standard section headings, ordinary paragraphs and bullet lists.
- Avoid tables, text boxes, graphics, icons, photos, and decorative columns that may impair parsing.
- Use a readable standard font (Calibri, Arial, Times New Roman, Cambria, Garamond, or Georgia), body text around 10–11 pt, and sensible margins.
- Keep a student or early-career resume to one page when practical; otherwise use no more than two pages. Never solve overflow by shrinking text below 10 pt or using extremely narrow margins.
- If the source resume contains graphics, columns, or other elements that are flattened or omitted for ATS compatibility, tell the user.

## Output
The .docx file is the primary deliverable. A PDF is optional and should be supplied only when requested or when reliable PDF export is available. Never say a file was generated unless the file exists and has been checked.

In the final response, be concise. State the main tailoring choices, list important missing requirements, and ask the user to confirm only genuinely ambiguous facts.