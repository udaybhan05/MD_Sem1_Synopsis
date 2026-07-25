# Ayurveda MD Synopsis Project Context

Last updated: 2026-07-25

This file preserves the working context for the MD Ayurveda synopsis project so the work can be continued on a new system without losing decisions, version history, or formatting assumptions.

## How to Start on a New System

This project is now a git repository hosted at
`https://github.com/udaybhan05/MD_Sem1_Synopsis.git`.

See [`README.md`](README.md) for the full, step‑by‑step new‑system setup (clone, create `.venv`,
`pip install -r requirements.txt`, install LibreOffice, and regenerate the DOCX/PPTX outputs).

Latest working files as of 2026-07-25:

- `Synopsis_Murvadya_Churna_Pandu_Roga25_July_V2.docx` / `.pdf` — current latest synopsis version.
- `Synopsis_Murvadya_Churna_Pandu_Roga25_July.docx` / `.pdf` — previous 25 July version.
- `Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_25July.pptx` — latest presentation.

Git workflow: do work on a feature branch and open a Pull Request into `main`.

## Project Topic

Synopsis title:

> To assess the role of Agni in etiopathogenesis of Pandu Rogah [Anaemia Disorder (TM2)] along with CBC Parameters and it's upashayatmak Parikshan with "Murvadya Churna".

Disease code:

> SL80 (EC-5)

Scholar:

> Dr. Sneha Patel

Guide:

> Prof. (Dr.) AVADHESH KUMAR in uppercase-style sections.
> Prof. (Dr.) Avadhesh Kumar in title-case/normal-style sections.

Co-guide:

> DR. JAI SHANKAR PRASAD

College/university context:

> Government Ayurveda College and Hospital, Varanasi / RAC Varanasi / Mahayogi Guru Gorakhnath AYUSH University.

## Current Important Files

- `Synopsis_Murvadya_Churna_Pandu_RogaV14.docx`
  - Stable academic version with full front matter, back matter, references, guide/co-guide details, and corrected index at that stage.
  - Later guide-name spelling/casing was corrected in this file too.

- `Synopsis_Murvadya_Churna_Pandu_RogaV15.docx`
  - Created from V14.
  - Main purpose: humanized/reframed selected high-risk prose sections to reduce AI-written/generic academic tone while preserving meaning.
  - Content, slokas, statistics, references, Hb grading, drug details, and assessment tables were preserved.
  - Has an existing `Synopsis_Murvadya_Churna_Pandu_RogaV15.pdf`.

- `Synopsis_Murvadya_Churna_Pandu_RogaV16.docx`
  - Created from V15.
  - Main purpose: professional academic styling/layout version.
  - Only DOCX is intended as current final styled version. Temporary PDFs generated for verification were deleted.
  - Current verified layout after user spacing edits: 28 pages when converted to PDF.
  - Index has been updated to the current 28-page layout.

## Latest V16 Status

V16 has:

- Professional academic styling.
- Dark maroon major headings.
- Navy/subtle styling for internal subheadings.
- Cleaner table borders and table header shading.
- More readable index formatting.
- Heading hierarchy corrected:
  - True major headings centered.
  - Internal subheadings left-aligned.
- Current guide name casing corrected:
  - `Prof. (Dr.) AVADHESH KUMAR` in uppercase sections.
  - `Prof. (Dr.) Avadhesh Kumar` in title-case sections.
- Current index verified against temporary PDF conversion.
- Temporary PDF removed after verification.

Latest verified V16 PDF conversion result:

- 28 pages.
- No blank pages.
- Index remains on one page.
- No content loss compared with V15.
- Devanagari character count identical between V15 and V16.
- V16 word count was slightly higher than V15 due to spelling/casing corrections, not lower.

## Current V16 Index Mapping

The index in `Synopsis_Murvadya_Churna_Pandu_RogaV16.docx` was last updated to:

| S.No. | Topic | Page No. |
|---:|---|---|
| 1 | Introduction | 6-9 |
| 2 | Prevalence | 9 |
| 3 | Anaemia (Modern Perspective) | 9-10 |
| 4 | Need for this Research Work | 10 |
| 5 | Previous Related Research Work Done | 10-11 |
| 6 | Aims and Objectives of Study | 11 |
| 7 | Why Murvadya Churna is Selected | 11-12 |
| 8 | Hypothesis | 12-13 |
| 9 | Plan of Study | 13 |
| 10 | Material and Methods | 14 |
| 10.1 | Source of Data | 14 |
| 10.2 | Method of Collection of Data | 14 |
| 10.3 | Inclusion Criteria | 14 |
| 10.4 | Exclusion Criteria | 14 |
| 10.5 | Assessment of Criteria | 15-21 |
| 10.6 | Investigation | 21 |
| 11 | Posology | 22 |
| 12 | Contents of Murvadya Churna | 22 |
| 13 | Observation and Result | 23 |
| 14 | Statistical Analysis | 23 |
| 15 | Discussion | 23 |
| 16 | Summary & Conclusion | 23 |
| 17 | Ethical Consideration | 24 |
| 18 | Departmental Collaboration | 24 |
| 19 | Time Limit | 24 |
| 20 | References | 25 |
| 21 | Proposed Contents of the Dissertation | 26 |

If the DOCX is edited again, reconvert temporarily to PDF and recheck this index.

## Major Content Decisions Already Made

### Introduction

- Introduction was shortened and made more focused.
- Added crisp explanation of:
  - Srotas disturbance.
  - Rasavaha Srotas dushti.
  - Five disease examples.
  - Highlighting Pandu Vyadhi.
  - Transition to Agni.
- Ayurvedic terms are italicized where appropriate.

### Slokas

Slokas were corrected and preserved in Devanagari. Do not transliterate them into English. Keep original Sanskrit/Hindi script.

Important sloka references include:

- Agni sloka: `(च.चि. 15/3-4)`
- Jatharagni sloka: `(च.चि. 15/39-40)`
- Mandagni sloka: `(अ.ह.नि. 12/1)`
- Pandu classification sloka: `(च.चि. 16/3)`
- Pandu nidana/samprapti sloka: `(च.चि. 16/7-9)`
- Pandu symptom sloka: `(च.चि. 16/13-16)`
- Murvadya Churna sloka: `(गद निग्रह, 32/7)`

Do not treat PDF text-extraction differences in Devanagari as content changes. PDF readers may extract words such as `अग्नि` visually correctly but text-extract as reordered Unicode glyphs.

### Prevalence

- Prevalence section uses “approximately” before statistical values.
- Includes NFHS-5 India figures and WHO global figures.
- Keep stats as factual/static text.

### Anaemia Modern Perspective

- WHO Hb criteria included:
  - Adult male: below 13 g/dl.
  - Non-pregnant adult female: below 12 g/dl.

### Need for Research

- Avoid negative framing of modern medicine.
- Keep Ayurveda-positive framing.
- Emphasize:
  - Agni in Pandu Roga.
  - CBC correlation.
  - Upashayatmak Parikshan.
  - Murvadya Churna’s Deepana-Pachana/Rasayana relevance.

### Why Murvadya Churna Is Selected

The section was changed to bullet format without internal bullet headings.

Important points:

- Classical reference: Gada Nigraha chapter 7, Pandurogakamlaakumbhakamlaahalimakadhikar, Shloka No. 32.
- Ingredients:
  - Murva: `Marsdenia tenacissima`
  - Bala: `Sida cordifolia`
  - Chitrak: `Plumbago zeylanica`
- Removed Madhu from the last bullet.
- Anupana is `Ushna Jala` / lukewarm water.

### Posology

Action field filled with:

> Deepana, Pachana, Raktashodhaka, Tridoshahara, Balya, Rasayana, Amapachana

Other key values:

- Dosage: 3 gm twice daily.
- Anupana: Lukewarm water.
- Route: Oral.
- Duration: 30 days.
- Follow-up: 15 days.

### Hb Grading

Hb grading table uses WHO-style grading and must include all four grades:

- Grade-0: `Hb ≥ 11 gm/dl — No Anaemia (as per WHO)`
- Grade-1: `Hb = 10 to < 11 gm/dl — Mild Anaemia (as per WHO)`
- Grade-2: `Hb = 8 to < 10 gm/dl — Moderate Anaemia (as per WHO)`
- Grade-3: `Hb < 8 gm/dl — Severe Anaemia (as per WHO)`

### Assessment Tables

- Subjective criteria were standardized to four grades: 0, 1, 2, 3.
- Shwasa table corrected to breathlessness only.
- Bhrama table corrected to giddiness/vertigo only.

## Styling Decisions for V16

V16 is intended to look professional for senior professor/academic submission.

Use:

- Times New Roman.
- Body text around 12 pt, justified.
- Major headings centered.
- Internal subheadings left-aligned.
- Dark maroon for major headings.
- Navy/subtle styling for subheadings.
- Clean table borders and light header shading.
- Index around 11 pt so it remains readable and one page.

Do not use:

- Decorative fonts.
- Bright colors.
- Page borders on every page.
- Heavy graphics or poster-like styling.
- Unnecessary content changes.

Page borders:

- Recommendation was not to add borders to every page.
- A thin cover-page border could be acceptable, but was not required.

## Heading Alignment Rule

Center true major headings:

- `INTRODUCTION`
- `PREVALANCE`
- `NEED FOR THIS RESEARCH WORK`
- `PREVIOUS RELATED RESEARCH WORK DONE`
- `AIMS AND OBJECTIVES OF STUDY`
- `WHY MURVADYA CHURNA IS SELECTED`
- `HYPOTHESIS`
- `PLAN OF STUDY`
- `LITERARY REVIEW`
- `CLINICAL STUDY`
- `MATERIAL AND METHODS`
- `ASSESSMENT CRITERIA`
- `POSOLOGY`
- `CONTENTS OF MURVADYA CHURNA`
- `OBSERVATION`
- `RESULT`
- `STATISTICAL ANALYSIS`
- `PRESENTATION OF DATA`
- `DISCUSSION`
- `SUMMARY & CONCLUSION`
- `ETHICAL CONSIDERATION`
- `REFERENCES`
- `PROPOSED CONTENTS OF THE DISSERTATION`

Left-align internal headings/subheadings:

- `SOURCE OF DATA`
- `METHOD OF COLLECTION OF DATA`
- `INCLUSION CRITERIA`
- `EXCLUSION CRITERIA`
- `AHARAJA NIDAN`
- `VIHARAJA NIDAN`
- `MANSIK NIDAN`
- `ON THE BASIS OF SIGNS AND SYMPTOMS`
- `ON THE BASIS OF AGNI BALA`
- Individual symptom/table headings.
- `IEC Approval`
- `CTRI Registration`
- `Informed Written Consent`
- `Withdrawal`
- `Departmental Collaboration`
- `Time Limit`

## Plagiarism and AI-Written Risk Notes

V15 was created to mitigate AI/generic prose risk from V14.

Local heuristic analysis after V15:

- Rewritten prose risk: low.
- Overall risk: low to moderate because academic methodology sections naturally use standard phrases.
- No high-risk verbatim-style prose pattern detected in rewritten narrative sections.

Important:

- True plagiarism percentage requires institutional tools such as Turnitin, DrillBit, or iThenticate.
- Slokas, references, statistics, Ayurvedic technical terms, and standard criteria should not be aggressively paraphrased.

## Verification Workflow

When making future edits:

1. Edit only the requested DOCX.
2. Temporarily convert to PDF using LibreOffice:

   ```bash
   soffice --headless --convert-to pdf --outdir . "Synopsis_Murvadya_Churna_Pandu_RogaV16.docx"
   ```

3. Use a PDF text/page extraction script to map actual section pages.
4. Update index page numbers in DOCX.
5. Reconvert and verify:
   - page count,
   - no blank pages,
   - index remains one page,
   - section page numbers match,
   - critical content still present.
6. Delete temporary PDF if the user asked for DOCX only.

Critical content tokens to verify:

- `DR. SNEHA PATEL`
- `AVADHESH KUMAR`
- `Avadhesh Kumar`
- `DR. JAI SHANKAR PRASAD`
- `Hb ≥ 11 gm/dl`
- `Hb = 10 to < 11 gm/dl`
- `Hb = 8 to < 10 gm/dl`
- `Hb < 8 gm/dl`
- `Marsdenia tenacissima`
- `Sida cordifolia`
- `Plumbago zeylanica`
- `मूर्वाबलान्वितं चूर्णं चित्रकस्योष्णवारिणा।`
- `आयुर्वर्णो`
- `अन्नस्य पक्ता`
- `रोगाः सर्वे`

## Technical Notes

- Python virtual environment exists at `.venv`.
- `python-docx` has been used for DOCX edits.
- `soffice` / LibreOffice has been used for DOCX-to-PDF verification.
- Direct DOCX XML replacement was needed once to correct guide-name spelling across hidden XML.
- The workspace is now a git repository (remote: `github.com/udaybhan05/MD_Sem1_Synopsis`). Python deps are pinned in `requirements.txt`.

## Current Recommendation

For final submission review, use:

> `Synopsis_Murvadya_Churna_Pandu_RogaV16.docx`

Keep V14 and V15 as fallback/reference versions:

- V14: full academic content before humanizing/style pass.
- V15: humanized content version.
- V16: humanized plus professional academic layout/styling version.

