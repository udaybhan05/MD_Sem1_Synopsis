# Ayurveda MD Synopsis — Murvadya Churna in Pandu Roga

This repository holds the complete working material for an MD (Ayurveda) Semester‑1 synopsis
project, including the academic synopsis documents, the auto‑generated presentation deck, the
Python code that regenerates both, and the preserved project context/decisions.

## Synopsis Topic

> To assess the role of **Agni** in the etiopathogenesis of **Pandu Roga** [Anaemia Disorder (TM2)]
> along with **CBC parameters** and its **Upashayatmak Parikshan** with **"Murvadya Churna"**.

| Field | Detail |
|---|---|
| Disease code | SL80 (EC‑5) |
| Scholar | Dr. Sneha Patel |
| Guide | Prof. (Dr.) Avadhesh Kumar |
| Co‑guide | Dr. Jai Shankar Prasad |
| Institution | Government Ayurveda College and Hospital, Varanasi / RAC Varanasi / Mahayogi Guru Gorakhnath AYUSH University |

Full topic decisions, slokas, drug details, Hb grading, styling rules, and the verification
workflow are preserved in [`PROJECT_CONTEXT.md`](PROJECT_CONTEXT.md).

## What Is in This Repo

### Synopsis documents (repo root)
- `Synopsis_Murvadya_Churna_Pandu_Roga25_July_V2.docx` / `.pdf` — **latest current version (25 July)**.
- `Synopsis_Murvadya_Churna_Pandu_Roga25_July.docx` / `.pdf` — previous 25 July version.
- `Synopsis_Murvadya_Churna_Pandu_RogaV3 … V19.docx` — historical iterations kept for reference.
- `Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_25July.pptx` — latest presentation copy at root.

### Generator code (repo root)
- `generate_synopsis.py`, `generate_synopsis_trimmed.py` — build the synopsis DOCX.
- `build_v12.py`, `apply_v9_changes.py` — versioned edit/build scripts.

### Presentation generator (`ppt_generator/`)
- `generate_pandu_synopsis_ppt.py` (+ `_v6…_v9`, `_v19_sample_style`) — build the PowerPoint deck.
- `preview_*.py`, `sheet_v9.py` — render slides to PNG preview sheets.
- `assets/`, `assets_rounded/` — logo and generated academic visuals used in the deck.
- `previews_v6 … previews_v9/` — rendered slide previews.
- `README_PPT_GENERATOR.md` — deck‑specific context and design notes.

### Context / memory files
- `PROJECT_CONTEXT.md` — authoritative record of all content, styling, and verification decisions.
- `ppt_generator/README_PPT_GENERATOR.md` — presentation‑specific decisions.

## Getting Started on a New System (Step by Step)

Follow these steps to continue the project on a fresh machine.

### 1. Prerequisites
- **Git**
- **Python 3.10+**
- **LibreOffice** (provides the `soffice` command, used to convert DOCX → PDF for verification)
  - macOS: `brew install --cask libreoffice`
  - Ubuntu/Debian: `sudo apt-get install libreoffice`

### 2. Clone the repository
```bash
git clone https://github.com/udaybhan05/MD_Sem1_Synopsis.git
cd MD_Sem1_Synopsis
```

### 3. Create and activate a virtual environment
```bash
python3 -m venv .venv
source .venv/bin/activate        # macOS / Linux
# .venv\Scripts\activate         # Windows PowerShell
```
> `.venv/` is git‑ignored, so it is never committed and must be recreated per machine.

### 4. Install Python dependencies
```bash
pip install -r requirements.txt
```

### 5. Verify the setup
```bash
python -c "import docx, pptx, PIL, lxml, fitz; print('All dependencies OK')"
```

## Regenerating the Outputs

### Rebuild the synopsis document
```bash
source .venv/bin/activate
python generate_synopsis.py
```

### Rebuild the presentation deck
```bash
source .venv/bin/activate
python ppt_generator/generate_pandu_synopsis_ppt.py
```

### Convert a DOCX to PDF for verification
```bash
soffice --headless --convert-to pdf --outdir . "Synopsis_Murvadya_Churna_Pandu_Roga25_July_V2.docx"
```

### Render slide previews (optional)
```bash
python ppt_generator/preview_all.py
```

## Editing / Verification Workflow

When making future edits to the synopsis, follow the workflow documented in
[`PROJECT_CONTEXT.md`](PROJECT_CONTEXT.md):

1. Edit only the requested DOCX.
2. Temporarily convert to PDF with LibreOffice (`soffice --headless --convert-to pdf …`).
3. Map actual section pages and update the index page numbers in the DOCX.
4. Reconvert and verify: page count, no blank pages, index stays on one page, section pages match,
   and all critical content (slokas, drug Latin names, Hb grading, guide/scholar names) is present.
5. Keep slokas in Devanagari — do **not** transliterate them.

## Git Workflow

- `main` — stable branch, always merge‑ready.
- Do work on a feature branch, then open a Pull Request into `main`:

```bash
git checkout -b your-change-name
# ...make changes...
git add -A
git commit -m "Describe the change"
git push -u origin your-change-name
gh pr create --base main --fill
```

## Notes

- Large binary outputs (`.docx`, `.pdf`, `.pptx`, `.png`) are committed intentionally so the
  finished artifacts travel with the code.
- The virtual environment, caches, and OS/office temp files are excluded via `.gitignore`.
