# PPT Generator Context

This folder contains the editable, Python-generated PowerPoint deck for the MD Ayurveda synopsis.

## Main Output

- `Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V2.pptx`
  - 55-slide professional academic presentation.
  - Built from the final synopsis context in `Synopsis_Murvadya_Churna_Pandu_RogaV16.docx`.
  - Uses the college logo and generated academic visuals.
  - V2 fixes the first deck's repeated-image/blank-panel/section-title overlap issues.
  - V2 includes native slide fade transitions plus progressive/reveal-style explanation slides.

Previous output:

- `Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V1.pptx`
  - First generated version retained for reference.

## Generator Script

- `generate_pandu_synopsis_ppt.py`
  - Recreates the PowerPoint deck.
  - Designed so future changes can be made in code and regenerated quickly.

Run from the project root:

```bash
cd /Users/udaysingh/Documents/Ayurveda_MD_Synopsis
source .venv/bin/activate
python ppt_generator/generate_pandu_synopsis_ppt.py
```

## Assets

Located in `ppt_generator/assets/`:

- `college_logo.jpeg`
- `agni_digestive_fire_3d.png`
- `pandu_anaemia_rbc_3d.png`
- `srotas_channels_3d.png`
- `murvadya_churna_herbs_3d.png`
- `pandu_patient_clinical_3d.png`
- `cbc_lab_analysis_3d.png`
- `ayurveda_research_methodology_3d.png`
- `ama_srotorodha_3d.png`
- `murva_bala_chitrak_roots_3d.png`
- `upashayatmak_parikshan_3d.png`

## Design Notes

- 16:9 widescreen academic format.
- Professional maroon, navy, gold and cream theme.
- Includes visual/diagrammatic slides for:
  - Agni
  - Srotas
  - Pandu Roga and anaemia
  - Samprapti Chakra
  - Murvadya Churna ingredients
  - Study workflow
  - Upashayatmak Parikshan timeline
  - Assessment criteria and Hb grading

## Animation Approach

The deck uses native slide fade transitions and animation-style progressive/reveal slides, especially for:

- Samprapti Chakra
- Study Workflow
- Upashayatmak Parikshan Timeline

These can be presented like animations by advancing slides. Complex object-level animations may be added manually later if desired.

## Verified Content

The V2 generated deck was checked for:

- 55 slides.
- College logo and generated visuals.
- No blank slides.
- No picture-empty slides.
- 55 slide fade transitions.
- Scholar, guide and co-guide details.
- Core Devanagari slokas.
- Murvadya Churna sloka.
- Drug Latin names:
  - `Marsdenia tenacissima`
  - `Sida cordifolia`
  - `Plumbago zeylanica`
- Hb grading including `Hb ≥ 11 gm/dl`.
- Dose: `3 gm twice daily`.
- Duration: `30 days`.
- Follow-up: `15 days`.

