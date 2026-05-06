from pathlib import Path
import fitz

PDF = Path(__file__).parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V6.pdf"
OUT_DIR = Path(__file__).parent / "previews_v6"
doc = fitz.open(str(PDF))
for idx in [11, 14, 15, 16, 17, 21, 22, 23, 24, 25, 27, 38, 42, 43, 47, 48, 49, 50, 51, 52, 53, 54]:
    if idx > len(doc):
        continue
    pix = doc[idx - 1].get_pixmap(matrix=fitz.Matrix(1.6, 1.6))
    pix.save(str(OUT_DIR / f"slide_{idx:02d}.png"))
