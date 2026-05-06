from pathlib import Path
import fitz

PDF = Path(__file__).parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V9.pdf"
OUT_DIR = Path(__file__).parent / "previews_v9"
OUT_DIR.mkdir(exist_ok=True)
doc = fitz.open(str(PDF))
print(f"PDF pages: {len(doc)}")
SHLOKA_PAGES = [4, 5, 6, 7, 8, 10, 19]
ALL_PAGES = SHLOKA_PAGES + [1, 2, 3, 11, 12, 14, 27, 36, 37, 56]
for idx in ALL_PAGES:
    if idx <= len(doc):
        pix = doc[idx - 1].get_pixmap(matrix=fitz.Matrix(1.6, 1.6))
        pix.save(str(OUT_DIR / f"slide_{idx:02d}.png"))
print("done")
