from pathlib import Path
import fitz

PDF = Path(__file__).parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V9.pdf"
OUT_DIR = Path(__file__).parent / "previews_v9"
OUT_DIR.mkdir(exist_ok=True)
doc = fitz.open(str(PDF))
print(f"PDF pages: {len(doc)}")
for idx in range(1, len(doc) + 1):
    pix = doc[idx - 1].get_pixmap(matrix=fitz.Matrix(1.4, 1.4))
    pix.save(str(OUT_DIR / f"slide_{idx:02d}.png"))
print("done")
