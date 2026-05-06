from pathlib import Path
import io
import fitz
from PIL import Image

PDF = Path(__file__).parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V7.pdf"
OUT_DIR = Path(__file__).parent / "previews_v7"
OUT_DIR.mkdir(exist_ok=True)
doc = fitz.open(str(PDF))
print(f"PDF pages: {len(doc)}")

# Save individual high-res previews for key slides.
KEY = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 19, 20, 27, 28, 29, 35, 36, 37, 38, 39, 40, 41, len(doc)]
for idx in KEY:
    if idx <= len(doc):
        pix = doc[idx - 1].get_pixmap(matrix=fitz.Matrix(1.6, 1.6))
        pix.save(str(OUT_DIR / f"slide_{idx:02d}.png"))

# Combined sheet of all slides at low resolution.
thumbs = []
for idx in range(len(doc)):
    pix = doc[idx].get_pixmap(matrix=fitz.Matrix(0.55, 0.55))
    thumbs.append(Image.open(io.BytesIO(pix.tobytes("png"))))
cols = 6
rows = (len(thumbs) + cols - 1) // cols
w, h = thumbs[0].size
sheet = Image.new("RGB", (w * cols, h * rows), (255, 255, 255))
for i, img in enumerate(thumbs):
    r, c = divmod(i, cols)
    sheet.paste(img, (c * w, r * h))
sheet = sheet.resize((int(sheet.width * 0.85), int(sheet.height * 0.85)), Image.LANCZOS)
sheet.save(OUT_DIR / "all_slides.png", optimize=True)
print(f"Sheet -> {OUT_DIR / 'all_slides.png'}")
