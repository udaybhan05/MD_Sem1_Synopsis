from pathlib import Path
import fitz
from PIL import Image

PDF = Path(__file__).parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V6.pdf"
OUT_DIR = Path(__file__).parent / "previews_v6"
OUT_DIR.mkdir(exist_ok=True)
doc = fitz.open(str(PDF))

# Render thumbnails for all 55 slides at lower resolution and combine into a sheet.
thumbs = []
for idx in range(len(doc)):
    pix = doc[idx].get_pixmap(matrix=fitz.Matrix(0.5, 0.5))
    img = Image.open(__import__("io").BytesIO(pix.tobytes("png")))
    thumbs.append(img)

cols = 6
rows = (len(thumbs) + cols - 1) // cols
w, h = thumbs[0].size
sheet = Image.new("RGB", (w * cols, h * rows), (255, 255, 255))
for i, img in enumerate(thumbs):
    r, c = divmod(i, cols)
    sheet.paste(img, (c * w, r * h))

scale = 0.85
sheet = sheet.resize((int(sheet.width * scale), int(sheet.height * scale)), Image.LANCZOS)
sheet.save(OUT_DIR / "all_slides_sheet.png", optimize=True)
print(f"all sheet -> {OUT_DIR / 'all_slides_sheet.png'}")
