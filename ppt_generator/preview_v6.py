import sys
from pathlib import Path

import fitz
from PIL import Image

PDF = Path(__file__).parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V6.pdf"
OUT_DIR = Path(__file__).parent / "previews_v6"
OUT_DIR.mkdir(exist_ok=True)

doc = fitz.open(str(PDF))
print(f"PDF pages: {len(doc)}")

KEY_PAGES = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 18, 19, 20, 41, 44, 45, 46, 55]

for idx in KEY_PAGES:
    if idx > len(doc):
        continue
    page = doc[idx - 1]
    pix = page.get_pixmap(matrix=fitz.Matrix(1.6, 1.6))
    out = OUT_DIR / f"slide_{idx:02d}.png"
    pix.save(str(out))

# Combined sheet for the most critical pages.
critical = [1, 2, 3, 4, 5, 6, 7, 12, 13]
imgs = []
for idx in critical:
    p = OUT_DIR / f"slide_{idx:02d}.png"
    if p.exists():
        imgs.append(Image.open(p))

if imgs:
    cols = 3
    rows = (len(imgs) + cols - 1) // cols
    w, h = imgs[0].size
    sheet = Image.new("RGB", (w * cols, h * rows), (255, 255, 255))
    for i, img in enumerate(imgs):
        r, c = divmod(i, cols)
        sheet.paste(img, (c * w, r * h))
    scale = 0.55
    sheet = sheet.resize((int(sheet.width * scale), int(sheet.height * scale)), Image.LANCZOS)
    sheet.save(OUT_DIR / "critical_sheet.png", optimize=True)
    print(f"sheet -> {OUT_DIR / 'critical_sheet.png'}")
