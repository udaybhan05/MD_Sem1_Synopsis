from pathlib import Path
from PIL import Image

OUT_DIR = Path(__file__).parent / "previews_v9"
SHEET = Path(__file__).parent / "V9_sheet.png"

slides = sorted(OUT_DIR.glob("slide_*.png"))
print(f"Found {len(slides)} slides")
cols = 4
W = 360
H = 203
gap = 6
rows = (len(slides) + cols - 1) // cols
sheet = Image.new("RGB", (cols * (W + gap) + gap, rows * (H + gap) + gap), (28, 28, 28))
for idx, p in enumerate(slides):
    img = Image.open(p)
    img.thumbnail((W, H))
    r, c = divmod(idx, cols)
    x = gap + c * (W + gap) + (W - img.width) // 2
    y = gap + r * (H + gap) + (H - img.height) // 2
    sheet.paste(img, (x, y))
sheet.save(SHEET)
print(f"Saved sheet -> {SHEET}")
