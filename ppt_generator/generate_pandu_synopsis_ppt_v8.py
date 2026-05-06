from __future__ import annotations

import re
from pathlib import Path

from PIL import Image, ImageDraw
from docx import Document
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "Synopsis_Murvadya_Churna_Pandu_RogaV19.docx"
ASSETS = Path(__file__).resolve().parent / "assets"
ROUNDED_DIR = Path(__file__).resolve().parent / "assets_rounded"
ROUNDED_DIR.mkdir(exist_ok=True)
OUTPUT = Path(__file__).resolve().parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V8.pptx"

LOGO = ASSETS / "college_logo.jpeg"
IMG_AGNI = ASSETS / "agni_digestive_fire_3d.png"
IMG_RBC = ASSETS / "pandu_anaemia_rbc_3d.png"
IMG_SROTAS = ASSETS / "srotas_channels_3d.png"
IMG_HERBS = ASSETS / "murvadya_churna_herbs_3d.png"
IMG_CBC = ASSETS / "cbc_lab_analysis_3d.png"
IMG_METHOD = ASSETS / "ayurveda_research_methodology_3d.png"
IMG_AMA = ASSETS / "ama_srotorodha_3d.png"
IMG_ROOTS = ASSETS / "murva_bala_chitrak_roots_3d.png"
IMG_UPASHAYA = ASSETS / "upashayatmak_parikshan_3d.png"

MAROON = RGBColor(110, 27, 37)
MAROON_DARK = RGBColor(74, 18, 25)
GOLD = RGBColor(201, 162, 74)
GOLD_DARK = RGBColor(165, 130, 56)
CREAM = RGBColor(251, 247, 238)
LIGHT_GOLD = RGBColor(240, 229, 201)
CHARCOAL = RGBColor(31, 31, 31)
WHITE = RGBColor(255, 255, 255)
BORDER = RGBColor(217, 200, 154)


AYUR_TERMS = sorted({
    "Murvadya Choorna Vati", "Upashayatmaka Parikshana", "Upashayatmak Parikshan", "Murvadya Churna",
    "Charaka Samhita", "Sushruta Samhita", "Ashtanga Hridaya", "Madhava Nidana",
    "Bhavaprakasha Nighantu", "Dravyaguna Vijnana", "Gada Nigraha",
    "Pandu Chikitsa Prakarana", "Pandu Chikitsa Adhyaya", "Pandu Chikitsa",
    "Pandurogakamlaakumbhakamlaahalimakadhikar",
    "Pandu Rogah", "Pandu Vyadhi", "Pandu Roga",
    "Chikitsa Sthana", "Vimana Sthana", "Nidana Sthana", "Uttara Tantra",
    "Kayachikitsa Khanda",
    "Adhyaya", "Adhikara", "Samhitas", "Samhita",
    "Acharyas", "Acharya", "Charaka", "Sushruta", "Vagbhata", "Sodhala",
    "Madhavakara", "Bhavamishra", "Agnivesha", "Dridhabala",
    "Ushna Jala", "Ushna Virya", "Sheeta Virya", "Tikta Rasa", "Madhura Rasa", "Katu Rasa", "Tikshna Guna",
    "Agni Mandya", "Ama Utpatti", "Sroto-Avarodha", "Srotorodha", "Srotodushti", "Srotoshodhana", "Srotoshodhan",
    "Rasavaha Srotas", "Raktavaha Srotas", "Annavaha Srotas",
    "Rasa Dhatu", "Rakta Dhatu", "Mamsa Dhatu", "Meda Dhatu",
    "Dhatu Poshana", "Dhatuposhan Krama",
    "Pitta Pradhana", "Kaphavata Shamaka", "Samprapti Ghataka",
    "Trishna Pravritti", "Jarana Shakti", "Karna Kshveda", "Ketaki Pushpa",
    "Anna-Dweshta", "Gatra-Shoola", "Varna Hani", "Ati Snigdha Ahara",
    "Deha-Prakriti", "Abhyavaharana Shakti", "Udgarashuddhi", "Pindikodweshtan",
    "Aharaja Nidan", "Viharaja Nidan", "Mansik Nidan",
    "Viruddha Ahara", "Asatmya Bhojana", "Mrid Bhakshana", "Atiyogama", "Divaswapna",
    "Hatanala", "Hrillasa", "Angamarda",
    "Atipravritti", "Atichinta",
    "Tridoshahara", "Tridoshaja", "Tridosha",
    "Sannipataja", "Vataja", "Pittaja", "Kaphaja",
    "Doshika", "Doshas", "Dosha",
    "Jatharagni", "Bhutagni", "Dhatvagni", "Mandagni",
    "Dhamanis", "Ojokshaya", "Sanga", "Siragranthi", "Vimargagamana",
    "Marsdenia tenacissima", "Sida cordifolia", "Plumbago zeylanica",
    "Deepana-Pachana", "Amapachana", "Agnivardhaka", "Agnivardhana",
    "Raktashodhaka", "Shothahara", "Brimhana", "Rasayana", "Balya", "Pachana", "Deepana",
    "Murva", "Bala", "Chitraka", "Chitrak", "Mula", "Samangsha",
    "Pandu", "Vayu", "Asruk", "Haridra", "Harita", "Rakta",
    "Panduta", "Daurbalya", "Rukshata", "Aruchi", "Nidraluta", "Gaurava",
    "Shwasa", "Hridrava", "Bhrama", "Trishna", "Jwara", "Shrama",
    "Sadana", "Ruchi", "Utsaha", "Vegotsarga", "Laghuta", "Kshudha",
    "Vata", "Pitta", "Kapha", "Agnis", "Agni", "Dhatus", "Dhatu", "Dushya",
    "Twak", "Ojas", "Sharira", "Indriya", "Satva", "Atma", "Ahara", "Vihara",
    "Pathya", "Apathya", "Anupana",
    "Hetu", "Samprapti", "Purvarupa", "Rupa", "Upashaya", "Anupashaya",
    "Vyadhi", "Rogah", "Roga", "Karma", "Rasa", "Guna", "Virya", "Vipaka", "Prabhava",
    "Shloka", "Sloka", "Srotas", "Nidana", "Ama",
    "Nishpava", "Masha", "Pinyaka", "Tila Taila",
    "Kama", "Chinta", "Bhaya", "Krodha", "Shoka",
}, key=lambda s: (-len(s), s.lower()))

TERM_PATTERN = re.compile(
    r"(?<![A-Za-z])(" + "|".join(re.escape(t) for t in AYUR_TERMS) + r")(?![A-Za-z])",
    re.IGNORECASE,
)


doc = Document(DOCX)
P = [" ".join(p.text.split()) for p in doc.paragraphs]


def table_data(idx: int) -> list[list[str]]:
    table = doc.tables[idx]
    return [[" ".join(cell.text.split()) for cell in row.cells] for row in table.rows]


def _devanagari_ratio(text: str) -> float:
    chars = [ch for ch in text if not ch.isspace()]
    if not chars:
        return 0.0
    deva = sum(1 for ch in chars if "\u0900" <= ch <= "\u097f")
    return deva / len(chars)


def is_devanagari(text: str) -> bool:
    return _devanagari_ratio(text) > 0.5


_SEG_PATTERN = re.compile(r"([\u0900-\u097f][\u0900-\u097f\s।॥|.,:;\-—'\"()0-9]*)", re.UNICODE)


# ----- Image rounded-corner masking -----
def rounded_image(path: Path, radius_ratio: float = 0.045) -> Path:
    """Return path to a rounded-corner cached version of the image (RGBA PNG)."""
    out = ROUNDED_DIR / (path.stem + "_rounded.png")
    if out.exists() and out.stat().st_mtime >= path.stat().st_mtime:
        return out
    with Image.open(path) as im:
        img = im.convert("RGBA")
    w, h = img.size
    radius = int(min(w, h) * radius_ratio)
    mask = Image.new("L", (w, h), 0)
    draw = ImageDraw.Draw(mask)
    draw.rounded_rectangle((0, 0, w, h), radius=radius, fill=255)
    img.putalpha(mask)
    img.save(out)
    return out


# ----- Drawing helpers -----
def add_bg(slide, color=CREAM):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def add_card(slide, x, y, w, h, fill=WHITE, line=BORDER, radius=True, line_width=1.25):
    shape_type = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if radius else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    card = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    card.line.color.rgb = line
    card.line.width = Pt(line_width)
    return card


def add_run(paragraph, text, *, font="Times New Roman", size=24, bold=False, italic=False, color=CHARCOAL):
    run = paragraph.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return run


def _emit_english_with_terms(paragraph, text, *, size, color, bold):
    if not text:
        return
    last = 0
    for match in TERM_PATTERN.finditer(text):
        start, end = match.span()
        if start > last:
            add_run(paragraph, text[last:start], size=size, bold=bold, italic=False, color=color)
        add_run(paragraph, text[start:end], size=size, bold=bold, italic=True, color=color)
        last = end
    if last < len(text):
        add_run(paragraph, text[last:], size=size, bold=bold, italic=False, color=color)


def add_smart_runs(paragraph, text, *, size, color=CHARCOAL, bold=False):
    if not text:
        return
    if is_devanagari(text):
        add_run(paragraph, text, font="Mangal", size=size, bold=True, italic=True, color=color)
        return
    last = 0
    for match in _SEG_PATTERN.finditer(text):
        start, end = match.span()
        if start > last:
            _emit_english_with_terms(paragraph, text[last:start], size=size, color=color, bold=bold)
        add_run(paragraph, match.group(), font="Mangal", size=size, bold=True, italic=True, color=color)
        last = end
    if last < len(text):
        _emit_english_with_terms(paragraph, text[last:], size=size, color=color, bold=bold)


def add_text(slide, text, x, y, w, h, *, size=24, bold=False, italic=False, color=CHARCOAL,
             align=PP_ALIGN.LEFT, font="Times New Roman", valign=MSO_ANCHOR.TOP, smart=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    if smart:
        add_smart_runs(p, text, size=size, color=color, bold=bold)
    else:
        add_run(p, text, font=font, size=size, bold=bold, italic=italic, color=color)
    return box


def add_body(slide, lines, x=0.85, y=1.25, w=11.6, h=5.85, size=24, bullet=False, color=CHARCOAL):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.06)
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(8)
        if bullet and not line.startswith("•"):
            add_run(p, "•  ", size=size, bold=True, color=GOLD)
        add_smart_runs(p, line, size=size, color=color)
    return box


def auto_size(text_total: str, line_count: int, base: int = 24, min_size: int = 14) -> int:
    length = len(text_total)
    cap = base
    if length > 1100:
        cap = min(cap, 14)
    elif length > 850:
        cap = min(cap, 16)
    elif length > 650:
        cap = min(cap, 18)
    elif length > 480:
        cap = min(cap, 20)
    elif length > 320:
        cap = min(cap, 22)
    if line_count > 12:
        cap = min(cap, 14)
    elif line_count > 9:
        cap = min(cap, 16)
    elif line_count > 6:
        cap = min(cap, 18)
    return max(cap, min_size)


def place_image_card(slide, image: Path, x, y, max_w, max_h, padding=0.10):
    """Render a soft golden card sized to image aspect, then place rounded image inside.

    The image is pre-rounded with PIL so the picture's own corners follow the card.
    """
    if not image.exists():
        return None
    rounded = rounded_image(image)
    with Image.open(rounded) as im:
        iw, ih = im.size
    aspect = ih / iw
    avail_w = max_w - 2 * padding
    avail_h = max_h - 2 * padding
    if avail_w * aspect <= avail_h:
        img_w = avail_w
        img_h = avail_w * aspect
    else:
        img_h = avail_h
        img_w = avail_h / aspect
    card_w = img_w + 2 * padding
    card_h = img_h + 2 * padding
    cx = x + (max_w - card_w) / 2
    cy = y + (max_h - card_h) / 2
    add_card(slide, cx, cy, card_w, card_h, fill=WHITE, line=GOLD, line_width=1.5)
    slide.shapes.add_picture(
        str(rounded),
        Inches(cx + padding),
        Inches(cy + padding),
        width=Inches(img_w),
        height=Inches(img_h),
    )
    return cx, cy, card_w, card_h


# ----- Header (with optional section breadcrumb) -----
def add_header(slide, title: str, slide_no: int, section: str | None = None) -> float:
    """Render header band; if `section` is given, render a gold pentagon tag below it.
    Returns the y-coordinate at which content should start.
    """
    add_bg(slide, CREAM)
    band = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.85))
    band.fill.solid(); band.fill.fore_color.rgb = MAROON; band.line.fill.background()
    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0.85), Inches(13.333), Inches(0.07))
    accent.fill.solid(); accent.fill.fore_color.rgb = GOLD; accent.line.fill.background()
    add_text(slide, title, 0.55, 0.13, 11.9, 0.62, size=30, bold=True, color=WHITE,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_text(slide, str(slide_no), 12.7, 0.22, 0.45, 0.32, size=12, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
    if section:
        tag = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.PENTAGON,
            Inches(-0.05), Inches(0.99), Inches(2.85), Inches(0.42),
        )
        tag.fill.solid(); tag.fill.fore_color.rgb = GOLD
        tag.line.fill.background()
        tf = tag.text_frame
        tf.clear()
        tf.margin_left = Inches(0.16)
        tf.margin_right = Inches(0.42)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_run(p, section, size=13, bold=True, color=MAROON_DARK)
        return 1.55
    return 1.05


# ----- Slides -----
def title_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, CREAM)
    top = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.85))
    top.fill.solid(); top.fill.fore_color.rgb = MAROON; top.line.fill.background()
    accent_top = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(1.85), Inches(13.333), Inches(0.08))
    accent_top.fill.solid(); accent_top.fill.fore_color.rgb = GOLD; accent_top.line.fill.background()
    bot = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(7.0), Inches(13.333), Inches(0.5))
    bot.fill.solid(); bot.fill.fore_color.rgb = MAROON; bot.line.fill.background()
    accent_bot = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(6.93), Inches(13.333), Inches(0.07))
    accent_bot.fill.solid(); accent_bot.fill.fore_color.rgb = GOLD; accent_bot.line.fill.background()
    add_text(slide, "MD AYURVEDA  •  SYNOPSIS", 0.5, 0.18, 12.3, 0.34, size=14, bold=True, color=GOLD,
             align=PP_ALIGN.CENTER)
    add_text(slide, P[0].strip("“”"), 0.6, 0.55, 12.13, 1.18, size=18, bold=True, color=WHITE,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, smart=True)
    if LOGO.exists():
        slide.shapes.add_picture(str(LOGO), Inches(5.78), Inches(2.18), height=Inches(1.3))
    add_text(slide, "PRESENTED BY", 5.0, 3.62, 3.33, 0.32, size=14, bold=True, color=GOLD_DARK, align=PP_ALIGN.CENTER)
    add_text(slide, "DR. SNEHA PATEL", 4.5, 3.95, 4.33, 0.42, size=24, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, "M.D. (AYU.) SCHOLAR  —  PART I", 4.5, 4.40, 4.33, 0.30, size=13, bold=True, color=CHARCOAL, align=PP_ALIGN.CENTER)
    add_card(slide, 0.85, 4.92, 5.7, 1.85, fill=WHITE, line=GOLD)
    add_text(slide, "GUIDE", 0.85, 5.0, 5.7, 0.3, size=14, bold=True, color=GOLD_DARK, align=PP_ALIGN.CENTER)
    add_text(slide, "Prof. (Dr.) AVADHESH KUMAR", 0.85, 5.32, 5.7, 0.34, size=16, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, "M.D. (AYU.)  PROFESSOR & H.O.D.", 0.95, 5.72, 5.5, 0.3, size=12, bold=True, color=CHARCOAL, align=PP_ALIGN.CENTER)
    add_text(slide, "Deptt. of Rog Nidan evum Vikriti Vigyan", 0.95, 6.05, 5.5, 0.3, size=12, color=CHARCOAL, align=PP_ALIGN.CENTER)
    add_card(slide, 6.78, 4.92, 5.7, 1.85, fill=WHITE, line=GOLD)
    add_text(slide, "CO-GUIDE", 6.78, 5.0, 5.7, 0.3, size=14, bold=True, color=GOLD_DARK, align=PP_ALIGN.CENTER)
    add_text(slide, "DR. JAI SHANKAR PRASAD", 6.78, 5.32, 5.7, 0.34, size=16, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, "M.D. (AYU.)  ASSISTANT PROFESSOR", 6.85, 5.72, 5.55, 0.3, size=12, bold=True, color=CHARCOAL, align=PP_ALIGN.CENTER)
    add_text(slide, "Deptt. of Kriya Sharir", 6.85, 6.05, 5.55, 0.3, size=12, color=CHARCOAL, align=PP_ALIGN.CENTER)
    add_text(slide, "P.G. Department of Roga Nidana Evum Vikriti Vigyana  |  Government Ayurveda College and Hospital, Varanasi",
             0.5, 7.07, 12.3, 0.22, size=11, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "Mahayogi Guru Gorakhnath AYUSH University, Gorakhpur, U.P.",
             0.5, 7.28, 12.3, 0.2, size=11, bold=True, color=GOLD, align=PP_ALIGN.CENTER)


def outline_slide(prs, items: list[tuple[str, str]], slide_no: int):
    """OUTLINE / OVERVIEW slide listing the major sections of the synopsis in two columns."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, "PRESENTATION OUTLINE", slide_no)
    cols = 2
    rows_per_col = (len(items) + cols - 1) // cols
    col_w = 5.85
    row_h = 0.78
    start_y = 1.30
    for i, (n, label) in enumerate(items):
        col = i // rows_per_col
        row = i % rows_per_col
        x = 0.85 + col * (col_w + 0.6)
        y = start_y + row * row_h
        circle = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Inches(x), Inches(y), Inches(0.7), Inches(0.7))
        circle.fill.solid(); circle.fill.fore_color.rgb = MAROON
        circle.line.color.rgb = GOLD
        circle.line.width = Pt(1.5)
        tf = circle.text_frame
        tf.clear()
        tf.margin_left = Inches(0.0); tf.margin_right = Inches(0.0)
        tf.margin_top = Inches(0.0); tf.margin_bottom = Inches(0.0)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_run(p, str(n), size=18, bold=True, color=WHITE)
        add_text(slide, label, x + 0.85, y + 0.05, col_w - 0.9, 0.6, size=18, bold=True, color=CHARCOAL,
                 align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, smart=True)


def text_slide(prs, title, lines, slide_no, image: Path | None = None, size=24, bullet=False,
               section: str | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    y_start = add_header(slide, title, slide_no, section=section)
    h_avail = 7.0 - y_start
    sized = auto_size("\n".join(lines), len(lines), base=size)
    if image and image.exists():
        place_image_card(slide, image, 8.05, y_start, 4.95, h_avail)
        add_body(slide, lines, 0.55, y_start, 7.45, h_avail + 0.05, size=sized, bullet=bullet)
    else:
        add_body(slide, lines, 0.7, y_start, 12.0, h_avail + 0.05, size=sized, bullet=bullet)


def quote_slide(prs, title, lines, slide_no, image: Path | None = None,
                section: str | None = None, sanskrit_first: bool = True):
    """Generic quote slide kept for non-translation cards (e.g. Murvadya intro card)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    y_start = add_header(slide, title, slide_no, section=section)
    if sanskrit_first:
        sanskrit = [l for l in lines if is_devanagari(l)]
        english = [l for l in lines if not is_devanagari(l)]
        ordered = sanskrit + english
    else:
        ordered = lines
    if image and image.exists():
        place_image_card(slide, image, 8.55, y_start + 0.05, 4.4, 6.95 - y_start)
        text_w = 7.7
    else:
        text_w = 12.0
    available_h = 6.95 - y_start
    count = len(ordered)
    gap = 0.18
    card_h = (available_h - gap * (count - 1)) / max(count, 1)
    y = y_start + 0.05
    for line in ordered:
        is_skt = is_devanagari(line)
        line_color = GOLD if is_skt else BORDER
        add_card(slide, 0.55, y, text_w, card_h, fill=WHITE, line=line_color)
        if is_skt:
            text_size = auto_size(line, 1, base=26, min_size=18)
            add_text(slide, line, 0.7, y + 0.14, text_w - 0.3, card_h - 0.28,
                     size=text_size, bold=True, italic=True, color=MAROON_DARK,
                     font="Mangal", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        else:
            text_size = auto_size(line, 1, base=20, min_size=14)
            add_text(slide, line, 0.75, y + 0.16, text_w - 0.35, card_h - 0.32,
                     size=text_size, color=CHARCOAL, align=PP_ALIGN.LEFT,
                     valign=MSO_ANCHOR.MIDDLE, smart=True)
        y += card_h + gap


def shloka_slide(prs, title, items, slide_no, image: Path | None = None,
                 section: str | None = None):
    """Render a Sanskrit shloka with its classical reference and English meaning.

    `items` is a list of dicts with keys:
        - 'sanskrit' : Devanagari shloka text (rendered bold + italic in Mangal)
        - 'reference': classical citation (e.g. 'Charaka Samhita, Chikitsa Sthana 15/3-4')
        - 'meaning'  : English translation (Ayurvedic terms italicised automatically)
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    y_start = add_header(slide, title, slide_no, section=section)
    if image and image.exists():
        place_image_card(slide, image, 8.55, y_start + 0.05, 4.4, 6.95 - y_start)
        text_w = 7.7
    else:
        text_w = 12.0
    available_h = 6.95 - y_start
    n_items = len(items)
    inter_gap = 0.20
    intra_gap = 0.10  # between Sanskrit card and meaning card of same item
    total_gap = intra_gap * n_items + inter_gap * (n_items - 1)
    pair_h = (available_h - total_gap) / n_items
    # Sanskrit card slightly shorter than meaning card to leave room for the reference line
    skt_h = pair_h * 0.45
    eng_h = pair_h - skt_h
    y = y_start + 0.05
    for item in items:
        sanskrit = item["sanskrit"]
        reference = item.get("reference", "")
        meaning = item["meaning"]
        # Sanskrit card with embedded reference at bottom-right
        add_card(slide, 0.55, y, text_w, skt_h, fill=WHITE, line=GOLD, line_width=1.5)
        skt_size = auto_size(sanskrit, 1, base=26, min_size=18)
        ref_band = 0.32 if reference else 0.0
        add_text(slide, sanskrit, 0.7, y + 0.12, text_w - 0.3, skt_h - 0.18 - ref_band,
                 size=skt_size, bold=True, italic=True, color=MAROON_DARK, font="Mangal",
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        if reference:
            add_text(slide, "— " + reference, 0.7, y + skt_h - ref_band - 0.04,
                     text_w - 0.3, ref_band, size=12, italic=True, bold=True,
                     color=GOLD_DARK, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
                     smart=True)
        y += skt_h + intra_gap
        # English meaning card
        add_card(slide, 0.55, y, text_w, eng_h, fill=WHITE, line=BORDER)
        eng_size = auto_size(meaning, 1, base=20, min_size=14)
        # caption "Meaning:" in maroon at top-left
        add_text(slide, "Meaning", 0.75, y + 0.10, 1.4, 0.32, size=13, bold=True,
                 color=MAROON, align=PP_ALIGN.LEFT)
        add_text(slide, meaning, 0.75, y + 0.40, text_w - 0.35, eng_h - 0.50,
                 size=eng_size, color=CHARCOAL, align=PP_ALIGN.LEFT,
                 valign=MSO_ANCHOR.TOP, smart=True)
        y += eng_h + inter_gap


def make_table(slide, data, x, y, w, h, font_size=12, header_align_center=True):
    rows, cols = len(data), len(data[0])
    table = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(h)).table
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.text = data[r][c]
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = MAROON if r == 0 else (WHITE if r % 2 else LIGHT_GOLD)
            for p in cell.text_frame.paragraphs:
                if r == 0:
                    p.alignment = PP_ALIGN.CENTER
                else:
                    p.alignment = PP_ALIGN.CENTER if (cols > 2 and c == cols - 1) else PP_ALIGN.LEFT
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(font_size if r else font_size + 1)
                    run.font.bold = r == 0
                    run.font.color.rgb = WHITE if r == 0 else CHARCOAL
    return table


def table_slide(prs, title, tables, slide_no, font_size=12, section: str | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    y_start = add_header(slide, title, slide_no, section=section)
    available = (7.0 - y_start) / len(tables)
    y = y_start
    for caption, data in tables:
        add_text(slide, caption, 0.65, y, 12.0, 0.32, size=20, bold=True, color=MAROON,
                 align=PP_ALIGN.CENTER, smart=True)
        make_table(slide, data, 0.65, y + 0.42, 12.0, available - 0.55, font_size=font_size)
        y += available


def bar_slide(prs, title, intro, items, slide_no, section: str | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    y_start = add_header(slide, title, slide_no, section=section)
    intro_box_h = 1.55
    intro_size = auto_size(intro, 1, base=18, min_size=12)
    add_text(slide, intro, 0.6, y_start + 0.05, 12.13, intro_box_h, size=intro_size, color=CHARCOAL,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, smart=True)
    chart_top = y_start + intro_box_h + 0.30
    row_h = (7.0 - chart_top) / len(items)
    max_v = max(v for _, v, _ in items)
    for i, (label, value, note) in enumerate(items):
        y = chart_top + i * row_h
        add_text(slide, label, 0.85, y + 0.04, 3.5, 0.4, size=18, bold=True, color=MAROON,
                 align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)
        add_card(slide, 4.55, y + 0.10, 6.4, 0.34, fill=LIGHT_GOLD, line=LIGHT_GOLD, radius=False)
        add_card(slide, 4.55, y + 0.10, 6.4 * value / max_v, 0.34, fill=MAROON, line=MAROON, radius=False)
        add_text(slide, note, 11.1, y + 0.04, 1.6, 0.4, size=18, bold=True, color=GOLD_DARK,
                 align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE)


def thank_you_slide(prs, slide_no):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, MAROON)
    add_card(slide, 0.95, 0.85, 11.45, 5.8, fill=CREAM, line=GOLD)
    if LOGO.exists():
        slide.shapes.add_picture(str(LOGO), Inches(5.85), Inches(1.2), height=Inches(1.25))
    add_text(slide, "THANK YOU", 1.5, 2.7, 10.35, 0.85, size=48, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, "Questions and Discussion", 1.5, 3.7, 10.35, 0.4, size=22, color=GOLD_DARK, align=PP_ALIGN.CENTER)
    add_text(slide, "DR. SNEHA PATEL", 1.5, 4.45, 10.35, 0.4, size=18, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, "P.G. Department of Roga Nidana Evum Vikriti Vigyana", 1.5, 4.85, 10.35, 0.32, size=14, color=CHARCOAL, align=PP_ALIGN.CENTER)
    add_text(slide, "Government Ayurveda College and Hospital, Varanasi", 1.5, 5.18, 10.35, 0.32, size=14, color=CHARCOAL, align=PP_ALIGN.CENTER)
    add_text(slide, str(slide_no), 12.6, 6.95, 0.4, 0.25, size=11, color=WHITE, align=PP_ALIGN.RIGHT)


# ----- Deck assembly -----
ETIO_TABLE = [
    ["Type", "Causative Factors"],
    ["Aharaja Nidan",
     "Viruddha Ahara, Asatmya Bhojana; excessive intake of alkaline, sour, saline, hot foods; "
     "Nishpava, Masha, Pinyaka and Tila Taila; Mrid Bhakshana (geophagia)."],
    ["Viharaja Nidan",
     "Atiyogama (excessive exercise); Divaswapna (day sleep); Mrid Bhakshana (geophagia)."],
    ["Mansik Nidan",
     "Kama, Chinta, Bhaya, Krodha, Shoka."],
]


# ----- Classical references and English meanings of each shloka used in the deck -----
SHLOKAS = {
    "agni_1": {
        "sanskrit": P[81],
        "reference": "Charaka Samhita, Chikitsa Sthana 15/3-4",
        "meaning": (
            "Life-span (Ayu), complexion (Varna), strength (Bala), good health (Swasthya), "
            "enthusiasm (Utsaha), nourishment (Upachaya), lustre (Prabha), Ojas, Tejas, the other "
            "Agnis and Prana — all these depend on the body's digestive fire (Dehagni). "
            "When Agni is extinguished, the person dies; when it functions properly, one lives long "
            "and free from disease; if it becomes vitiated, one becomes diseased. Hence, Agni is "
            "described as the very Mula (root) of life."
        ),
    },
    "agni_2": {
        "sanskrit": P[84],
        "reference": "Charaka Samhita, Chikitsa Sthana 15/39-40",
        "meaning": (
            "The digester of food (Jatharagni) is regarded as the supreme among all the body's "
            "Agnis; the others (Bhutagni and Dhatvagni) are rooted in it, and their increase or "
            "decrease follows its own. Therefore, one should diligently maintain Jatharagni by "
            "suitable food, drink and digestive 'fuel' — for upon its preservation rests the very "
            "stability of life-span and strength."
        ),
    },
    "agni_3": {
        "sanskrit": P[88],
        "reference": "Ashtanga Hridaya, Nidana Sthana 12/1",
        "meaning": (
            "All diseases arise from Mandagni (weakened digestive fire); abdominal disorders "
            "particularly so. They originate from Ajirna (indigestion) and from impure or "
            "improperly prepared food, leading to accumulation of Mala (toxic by-products) in "
            "the body."
        ),
    },
    "pandu_types": {
        "sanskrit": P[95],
        "reference": "Charaka Samhita, Chikitsa Sthana 16/3",
        "meaning": (
            "Pandu Roga is described as being of five types: three caused by the individual "
            "vitiation of Vata, Pitta and Kapha; the fourth caused by Sannipata (combined "
            "vitiation of all three Doshas); and the fifth arising from Mrid Bhakshana (habitual "
            "eating of clay)."
        ),
    },
    "pandu_nidana": {
        "sanskrit": P[100],
        "reference": "Charaka Samhita, Chikitsa Sthana 16/7-9",
        "meaning": (
            "From excessive intake of alkaline, sour, salty, very hot, Viruddha (incompatible) "
            "and Asatmya (unsuitable) food; from consumption of Nishpava, Masha, Pinyaka and "
            "Tila Taila; from Divaswapna after a partly-digested meal, undue exercise and "
            "sexual indulgence; suppression of natural urges; improper observance of seasonal "
            "regimen; and from a mind afflicted by Kama, Chinta, Bhaya, Krodha and Shoka — the "
            "aggravated Pitta becomes lodged in the heart."
        ),
    },
    "pandu_lakshana": {
        "sanskrit": P[110],
        "reference": "Charaka Samhita, Chikitsa Sthana 16/13-16",
        "meaning": (
            "Once this disease is fully manifest, the patient experiences Karna Kshveda "
            "(tinnitus), Hatanala (loss of digestive power), weakness, Sadana (despondency), "
            "Shrama (fatigue) and Bhrama (giddiness). He suffers from Gatra-Shoola (body ache), "
            "Jwara, Shwasa, Gaurava (heaviness) and Aruchi (anorexia); his limbs feel as though "
            "pounded and crushed. His eye-orbits swell, complexion turns Harita (greenish-"
            "yellow), hair becomes brittle and lustre is lost. He becomes irritable, averse to "
            "cold, drowsy, salivates often and speaks little. Pain and weakness appear in the "
            "calves (Pindikodweshtan), waist, thighs and feet — symptoms which worsen on "
            "climbing or any exertion."
        ),
    },
    "murvadya": {
        "sanskrit": P[178],
        "reference": "Gada Nigraha, Kayachikitsa Khanda, Pandu Chikitsa Adhikara 7/32",
        "meaning": (
            "A Churna (powder) prepared from Murva combined with Bala and Chitraka, taken in the "
            "morning with Ushna Jala (warm water), destroys Pandu Roga."
        ),
    },
}


def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    title_slide(prs)
    n = 2

    # Slide 2 — Outline / Agenda
    outline_items = [
        ("01", "Introduction"),
        ("02", "Agni and Pandu Roga in Ayurveda"),
        ("03", "Prevalence and Anaemia (Modern view)"),
        ("04", "Need for Research and Aims"),
        ("05", "Why Murvadya Churna is Selected"),
        ("06", "Hypothesis and Plan of Study"),
        ("07", "Material, Methods and Criteria"),
        ("08", "Assessment Criteria and Investigations"),
        ("09", "Posology and Contents of the Drug"),
        ("10", "Observation, Result and Discussion"),
        ("11", "Summary, Conclusion and Ethics"),
        ("12", "References"),
    ]
    outline_slide(prs, outline_items, n); n += 1

    # Introduction section
    text_slide(prs, "INTRODUCTION", [P[78]], n, image=IMG_SROTAS, size=24); n += 1
    shloka_slide(prs, "AGNI", [SHLOKAS["agni_1"]], n, image=IMG_AGNI, section="INTRODUCTION"); n += 1
    shloka_slide(prs, "AGNI", [SHLOKAS["agni_2"]], n, section="INTRODUCTION"); n += 1
    shloka_slide(prs, "AGNI", [SHLOKAS["agni_3"]], n, section="INTRODUCTION"); n += 1
    shloka_slide(prs, "PANDU ROGA", [SHLOKAS["pandu_types"]], n, section="INTRODUCTION"); n += 1
    shloka_slide(prs, "PANDU ROGA", [SHLOKAS["pandu_nidana"]], n, section="INTRODUCTION"); n += 1
    text_slide(prs, "PANDU ROGA", [P[102]], n, image=IMG_AMA, size=22, section="INTRODUCTION"); n += 1
    shloka_slide(prs, "PANDU ROGA", [SHLOKAS["pandu_lakshana"]], n, section="INTRODUCTION"); n += 1
    table_slide(prs, "SAMPRAPTI GHATAKA", [("Samprapti Ghataka", table_data(2))], n, font_size=11, section="INTRODUCTION"); n += 1

    # Prevalence
    bar_slide(
        prs, "PREVALENCE",
        "According to NFHS-5 (2019-21), anaemia is widespread in India and closely correlates with Pandu Roga in Ayurveda.",
        [
            ("Women 15-49 years", 57, "57%"),
            ("Children under 5 years", 67.1, "67.1%"),
            ("Men 15-49 years", 25, "25%"),
        ],
        n,
    ); n += 1
    bar_slide(
        prs, "PREVALENCE",
        "WHO global anaemia data — among children, pregnant women and overall population, with iron-deficiency contributing the largest share.",
        [
            ("World population", 24.8, "24.8%"),
            ("Children under 5 years", 42, "42%"),
            ("Pregnant women", 40, "40%"),
            ("IDA contribution", 75, "75%"),
        ],
        n,
    ); n += 1

    text_slide(prs, "ANAEMIA (Modern Perspective)", [P[133]], n, image=IMG_RBC, size=22); n += 1
    text_slide(prs, "NEED FOR THIS RESEARCH WORK", [P[i] for i in [136, 138, 139, 140, 141]], n, size=22); n += 1
    text_slide(prs, "PREVIOUS RELATED RESEARCH WORK DONE", [P[i] for i in range(156, 160)], n, size=18); n += 1
    text_slide(prs, "PREVIOUS RELATED RESEARCH WORK DONE", [P[i] for i in range(160, 164)], n, size=18); n += 1
    text_slide(prs, "AIMS AND OBJECTIVES OF STUDY", [P[i] for i in range(166, 170)], n, image=IMG_METHOD, size=22, bullet=True); n += 1

    # Why Murvadya Churna — Sanskrit + classical reference + English meaning
    shloka_slide(prs, "WHY MURVADYA CHURNA IS SELECTED", [SHLOKAS["murvadya"]], n,
                 image=IMG_HERBS); n += 1
    text_slide(prs, "WHY MURVADYA CHURNA IS SELECTED", [P[181], P[182], P[183], P[184]], n, image=IMG_ROOTS, size=20); n += 1
    text_slide(prs, "WHY MURVADYA CHURNA IS SELECTED", [P[185], P[186], P[187]], n, size=22); n += 1

    text_slide(prs, "HYPOTHESIS", [P[202], P[203], P[204], P[205]], n, size=22); n += 1
    text_slide(prs, "PLAN OF STUDY", [P[i] for i in range(207, 214) if P[i]], n, size=22, bullet=True); n += 1
    text_slide(prs, "MATERIAL AND METHODS", [P[215], P[217], P[218], P[219], P[220]], n, size=20); n += 1
    text_slide(prs, "INCLUSION CRITERIA", [P[222]], n, size=22); n += 1
    text_slide(prs, "EXCLUSION CRITERIA", [P[224]], n, size=20); n += 1

    # Assessment Criteria — 1. Etiological Factors as a TABLE
    s = prs.slides.add_slide(prs.slide_layouts[6])
    y0 = add_header(s, "ASSESSMENT CRITERIA", n)
    add_text(s, P[233], 0.65, y0, 12.0, 0.4, size=18, color=CHARCOAL, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, smart=True)
    add_text(s, "1. ETIOLOGICAL FACTORS  (According to Ayurveda)", 0.65, y0 + 0.55, 12.0, 0.4, size=20, bold=True, color=MAROON, align=PP_ALIGN.CENTER, smart=True)
    make_table(s, ETIO_TABLE, 0.85, y0 + 1.05, 11.6, 4.6, font_size=14)
    n += 1

    # 2. SUBJECTIVE CRITERIA preamble
    text_slide(prs, "2. SUBJECTIVE CRITERIA", [P[i] for i in [248, 249, 250, 252, 253, 255, 257, 259, 261, 263, 265, 267, 268, 269, 271]], n, size=18); n += 1

    # Signs & Symptoms — 13 items in 6 pair-slides + a final triple slide
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS", [(P[250], table_data(3)), (P[252], table_data(4))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS", [(P[253], table_data(5)), (P[255], table_data(6))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS", [(P[257], table_data(7)), (P[259], table_data(8))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS", [(P[261], table_data(9)), (P[263], table_data(10))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS", [(P[265], table_data(11)), (P[267], table_data(12))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS", [(P[268], table_data(13)), (P[269], table_data(14))], n, font_size=11); n += 1
    # 13. SHRAMA / SADANA — single
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS", [(P[271], table_data(15))], n, font_size=14); n += 1

    # Agni Bala — text overview slide first, then tables (Jarana Shakti now first table)
    text_slide(prs, "ON THE BASIS OF AGNI BALA",
               [P[i] for i in [280, 281, 283, 285, 287, 289, 291, 294, 296, 299]],
               n, image=IMG_UPASHAYA, size=20); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA", [(P[281], table_data(16)), (P[283], table_data(17))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA", [(P[285], table_data(18)), (P[287], table_data(19))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA", [(P[289], table_data(20)), (P[291], table_data(21))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA", [(P[294], table_data(22)), (P[296], table_data(23))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA", [(P[299], table_data(24))], n, font_size=14); n += 1

    table_slide(prs, "3. OBJECTIVE CRITERIA", [("Hb% Grading (as per WHO criteria)", table_data(25))], n, font_size=14); n += 1
    text_slide(prs, "INVESTIGATIONS", [P[301], P[302], P[303], P[306], P[307], P[308], P[309], P[310], P[311]], n, image=IMG_CBC, size=18); n += 1
    text_slide(prs, "POSOLOGY", [P[i] for i in range(317, 325)], n, size=22, bullet=True); n += 1
    table_slide(prs, "CONTENTS OF MURVADYA CHURNA", [("Contents of Murvadya Churna", table_data(26))], n, font_size=10); n += 1

    text_slide(prs, "OBSERVATION", [P[336], P[337]], n, size=22); n += 1
    text_slide(prs, "RESULT", [P[i] for i in range(339, 343)], n, size=22, bullet=True); n += 1
    text_slide(prs, "STATISTICAL ANALYSIS", [P[344], P[345], P[346], P[347], P[348]], n, size=22); n += 1
    text_slide(prs, "DISCUSSION", [P[350]], n, size=24); n += 1
    text_slide(prs, "SUMMARY & CONCLUSION", [P[352]], n, size=24); n += 1
    text_slide(prs, "ETHICAL CONSIDERATION", [P[i] for i in range(355, 364) if P[i]], n, size=20); n += 1
    text_slide(prs, "DEPARTMENTAL COLLABORATION", [P[i] for i in range(365, 379) if P[i]], n, size=18); n += 1
    text_slide(prs, "TIME LIMIT", [P[380]], n, size=24); n += 1
    text_slide(prs, "REFERENCES", [P[i] for i in range(383, 391)], n, size=14); n += 1
    text_slide(prs, "REFERENCES", [P[i] for i in range(391, 401)], n, size=14); n += 1
    thank_you_slide(prs, n); n += 1
    prs.save(OUTPUT)
    return OUTPUT, len(prs.slides)


if __name__ == "__main__":
    output, count = build_deck()
    print(f"Generated: {output}")
    print(f"Slide count: {count}")
