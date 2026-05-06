from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from docx import Document


ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "Synopsis_Murvadya_Churna_Pandu_RogaV19.docx"
ASSETS = Path(__file__).resolve().parent / "assets"
OUTPUT = Path(__file__).resolve().parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V5_Sample_Style_Fixed.pptx"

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

# User-provided muted/elegant palette.
MOUNTAIN_PINK = RGBColor(133, 107, 114)  # #856B72
PALE_DOGWOOD = RGBColor(208, 190, 189)   # #D0BEBD
ROSY_BROWN = RGBColor(184, 159, 159)     # #B89F9F
CINEREOUS = RGBColor(161, 144, 146)      # #A19092
CINEREOUS_DARK = RGBColor(153, 137, 137) # #998989
INK = RGBColor(38, 32, 33)
WHITE = RGBColor(255, 255, 255)
SOFT_WHITE = RGBColor(250, 247, 246)
BLACK = RGBColor(0, 0, 0)


doc = Document(DOCX)
P = [" ".join(p.text.split()) for p in doc.paragraphs]


def table_data(idx: int) -> list[list[str]]:
    table = doc.tables[idx]
    return [[" ".join(cell.text.split()) for cell in row.cells] for row in table.rows]


def add_bg(slide, color=SOFT_WHITE):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def add_text(slide, text, x, y, w, h, size=24, bold=False, italic=False, color=INK, align=PP_ALIGN.LEFT, font="Times New Roman", valign=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(4)
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return box


def add_body(slide, lines, x=0.85, y=1.25, w=11.6, h=5.75, size=24):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(8)
        r = p.add_run()
        r.text = line
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.font.color.rgb = INK
    return box


def add_card(slide, x, y, w, h, fill=WHITE, line=PALE_DOGWOOD, radius=True):
    shape_type = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if radius else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    card = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    card.line.color.rgb = line
    card.line.width = Pt(1)
    return card


def add_picture(slide, path: Path, x, y, w=None, h=None):
    if not path.exists():
        return None
    kwargs = {}
    if w is not None:
        kwargs["width"] = Inches(w)
    if h is not None:
        kwargs["height"] = Inches(h)
    return slide.shapes.add_picture(str(path), Inches(x), Inches(y), **kwargs)


def add_header(slide, title: str, slide_no: int):
    add_bg(slide)
    band = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.86))
    band.fill.solid()
    band.fill.fore_color.rgb = MOUNTAIN_PINK
    band.line.fill.background()
    add_text(slide, title, 0.5, 0.17, 11.8, 0.48, size=34, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, str(slide_no), 12.55, 0.23, 0.35, 0.22, size=10, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)


def size_for_text(text: str, base: int = 24, min_size: int = 15) -> int:
    length = len(text)
    if length > 950:
        return max(min_size, 15)
    if length > 700:
        return max(min_size, 17)
    if length > 520:
        return max(min_size, 19)
    if length > 360:
        return max(min_size, 21)
    return base


def title_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, WHITE)
    left = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(3.2), Inches(7.5))
    left.fill.solid()
    left.fill.fore_color.rgb = MOUNTAIN_PINK
    left.line.fill.background()
    right = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(9.9), Inches(0), Inches(3.433), Inches(7.5))
    right.fill.solid()
    right.fill.fore_color.rgb = PALE_DOGWOOD
    right.line.fill.background()
    add_text(slide, P[0].strip("“”"), 3.35, 0.28, 6.4, 1.55, size=16, bold=True, color=INK, align=PP_ALIGN.CENTER)
    add_text(slide, "PRESENTED BY", 5.1, 1.98, 2.7, 0.28, size=16, bold=True, color=MOUNTAIN_PINK, align=PP_ALIGN.CENTER)
    add_text(slide, "DR. SNEHA PATEL", 4.75, 2.33, 3.45, 0.32, size=18, bold=True, color=MOUNTAIN_PINK, align=PP_ALIGN.CENTER)
    if LOGO.exists():
        add_picture(slide, LOGO, 5.58, 2.82, h=1.25)
    add_text(slide, "GUIDE:", 1.1, 4.65, 4.4, 0.24, size=16, bold=True, color=INK, align=PP_ALIGN.CENTER)
    add_text(slide, "Prof. (Dr.) AVADHESH KUMAR", 0.75, 5.0, 5.1, 0.32, size=16, bold=True, color=MOUNTAIN_PINK, align=PP_ALIGN.CENTER)
    add_text(slide, "M.D. (AYU.) PROFESSOR & H.O.D.\nDEPTT. OF ROG NIDAN EVUM VIKRITI VIGYAN", 0.85, 5.36, 4.9, 0.72, size=13, bold=True, color=INK, align=PP_ALIGN.CENTER)
    add_text(slide, "CO-GUIDE:", 7.85, 4.65, 4.4, 0.24, size=16, bold=True, color=INK, align=PP_ALIGN.CENTER)
    add_text(slide, "DR. JAI SHANKAR PRASAD", 7.5, 5.0, 5.1, 0.32, size=16, bold=True, color=MOUNTAIN_PINK, align=PP_ALIGN.CENTER)
    add_text(slide, "M.D. (AYU.) ASSISTANT PROFESSOR\nDEPTT. OF KRIYA SHARIR", 7.6, 5.36, 4.9, 0.72, size=13, bold=True, color=INK, align=PP_ALIGN.CENTER)
    add_text(slide, "P.G. Department of Roga Nidana Evum Vikriti Vigyana\nGovernment Ayurveda College and Hospital, Varanasi", 3.55, 6.45, 6.2, 0.45, size=13, bold=True, color=INK, align=PP_ALIGN.CENTER)


def image_intro_slide(prs, title, img, slide_no):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, PALE_DOGWOOD)
    add_card(slide, 0.6, 0.55, 12.1, 6.35, fill=SOFT_WHITE, line=WHITE)
    add_text(slide, title, 0.9, 0.92, 11.4, 0.65, size=36, bold=True, color=MOUNTAIN_PINK, align=PP_ALIGN.CENTER)
    add_picture(slide, img, 3.65, 1.75, w=6.0)
    add_text(slide, P[0].strip("“”"), 1.35, 6.15, 10.65, 0.45, size=20, bold=True, color=INK, align=PP_ALIGN.CENTER)
    add_text(slide, str(slide_no), 12.2, 6.72, 0.35, 0.2, size=10, color=CINEREOUS_DARK, align=PP_ALIGN.RIGHT)


def text_slide(prs, title, lines, slide_no, image=None, size=24):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, title, slide_no)
    effective_size = min(size, size_for_text("\n".join(lines), base=size, min_size=16))
    if len(lines) > 12:
        effective_size = min(effective_size, 15)
    elif len(lines) > 9:
        effective_size = min(effective_size, 17)
    elif len(lines) > 6:
        effective_size = min(effective_size, 19)
    if image and image.exists():
        add_card(slide, 8.35, 1.25, 4.25, 3.7, fill=WHITE, line=ROSY_BROWN)
        add_picture(slide, image, 8.62, 1.48, w=3.72)
        add_body(slide, lines, 0.75, 1.18, 7.35, 5.85, size=effective_size)
    else:
        add_body(slide, lines, 0.85, 1.25, 11.65, 5.75, size=effective_size)


def quote_slide(prs, title, lines, slide_no, image=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, title, slide_no)
    if image and image.exists():
        add_card(slide, 8.72, 1.35, 3.82, 3.1, fill=WHITE, line=ROSY_BROWN)
        add_picture(slide, image, 8.9, 1.55, w=3.45)
        w = 7.7
    else:
        w = 11.2
    count = len(lines)
    gap = 0.16
    card_h = (5.75 - gap * (count - 1)) / count
    y0 = 1.08
    for idx, line in enumerate(lines):
        y = y0 + idx * (card_h + gap)
        add_card(slide, 0.9, y, w, card_h, fill=WHITE, line=ROSY_BROWN)
        font = "Mangal" if any("\u0900" <= c <= "\u097f" for c in line) else "Times New Roman"
        text_size = 15 if len(line) > 420 else (17 if len(line) > 280 else (19 if len(line) > 160 else 22))
        add_text(slide, line, 1.15, y + 0.12, w - 0.5, card_h - 0.22, size=text_size, bold=True, italic=True, color=INK, align=PP_ALIGN.CENTER, font=font, valign=MSO_ANCHOR.MIDDLE)


def three_card_text_slide(prs, title, lines, slide_no):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, title, slide_no)
    card_h = 1.65
    y_positions = [1.12, 3.0, 4.88]
    for line, y in zip(lines, y_positions):
        add_card(slide, 0.95, y, 11.4, card_h, fill=WHITE, line=ROSY_BROWN)
        add_text(slide, line, 1.22, y + 0.14, 10.85, card_h - 0.25, size=size_for_text(line, base=21, min_size=15), bold=True, italic=True, color=INK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


def table_slide(prs, title, tables, slide_no, font_size=12):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, title, slide_no)
    y = 1.05
    available_h = 5.95 / len(tables)
    for caption, data in tables:
        add_text(slide, caption, 0.75, y, 11.8, 0.28, size=20, bold=True, color=MOUNTAIN_PINK, align=PP_ALIGN.CENTER)
        rows, cols = len(data), len(data[0])
        table = slide.shapes.add_table(rows, cols, Inches(0.75), Inches(y + 0.38), Inches(11.85), Inches(available_h - 0.45)).table
        for r in range(rows):
            for c in range(cols):
                cell = table.cell(r, c)
                cell.text = data[r][c]
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                cell.fill.fore_color.rgb = MOUNTAIN_PINK if r == 0 else (WHITE if r % 2 else PALE_DOGWOOD)
                for p in cell.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.CENTER if r == 0 or c == cols - 1 else PP_ALIGN.LEFT
                    for run in p.runs:
                        run.font.name = "Times New Roman"
                        run.font.size = Pt(font_size if r else font_size + 1)
                        run.font.bold = r == 0
                        run.font.color.rgb = WHITE if r == 0 else INK
        y += available_h


def bar_slide(prs, title, intro, items, slide_no):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, title, slide_no)
    add_text(slide, intro, 0.85, 1.02, 11.65, 1.45, size=size_for_text(intro, base=15, min_size=12), color=INK, align=PP_ALIGN.CENTER)
    max_v = max(v for _, v, _ in items)
    for i, (label, value, note) in enumerate(items):
        y = 3.05 + i * 0.68
        add_text(slide, label, 1.15, y, 3.35, 0.28, size=20, bold=True, color=INK)
        add_card(slide, 4.6, y + 0.04, 6.0, 0.26, fill=PALE_DOGWOOD, line=PALE_DOGWOOD, radius=False)
        add_card(slide, 4.6, y + 0.04, 6.0 * value / max_v, 0.26, fill=MOUNTAIN_PINK, line=MOUNTAIN_PINK, radius=False)
        add_text(slide, note, 10.85, y, 1.15, 0.25, size=18, bold=True, color=MOUNTAIN_PINK)


def thank_you_slide(prs, slide_no):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, MOUNTAIN_PINK)
    add_card(slide, 1.0, 0.9, 11.35, 5.75, fill=SOFT_WHITE, line=WHITE)
    if LOGO.exists():
        add_picture(slide, LOGO, 5.75, 1.35, h=1.15)
    add_text(slide, "Thank you", 3.0, 3.0, 7.3, 0.75, size=44, bold=True, color=MOUNTAIN_PINK, align=PP_ALIGN.CENTER)
    add_text(slide, "DR. SNEHA PATEL\nP.G. Department of Roga Nidana Evum Vikriti Vigyana", 2.7, 4.15, 8.0, 0.65, size=20, color=INK, align=PP_ALIGN.CENTER)
    add_text(slide, str(slide_no), 12.15, 6.85, 0.35, 0.2, size=10, color=WHITE, align=PP_ALIGN.RIGHT)


def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    title_slide(prs)
    n = 2
    image_intro_slide(prs, "PANDU ROGA (पाण्डु रोग)", IMG_RBC, n); n += 1
    text_slide(prs, "INTRODUCTION", [P[78]], n, image=IMG_SROTAS, size=24); n += 1
    quote_slide(prs, "AGNI (अग्नि)", [P[80], P[81]], n, image=IMG_AGNI); n += 1
    quote_slide(prs, "AGNI (अग्नि)", [P[83], P[84]], n); n += 1
    quote_slide(prs, "AGNI (अग्नि)", [P[86], P[87], P[88]], n); n += 1
    quote_slide(prs, "PANDU ROGA (पाण्डु रोग)", [P[93], P[95]], n); n += 1
    quote_slide(prs, "PANDU ROGA (पाण्डु रोग)", [P[97], P[99], P[100]], n); n += 1
    quote_slide(prs, "PANDU ROGA (पाण्डु रोग)", [P[102]], n, image=IMG_AMA); n += 1
    quote_slide(prs, "PANDU ROGA (पाण्डु रोग)", [P[110], P[112]], n); n += 1
    table_slide(prs, "Samprapti Ghataka", [("Samprapti Ghataka", table_data(2))], n, font_size=11); n += 1
    bar_slide(prs, "PREVALENCE:-", P[123] + " " + P[126], [("Women 15-49 years", 57, "57%"), ("Children under 5 years", 67.1, "67.1%"), ("Men 15-49 years", 25, "25%")], n); n += 1
    bar_slide(prs, "PREVALENCE:-", P[128], [("World population", 24.8, "24.8%"), ("Children under 5 years", 42, "42%"), ("Pregnant women", 40, "40%"), ("IDA contribution", 75, "75%")], n); n += 1
    text_slide(prs, "ANAEMIA (Modern Perspective)", [P[133]], n, image=IMG_CBC, size=24); n += 1
    text_slide(prs, "NEED FOR THIS RESEARCH WORK", [P[i] for i in [136, 138, 139, 140, 141]], n, size=24); n += 1
    text_slide(prs, "PREVIOUS RELATED RESEARCH WORK DONE", [P[i] for i in range(156, 160)], n, size=20); n += 1
    text_slide(prs, "PREVIOUS RELATED RESEARCH WORK DONE", [P[i] for i in range(160, 164)], n, size=20); n += 1
    text_slide(prs, "AIMS AND OBJECTIVES OF STUDY", [P[i] for i in range(166, 170)], n, image=IMG_METHOD, size=24); n += 1
    quote_slide(prs, "WHY MURVADYA CHURNA IS SELECTED", [P[177], P[178], P[179]], n, image=IMG_HERBS); n += 1
    text_slide(prs, "WHY MURVADYA CHURNA IS SELECTED", [P[i] for i in [181, 182, 183, 184]], n, image=IMG_ROOTS, size=21); n += 1
    text_slide(prs, "WHY MURVADYA CHURNA IS SELECTED", [P[i] for i in [185, 186, 187]], n, size=24); n += 1
    text_slide(prs, "HYPOTHESIS", [P[202], P[203], P[204], P[205]], n, size=22); n += 1
    text_slide(prs, "PLAN OF STUDY:-", [P[i] for i in range(207, 214) if P[i]], n, size=24); n += 1
    text_slide(prs, "MATERIAL AND METHODS:", [P[215], P[217], P[218], P[219], P[220]], n, size=21); n += 1
    text_slide(prs, "INCLUSION CRITERIA:-", [P[222]], n, size=24); n += 1
    text_slide(prs, "EXCLUSION CRITERIA:-", [P[224]], n, size=22); n += 1
    text_slide(prs, "ASSESSMENT CRITERIA:-", [P[i] for i in range(233, 247) if P[i]], n, size=21); n += 1
    text_slide(prs, "2. SUBJECTIVE CRITERIA:-", [P[i] for i in [248, 249, 250, 252, 253, 255, 257, 259, 261, 263, 265, 267, 268, 269, 271]], n, size=21); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS:-", [(P[250], table_data(3)), (P[252], table_data(4))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS:-", [(P[253], table_data(5)), (P[255], table_data(6))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS:-", [(P[257], table_data(7)), (P[259], table_data(8))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS:-", [(P[261], table_data(9)), (P[263], table_data(10))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS:-", [(P[265], table_data(11)), (P[267], table_data(12))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF SIGNS AND SYMPTOMS:-", [(P[268], table_data(13)), (P[269], table_data(14))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA:-", [(P[271], table_data(15)), (P[281], table_data(16))], n, font_size=11); n += 1
    text_slide(prs, "ON THE BASIS OF AGNI BALA:-", [P[i] for i in [280, 281, 283, 285, 287, 289, 291, 294, 296, 299]], n, image=IMG_UPASHAYA, size=22); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA:-", [(P[283], table_data(17)), (P[285], table_data(18))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA:-", [(P[287], table_data(19)), (P[289], table_data(20))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA:-", [(P[291], table_data(21)), (P[294], table_data(22))], n, font_size=11); n += 1
    table_slide(prs, "ON THE BASIS OF AGNI BALA:-", [(P[296], table_data(23)), (P[299], table_data(24))], n, font_size=11); n += 1
    table_slide(prs, "3. OBJECTIVE CRITERIA:-", [("Hb% Grading (as per WHO criteria):-", table_data(25))], n, font_size=14); n += 1
    text_slide(prs, "INVESTIGATIONS:-", [P[301], P[302], P[303], P[306], P[307], P[308], P[309], P[310], P[311]], n, size=21); n += 1
    text_slide(prs, "POSOLOGY:-", [P[i] for i in range(317, 325)], n, size=24); n += 1
    table_slide(prs, "CONTENTS OF MURVADYA CHURNA", [("CONTENTS OF MURVADYA CHURNA", table_data(26))], n, font_size=9); n += 1
    text_slide(prs, "OBSERVATION", [P[336], P[337]], n, size=24); n += 1
    text_slide(prs, "RESULT:-", [P[i] for i in range(339, 343)], n, size=24); n += 1
    text_slide(prs, "STATISTICAL ANALYSIS:-", [P[344], P[345], P[346], P[347], P[348]], n, size=22); n += 1
    text_slide(prs, "DISCUSSION:-", [P[350]], n, size=24); n += 1
    text_slide(prs, "SUMMARY & CONCLUSION:-", [P[352]], n, size=24); n += 1
    text_slide(prs, "ETHICAL CONSIDERATION:-", [P[i] for i in range(355, 364) if P[i]], n, size=22); n += 1
    text_slide(prs, "Departmental Collaboration:-", [P[i] for i in range(365, 379) if P[i]], n, size=20); n += 1
    text_slide(prs, "Time Limit:", [P[380]], n, size=28); n += 1
    text_slide(prs, "REFERENCES", [P[i] for i in range(383, 391)], n, size=16); n += 1
    text_slide(prs, "REFERENCES", [P[i] for i in range(391, 401)], n, size=15); n += 1
    thank_you_slide(prs, n); n += 1
    prs.save(OUTPUT)
    return OUTPUT, len(prs.slides)


if __name__ == "__main__":
    output, count = build_deck()
    print(f"Generated: {output}")
    print(f"Slide count: {count}")
