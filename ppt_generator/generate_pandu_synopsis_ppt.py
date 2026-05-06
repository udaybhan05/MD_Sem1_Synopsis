from __future__ import annotations

from pathlib import Path
from typing import Sequence

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


ASSETS = Path(__file__).resolve().parent / "assets"
OUTPUT = Path(__file__).resolve().parent / "Pandu_Roga_Murvadya_Churna_Synopsis_Presentation_V3.pptx"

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

TITLE = (
    "TO ASSESS THE ROLE OF AGNI IN ETIOPATHOGENESIS OF PANDU ROGAH "
    "[ANAEMIA DISORDER (TM2)] ALONG WITH CBC PARAMETERS AND ITS "
    "UPASHAYATMAK PARIKSHAN WITH MURVADYA CHURNA"
)
DISEASE_CODE = "DISEASE CODE: SL80 (EC-5)"
SCHOLAR = "DR. SNEHA PATEL"
GUIDE_NAME = "Prof. (Dr.) AVADHESH KUMAR"
GUIDE_QUAL = "M.D. (AY.) PROFESSOR & H.O.D."
GUIDE_DEPT = "DEPTT. OF ROG NIDAN EVUM VIKRITI VIGYAN"
COGUIDE_NAME = "DR. JAI SHANKAR PRASAD"
COGUIDE_QUAL = "M.D. (AYU.) ASSISTANT PROFESSOR"
COGUIDE_DEPT = "DEPTT. OF KRIYA SHARIR"
DEPARTMENT = "P.G. Department of Roga Nidana Evum Vikriti Vigyana"
COLLEGE = "Government Ayurveda College and Hospital, Varanasi"
UNIVERSITY = "Mahayogi Guru Gorakhnath AYUSH University, Gorakhpur, U.P."

MAROON = RGBColor(122, 31, 31)
DARK_MAROON = RGBColor(80, 20, 20)
GOLD = RGBColor(196, 145, 61)
CREAM = RGBColor(250, 247, 240)
LIGHT_GOLD = RGBColor(244, 232, 208)
WHITE = RGBColor(255, 255, 255)
BLACK = RGBColor(20, 20, 20)
GRAY = RGBColor(94, 94, 94)
LIGHT_GRAY = RGBColor(235, 235, 235)
PALE_RED = RGBColor(247, 232, 232)
NAVY = RGBColor(31, 78, 121)

SLOKAS = {
    "agni": (
        "आयुर्वर्णो बलं स्वास्थ्यम् उत्साह उपचयौ प्रभा |\n"
        "ओजस्तेजोऽग्नयः प्राणाश्वोक्ता देहाग्निहेतुकाः||\n"
        "[शान्तेऽग्नौ म्रियते], [युक्ते चिरं जीवत्यनामयः ]|\n"
        "[रोगी स्याद्विकृते], मूलमग्निस्तस्मान्निरुच्यते ||\n\n"
        "(च.चि. 15/3-4)"
    ),
    "jatharagni": (
        "अन्नस्य पक्ता सर्वेषां पक्तृणामधिपो मतः ।\n"
        '"तन्मूलास्ते हि तद्वृद्धिक्षयवृद्धिक्षयात्मकाः " ||\n'
        "तस्मात्तं विधिवद्युक्तैरन्नपानेन्धनैर्हितैः ।\n"
        "पालयेत् प्रयतस्तस्य स्थितौ ह्ययुर्बलस्थितिः ||\n\n"
        "(च.चि. 15/39-40)"
    ),
    "mandagni": (
        "रोगाः सर्वेऽपि मन्देऽग्री सुतरामुदराणि तु।\n"
        "अजीर्णान्मलिनैवान्नैर्जायन्ते मलसञ्चपात् ||"
    ),
    "pandu_types": (
        "पाण्डुरोगाः स्मृताः पञ्च वातपित्तकफैस्त्रयः।\n"
        "चतुर्थः सन्निपातेन पञ्चमो भक्षणान्मृदः॥\n\n"
        "(च.चि. 16/3)"
    ),
    "pandu_nidana": (
        "क्षाराम्ललवणात्युष्णविरुद्धासात्म्यभोजनात्।\n"
        "निष्पावमाषपिण्याकतिलतैलनिषेवणात्॥\n"
        "विदग्धेऽन्ने दिवास्वप्नाद्व्यायामान्मैथुनात्तथा।\n"
        "प्रतिकर्मर्तुवैषम्याद्वेगानां च विधारणात्॥\n"
        "कामचिन्ताभयक्रोधशोकोपहतचेतसः।\n"
        "समुदीर्णं यदा पित्तं हृदये समवस्थितम्॥\n\n"
        "(च.चि. 16/7-9)"
    ),
    "pandu_symptoms": (
        "सम्भूतेऽस्मिन् भवेत् सर्वः कर्णक्ष्वेडी हतानलः |\n"
        "दुर्बलः सदनोऽन्नद्विट् श्रमभ्रमनिपीडितः ||\n"
        "गात्रशूलज्वरश्वासगौरवारुचिमान्नरः |\n"
        "मृदितैरिव गात्रैश्च पीडितोन्मथितैरिव ||\n"
        "शूनाक्षिकूटो हरितः शीर्णलोमा हतप्रभः |\n"
        "कोपनः शिशिरद्वेषी निद्रालुः ष्ठीवनोऽल्पवाक् ||\n"
        "पिण्डिकोद्वेष्टकट्यूरुपादरुक्सदनानि च ।\n"
        "भवन्त्यारोहणायासैर्विशेषश्चास्य वक्ष्यते ||\n\n"
        "(च.चि. 16/13-16)"
    ),
    "murvadya": (
        "मूर्वाबलान्वितं चूर्णं चित्रकस्योष्णवारिणा।\n"
        "पाण्डुरोगविनाशाय प्रातरुत्थाय संपिबेत्॥\n\n"
        "(गद निग्रह, 32/7)"
    ),
}


def add_bg(slide, color=CREAM):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def add_text(
    slide,
    text: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    size: int = 20,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = BLACK,
    align=PP_ALIGN.LEFT,
    font: str = "Times New Roman",
    valign=MSO_ANCHOR.TOP,
):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return box


def add_bullets(slide, bullets: Sequence[str], x: float, y: float, w: float, h: float, *, size: int = 21, color=BLACK):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    for i, item in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(6)
        p.text = ""
        marker = p.add_run()
        marker.text = "• "
        marker.font.name = "Times New Roman"
        marker.font.size = Pt(size)
        marker.font.bold = True
        marker.font.color.rgb = MAROON
        run = p.add_run()
        run.text = item
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        run.font.color.rgb = color
    return box


def add_card(slide, x: float, y: float, w: float, h: float, fill=WHITE, line=LIGHT_GRAY, radius=False):
    shape_type = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if radius else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    card = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    card.line.color.rgb = line
    card.line.width = Pt(1)
    return card


def add_picture(slide, path: Path, x: float, y: float, w: float | None = None, h: float | None = None):
    if not path.exists():
        return None
    kwargs = {}
    if w is not None:
        kwargs["width"] = Inches(w)
    if h is not None:
        kwargs["height"] = Inches(h)
    return slide.shapes.add_picture(str(path), Inches(x), Inches(y), **kwargs)


def add_header(slide, title: str, slide_no: int, section: str = ""):
    add_text(slide, title, 0.72, 0.22, 11.1, 0.42, size=21, bold=True, color=MAROON)
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.72), Inches(0.72), Inches(10.9), Inches(0.025))
    line.fill.solid()
    line.fill.fore_color.rgb = GOLD
    line.line.fill.background()
    add_text(slide, f"{slide_no:02d}", 12.25, 0.23, 0.55, 0.25, size=10, bold=True, color=GRAY, align=PP_ALIGN.RIGHT)
    if section:
        add_text(slide, section.upper(), 0.72, 6.92, 4.8, 0.22, size=8, bold=True, color=GRAY)
    add_text(slide, "MD Ayurveda Synopsis Presentation", 9.0, 6.92, 3.5, 0.22, size=8, color=GRAY, align=PP_ALIGN.RIGHT)


def add_fade_transition(slide):
    sld = slide._element
    for old in list(sld.findall(qn("p:transition"))):
        sld.remove(old)
    transition = etree.Element(qn("p:transition"))
    transition.set("spd", "med")
    transition.append(etree.Element(qn("p:fade")))
    c_sld = sld.find(qn("p:cSld"))
    insert_at = list(sld).index(c_sld) + 1 if c_sld is not None else 0
    sld.insert(insert_at, transition)


def title_slide(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, WHITE)
    add_text(slide, TITLE, 0.6, 0.26, 12.15, 1.18, size=18, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, DISEASE_CODE, 4.0, 1.45, 5.3, 0.25, size=11, bold=True, color=GRAY, align=PP_ALIGN.CENTER)
    add_text(slide, "PRESENTED BY", 5.25, 1.8, 2.85, 0.25, size=12, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, SCHOLAR, 4.85, 2.12, 3.65, 0.28, size=14, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    if LOGO.exists():
        add_picture(slide, LOGO, 5.48, 2.47, h=1.36)
    rule = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.7), Inches(4.08), Inches(11.95), Inches(0.02))
    rule.fill.solid()
    rule.fill.fore_color.rgb = LIGHT_GRAY
    rule.line.fill.background()
    add_text(slide, "GUIDE:", 1.05, 4.28, 5.15, 0.22, size=12, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_text(slide, GUIDE_NAME, 1.05, 4.58, 5.15, 0.22, size=13, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, GUIDE_QUAL, 1.05, 4.88, 5.15, 0.22, size=11, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_text(slide, GUIDE_DEPT, 1.05, 5.18, 5.15, 0.44, size=11, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_text(slide, "CO-GUIDE:", 7.05, 4.28, 5.15, 0.22, size=12, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_text(slide, COGUIDE_NAME, 7.05, 4.58, 5.15, 0.22, size=13, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    add_text(slide, COGUIDE_QUAL, 7.05, 4.88, 5.15, 0.22, size=11, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_text(slide, COGUIDE_DEPT, 7.05, 5.18, 5.15, 0.44, size=11, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_text(slide, DEPARTMENT, 1.3, 6.05, 10.75, 0.22, size=12, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    add_text(slide, COLLEGE, 1.3, 6.33, 10.75, 0.22, size=12, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
    add_text(slide, UNIVERSITY, 1.3, 6.61, 10.75, 0.22, size=11, color=BLACK, align=PP_ALIGN.CENTER)


def section_slide(prs: Presentation, title: str, subtitle: str, slide_no: int, image: Path | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, DARK_MAROON)
    add_card(slide, 0.45, 0.45, 12.45, 6.6, fill=DARK_MAROON, line=GOLD)
    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.45), Inches(0.45), Inches(0.12), Inches(6.6))
    accent.fill.solid()
    accent.fill.fore_color.rgb = GOLD
    accent.line.fill.background()
    if image and image.exists():
        add_card(slide, 7.35, 1.05, 4.95, 5.15, fill=RGBColor(35, 22, 22), line=GOLD, radius=True)
        add_picture(slide, image, 7.62, 1.35, w=4.4)
        add_text(slide, title, 0.95, 2.1, 6.0, 1.15, size=30 if len(title) > 25 else 36, bold=True, color=WHITE)
        add_text(slide, subtitle, 0.98, 3.62, 5.9, 0.85, size=18, color=LIGHT_GOLD)
    else:
        add_text(slide, title, 1.2, 2.38, 10.9, 0.8, size=34 if len(title) > 25 else 40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_text(slide, subtitle, 2.2, 3.45, 8.9, 0.52, size=19, color=LIGHT_GOLD, align=PP_ALIGN.CENTER)
    add_text(slide, f"{slide_no:02d}", 0.9, 6.55, 0.5, 0.25, size=11, bold=True, color=LIGHT_GOLD)


def content_slide(prs, title, bullets, slide_no, section="", image: Path | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, CREAM)
    add_header(slide, title, slide_no, section)
    if image and image.exists():
        add_card(slide, 7.55, 1.05, 5.0, 4.9, fill=WHITE, line=LIGHT_GRAY, radius=True)
        add_picture(slide, image, 7.85, 1.3, w=4.4)
        text_w = 6.4
    else:
        text_w = 11.35
    add_bullets(slide, bullets, 0.92, 1.1, text_w, 5.55)


def quote_slide(prs, title, sloka, takeaway, slide_no, section="Classical Foundation"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, CREAM)
    add_header(slide, title, slide_no, section)
    add_card(slide, 0.9, 1.0, 11.55, 4.15, fill=WHITE, line=GOLD, radius=True)
    add_text(slide, sloka, 1.22, 1.22, 10.95, 3.6, size=19, bold=True, color=BLACK, align=PP_ALIGN.CENTER, font="Mangal", valign=MSO_ANCHOR.MIDDLE)
    add_card(slide, 1.25, 5.38, 10.85, 0.78, fill=LIGHT_GOLD, line=GOLD, radius=True)
    add_text(slide, takeaway, 1.55, 5.55, 10.25, 0.38, size=18, bold=True, color=DARK_MAROON, align=PP_ALIGN.CENTER)


def flow_slide(prs, title, steps, slide_no, section="", highlight_index: int | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, CREAM)
    add_header(slide, title, slide_no, section)
    x0, y0 = 0.75, 1.25
    box_w, box_h, gap = 2.15, 0.62, 0.3
    for i, step in enumerate(steps):
        row = i // 4
        col = i % 4
        x = x0 + col * (box_w + gap)
        y = y0 + row * 1.25
        active = highlight_index is not None and i <= highlight_index
        fill = MAROON if active else WHITE
        card = add_card(slide, x, y, box_w, box_h, fill=fill, line=MAROON if active else GOLD, radius=True)
        add_text(slide, step, x + 0.1, y + 0.12, box_w - 0.2, 0.35, size=13, bold=True, color=WHITE if active else BLACK, align=PP_ALIGN.CENTER)
        if col < 3 and i < len(steps) - 1:
            add_text(slide, "→", x + box_w + 0.05, y + 0.11, 0.22, 0.22, size=18, bold=True, color=GOLD, align=PP_ALIGN.CENTER)
        elif col == 3 and i < len(steps) - 1:
            add_text(slide, "↓", x + 0.95, y + 0.72, 0.22, 0.22, size=18, bold=True, color=GOLD, align=PP_ALIGN.CENTER)


def table_slide(prs, title, data, slide_no, section="", col_widths=None, font_size=13):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, CREAM)
    add_header(slide, title, slide_no, section)
    table = slide.shapes.add_table(len(data), len(data[0]), Inches(0.75), Inches(1.05), Inches(11.85), Inches(5.55)).table
    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = Inches(w)
    for r, row in enumerate(data):
        for c, value in enumerate(row):
            cell = table.cell(r, c)
            cell.text = str(value)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = MAROON if r == 0 else (WHITE if r % 2 else PALE_RED)
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER if r == 0 or c == 0 else PP_ALIGN.LEFT
                for run in p.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(font_size if r else font_size + 1)
                    run.font.bold = r == 0
                    run.font.color.rgb = WHITE if r == 0 else BLACK


def bar_slide(prs, title, items, slide_no, section="Prevalence"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, CREAM)
    add_header(slide, title, slide_no, section)
    max_val = max(v for _, v, _ in items)
    for i, (label, value, note) in enumerate(items):
        y = 1.25 + i * 0.9
        add_text(slide, label, 0.95, y, 3.2, 0.3, size=17, bold=True, color=NAVY)
        add_card(slide, 4.0, y + 0.03, 6.4, 0.32, fill=LIGHT_GRAY, line=LIGHT_GRAY)
        add_card(slide, 4.0, y + 0.03, 6.4 * value / max_val, 0.32, fill=MAROON, line=MAROON)
        add_text(slide, note, 10.55, y, 1.6, 0.3, size=15, bold=True, color=DARK_MAROON)
    add_text(slide, "Data used as approximate contextual prevalence indicators from synopsis.", 1.0, 6.35, 10.8, 0.35, size=13, color=GRAY, italic=True)


def build_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    title_slide(prs)
    slide_no = 2

    content_slide(prs, "Presentation Roadmap", [
        "Classical Ayurvedic foundation of Agni and Pandu Roga",
        "Modern anaemia perspective with CBC relevance",
        "Research gap, aims, objectives and hypothesis",
        "Murvadya Churna rationale and study methodology",
        "Assessment criteria, expected analysis and ethical framework",
    ], slide_no, "Overview")
    slide_no += 1

    section_slide(prs, "Conceptual Foundation", "Agni, Srotas and Pandu Roga as the core clinical frame", slide_no, IMG_AGNI)
    slide_no += 1
    for title, bullets, image in [
        ("Why This Topic Matters", [
            "Pandu Roga is a clinically important Rasavaha-Raktavaha Srotas related disorder.",
            "Agni Mandya provides a classical explanation for impaired Dhatu Poshana.",
            "CBC parameters help correlate Ayurvedic assessment with modern haematology.",
            "Upashayatmak Parikshan offers a therapeutic-diagnostic approach.",
        ], None),
        ("Ayurveda and Disease Formation", [
            "Disease formation is explained through Ahara, Vihara, Dosha, Dhatu and Agni.",
            "Improper digestion leads to Ama formation and Sroto-Avarodha.",
            "Pandu Roga reflects disturbed nourishment and Rakta Dhatu involvement.",
        ], IMG_AMA),
        ("Srotas: Channels of Nourishment", [
            "Srotas are pathways of transport, transformation and tissue nourishment.",
            "Vitiation can occur through Sanga, Atipravritti, Siragranthi or Vimargagamana.",
            "Rasavaha Srotas is central because Rasa Dhatu nourishes subsequent Dhatus.",
        ], IMG_SROTAS),
        ("Rasavaha Srotodushti", [
            "Guru, Sheeta and Ati Snigdha Ahara with Atichinta may disturb Rasavaha Srotas.",
            "Diseases linked with Rasavaha disturbance include Jwara, Aruchi, Hrillasa, Angamarda and Pandu Roga.",
            "Pandu Roga is emphasized because Agni impairment directly influences its Samprapti.",
        ], None),
    ]:
        content_slide(prs, title, bullets, slide_no, "Ayurvedic Basis", image=image)
        slide_no += 1

    quote_slide(prs, "Agni: Classical Importance", SLOKAS["agni"], "Agni is the root of strength, health, vitality and disease-free life.", slide_no)
    slide_no += 1
    content_slide(prs, "Types of Agni", [
        "Jatharagni: primary digestive fire responsible for food digestion.",
        "Bhutagni: transforms Panchamahabhuta components of food.",
        "Dhatvagni: supports metabolism and nourishment at Dhatu level.",
        "In Pandu Roga, Jatharagni and Rasa-Rakta Dhatvagni are especially relevant.",
    ], slide_no, "Agni Framework")
    slide_no += 1
    quote_slide(prs, "Jatharagni: Master Digestive Fire", SLOKAS["jatharagni"], "Jatharagni governs downstream Agni function and supports Ayu-Bala.", slide_no)
    slide_no += 1
    quote_slide(prs, "Mandagni and Disease", SLOKAS["mandagni"], "Mandagni is a key pathological trigger for many disease processes.", slide_no)
    slide_no += 1

    content_slide(prs, "Pandu Roga: Ayurvedic View", [
        "Pandu denotes pallor with yellowish-white discoloration.",
        "It is described as Pitta Pradhana Tridoshaja Vyadhi.",
        "Rasa, Rakta, Mamsa, Meda and Twak are involved as Dushya.",
        "The presentation closely resembles anaemia in modern clinical understanding.",
    ], slide_no, "Pandu Roga")
    slide_no += 1
    quote_slide(prs, "Types of Pandu Roga", SLOKAS["pandu_types"], "Classical classification supports clinical differentiation of Pandu Roga.", slide_no, "Pandu Roga")
    slide_no += 1
    quote_slide(prs, "Nidana of Pandu Roga", SLOKAS["pandu_nidana"], "Diet, lifestyle and psychological factors can aggravate Pitta and disturb Agni.", slide_no, "Pandu Roga")
    slide_no += 1
    quote_slide(prs, "Clinical Features of Pandu Roga", SLOKAS["pandu_symptoms"], "Symptoms include Daurbalya, Aruchi, Shwasa, Bhrama, Gaurava and Varna Hani.", slide_no, "Pandu Roga")
    slide_no += 1

    samprapti = ["Nidana Sevana", "Agni Mandya", "Ama Utpatti", "Sroto-Avarodha", "Rasa Dhatu Dushti", "Raktadhatvagni Mandya", "Rakta Kshaya", "Pandu Roga"]
    for hi in [1, 3, 5, 7]:
        flow_slide(prs, f"Samprapti Chakra: Step {hi + 1}", samprapti, slide_no, "Progressive Reveal", highlight_index=hi)
        slide_no += 1

    section_slide(prs, "Modern Correlation", "Anaemia, CBC parameters and public-health relevance", slide_no, IMG_RBC)
    slide_no += 1
    content_slide(prs, "Anaemia: Modern Perspective", [
        "Anaemia occurs when haemoglobin concentration or RBC mass is inadequate for oxygen transport.",
        "Clinical features such as pallor, weakness, fatigue, dizziness and breathlessness overlap with Pandu Roga.",
        "WHO criteria: below 13 g/dl in adult males and below 12 g/dl in non-pregnant adult females.",
    ], slide_no, "Anaemia")
    slide_no += 1
    bar_slide(prs, "Prevalence in India", [
        ("Women 15-49 years", 57.0, "≈57%"),
        ("Children under 5 years", 67.1, "≈67.1%"),
        ("Men 15-49 years", 25.0, "≈25%"),
    ], slide_no)
    slide_no += 1
    bar_slide(prs, "Global Burden of Anaemia", [
        ("World population affected", 24.8, "≈24.8%"),
        ("Children under 5 years", 42.0, "≈42%"),
        ("Pregnant women", 40.0, "≈40%"),
        ("IDA contribution", 75.0, "≈75%"),
    ], slide_no)
    slide_no += 1

    section_slide(prs, "Research Need and Gap", "Why this study is clinically and academically relevant", slide_no, IMG_METHOD)
    slide_no += 1
    content_slide(prs, "Need for This Research Work", [
        "Pandu Roga involves Rasa and Rakta Dhatu impairment with Agni as a key pathological factor.",
        "CBC parameters can help document objective change during clinical assessment.",
        "Upashayatmak Parikshan can validate the classical therapeutic-diagnostic approach.",
        "Murvadya Churna offers a classical, Agni-correcting formulation for evaluation.",
    ], slide_no, "Research Need")
    slide_no += 1
    content_slide(prs, "Previous Work and Research Gap", [
        "Prior work has assessed formulations such as Punarnava Mandura, Navayasa Lauha and Darvyadi Lauha.",
        "Murvadya Churna has limited focused clinical assessment in Pandu Roga.",
        "The combined study of Agni, CBC parameters and Upashayatmak Parikshan requires focused exploration.",
    ], slide_no, "Research Gap")
    slide_no += 1

    section_slide(prs, "Murvadya Churna", "Classical rationale, ingredients and expected action", slide_no, IMG_HERBS)
    slide_no += 1
    quote_slide(prs, "Murvadya Churna: Classical Reference", SLOKAS["murvadya"], "Gada Nigraha describes Murvadya Churna in the context of Pandu Roga.", slide_no, "Murvadya Churna")
    slide_no += 1
    table_slide(prs, "Contents of Murvadya Churna", [
        ["Drug", "Latin Name", "Part", "Key Karma"],
        ["Murva", "Marsdenia tenacissima", "Mula", "Deepana, Pachana, Raktashodhaka"],
        ["Bala", "Sida cordifolia", "Mula", "Balya, Brimhana, Rasayana"],
        ["Chitrak", "Plumbago zeylanica", "Mula", "Agnivardhana, Amapachana, Srotoshodhana"],
    ], slide_no, "Drug Profile", col_widths=[1.55, 3.0, 1.25, 5.2], font_size=14)
    slide_no += 1
    content_slide(prs, "Murva: Raktashodhaka and Tridoshahara", [
        "Tikta Rasa and Ushna Virya support Deepana and detoxifying action.",
        "Useful in Rakta Dushti, Ama and Srotodushti.",
        "Supports correction of obstruction in Rasa and Rakta related pathology.",
    ], slide_no, "Drug Rationale", image=IMG_ROOTS)
    slide_no += 1
    content_slide(prs, "Bala: Balya and Rasayana Support", [
        "Madhura Rasa and nourishing nature help counter Daurbalya.",
        "Supports Ojas and Dhatu Poshana.",
        "Brimhana and Rasayana properties are relevant in depleted Rasa-Rakta states.",
    ], slide_no, "Drug Rationale")
    slide_no += 1
    content_slide(prs, "Chitrak: Agnivardhaka Focus", [
        "Katu Rasa, Ushna Virya and Tikshna Guna make it a strong Deepana-Pachana drug.",
        "Targets Agni Mandya and Ama formation.",
        "Supports Srotoshodhana in Rasavaha and Raktavaha Srotas.",
    ], slide_no, "Drug Rationale")
    slide_no += 1
    content_slide(prs, "Combined Formulation Rationale", [
        "Murva and Chitrak support Kapha-Vata pacification through Ushna action.",
        "Bala supports strength, nourishment and Rasayana effect.",
        "The combination targets Agni, Ama, Srotas and Dhatu Poshana together.",
    ], slide_no, "Drug Rationale")
    slide_no += 1

    section_slide(prs, "Aims, Objectives and Hypothesis", "Research direction translated into study design", slide_no)
    slide_no += 1
    content_slide(prs, "Aim of the Study", [
        "To assess the role of Agni in the etiopathogenesis of Pandu Roga.",
        "To evaluate Upashayatmak Parikshan with Murvadya Churna.",
        "To correlate clinical findings with CBC parameters.",
    ], slide_no, "Study Aim")
    slide_no += 1
    content_slide(prs, "Objectives", [
        "Assess Agni in patients of Pandu Roga.",
        "Evaluate symptomatic relief after Murvadya Churna administration.",
        "Assess CBC parameters including Hb%, RBC count, PCV, MCV, MCH and MCHC.",
        "Study the relationship between Agni improvement and haematological change.",
    ], slide_no, "Objectives")
    slide_no += 1
    content_slide(prs, "Hypothesis", [
        "Null hypothesis: Agni has no significant role in pathogenesis and Murvadya Churna has no significant effect.",
        "Alternate hypothesis: Agni has a significant role in pathogenesis and Murvadya Churna has significant effect.",
    ], slide_no, "Hypothesis")
    slide_no += 1

    section_slide(prs, "Materials and Methods", "Clinical study plan, selection criteria and assessment framework", slide_no)
    slide_no += 1
    content_slide(prs, "Study Design", [
        "Randomized single-arm clinical trial structure as planned in synopsis.",
        "Total sample size: 60 patients.",
        "Patients selected irrespective of sex, occupation, religion and caste.",
        "Clinical evaluation supported by laboratory investigation.",
    ], slide_no, "Methodology")
    slide_no += 1
    content_slide(prs, "Source of Data", [
        "Patients of Pandu Roga will be registered from OPD and IPD.",
        "Study site: Government Ayurveda College and Hospital, Varanasi.",
        "Diagnosis will be based on clinical features and laboratory support.",
    ], slide_no, "Methodology")
    slide_no += 1
    table_slide(prs, "Inclusion and Exclusion Criteria", [
        ["Inclusion", "Exclusion"],
        ["Age group 16-70 years", "Below 16 and above 70 years"],
        ["Clinical signs and symptoms of Pandu Roga", "Hb% less than 8 gm%"],
        ["Hb 8 gm% to 11 gm%", "Haemorrhagic/hereditary anaemia disorders"],
        ["Low RBC/PCV/MCV/MCH/MCHC/Hb", "Major systemic illness, pregnancy/lactation"],
    ], slide_no, "Patient Selection", col_widths=[5.6, 5.6], font_size=13)
    slide_no += 1
    flow_slide(prs, "Study Workflow", ["Screening", "Consent", "Baseline Agni/CBC", "Murvadya Churna", "Follow-up", "Post assessment", "Statistical analysis", "Conclusion"], slide_no, "Progressive Workflow", highlight_index=7)
    slide_no += 1

    section_slide(prs, "Assessment Criteria", "Subjective, objective and Agni Bala assessment", slide_no, IMG_UPASHAYA)
    slide_no += 1
    content_slide(prs, "Subjective Criteria", [
        "Panduta, Daurbalya, Rukshata and Pindikodweshtan.",
        "Aruchi, Nidraluta, Gaurava, Shwasa and Hridrava.",
        "Bhrama, Trishna, Jwara and Shrama/Sadana.",
        "All key symptom tables follow Grade 0-3 structure.",
    ], slide_no, "Assessment")
    slide_no += 1
    content_slide(prs, "Agni Bala Assessment", [
        "Jarana Shakti: digestive capacity.",
        "Udgarashuddhi: clarity of belching.",
        "Utsaha, Vegotsarga, Laghuta, Kshudha and Trishna Pravritti.",
        "Abhyavaharana Shakti and Ruchi assess intake/appetite capacity.",
    ], slide_no, "Assessment")
    slide_no += 1
    table_slide(prs, "Objective Criteria: Hb% Grading", [
        ["Grade", "Description"],
        ["Grade-0", "Hb ≥ 11 gm/dl - No Anaemia (as per WHO)"],
        ["Grade-1", "Hb = 10 to < 11 gm/dl - Mild Anaemia (as per WHO)"],
        ["Grade-2", "Hb = 8 to < 10 gm/dl - Moderate Anaemia (as per WHO)"],
        ["Grade-3", "Hb < 8 gm/dl - Severe Anaemia (as per WHO)"],
    ], slide_no, "CBC Assessment", col_widths=[2.0, 8.8], font_size=15)
    slide_no += 1
    content_slide(prs, "CBC Parameters", [
        "Hb% before and after Upashayatmak Parikshan.",
        "RBC count, PCV, MCV, MCH and MCHC.",
        "Objective comparison supports clinical interpretation of Pandu Roga.",
    ], slide_no, "CBC Assessment", image=IMG_CBC)
    slide_no += 1
    table_slide(prs, "Posology", [
        ["Parameter", "Details"],
        ["Drug", "Murvadya Churna"],
        ["Reference", "Gada Nigraha, Pandu Chikitsa Prakarana"],
        ["Action", "Deepana, Pachana, Raktashodhaka, Tridoshahara, Balya, Rasayana, Amapachana"],
        ["Dosage", "3 gm twice daily"],
        ["Anupana / Route", "Lukewarm water / Oral"],
        ["Duration / Follow-up", "30 days / 15 days"],
    ], slide_no, "Intervention", col_widths=[3.0, 8.2], font_size=13)
    slide_no += 1
    flow_slide(prs, "Upashayatmak Parikshan Timeline", ["Baseline", "Drug administration", "15-day follow-up", "30-day completion", "Symptom scoring", "CBC reassessment", "Before-after comparison", "Inference"], slide_no, "Intervention Timeline", highlight_index=7)
    slide_no += 1
    table_slide(prs, "Result Criteria", [
        ["Response", "Relief in signs and symptoms"],
        ["Marked improvement", "> 75% relief"],
        ["Moderate improvement", "51-75% relief"],
        ["Mild improvement", "25-50% relief"],
        ["No improvement", "< 25% relief"],
    ], slide_no, "Observation and Result", col_widths=[3.8, 6.8], font_size=15)
    slide_no += 1
    content_slide(prs, "Statistical Analysis", [
        "Data will be tabulated and analysed statistically.",
        "Before and after treatment values will be compared.",
        "Paired t-test or Wilcoxon signed-rank test will be applied as suitable.",
        "p-value < 0.05 will be considered statistically significant.",
    ], slide_no, "Statistics")
    slide_no += 1
    content_slide(prs, "Ethical Considerations", [
        "IEC approval will be obtained before clinical study initiation.",
        "CTRI registration will be completed before starting the research study.",
        "Written informed consent will be taken at registration.",
        "Patients may be withdrawn if deterioration occurs during treatment.",
    ], slide_no, "Ethics")
    slide_no += 1
    content_slide(prs, "Expected Discussion Framework", [
        "Clinical changes will be interpreted through Ayurvedic concepts.",
        "Agni improvement will be correlated with symptom relief.",
        "CBC changes will provide modern objective support.",
        "Findings will help understand the role of Murvadya Churna in Upashayatmak Parikshan.",
    ], slide_no, "Discussion")
    slide_no += 1
    content_slide(prs, "Key References", [
        "Charaka Samhita: Chikitsa Sthana, Chapters 15 and 16.",
        "Gada Nigraha: Pandu Chikitsa, Shloka 32.",
        "Dravyaguna references for Murva, Bala and Chitraka.",
        "WHO and NFHS references for anaemia prevalence and Hb criteria.",
        "Recent clinical/literary studies on Pandu Roga and iron deficiency anaemia.",
    ], slide_no, "References")
    slide_no += 1

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, DARK_MAROON)
    if LOGO.exists():
        add_picture(slide, LOGO, 5.72, 0.75, h=1.1)
    add_text(slide, "THANK YOU", 3.4, 2.25, 6.5, 0.7, size=44, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "Questions and Discussion", 3.55, 3.08, 6.2, 0.35, size=24, color=LIGHT_GOLD, align=PP_ALIGN.CENTER)
    add_text(slide, f"{SCHOLAR}\n{DEPARTMENT}\n{COLLEGE}", 3.25, 4.2, 6.8, 0.95, size=18, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "Generated as an editable academic PowerPoint deck from the approved synopsis.", 2.45, 6.35, 8.45, 0.3, size=12, color=LIGHT_GOLD, align=PP_ALIGN.CENTER)

    for slide in prs.slides:
        add_fade_transition(slide)

    prs.save(OUTPUT)
    return OUTPUT, len(prs.slides)


if __name__ == "__main__":
    output, count = build_deck()
    print(f"Generated: {output}")
    print(f"Slide count: {count}")
