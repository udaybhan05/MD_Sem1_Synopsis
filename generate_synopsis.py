#!/usr/bin/env python3
"""
Generate MD Ayurveda Synopsis Word Document
Topic: Role of Agni in Etiopathogenesis of Pandu Roga with CBC Parameters
       and Upashayatmak Parikshan with Murvadya Churna
"""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

# ─────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────

def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}></w:tcBorders>')
    for edge, val in kwargs.items():
        element = parse_xml(
            f'<w:{edge} {nsdecls("w")} w:val="{val.get("val", "single")}" '
            f'w:sz="{val.get("sz", "4")}" w:space="0" '
            f'w:color="{val.get("color", "000000")}"/>'
        )
        tcBorders.append(element)
    tcPr.append(tcBorders)

def add_page_border(section):
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        f'<w:top w:val="dashSmallGap" w:sz="12" w:space="24" w:color="000000"/>'
        f'<w:left w:val="dashSmallGap" w:sz="12" w:space="24" w:color="000000"/>'
        f'<w:bottom w:val="dashSmallGap" w:sz="12" w:space="24" w:color="000000"/>'
        f'<w:right w:val="dashSmallGap" w:sz="12" w:space="24" w:color="000000"/>'
        f'</w:pgBorders>'
    )
    sectPr.append(pgBorders)

def set_paragraph_spacing(paragraph, before=0, after=0, line=276):
    pPr = paragraph._p.get_or_add_pPr()
    spacing = parse_xml(
        f'<w:spacing {nsdecls("w")} w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="auto"/>'
    )
    existing = pPr.find(qn('w:spacing'))
    if existing is not None:
        pPr.remove(existing)
    pPr.append(spacing)

def add_run(paragraph, text, bold=False, italic=False, size=12, font_name='Times New Roman', color=None, underline=False):
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    run.underline = underline
    run.font.size = Pt(size)
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>')
    rPr.append(rFonts)
    if color:
        run.font.color.rgb = RGBColor(*color)
    return run

def add_heading_styled(doc, text, level=1, size=14, bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, color=None):
    p = doc.add_paragraph()
    p.alignment = alignment
    set_paragraph_spacing(p, before=120, after=120, line=276)
    run = add_run(p, text, bold=bold, size=size, color=color)
    if level == 1:
        run.underline = True
    return p

def add_body_text(doc, text, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, bold=False, italic=False, size=12):
    p = doc.add_paragraph()
    p.alignment = alignment
    set_paragraph_spacing(p, before=60, after=60, line=276)
    add_run(p, text, bold=bold, italic=italic, size=size)
    return p

def add_sloka(doc, sloka_text, reference="", size=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=80, after=40, line=276)
    add_run(p, sloka_text, italic=True, size=size)
    if reference:
        pr = doc.add_paragraph()
        pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        set_paragraph_spacing(pr, before=0, after=80, line=276)
        add_run(pr, reference, italic=True, size=10)
    return p

def add_bullet(doc, text, bold_prefix="", size=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=30, after=30, line=276)
    pPr = p._p.get_or_add_pPr()
    ind = parse_xml(f'<w:ind {nsdecls("w")} w:left="720" w:hanging="360"/>')
    pPr.append(ind)
    if bold_prefix:
        add_run(p, bold_prefix, bold=True, size=size)
    add_run(p, text, size=size)
    return p

def set_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>') 
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'</w:tblBorders>'
    )
    existing = tblPr.find(qn('w:tblBorders'))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(borders)

def add_grading_table(doc, title, grades):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=80, after=40, line=276)
    add_run(p, title, bold=True, size=12, underline=True)
    
    table = doc.add_table(rows=len(grades)+1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)
    
    hdr = table.rows[0].cells
    for cell in hdr:
        set_cell_shading(cell, "D9D9D9")
    hdr[0].text = "Grade"
    hdr[1].text = "Description"
    for cell in hdr:
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.bold = True
                run.font.size = Pt(11)
                run.font.name = 'Times New Roman'
    
    for i, (grade, desc) in enumerate(grades):
        row = table.rows[i+1].cells
        row[0].text = str(grade)
        row[1].text = desc
        for cell in row:
            for para in cell.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(11)
                    run.font.name = 'Times New Roman'
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    
    doc.add_paragraph()
    return table

def add_page_number(doc):
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fld_char1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
        r1 = p.add_run()
        r1._r.append(fld_char1)
        fld_code = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
        r2 = p.add_run()
        r2._r.append(fld_code)
        fld_char2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
        r3 = p.add_run()
        r3._r.append(fld_char2)

# ─────────────────────────────────────────────────────────
# MAIN DOCUMENT GENERATION
# ─────────────────────────────────────────────────────────

doc = Document()

style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(12)
style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
rPr = style.element.get_or_add_rPr()
rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>')
rPr.append(rFonts)

section = doc.sections[0]
section.page_width = Cm(21.0)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.54)
section.bottom_margin = Cm(2.54)
section.left_margin = Cm(2.54)
section.right_margin = Cm(2.54)

# ═══════════════════════════════════════════════════════════
# PAGE 1: COVER PAGE
# ═══════════════════════════════════════════════════════════

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=600, after=200, line=276)
add_run(p, '"TO ASSESS THE ROLE OF AGNI IN ETIOPATHOGENESIS OF PANDU ROGAH\n[ANAEMIA DISORDER (TM2)] ALONG WITH CBC PARAMETERS AND\nITS UPASHAYATMAK PARIKSHAN WITH "MURVADYA CHURNA"', 
        bold=True, size=14, color=(255, 0, 0))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=100, after=100, line=276)
add_run(p, 'Disease Code - SL80 (EC-5)', bold=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=200, after=100, line=360)
add_run(p, 'SYNOPSIS\n', bold=True, size=14)
add_run(p, 'FOR THE DEGREE OF AYURVEDA VACHASPATI M.D.(AY)\n', bold=True, size=12)
add_run(p, 'IN ROGA NIDANA EVUM VIKRITI VIGYAN\n', bold=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=100, after=50, line=276)
add_run(p, 'SUBMITTED AS PARTIAL FULFILLMENT', size=11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=200, after=50, line=276)
add_run(p, '[UNIVERSITY LOGO]', bold=True, size=12, color=(128, 128, 128))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=200, after=50, line=300)
add_run(p, 'SCHOLAR\n', bold=True, size=12)
add_run(p, '[YOUR NAME]\n', bold=True, size=13, color=(0, 0, 180))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=100, after=50, line=300)
add_run(p, 'UNDER SUPERVISION OF\n', bold=True, size=11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=80, after=40, line=300)
add_run(p, 'GUIDE:-\n', bold=True, size=12)
add_run(p, '[GUIDE NAME]\n', bold=True, size=12, color=(0, 0, 180))
add_run(p, '[GUIDE DESIGNATION]\n', size=11, color=(0, 0, 180))
add_run(p, '(P.G. Dept. of Roga Nidana Evum Vikriti Vigyana)', size=11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=80, after=40, line=300)
add_run(p, 'CO-GUIDE:-\n', bold=True, size=12)
add_run(p, '[CO-GUIDE 1 NAME]\n', bold=True, size=12, color=(0, 0, 180))
add_run(p, '[CO-GUIDE 1 DESIGNATION & DEPARTMENT]\n', size=11, color=(0, 0, 180))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=80, after=40, line=300)
add_run(p, 'CO-GUIDE:-\n', bold=True, size=12)
add_run(p, '[CO-GUIDE 2 NAME]\n', bold=True, size=12, color=(0, 0, 180))
add_run(p, '[CO-GUIDE 2 DESIGNATION & DEPARTMENT]\n', size=11, color=(0, 0, 180))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=200, after=50, line=300)
add_run(p, 'P.G. Department of Roga Nidana Evum Vikriti Vigyan\n', bold=True, size=11)
add_run(p, '[YOUR COLLEGE NAME]\n', bold=True, size=11, color=(0, 0, 180))
add_run(p, '[YOUR UNIVERSITY NAME]\n', bold=True, size=11, color=(0, 0, 180))

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# PAGE 2: APPLICATION LETTER
# ═══════════════════════════════════════════════════════════

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=100, after=80, line=276)
add_run(p, 'FROM:\n', bold=True, size=12)
add_run(p, '[YOUR NAME], 1st Year M.D. (Ay.)\n', bold=True, size=12)
add_run(p, 'Dept. of P.G. Studies in Roga Nidana Evum Vikriti Vigyana\n', size=11)
add_run(p, '[YOUR COLLEGE NAME]', size=11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=80, after=80, line=276)
add_run(p, 'To,\n', size=12)
add_run(p, 'The Registrar,\n', size=12)
add_run(p, '[YOUR UNIVERSITY NAME]\n', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Through proper channel,\n', size=12)
add_run(p, 'The Principal,\n', size=12)
add_run(p, '[YOUR COLLEGE NAME]', size=12)

add_body_text(doc, 'Respected Sir,')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Subject: Submission of complete proforma for the registration of subject for dissertation.', bold=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'I request you to kindly register the below-mentioned subject against my name for the submission of the dissertation to [YOUR UNIVERSITY NAME]. Title of Dissertation Herewith, as partial fulfillment of M.D. (Ay.) in Roga Nidana evum Vikriti Vigyana. Title of Dissertation: ', size=12)
add_run(p, '"To Assess the Role of Agni in Etiopathogenesis of Pandu Rogah [Anaemia Disorder (TM2)] along with CBC Parameters and its Upashayatmak Parikshan with Murvadya Churna."', bold=True, italic=True, size=12)

add_body_text(doc, 'I am enclosing the complete proforma for registration.')
add_body_text(doc, 'Thanking you.')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
set_paragraph_spacing(p, before=200, after=60, line=276)
add_run(p, 'Yours Sincerely\n\n', size=12)
add_run(p, '[YOUR NAME]', bold=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=100, after=60, line=276)
add_run(p, 'Date:\nPlace:', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=200, after=60, line=276)
add_run(p, '[YOUR UNIVERSITY NAME]', bold=True, size=14)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# PAGE 3: SYNOPSIS DETAILS FORM
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'DEPARTMENT OF ROGA NIDANA EVUM VIKRITI VIGYANA', level=1, size=14)
add_heading_styled(doc, 'SYNOPSIS', level=1, size=16)

details = [
    ("Name of Candidate", ": [YOUR NAME]"),
    ("Name of Course", ": M.D.(AY.) Roga Nidana Evum Vikriti Vigyan"),
    ("Year and month of registration", ": [MONTH, YEAR]"),
    ("Year and month of examination", ": [MONTH, YEAR]"),
    ("Title of the proposed thesis", ': "TO ASSESS THE ROLE OF AGNI IN ETIOPATHOGENESIS OF PANDU ROGAH [ANAEMIA DISORDER (TM2)] ALONG WITH CBC PARAMETERS AND ITS UPASHAYATMAK PARIKSHAN WITH MURVADYA CHURNA"\nDisease Code - SL80 (EC-5)'),
    ("Name and Designation of Supervisor", ": [GUIDE NAME]\n  [GUIDE DESIGNATION]\n  (Head of PG Department of Roga Nidana)"),
    ("Name and Designation of Co-Supervisor", ": [CO-GUIDE 1 NAME]\n  [CO-GUIDE 1 DESIGNATION & DEPARTMENT]"),
    ("Name and Designation of Co-Supervisor", ": [CO-GUIDE 2 NAME]\n  [CO-GUIDE 2 DESIGNATION & DEPARTMENT]"),
]

for label, value in details:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=60, after=60, line=300)
    add_run(p, label, bold=True, size=12)
    add_run(p, '\t' + value, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=200, after=60, line=276)
add_run(p, 'Department of Roga Nidana Evum Vikriti Vigyana\n', bold=True, size=12)
add_run(p, '[YOUR COLLEGE NAME]\n', bold=True, size=12)
add_run(p, '[YOUR UNIVERSITY NAME]', bold=True, size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# PAGE 4: INDEX
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'INDEX', level=1, size=16)

index_items = [
    ("1.", "Introduction", "1-4"),
    ("2.", "Previous Related Research Work Done", "4-5"),
    ("3.", "Need for this Research Work", "5"),
    ("4.", "Why Murvadya Churna is selected?", "5-6"),
    ("5.", "Hypothesis", "6"),
    ("6.", "Plan of Study", "6"),
    ("7.", "Material and Methods", "6-7"),
    ("", "7.1. Source of Data", ""),
    ("", "7.2. Method of collection of data", ""),
    ("", "7.3. Inclusion Criteria", ""),
    ("", "7.4. Exclusion Criteria", ""),
    ("", "7.5. Assessment Criteria", ""),
    ("8.", "Review of literature", ""),
    ("9.", "Proforma", "7-13"),
    ("10.", "Observation and Results", "13-15"),
    ("11.", "Discussion", "15-16"),
    ("12.", "Summary and Conclusion", "16"),
    ("13.", "Statistical Analysis", "16"),
    ("14.", "Departmental Collaboration", "17"),
    ("15.", "Time Limit", "17"),
    ("16.", "References", "18"),
    ("17.", "Proposed Contents of the Dissertation", "19"),
]

table = doc.add_table(rows=len(index_items)+1, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(table)

hdr = table.rows[0].cells
headers_text = ["S.No.", "TOPIC", "Page No."]
for i, txt in enumerate(headers_text):
    hdr[i].text = txt
    set_cell_shading(hdr[i], "D9D9D9")
    for para in hdr[i].paragraphs:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in para.runs:
            run.bold = True
            run.font.size = Pt(11)
            run.font.name = 'Times New Roman'

for i, (sno, topic, pgno) in enumerate(index_items):
    row = table.rows[i+1].cells
    row[0].text = sno
    row[1].text = topic
    row[2].text = pgno
    for cell in row:
        for para in cell.paragraphs:
            for run in para.runs:
                run.font.size = Pt(11)
                run.font.name = 'Times New Roman'

table.columns[0].width = Cm(1.5)
table.columns[1].width = Cm(11.0)
table.columns[2].width = Cm(2.5)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# PAGES 5-7: INTRODUCTION
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'INTRODUCTION', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Ayurveda is a science of life that deals with every aspect of "Ayu" (life span). It is not just a medical regime but a complete holistic science that covers the origin, growth and maintenance of life, dealing with the treatment of diseases through a wholesome systematic time-tested regime covering the origin, growth and maintenance of life. In Ayurveda, the majority of diseases which we are facing prevalently are the result of improper diet and various digestive patterns. Unwholesome diet, which is the key factor for the imbalance of ', size=12)
add_run(p, 'Agni', bold=True, italic=True, size=12)
add_run(p, ' (digestive fire), and its disturbance are the main causative factors for ', size=12)
add_run(p, 'Dosha', italic=True, size=12)
add_run(p, ' vitiation and subsequent disease manifestation.', size=12)

add_heading_styled(doc, 'AGNI (अग्नि)', level=2, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In Ayurveda, ', size=12)
add_run(p, 'Agni', bold=True, italic=True, size=12)
add_run(p, ' is considered the most fundamental factor governing health and disease. ', size=12)
add_run(p, 'Acharya Charaka', italic=True, size=12)
add_run(p, ' has given paramount importance to ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' by stating that the longevity, complexion, strength, health, enthusiasm, corpulence, lustre, immunity, energy, heat processes and vital breath — all depend on ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, '. When this ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' gets extinguished, the person dies; if it functions properly, the person lives a long and healthy life; if it gets vitiated, the person becomes diseased. Hence, ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' is regarded as the root cause (', size=12)
add_run(p, 'Mula', italic=True, size=12)
add_run(p, ') of all living beings.', size=12)

add_sloka(doc, 
    'आयुर्वर्णो बलं स्वास्थ्यमुत्साहोपचयौ प्रभा।\nओजस्तेजोऽग्नयः प्राणाश्चोक्ता देहाग्निहेतुकाः॥\nशान्तेऽग्नौ म्रियते, युक्ते चिरं जीवत्यनामयः।\nसरोगं चायुषा युक्तं विकृते कोपिते बलम्॥',
    '(च.चि. 15/3-4)')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The concept of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' is central to the understanding of health and disease in Ayurveda. According to classical texts, there are 13 types of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' in the human body: one ', size=12)
add_run(p, 'Jatharagni', italic=True, size=12)
add_run(p, ' (the primary digestive fire in the gastrointestinal tract), five ', size=12)
add_run(p, 'Bhutagni', italic=True, size=12)
add_run(p, ' (elemental fires responsible for the transformation of the five elements in food), and seven ', size=12)
add_run(p, 'Dhatvagni', italic=True, size=12)
add_run(p, ' (tissue-level metabolic fires responsible for the nourishment and transformation of ', size=12)
add_run(p, 'Dhatus', italic=True, size=12)
add_run(p, '). Among these, ', size=12)
add_run(p, 'Jatharagni', italic=True, size=12)
add_run(p, ' is considered the most important, as all other ', size=12)
add_run(p, 'Agnis', italic=True, size=12)
add_run(p, ' depend upon it.', size=12)

add_sloka(doc, 
    'तत्र सर्वाग्नीनां जठराग्निः श्रेष्ठः। तस्य हि बलवृद्धिक्षयैः\nबलवृद्धिक्षया अपरेषामग्नीनां भवन्ति॥',
    '(च.चि. 15/39-40)')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'When the four types of food enriched with ', size=12)
add_run(p, 'Shada Rasa', italic=True, size=12)
add_run(p, ' (six tastes), devoid of ', size=12)
add_run(p, 'Virudha Ahara', italic=True, size=12)
add_run(p, ' (mutually contradictory food), and many other qualities are ingested, it is converted into micro-fine essence with the help of ', size=12)
add_run(p, 'Jatharagni', italic=True, size=12)
add_run(p, '. After proper digestion, this essence is termed ', size=12)
add_run(p, 'Ahara Rasa', italic=True, size=12)
add_run(p, ' which undergoes further transformation of ', size=12)
add_run(p, 'Rasa Dhatu', italic=True, size=12)
add_run(p, ' and subsequently ', size=12)
add_run(p, 'Rakta Dhatu', italic=True, size=12)
add_run(p, ' (blood tissue) through the sequential ', size=12)
add_run(p, 'Dhatuposhan Krama', italic=True, size=12)
add_run(p, '. Any impairment at any level of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' directly impacts the formation and quality of these tissues, giving rise to various diseases.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'According to ', size=12)
add_run(p, 'Acharya Vagbhata', italic=True, size=12)
add_run(p, ', the equilibrium of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' is the root cause of all diseases. Proper maintenance of ', size=12)
add_run(p, 'Doshas', italic=True, size=12)
add_run(p, ' helps a person to live a long life free of all types of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, '-dependent diseases and the disturbance gives rise to various diseases. The equilibrium of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' is the root cause of all diseases:',size=12)

add_sloka(doc, 
    'रोगाः सर्वेऽपि मन्दाग्नौ सुमन्दाग्निश्च लङ्घनात्।\nतस्मात् तं कारणं ज्ञात्वा सर्वरोगानपोहति॥',
    '(अ.ह.नि. 12/1)')

# PANDU ROGA Section
add_heading_styled(doc, 'PANDU ROGA (पाण्डु रोग)', level=2, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In Ayurvedic classics, the description of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' (पाण्डु रोग) is available in three forms: i.e. ', size=12)
add_run(p, 'Pandu', italic=True, size=12)
add_run(p, ' as a symptom, ', size=12)
add_run(p, 'Pandu', italic=True, size=12)
add_run(p, ' as a complication, and ', size=12)
add_run(p, 'Pandu', italic=True, size=12)
add_run(p, ' as a type of certain diseases. Here we are focusing on ', size=12)
add_run(p, 'Pandu', italic=True, size=12)
add_run(p, ' as a separate disease entity. It is a disease of ', size=12)
add_run(p, 'Rasa-Raktavaha Srotas', italic=True, size=12)
add_run(p, ' and is a ', size=12)
add_run(p, 'Pitta Pradhana Tridoshaja Vyadhi', italic=True, size=12)
add_run(p, ' (Pitta-predominant Tridoshic disease). The word "', size=12)
add_run(p, 'Pandu', italic=True, size=12)
add_run(p, '" literally denotes a colour which is a mixture of white and yellow, resembling the colour of the ', size=12)
add_run(p, 'Ketaki Pushpa', italic=True, size=12)
add_run(p, ' (Pandanus flower). ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' is classified as a ', size=12)
add_run(p, 'Varnopalakshita Roga', italic=True, size=12)
add_run(p, ' — a disease characterized by the change in colour of the body.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Acharya Charaka', italic=True, size=12)
add_run(p, ' has described ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' in detail in ', size=12)
add_run(p, 'Chikitsa Sthana', italic=True, size=12)
add_run(p, ', Chapter 16. According to this classical text, ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' is classified into five types:', size=12)

add_sloka(doc, 
    'पाण्डुरोगाः स्मृताः पञ्च वातपित्तकफैस्त्रयः।\nचतुर्थः सन्निपातेन पञ्चमो भक्षणान्मृदः॥',
    '(च.चि. 16/3)')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'These five types are: (1) ', size=12)
add_run(p, 'Vataja Pandu', italic=True, size=12)
add_run(p, ', (2) ', size=12)
add_run(p, 'Pittaja Pandu', italic=True, size=12)
add_run(p, ', (3) ', size=12)
add_run(p, 'Kaphaja Pandu', italic=True, size=12)
add_run(p, ', (4) ', size=12)
add_run(p, 'Sannipataja Pandu', italic=True, size=12)
add_run(p, ', and (5) ', size=12)
add_run(p, 'Mrittikabhakshana Janya Pandu', italic=True, size=12)
add_run(p, '. Among these, ', size=12)
add_run(p, 'Pitta Pradhana', italic=True, size=12)
add_run(p, ' aggravation is the common pathological factor in all types.', size=12)

# Samprapti
add_heading_styled(doc, 'Samprapti (Etiopathogenesis)', level=2, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The general etiopathogenesis of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' as described by ', size=12)
add_run(p, 'Acharya Charaka', italic=True, size=12)
add_run(p, ' begins with the aggravation of ', size=12)
add_run(p, 'Pitta Dosha', italic=True, size=12)
add_run(p, ' due to improper dietary habits and lifestyle factors. The causative factors include:', size=12)

add_sloka(doc,
    'क्षाराम्ललवणात्युष्णविरुद्धासात्म्यभोजनात्।\nनिष्पावमाषपिण्याकतिलतैलनिषेवणात्॥\nविदग्धेऽन्ने दिवास्वप्नाद्व्यायामान्मैथुनात्तथा।\nप्रतिकर्मर्तुवैषम्याद्वेगानां च विधारणात्॥\nकामचिन्ताभयक्रोधशोकोपहतचेतसः।\nसमुदीर्णं यदा पित्तं हृदये समवस्थितम्॥',
    '(च.चि. 16/7-9)')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The aggravated ', size=12)
add_run(p, 'Pitta', italic=True, size=12)
add_run(p, ', forcefully propelled by ', size=12)
add_run(p, 'Vata', italic=True, size=12)
add_run(p, ', enters the ten ', size=12)
add_run(p, 'Dhamanis', italic=True, size=12)
add_run(p, ' (vessels) attached to the heart and circulates throughout the entire body. Being located between the skin and muscle tissue, this aggravated ', size=12)
add_run(p, 'Pitta', italic=True, size=12)
add_run(p, ' vitiates ', size=12)
add_run(p, 'Kapha, Vayu, Asruk', italic=True, size=12)
add_run(p, ' (blood), skin and muscles, resulting in various skin discolorations — ', size=12)
add_run(p, 'Pandu', italic=True, size=12)
add_run(p, ' (pale yellow), ', size=12)
add_run(p, 'Haridra', italic=True, size=12)
add_run(p, ' (yellow) and ', size=12)
add_run(p, 'Harita', italic=True, size=12)
add_run(p, ' (green). This condition is called ', size=12)
add_run(p, 'Pandu Roga', bold=True, italic=True, size=12)
add_run(p, '.', size=12)

# Samprapti Ghatakas
add_heading_styled(doc, 'Samprapti Ghatakas (Pathological Components)', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

samprapti_data = [
    ("Dosha", "Pitta Pradhana Tridosha (Pachaka Pitta, Ranjaka Pitta primarily)"),
    ("Dushya", "Rasa, Rakta, Mamsa, Meda, Twak"),
    ("Agni", "Jatharagni Mandya, Dhatvagni Mandya (especially Rasadhatvagni and Raktadhatvagni)"),
    ("Ama", "Jatharagni-janya Ama and Dhatvagni-janya Ama"),
    ("Srotas", "Rasavaha, Raktavaha, Annavaha"),
    ("Sroto Dushti Prakara", "Sanga (obstruction)"),
    ("Udbhava Sthana", "Amashaya and Pakvashaya"),
    ("Sanchara Sthana", "Dasha Dhamani (connected to Hridaya), Sarva Shareera"),
    ("Adhisthana", "Twak-Mamsa Antarala (between skin and muscle)"),
    ("Vyakti Sthana", "Twak (Skin), Nakha (Nails), Netra (Eyes)"),
    ("Rogamarga", "Madhyama and Bahya"),
    ("Swabhava", "Chirakari (chronic)"),
]

table = doc.add_table(rows=len(samprapti_data)+1, cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(table)
hdr = table.rows[0].cells
hdr[0].text = "Samprapti Ghataka"
hdr[1].text = "Description"
for cell in hdr:
    set_cell_shading(cell, "D9D9D9")
    for para in cell.paragraphs:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in para.runs:
            run.bold = True
            run.font.size = Pt(11)
            run.font.name = 'Times New Roman'

for i, (ghataka, desc) in enumerate(samprapti_data):
    row = table.rows[i+1].cells
    row[0].text = ghataka
    row[1].text = desc
    for cell in row:
        for para in cell.paragraphs:
            for run in para.runs:
                run.font.size = Pt(11)
                run.font.name = 'Times New Roman'
    for para in row[0].paragraphs:
        for run in para.runs:
            run.bold = True

table.columns[0].width = Cm(4.0)
table.columns[1].width = Cm(12.0)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=80, after=60, line=276)
add_run(p, 'The general symptoms of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' include:', size=12)

add_sloka(doc,
    'सम्भूतेऽस्मिन् भवेत् सर्वः कर्णक्ष्वेडी हतानलः।\nदुर्बलः सदनोऽन्नद्विट् श्रमभ्रमनिपीडितः॥\nगात्रशूलज्वरश्वासगौरवारुचिमान्नरः।\nमृदितैरिव गात्रैश्च पीडितोन्मथितैरिव॥\nशूनाक्षिकूटो हरितः शीर्णलोमा हतप्रभः।\nकोपनः शिशिरद्वेषी निद्रालुः ष्ठीवनोऽल्पवाक्॥\nपिण्डिकोद्वेष्टकट्यूरुपादरुक्सदनानि च।',
    '(च.चि. 16/13-16)')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The general symptoms include tinnitus (', size=12)
add_run(p, 'Karna Kshveda', italic=True, size=12)
add_run(p, '), suppression of digestive power (', size=12)
add_run(p, 'Hatanala', italic=True, size=12)
add_run(p, '), weakness (', size=12)
add_run(p, 'Daurbalya', italic=True, size=12)
add_run(p, '), repugnance against food (', size=12)
add_run(p, 'Anna-Dweshta', italic=True, size=12)
add_run(p, '), fatigue (', size=12)
add_run(p, 'Shrama', italic=True, size=12)
add_run(p, '), giddiness (', size=12)
add_run(p, 'Bhrama', italic=True, size=12)
add_run(p, '), body ache (', size=12)
add_run(p, 'Gatra-Shoola', italic=True, size=12)
add_run(p, '), fever (', size=12)
add_run(p, 'Jwara', italic=True, size=12)
add_run(p, '), breathlessness (', size=12)
add_run(p, 'Shwasa', italic=True, size=12)
add_run(p, '), heaviness (', size=12)
add_run(p, 'Gaurava', italic=True, size=12)
add_run(p, '), anorexia (', size=12)
add_run(p, 'Aruchi', italic=True, size=12)
add_run(p, '), peri-orbital swelling, greenish complexion, hair fall, calf-cramps (', size=12)
add_run(p, 'Pindikodweshtan', italic=True, size=12)
add_run(p, '), pain and weakness in the lumbar region, thighs and feet.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In the context of ', size=12)
add_run(p, 'Sushruta Samhita', italic=True, size=12)
add_run(p, ', ', size=12)
add_run(p, 'Acharya Sushruta', italic=True, size=12)
add_run(p, ' has also described ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' in ', size=12)
add_run(p, 'Uttara Tantra', italic=True, size=12)
add_run(p, ' Chapter 44 (',  size=12)
add_run(p, 'Pandu Roga Pratishedha', italic=True, size=12)
add_run(p, '). ', size=12)
add_run(p, 'Sushruta', italic=True, size=12)
add_run(p, ' has considered ', size=12)
add_run(p, 'Sthapana', italic=True, size=12)
add_run(p, ' (', size=12)
add_run(p, 'Sadana', italic=True, size=12)
add_run(p, ') as the main constituent of the body, mentioned for its proper maintenance and should be preserved with the greatest care.', size=12)

# ROLE OF AGNI IN PANDU
add_heading_styled(doc, 'Role of Agni in Etiopathogenesis of Pandu Roga', level=2, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The role of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' in the etiopathogenesis of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' is pivotal and multi-layered. The disease process begins with ', size=12)
add_run(p, 'Agni Mandya', italic=True, size=12)
add_run(p, ' (impaired digestive fire) which leads to formation of ', size=12)
add_run(p, 'Ama', italic=True, size=12)
add_run(p, ' (metabolic toxins). This ', size=12)
add_run(p, 'Ama', italic=True, size=12)
add_run(p, ' obstructs the ', size=12)
add_run(p, 'Srotas', italic=True, size=12)
add_run(p, ' (channels of circulation) and impairs the sequential process of ', size=12)
add_run(p, 'Dhatuposhan Krama', italic=True, size=12)
add_run(p, ' (tissue nourishment). When ', size=12)
add_run(p, 'Jatharagni', italic=True, size=12)
add_run(p, ' is weakened, the ', size=12)
add_run(p, 'Rasa Dhatu', italic=True, size=12)
add_run(p, ' formation becomes defective. Consequently, the ', size=12)
add_run(p, 'Rasadhatvagni', italic=True, size=12)
add_run(p, ' and ', size=12)
add_run(p, 'Raktadhatvagni', italic=True, size=12)
add_run(p, ' are also impaired, leading to deficient ', size=12)
add_run(p, 'Rakta Dhatu', italic=True, size=12)
add_run(p, ' (blood tissue) formation — the hallmark of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, '. This can be represented as a ', size=12)
add_run(p, 'Samprapti Chakra', italic=True, size=12)
add_run(p, ':', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=80, after=80, line=300)
add_run(p, 'Nidana Sevana (Aharaja, Viharaja, Manasika)\n↓\nAgni Mandya (Jatharagni Dushti)\n↓\nAma Utpatti\n↓\nSroto-Avarodha (Rasavaha & Raktavaha Srotas)\n↓\nRasa Dhatu Dushti\n↓\nRaktadhatvagni Mandya\n↓\nRakta Dhatu Kshaya (Alpa Rakta)\n↓\nOjokshaya → Varna-Bala-Sneha Kshaya\n↓\nPANDU ROGA', 
        bold=True, size=11)

# ANEMIA - MODERN PERSPECTIVE
add_heading_styled(doc, 'ANAEMIA (Modern Perspective)', level=2, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In modern science, ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' closely resembles Anaemia. It is ignored in most developing countries even though it is one of the most prevalent public health problems and has serious consequences. Anaemia is a condition in which the number of red blood cells or the haemoglobin concentration within them is lower than normal. Haemoglobin is needed to carry oxygen and if you have too few red blood cells or not enough haemoglobin, there will be a decreased capacity of the blood to carry oxygen to the body tissues (WHO). This results in symptoms such as fatigue, weakness, dizziness and shortness of breath, among others.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'According to the latest data from the ', size=12)
add_run(p, 'National Family Health Survey (NFHS-5, 2019-21)', bold=True, size=12)
add_run(p, ', the prevalence of anaemia in India remains alarmingly high: ', size=12)
add_run(p, '57% of women aged 15-49 years', bold=True, size=12)
add_run(p, ' are anaemic (increased from 53% in NFHS-4), approximately ', size=12)
add_run(p, '67% of children under 5 years', bold=True, size=12)
add_run(p, ', and about ', size=12)
add_run(p, '25% of men aged 15-49 years', bold=True, size=12)
add_run(p, '. Globally, anaemia affects approximately ', size=12)
add_run(p, '1.62 billion people (24.8% of world population)', bold=True, size=12)
add_run(p, ' according to WHO. Iron Deficiency Anaemia (IDA) accounts for approximately 75% of all anaemia cases.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Common factors for developing anaemia include iron deficiency, vitamin B12 deficiency, folate deficiency, certain medicines, pregnancy, blood loss, chronic diseases and problems with bone marrow. WHO estimates that 42% of children less than 5 years of age and 40% of pregnant women worldwide are anaemic. To tackle Anaemia, the Government of India is aiming for cost-effective interventions, stepping forward to bring down the increasing prevalence of Anaemia sufferers with the help of various interventions and by initiating various programmes for all age groups.', size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# PREVIOUS RELATED RESEARCH WORK DONE
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'PREVIOUS RELATED RESEARCH WORK DONE', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

research_works = [
    "1. Khan S. et al. (2023): \"Study the efficacy of Murvadya Choorna Vati in Pandu Vyadhi with special reference to Iron Deficiency Anaemia\" — Published in Journal of Ayurveda and Integrated Medical Sciences (JAIMS). The study demonstrated significant improvement in both subjective symptoms and objective haematological parameters (Hb%, RBC count) in patients of Pandu Roga treated with Murvadya Choorna Vati.",
    
    "2. Comparative Clinical Trial (2023): A peer-reviewed study published in Ayurline (July-September 2023) compared Murvadya Churna with Lauha Bhasma against Navayas Churna in treating Pandu Roga (IDA) in 60 patients over a 30-day treatment period. Both groups showed significant improvement in subjective and objective parameters.",
    
    "3. CTRI Registered Trial (CTRI/2020/12/029818): A Phase 2 clinical trial titled \"Management of Anaemia with Ayurvedic Medicine\" comparing Murvadya Churna with Lauha Bhasma and Navayas Churna for Iron Deficiency Anaemia. Outcome measures included symptom relief and increases in Hb, MCV, MCHC, MCH, and serum ferritin.",
    
    "4. Urvi Dave (2007): An Etiopathological study of Pandu and Dhatu-pravicharana w.s.r. to Iron Deficiency Anaemia and its management with Punarnava Mandura — I.P.G.T. & R.A., Jamnagar.",
    
    "5. Mandar PK: A comparative pharmaco-pharmaceutical study of Lauha Bhasma and Navayasa Lauha and their effect in Pandu Roga w.s.r. to Iron Deficiency Anaemia — Gujrat Ayurved University, 2005.",
    
    "6. Dr. Ashwini: A clinical study on the effect of Vidangadi Lauha and Punarnava Mandura in the management of Pandu w.s.r. to Iron Deficiency Anaemia — Ayurvedic medical college, Davangeri, 2005.",
    
    "7. Saraswja Nisha (2012): A comparative study of Vidangadi Lauha and Navayasa Lauha in the management of Pandu w.s.r. to Iron Deficiency Anaemia.",
    
    "8. Gupta Nripendra (2013): Clinical study to evaluate the effect of Gomansi herbal and Navayasa Churna in the management of Pandu (Anaemia).",
    
    "9. Madhu Agrawal (2011): Role of Darvyadi Lauha in Pandu Roga w.s.r. to Iron Deficiency Anaemia, clinical study on the effect of Vrishana Karma and Darvyadi Lauha.",
    
    "10. Dr. Sima Singh: An Ayurvedic medical journal evaluation of Hb Percentage problems of Pandu Roga w.s.r. to Iron Deficiency Anaemia — Vishwabharati University, Varanasi, 2018.",
]

for work in research_works:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=40, after=40, line=276)
    add_run(p, work, size=11)

# ═══════════════════════════════════════════════════════════
# NEED FOR THIS RESEARCH WORK
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'NEED FOR THIS RESEARCH WORK', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' is a disease of ', size=12)
add_run(p, 'Rasavaha Srotas', italic=True, size=12)
add_run(p, ', and maintenance of ', size=12)
add_run(p, 'Rasa Dhatu', italic=True, size=12)
add_run(p, ' is also a function of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, '. Anaemia, which is a serious global public health problem, can be correlated with ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' at present time. Many medications are available in modern science to treat anaemia, yet the Ayurvedic approach offers a holistic alternative primarily involved in the maintenance of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' and correcting the root cause. Moreover, the various medications used in modern science have several side-effects including gastrointestinal issues, nausea, diarrhoea, and other gastro-intestinal manifestations. Hence, there is a necessity of a single herbal remedy that is affordable for the efficient management of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' with correction of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, '.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Though several studies have been conducted on various formulations for ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' (like ', size=12)
add_run(p, 'Darvyadi Lauha, Punarnava Mandura, Navayasa Churna', italic=True, size=12)
add_run(p, '), there remains a significant research gap in specifically assessing the ', size=12)
add_run(p, 'role of Agni', bold=True, size=12)
add_run(p, ' as a pathogenic factor in ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' along with comprehensive ', size=12)
add_run(p, 'CBC Parameters', bold=True, size=12)
add_run(p, ' and the ', size=12)
add_run(p, 'Upashayatmak Parikshan', bold=True, size=12)
add_run(p, ' (therapeutic test) with ', size=12)
add_run(p, 'Murvadya Churna', bold=True, italic=True, size=12)
add_run(p, '. So for this, in the present study, an attempt will be made to see the role of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' in etiopathogenesis of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' and the ', size=12)
add_run(p, 'Upashayatmaka', italic=True, size=12)
add_run(p, ' effect of ', size=12)
add_run(p, 'Murvadya Churna', italic=True, size=12)
add_run(p, ', which is accessible to the common man easily and is readily affordable.', size=12)

# ═══════════════════════════════════════════════════════════
# WHY MURVADYA CHURNA IS SELECTED
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'WHY MURVADYA CHURNA IS SELECTED', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In Ayurvedic texts, there are many formulations described by ', size=12)
add_run(p, 'Acharyas', italic=True, size=12)
add_run(p, '; among them ', size=12)
add_run(p, 'Murvadya Churna', bold=True, italic=True, size=12)
add_run(p, ' is selected for the present study. It is described in ', size=12)
add_run(p, 'Gada Nigraha', bold=True, italic=True, size=12)
add_run(p, ' in the context of ', size=12)
add_run(p, 'Pandu Chikitsa', italic=True, size=12)
add_run(p, '. It contains ', size=12)
add_run(p, 'Murva', italic=True, size=12)
add_run(p, ' (Marsdenia tenacissima), ', size=12)
add_run(p, 'Bala', italic=True, size=12)
add_run(p, ' (Sida cordifolia), and ', size=12)
add_run(p, 'Chitrak', italic=True, size=12)
add_run(p, ' (Plumbago zeylanica) in equal parts.', size=12)

add_sloka(doc,
    'मूर्वा बला चित्रकमूलमेतत् चूर्णं समांशं मधुना प्रलिप्तम्।\nपाण्डुप्रमेहज्वरकासशोफशूलप्रशान्त्यै च हितं वदन्ति॥',
    '(गद निग्रह, पाण्डु चिकित्सा)')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The majority of drugs in ', size=12)
add_run(p, 'Murvadya Churna', italic=True, size=12)
add_run(p, ' possess ', size=12)
add_run(p, 'Deepana', italic=True, size=12)
add_run(p, ' (appetizer), ', size=12)
add_run(p, 'Pachana', italic=True, size=12)
add_run(p, ' (digestive), and ', size=12)
add_run(p, 'Rasayana', italic=True, size=12)
add_run(p, ' (rejuvenative) properties. As we know ', size=12)
add_run(p, 'Agni Mandya', italic=True, size=12)
add_run(p, ' (impaired digestion) and ', size=12)
add_run(p, 'Ama', italic=True, size=12)
add_run(p, ' formation are the fundamental pathogenic factors in ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ', ', size=12)
add_run(p, 'Murvadya Churna', italic=True, size=12)
add_run(p, ' with its ', size=12)
add_run(p, 'Deepana-Pachana', italic=True, size=12)
add_run(p, ' properties directly addresses this root cause by correcting ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, '. The ', size=12)
add_run(p, 'Rasayana', italic=True, size=12)
add_run(p, ' property ensures proper ', size=12)
add_run(p, 'Dhatu Poshana', italic=True, size=12)
add_run(p, ' (tissue nourishment). ', size=12)
add_run(p, 'Chitrak', italic=True, size=12)
add_run(p, ' is one of the best ', size=12)
add_run(p, 'Agni-vardhaka', italic=True, size=12)
add_run(p, ' (digestive fire enhancer) drugs described in Ayurveda. ', size=12)
add_run(p, 'Murva', italic=True, size=12)
add_run(p, ' acts as a blood purifier with detoxifying properties. ', size=12)
add_run(p, 'Bala', italic=True, size=12)
add_run(p, ' provides strength (', size=12)
add_run(p, 'Balya', italic=True, size=12)
add_run(p, ') and acts as ', size=12)
add_run(p, 'Rasayana', italic=True, size=12)
add_run(p, '. Thus, these drugs collectively will work on the ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' system and will correct all the diseases happening in the human body and will keep all three ', size=12)
add_run(p, 'Doshas', italic=True, size=12)
add_run(p, ' in equilibrium. Moreover, ', size=12)
add_run(p, 'Murvadya Churna', italic=True, size=12)
add_run(p, ' is easy to prepare, cost-effective, and can be easily administered orally — making it suitable for widespread use.', size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# AIMS AND OBJECTIVES
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'AIMS AND OBJECTIVES OF STUDY', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

objectives = [
    'To assess the role of Agni in the etiopathogenesis of Pandu Roga.',
    'To evaluate the Upashayatmaka Parikshana of Pandu Roga with Murvadya Churna.',
    'To study the clinical evaluation of aetiology, types, signs, and symptoms in relation to Murvadya Churna in Pandu Roga.',
    'To assess the effect of Murvadya Churna on CBC Parameters (Hb%, RBC Count, PCV, MCV, MCH, MCHC) in patients of Pandu Roga.',
]

for obj in objectives:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=40, after=40, line=276)
    pPr = p._p.get_or_add_pPr()
    ind = parse_xml(f'<w:ind {nsdecls("w")} w:left="720" w:hanging="360"/>')
    pPr.append(ind)
    add_run(p, '• ', bold=True, size=12)
    add_run(p, obj, size=12)

# HYPOTHESIS
add_heading_styled(doc, 'HYPOTHESIS', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=80, after=40, line=276)
add_run(p, 'NULL HYPOTHESIS (H', bold=True, size=12)
add_run(p, '0', bold=True, size=8)
add_run(p, '):-', bold=True, size=12)

add_body_text(doc, 'An assessment of Role of Agni in Pandu Roga and its Upashayatmaka Parikshana with Murvadya Churna — there is no significant role of Agni in the pathogenesis of Pandu Roga, and Murvadya Churna has no significant effect on Pandu Roga.')

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=80, after=40, line=276)
add_run(p, 'ALTERNATE HYPOTHESIS (H', bold=True, size=12)
add_run(p, 'a', bold=True, size=8)
add_run(p, '):-', bold=True, size=12)

add_body_text(doc, 'There is a significant role of Agni in the pathogenesis of Pandu Roga and Murvadya Churna has a significant effect on Pandu Roga.')

# PLAN OF STUDY
add_heading_styled(doc, 'PLAN OF STUDY:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

plan_items = [
    '➢ Literary review',
    '➢ Clinical study',
    '➢ Observation and results',
    '➢ Discussion',
    '➢ Summary and conclusion',
]
for item in plan_items:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=30, after=30, line=276)
    add_run(p, item, size=12)

# LITERARY REVIEW
add_heading_styled(doc, 'LITERARY REVIEW:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In this literary review, the Ayurvedic concepts will be explained based on several ', size=12)
add_run(p, 'Samhitas', italic=True, size=12)
add_run(p, ' (classical texts). Further modern concepts will be introduced in the study as mentioned in the textbooks of pathology, medicine, research articles and other study sources.', size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# CLINICAL STUDY / MATERIAL AND METHODS
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'CLINICAL STUDY', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_heading_styled(doc, 'MATERIAL AND METHODS:', level=1, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

add_heading_styled(doc, 'SOURCE OF DATA:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In this study patients of the department will be registered from OPD and IPD of Roga Nidana Evum Vikriti Vigyana and other departments of [YOUR COLLEGE NAME]. The collection of the primary data will be sustained by laboratory findings.', size=12)

add_heading_styled(doc, 'METHOD OF COLLECTION OF DATA:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'A total of 60 patients will be selected irrespective of their sex, occupation, religion, caste etc. suffering the signs and symptoms of ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, ' (Anaemia), and a special proforma will be made with details of history taking and physical signs and symptoms as mentioned in our classics and allied science. The patient will be analyzed and selected accordingly.', size=12)

add_heading_styled(doc, 'INCLUSION CRITERIA:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

inclusion = [
    'Patients with the signs and symptoms of Pandu Roga (Anaemia).',
    'Patients of age group between 16-70 Yrs.',
    'Patients will be selected irrespective of their sex, occupation, religion, caste etc.',
    'Blood sample having Hb 6.5 gm% to 11 gm%.',
    'Patients having a low level of RBC count, PCV, MCV, MCH, MCHC.',
    'Marital status — Married and unmarried both.',
]

for i, item in enumerate(inclusion):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=30, after=30, line=276)
    add_run(p, f'{i+1}. ', bold=True, size=12)
    add_run(p, item, size=12)

add_heading_styled(doc, 'EXCLUSION CRITERIA:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

exclusion = [
    'Patients below 16 years and above 70 years.',
    'Blood sample having Hb % less than 6.5 gm%.',
    'Any haemorrhagic disorder or hereditary condition like Thalassemia, Sickle cell anaemia, Leukaemia, Aplastic anaemia, anaemia due to bleeding piles, Menorrhagia etc.',
    'Patient having any other major complicated disease like Cardiac disease, Leukaemia, Chronic renal disease etc.',
    'Patients having congenital anomaly.',
    'Mentally Retarded and psychologically ill person.',
    'Pregnant woman.',
]

for i, item in enumerate(exclusion):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=30, after=30, line=276)
    add_run(p, f'{i+1}. ', bold=True, size=12)
    add_run(p, item, size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# ASSESSMENT CRITERIA
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'ASSESSMENT CRITERIA:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Assessment of the patient was done on the basis of the following aspects:-', size=12)

add_heading_styled(doc, '1. ETIOLOGICAL FACTORS:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)
add_body_text(doc, 'On the basis of etiological factors at the time of admission-')
add_heading_styled(doc, 'According To Ayurveda', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER)

# Etiological factors table
etio_categories = [
    ("AHARAJA NIDAN:-", [
        "Viruddha Ahara, Asatmya Bhojana",
        "Excessive intake of alkaline, sour, saline, hot, Nishpava, Masha, Pinyaka & Tila Taila",
        "Mrid Bhakshana",
    ]),
    ("VIHARAJA NIDAN:-", [
        "Atiyogama (excessive exercise)",
        "Divaswapna (day sleep)",
        "Mrid Bhakshana",
    ]),
    ("MANSIK NIDAN:-", [
        "Kama, Chinta, Bhaya, Krodha, Shoka",
    ]),
]

for cat_name, items in etio_categories:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=60, after=30, line=276)
    add_run(p, cat_name, bold=True, size=11)
    for item in items:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p, before=20, after=20, line=276)
        pPr = p._p.get_or_add_pPr()
        ind = parse_xml(f'<w:ind {nsdecls("w")} w:left="720"/>')
        pPr.append(ind)
        add_run(p, '. ' + item, size=11)

# SUBJECTIVE CRITERIA
add_heading_styled(doc, '2. SUBJECTIVE CRITERIA:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)
add_heading_styled(doc, 'ON THE BASIS OF SIGNS AND SYMPTOMS:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

# 1. PANDUTA
add_grading_table(doc, '1. PANDUTA (SKIN COLOUR / PALLOR):-', [
    (0, 'No pallor — Normal skin colour, conjunctiva and tongue of normal colour'),
    (1, 'Mild pallor present in Pandusthana (skin), Nakha (nail) and Hastapadatala'),
    (2, 'Moderate pallor — Present in skin, conjunctiva and tongue'),
    (3, 'Severe pallor — Present in all parts, Panduta present all over body'),
    (4, 'Very severe — Panduta present in all parts along with Haridra/Harita Varna'),
])

# 2. DAURBALYA
add_grading_table(doc, '2. DAURBALYA (GENERAL WEAKNESS):-', [
    (0, 'No daurbalya'),
    (1, 'Not able to perform strenuous activity'),
    (2, 'Can perform moderate activity only; can not perform heavy work'),
    (3, 'Can perform only mild activity without difficulty'),
    (4, 'Not able to perform even routine work'),
])

# 3. RUKSHATA
add_grading_table(doc, '3. RUKSHATA (DRYNESS):-', [
    (0, 'No line on scratching with nail'),
    (1, 'Faint line on scratching by nail'),
    (2, 'Lining even without scratching by nail; dryness of skin'),
    (3, 'Excessive Rukshata; skin fissures and cracks come'),
    (4, 'Dryness everywhere; fissures and cracks visible prominently'),
])

# 4. PINDIKODWESHTAN
add_grading_table(doc, '4. PINDIKODWESHTAN (LEG CRAMPS):-', [
    (0, 'Absent'),
    (1, 'Occurs only during heavy work like exercise, running, climbing upstairs'),
    (2, 'Occurs during normal work; light walking; life routine; frequently'),
    (3, 'Occurs even during the sleeping condition; at rest; after the first step'),
])

# 5. ARUCHI
add_grading_table(doc, '5. ARUCHI (ANOREXIA):-', [
    (0, 'Not present'),
    (1, 'Desire for food present but reduced; can eat when food is offered'),
    (2, 'After effort, feels hatred towards food; loss of desire for food'),
    (3, 'Absence of desire for food; not eating even after persuading'),
    (4, 'Absolute loss of desire; nausea and vomiting condition'),
])

# 6. NIDRALUTA
add_grading_table(doc, '6. NIDRALUTA (EXCESSIVE SLEEP / DROWSINESS):-', [
    (0, 'Normal'),
    (1, 'Sleep upto 8 to 10 hrs. per day'),
    (2, 'Sleep more than 10 hrs. day with Tandra'),
    (3, 'Sleep more than 10 hrs. day with Tandra and Klama and Jwarhba'),
])

# 7. GAURAVA
add_grading_table(doc, '7. GAURAVA (HEAVINESS):-', [
    (0, 'No heaviness of body'),
    (1, 'Occasionally feeling of heaviness; for sometimes in hands and feet'),
    (2, 'A feeling of heaviness; sometimes in hands and feet affecting activities of daily living'),
    (3, 'A constant numbness in the body; heaviness for most part of the day'),
])

# 8. SHWASA
add_grading_table(doc, '8. SHWASA (BREATHLESSNESS):-', [
    (0, 'No breathlessness'),
    (1, 'Pain 1 to 2 times / week'),
    (2, 'Pain 3 to 5 times / week'),
    (3, 'Pain more than 5 times / week'),
    (4, 'Continuous breathing difficulty'),
])

# 9. HRIDRAVA
add_grading_table(doc, '9. HRIDRAVA (PALPITATION):-', [
    (0, 'Normal rate of palpitation'),
    (1, 'Occasional increased palpitation rate, subsides after resting'),
    (2, 'Continuous mild sensation of rapid heartbeats'),
    (3, 'Continuous rapid palpitations; palpitation remains throughout the day'),
    (4, 'Severe uncontrollable palpitations even at rest; limiting activities'),
])

# 10. BHRAMA
add_grading_table(doc, '10. BHRAMA (GIDDINESS / VERTIGO):-', [
    (0, 'Normal'),
    (1, 'Gets angry only for reasonable cause'),
    (2, 'Feeling dizzy while changes in body posture'),
    (3, 'Uncontrollable severe vertigo even while resting'),
])

# 11. TRISHNA
add_grading_table(doc, '11. TRISHNA (THIRST):-', [
    (0, 'Normal'),
    (1, 'Frequently feeling of thirsty but associated with a normal amount of liquids'),
    (2, 'Satisfactory quenched after increased intake of fluids but no weakening'),
    (3, 'Not quenched even after heavy intake of fluids; with irregular drinking pattern'),
])

# 12. JWARA
add_grading_table(doc, '12. JWARA (FEVER):-', [
    (0, 'No fever'),
    (1, 'Sometime feeling of feverishness; < 3 times a day'),
    (2, 'Frequency of rising fever/ Bhrama > 3 times a day'),
    (3, 'Continuous rising of body temperature; head changes of posture causes the severe problems'),
])

# 13. SHRAMA
add_grading_table(doc, '13. SHRAMA / SADANA (FATIGUE):-', [
    (0, 'No fatigue'),
    (1, 'Mild fatigue in doing routine work'),
    (2, 'Moderate fatigue in doing routine work'),
    (3, 'Excessive fatigue even in doing little work'),
    (4, 'Excessive fatigue even at rest; bedridden'),
])

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# ASSESSMENT OF AGNI BALA
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'ON THE BASIS OF AGNI BALA:-', level=1, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

# I. JARANA SHAKTI
add_grading_table(doc, 'I. JARANA SHAKTI (DIGESTIVE CAPACITY):-', [
    (0, 'No fatigue; digests food normally within 3-4 hours'),
    (1, 'Mild fatigue in doing routine work; digests food in 4-6 hours'),
    (2, 'Moderate fatigue in doing routine work; digests food in 6-8 hours'),
    (3, 'Excessive fatigue in doing routine work; digests food in 8-12 hours'),
    (4, 'Excessive fatigue even in doing little work; takes more than 12 hours'),
])

# II. UDGARASHUDDHI
add_grading_table(doc, 'II. UDGARASHUDDHI (CLEAR BELCHING):-', [
    (0, '2-3 hours after meal'),
    (1, '3-4 hours after meal'),
    (2, '4-6 hours after meal'),
    (3, 'No feeling of Udgarashuddhi till next meal'),
])

# III. UTSAHA
add_grading_table(doc, 'III. UTSAHA (ENTHUSIASM):-', [
    (0, 'Active for daily routine work within hour after meal'),
    (1, 'Active enough for light work within hour after meal'),
    (2, 'Unable to perform; light work and need to sleep'),
    (3, 'Discomfort in every position after meal'),
])

# IV. VEGOTSARGA
add_grading_table(doc, 'IV. VEGOTSARGA (MALA PRAVRITTI):-', [
    (0, 'At proper time and without any difficulty'),
    (1, 'Not in proper time but without extra effort'),
    (2, 'Not in proper time; but with extra effort'),
    (3, 'Not in proper time and with much difficulty; constipation'),
])

# V. LAGHUTA
add_grading_table(doc, 'V. LAGHUTA (LIGHTNESS IN THE ABDOMEN & BODY):-', [
    (0, 'Feeling of Laghuta within 4-6 hours after food'),
    (1, 'Feeling of Laghuta within 6-8 hours after food'),
    (2, 'Feeling of Laghuta within 8-10 hours after food'),
    (3, 'Feeling of Laghuta within 10-12 hours after food'),
    (4, 'No particular feeling of Laghuta in whole day'),
])

# VI. KSHUDHA
add_grading_table(doc, 'VI. KSHUDHA (HUNGER):-', [
    (0, 'In 4-6 hours after meal'),
    (1, 'In 6-8 hours after meal'),
    (2, 'In 8-10 hours after meal'),
    (3, 'In 10-12 hours after meal; or more'),
])

# VII. TRISHNA PRAVRITTI
add_grading_table(doc, 'VII. TRISHNA PRAVRITTI (THIRST):-', [
    (0, 'In 3 hours after meal'),
    (1, 'In 6 hours after meal'),
    (2, '> 8 hours after meal'),
])

# ABHYAVAHARANA SHAKTI
add_heading_styled(doc, '2) ABHYAVAHARANA SHAKTI (CAPACITY TO EAT):-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

table = doc.add_table(rows=5, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(table)
abhya_data = [
    ("Score", "Quantity", "Grade"),
    ("0-6", "Taking food in a proper quantity in proper twice a day", "Pravara"),
    ("6-12", "Taking food 10-15% less quantity to proper; twice a day", "Madhyama"),
    ("12-18", "Taking food below 20-25% to proper quantity; twice a day or taking food once a day", "Avara"),
]
for i, (s, q, g) in enumerate(abhya_data):
    row = table.rows[i].cells
    row[0].text = s
    row[1].text = q
    row[2].text = g
    for cell in row:
        for para in cell.paragraphs:
            for run in para.runs:
                run.font.size = Pt(11)
                run.font.name = 'Times New Roman'
    if i == 0:
        for cell in row:
            set_cell_shading(cell, "D9D9D9")
            for para in cell.paragraphs:
                for run in para.runs:
                    run.bold = True

# Dummy extra row fix
hdr_row = table.rows[0].cells
hdr_row[0].text = "Score"
hdr_row[1].text = "Quantity"
hdr_row[2].text = "Grade"

doc.add_paragraph()

# RUCHI
add_grading_table(doc, '3) RUCHI (APPETITE):-', [
    (0, 'Full desire for food at both times (lunch & dinner); regularly'),
    (1, 'Full desire for food at one time and partially at other time (irregular)'),
    (2, 'Taking food at both times without the desire'),
    (3, 'Taking food at one time only; or not eating at all; 3 or more days without appetite'),
])

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# OBJECTIVE CRITERIA
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, '3. OBJECTIVE CRITERIA:-', level=1, size=13, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=60, after=40, line=276)
add_run(p, '• CBC', bold=True, size=12)

add_body_text(doc, 'Hb values before and after Upashayatmaka Parikshana will be assessed.')

add_grading_table(doc, 'Hb% Grading:-', [
    ("Grade-0", "Hb > 13 (Adult male), Hb > 12 (Adult female) — Normal"),
    ("Grade-1", "Hb = 10 to lower limit of normal"),
    ("Grade-2", "Hb = 8 to < 10 gm/dl — Mild"),
    ("Grade-3", "Hb = 6.5 to 8 gm/dl — Moderate/Severe"),
])

add_body_text(doc, '* As per National Institute of Health (NIH) guidelines.')

# ASSESSMENT OF DEHA PRAKRITI
add_heading_styled(doc, 'ASSESSMENT OF DEHA - PRAKRITI OF PATIENTS:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Deha-Prakriti', italic=True, size=12)
add_run(p, ' of patients will be assessed on the proforma prepared on the Ayurvedic concept according to ', size=12)
add_run(p, 'Doshika', italic=True, size=12)
add_run(p, ' features. The analysis will be made for the evaluation of the incidence or association of the diseases with the types of ', size=12)
add_run(p, 'Deha-Prakriti', italic=True, size=12)
add_run(p, '.', size=12)

# INVESTIGATIONS
add_heading_styled(doc, 'INVESTIGATIONS:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=40, after=30, line=276)
add_run(p, 'CBC: Hb%, RBC Count, TLC, PCV, MCV, MCH, MCHC.', bold=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=30, after=30, line=276)
add_run(p, 'ESR', bold=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=30, after=30, line=276)
add_run(p, 'GBP/PBS (General Blood Picture / Peripheral Blood Smear)', bold=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=30, after=30, line=276)
add_run(p, 'Haematological', bold=True, size=12)

# DIET AND RESTRICTIONS
add_heading_styled(doc, 'DIET AND RESTRICTIONS:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Patients will be advised to follow the ', size=12)
add_run(p, 'Pathya', italic=True, size=12)
add_run(p, ' and ', size=12)
add_run(p, 'Apathya', italic=True, size=12)
add_run(p, ' available in Ayurvedic literature in ', size=12)
add_run(p, 'Pandu Roga', italic=True, size=12)
add_run(p, '.', size=12)

# POSOLOGY
add_heading_styled(doc, 'POSOLOGY:-', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

posology = [
    ("Drug name", "Murvadya Churna"),
    ("Reference", "Gada Nigraha, Pandu Chikitsa Prakarana"),
    ("Dosage", "3 gm twice daily"),
    ("Anupana", "Madhu (Honey) / Lukewarm water"),
    ("Route", "Oral"),
    ("Duration", "30 days"),
    ("Follow up", "15 days"),
]

for label, value in posology:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=30, after=30, line=276)
    add_run(p, '• ', size=12)
    add_run(p, label + '— ', bold=True, size=12)
    add_run(p, value, size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# CONTENTS OF MURVADYA CHURNA
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'CONTENTS OF MURVADYA CHURNA', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

drug_table = doc.add_table(rows=4, cols=7)
drug_table.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(drug_table)

headers = ["S.N.", "Content", "Latin Name", "Part Used", "Action (Karma)", "Rasa Panchaka", "Proportion"]
for i, h in enumerate(headers):
    cell = drug_table.rows[0].cells[i]
    cell.text = h
    set_cell_shading(cell, "D9D9D9")
    for para in cell.paragraphs:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in para.runs:
            run.bold = True
            run.font.size = Pt(10)
            run.font.name = 'Times New Roman'

drugs = [
    ("1", "Murva\n(मूर्वा)", "Marsdenia\ntenacissima", "Mula\n(Root)",
     "Deepana, Pachana,\nRaktashodhaka,\nTridoshahara,\nShothahara",
     "Rasa: Tikta, Kashaya\nGuna: Guru, Snigdha\nVirya: Ushna\nVipaka: Katu",
     "1 part"),
    ("2", "Bala\n(बला)", "Sida\ncordifolia", "Mula\n(Root)",
     "Balya, Rasayana,\nVatahara, Brimhana,\nOjovardhaka,\nShothahara",
     "Rasa: Madhura\nGuna: Laghu, Snigdha,\nPicchila\nVirya: Sheeta\nVipaka: Madhura",
     "1 part"),
    ("3", "Chitrak\n(चित्रक)", "Plumbago\nzeylanica", "Mula\n(Root)",
     "Deepana, Pachana,\nAgnivardhaka,\nAmapachana,\nKrimighna,\nKaphavata Shamaka",
     "Rasa: Katu\nGuna: Laghu, Ruksha,\nTikshna\nVirya: Ushna\nVipaka: Katu",
     "1 part"),
]

for i, row_data in enumerate(drugs):
    for j, val in enumerate(row_data):
        cell = drug_table.rows[i+1].cells[j]
        cell.text = val
        for para in cell.paragraphs:
            for run in para.runs:
                run.font.size = Pt(10)
                run.font.name = 'Times New Roman'

doc.add_paragraph()

# ═══════════════════════════════════════════════════════════
# OBSERVATION / UPASHAYATMAKA PARIKSHANA
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'OBSERVATION', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

add_heading_styled(doc, 'Criteria for Upashayatmaka assessment of the role of Agni & the overall effect of Murvadya Churna:', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Assessment of ', size=12)
add_run(p, 'Agni', italic=True, size=12)
add_run(p, ' will be done before and after ', size=12)
add_run(p, 'Upashayatmaka Parikshana', italic=True, size=12)
add_run(p, ' on the basis of related questionnaire. The effect of the ', size=12)
add_run(p, 'Upashayatmaka Parikshana', italic=True, size=12)
add_run(p, ' will be assessed after 15 days on the basis of relief of signs and symptoms of the diseases on scoring pattern by a specially designed proforma.', size=12)

# RESULT
add_heading_styled(doc, 'RESULT:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

results = [
    ('1. Marked improvement — ', '> 75% relief in signs and symptoms.'),
    ('2. Moderate improvement — ', '51-75% relief in signs and symptoms.'),
    ('3. Mild improvement — ', '25-50% relief in signs and symptoms.'),
    ('4. No improvement — ', '< 25% relief in signs and symptoms.'),
]

for label, desc in results:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=40, after=40, line=276)
    add_run(p, label, bold=True, size=12)
    add_run(p, desc, size=12)

# STATISTICAL ANALYSIS
add_heading_styled(doc, 'STATISTICAL ANALYSIS:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'All information and data obtained will be analyzed and presented on the statistical basis in the proforma. Data performing from randomized single-arm clinical trial. The results will be analyzed using paired t-test or Wilcoxon signed-rank test for comparing before and after treatment values. Statistical significance will be set at p < 0.05.', size=12)

# PRESENTATION OF DATA
add_heading_styled(doc, 'PRESENTATION OF DATA:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The collection of data and its analysis will be depicted in the following sequence:', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=40, after=40, line=276)
add_run(p, '1. ', bold=True, size=12)
add_run(p, 'General observations viz. age, sex, religion etc.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=40, after=40, line=276)
add_run(p, '2. ', bold=True, size=12)
add_run(p, 'The result of therapy is evaluated on the basis of improvement both in complaints as well as laboratory parameters.', size=12)

# DISCUSSION
add_heading_styled(doc, 'DISCUSSION:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'In this section, obtained results will be discussed on the basis of Ayurvedic concepts & modern scientific parameters. The whole research work will be summarized and a conclusion will be made on the subjective and objective parameters. The results will be analyzed statistically & discussed accordingly.', size=12)

# SUMMARY & CONCLUSION
add_heading_styled(doc, 'SUMMARY & CONCLUSION:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'The whole research work will be summarized and a conclusion will be made on the basis of the observation which will be done on the subjective and objective parameters. The results will be analyzed statistically & discussed accordingly.', size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# ETHICAL CONSIDERATION
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'ETHICAL CONSIDERATION:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

add_heading_styled(doc, 'IEC Approval:', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)
add_body_text(doc, 'The clinical study will be carried only after getting the clearance from IEC (Institutional Ethics Committee), [YOUR COLLEGE NAME].')

add_heading_styled(doc, 'CTRI Registration:', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=40, after=40, line=276)
add_run(p, '• ', size=12)
add_run(p, 'The research study will be started after CTRI Registration.', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=40, after=40, line=276)
add_run(p, '• ', size=12)
add_run(p, 'Drug will be procured and standardized from the college pharmacy.', size=12)

# INFORMED CONSENT
add_heading_styled(doc, 'Informed Written Consent:', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)
add_body_text(doc, 'Written consent will be taken at the time of Registration.')

add_heading_styled(doc, 'Withdrawal:', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)
add_body_text(doc, 'During the treatment, if the patient deteriorates, he/she will be withdrawn from the study.')

# DEPARTMENTAL COLLABORATION
add_heading_styled(doc, 'Departmental Collaboration:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=40, line=276)
add_run(p, 'If required, Co-Operation from other departments of [YOUR COLLEGE NAME]. The permission will be taken from the concerned authority.', size=12)

departments = [
    "Department of Rog Nidan.",
    "Department of Kayachikitsa.",
    "Department of Shalya Chikitsa.",
    "Department of Ras Shastra and Bhaishajyakalpana.",
    "Department of Stri Rog and Koumarabhritya.",
    "Department of Shalakya Tantra.",
    "Department of Panchkarma.",
    "Department of Kriya Sharir.",
    "Department of Rachana Sharir.",
    "Department of Samhita and Mansik Siddhant.",
    "Department of Swasthavritta.",
    "Department of Dravya Guna.",
    "Department of Agad Tantra Evum Vidhivaidyaka.",
]

for i, dept in enumerate(departments):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=20, after=20, line=276)
    add_run(p, f'{i+1}. ', bold=True, size=11)
    add_run(p, dept, size=11)

# TIME LIMIT
add_heading_styled(doc, 'Time Limit:', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.LEFT)
add_body_text(doc, 'The study will be completed within the stipulated time provided by [YOUR UNIVERSITY NAME] and [YOUR COLLEGE NAME].')

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# TOTAL EXPENDITURE
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'TOTAL EXPENDITURE (APPROXIMATELY)', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

add_heading_styled(doc, 'For Murvadya Churna', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)

exp_table = doc.add_table(rows=7, cols=4)
exp_table.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(exp_table)

exp_headers = ["Detail", "Rate in Kg. (Rs.)", "Rate per requirement (Rs.)", ""]
for i, h in enumerate(exp_headers):
    cell = exp_table.rows[0].cells[i]
    cell.text = h
    set_cell_shading(cell, "D9D9D9")
    for para in cell.paragraphs:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in para.runs:
            run.bold = True
            run.font.size = Pt(11)
            run.font.name = 'Times New Roman'

exp_items = [
    ("Murva (Root)", "", "", ""),
    ("Bala (Root)", "", "", ""),
    ("Chitrak (Root)", "", "", ""),
    ("Total cost of Raw Drug", "", "", ""),
    ("Making charges (Churna)", "", "", ""),
    ("Investigation Charge", "", "", ""),
]

for i, row_data in enumerate(exp_items):
    for j, val in enumerate(row_data):
        cell = exp_table.rows[i+1].cells[j]
        cell.text = val
        for para in cell.paragraphs:
            for run in para.runs:
                run.font.size = Pt(11)
                run.font.name = 'Times New Roman'

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'TOTAL COST: _______________', bold=True, size=12)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# REFERENCES
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'REFERENCES', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

references = [
    'Charak Samhita — Vidyotini Vyakhya, Hindi commentary by Pandit Kashinath Shastri and Gorakhnath Chaturvedi, Chaukhambha Bharati Prakashan, Varanasi.',
    'Sushruta Samhita of Acharya Sushruta, edited by Kaviraj Ambika Dutta Shastri, Chaukhambha Sanskrit Sansthan Prakashan, Varanasi, Sutra Sthana.',
    'Ashtanga Hridayam of Vagbhata, edited with the Vidyotini Hindi commentary by Kaviraja Atrideva Gupta, Chaukhambha Prakashan, Varanasi.',
    'Gada Nigraha of Vaidya Sodhala, edited with the Vidyotini Hindi commentary by Sri Indradeva Tripathi, Chaukhambha Sanskrit Sansthan, Varanasi.',
    'Dravyaguna Vigyan (Volume 2) by Acharya P.V. Sharma, Chaukhambha Bharati Prakashan, Varanasi.',
    'Chakradatta (Chikitsa Sangraha) of Chakrapanidatta by Dr. G. Prabhakar Rao, Chaukhambha Orientalia, Varanasi.',
    'Bhavaprakasha Nighantu of Bhavamishra, edited by K.R. Shrikantha Murthy, Chaukhambha Krishnadas Academy, Varanasi.',
    'Madhava Nidana of Madhavakara with Madhukosha Sanskrit Commentary, edited by Sri Sudarshana Shastri, Chaukhambha Prakashan, Varanasi.',
    'Sharangadhara Samhita of Acharya Sharangadhara, edited by Dr. Smt. Shailaja Srivastava, Chaukhambha Orientalia, Varanasi.',
    'Harrison\'s Principles of Internal Medicine, 21st Edition, McGraw Hill Education.',
    'Harsh Mohan: Text book of Pathology, by J.P. Brothers, Medical publisher Ltd.',
    'WHO — World Health Organization. https://www.who.int, Anaemia.',
    'National Family Health Survey (NFHS-5), 2019-21, Ministry of Health and Family Welfare, Government of India.',
    'Khan S. et al. (2023): "Study the efficacy of Murvadya Choorna Vati in Pandu Vyadhi with special reference to Iron Deficiency Anaemia" — JAIMS.',
    'CTRI Clinical Trial Registry: CTRI/2020/12/029818 — Management of Anemia with Ayurvedic Medicine.',
    'https://www.gotomedicine.org, Anaemia symptoms and causes.',
]

for i, ref in enumerate(references):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=30, after=30, line=276)
    add_run(p, f'{i+1}. ', bold=True, size=11)
    add_run(p, ref, size=11)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# PROPOSED CONTENTS OF THE DISSERTATION
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'PROPOSED CONTENTS OF THE DISSERTATION:-', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, 'Present research work will be presented in the form of thesis including following contents:', italic=True, size=12)

contents = [
    "Title page",
    "Signature Certificate (Optional)",
    "Signature by supervisor and Co-Supervisor(s)",
    "Bonafide Certificate",
    "(Signed by supervisor, Co-Supervisor, HOD, Director/Principal)",
    "Acknowledgement (if any)",
    "List of Abbreviations (if any)",
    "Abstract",
    "Introduction",
    "Review of Literature",
    "Material and Methods",
    "Observation and Results",
    "Discussion",
    "Summary and Conclusion",
    "Recommendations",
    "References",
    "Case Proforma",
    "CTRI Registration certificate",
    "IEC Approval",
    "At least one Published research paper in a reputed journal with an ISSN",
    "PDF/Soft copy of dissertation project (DVD enclosed)",
    "For hosting in the UAV digital repository Examiners",
]

for i, item in enumerate(contents):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p, before=20, after=20, line=276)
    if i < 4 or (i > 4 and i < 22):
        add_run(p, f'{i+1 if i < 5 else i}. ', bold=True, size=11)
    else:
        add_run(p, '   ', size=11)
    add_run(p, item, size=11)

# Signature section
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=300, after=60, line=300)
add_run(p, 'SCHOLAR\t\t\t\tGUIDE\t\t\tCO-GUIDE\t\tCO-GUIDE', bold=True, size=11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=60, after=60, line=300)
add_run(p, '[YOUR NAME]\t\t\t[GUIDE NAME]\t\t[CO-GUIDE 1]\t\t[CO-GUIDE 2]', size=11, color=(0, 0, 180))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_paragraph_spacing(p, before=200, after=60, line=276)
add_run(p, 'Department of Roga Nidana evum Vikriti Vigyana\n', bold=True, size=11)
add_run(p, '[YOUR COLLEGE NAME]\n', bold=True, size=11)

doc.add_page_break()

# ═══════════════════════════════════════════════════════════
# PATIENT CONSENT FORM
# ═══════════════════════════════════════════════════════════

add_heading_styled(doc, 'PATIENT CONSENT FOR THE CLINICAL TRIAL', level=1, size=14, alignment=WD_ALIGN_PARAGRAPH.CENTER)

add_body_text(doc, 'I, _________________________ exercising my free power of choice, here by give my consent to be included as a subject in the clinical trial of ________________________________.')

consent_points = [
    'I understand that I may be treated with this procedure for the disease I am suffering from. I have been informed to my satisfaction, by the attending physician about the purpose, method and likely duration of the treatment and the nature of treatment and follow-up, including the laboratory investigations to monitor the trial and safeguard body functions.',
    'I am also aware of my right to opt-out of the trial at any time during the course of trial without having to give the reasons for doing so.',
]

for point in consent_points:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_paragraph_spacing(p, before=60, after=60, line=276)
    add_run(p, point, size=12)

# Hindi consent
add_heading_styled(doc, 'सहमति पत्र (हिंदी में)', level=2, size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER)

hindi_consent = (
    'मैं इस पत्र के माध्यम से यह प्रमाणित करता/करती हूँ कि मुझे इस अनुसंधान '
    'कार्य के बारे में मेरी भाषा में संतोषजनक रूप से समझा दिया गया है। मुझे इस '
    'अध्ययन में भाग लेने वाले रोगी के रूप में रखा गया है।\n\n'
    'मुझे अवगत कराया गया है कि मैं इस अनुसंधान कार्य से किसी भी समय अपने आप '
    'को अलग कर सकता/सकती हूँ और इसके लिए मुझे कोई कारण देने की आवश्यकता '
    'नहीं है।\n\n'
    'इस अनुसंधान कार्य से सम्बंधित किसी भी प्रकार की जानकारी जो मुझसे जुड़ी '
    'हो, उसे गोपनीय रखा जायेगा।\n\n'
    'मैं अपनी इच्छा से इस शोधकार्य में भाग लेने के लिए सहमत हूँ।\n\n'
    'और इसके लिए मैंने किसी के दबाव में आकर यह सहमति पत्र नहीं दिया है।'
)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_paragraph_spacing(p, before=60, after=60, line=276)
add_run(p, hindi_consent, italic=True, size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=200, after=40, line=276)
add_run(p, 'Date/Place:\t\t\t\t\tSignature of Patient', size=12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(p, before=100, after=40, line=276)
add_run(p, 'Date/Place:\t\t\t\t\tSignature of the attending Physician', size=12)

# ═══════════════════════════════════════════════════════════
# ADD PAGE BORDERS AND PAGE NUMBERS
# ═══════════════════════════════════════════════════════════

for section in doc.sections:
    add_page_border(section)

add_page_number(doc)

# ═══════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════

output_path = '/Users/udaysingh/Documents/Ayurveda_MD_Synopsis/Synopsis_Murvadya_Churna_Pandu_Roga.docx'
doc.save(output_path)
print(f"Synopsis saved successfully to: {output_path}")
print(f"File size: {os.path.getsize(output_path) / 1024:.1f} KB")
