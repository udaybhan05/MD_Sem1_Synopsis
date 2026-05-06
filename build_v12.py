"""
Build V12 from V11 by adding:
- 4 front pages (Cover, University Forwarding, Application, Synopsis Details Form)
- INDEX (already exists, page numbers updated +4)
- 3 back pages (Proposed Contents, Hindi Consent, English Consent)
"""

from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.enum.text import WD_ALIGN_PARAGRAPH
from copy import deepcopy

doc = Document('Synopsis_Murvadya_Churna_Pandu_RogaV11.docx')

# Constants
TITLE = '"TO ASSESS THE ROLE OF AGNI IN ETIOPATHOGENESIS OF PANDU ROGAH [ANAEMIA DISORDER (TM2)] ALONG WITH CBC PARAMETERS AND IT\u2019S UPASHAYATMAK PARIKSHAN WITH MURVADYA CHURNA"'
DISEASE_CODE = 'Disease Code: SL80 (EC-5)'
SCHOLAR_NAME = 'DR. SNEHA PATEL'
SCHOLAR_NAME_TC = 'Dr. Sneha Patel'
GUIDE_NAME = '[DR. GUIDE NAME PLACEHOLDER]'
GUIDE_DESIG = '[GUIDE DESIGNATION PLACEHOLDER]'
COGUIDE_NAME = '[DR. CO-GUIDE NAME PLACEHOLDER]'
COGUIDE_DESIG = '[CO-GUIDE DESIGNATION PLACEHOLDER]'
HOD_NAME = '[PROF. (DR.) HOD NAME PLACEHOLDER]'
DEPARTMENT = 'P.G. Department of Roga Nidana Evum Vikriti Vigyana'
COLLEGE = 'Government Ayurveda College & Hospital'
UNIVERSITY = 'Mahayogi Guru Gorakhnath AYUSH University, Gorakhpur, U.P.'
COLLEGE_LOC = 'Varanasi'

# ─── Helpers ───
def add_run(p, text, bold=False, italic=False, size=12, font='Times New Roman', underline=False):
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.underline = underline
    run.font.size = Pt(size)
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>')
    rPr.append(rFonts)
    return run

def make_p(align='left', before=0, after=0, line=276):
    align_map = {'left': 'left', 'center': 'center', 'right': 'right', 'both': 'both'}
    a = align_map.get(align, 'left')
    p = parse_xml(
        f'<w:p {nsdecls("w")}>'
        f'<w:pPr>'
        f'<w:jc w:val="{a}"/>'
        f'<w:spacing w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="auto"/>'
        f'</w:pPr></w:p>'
    )
    return p

def make_page_break_p():
    return parse_xml(
        f'<w:p {nsdecls("w")}>'
        f'<w:r><w:br w:type="page"/></w:r>'
        f'</w:p>'
    )

def insert_before(body, ref_element, new_p):
    body.insert(list(body).index(ref_element), new_p)
    return new_p

body = doc.element.body
# The first paragraph in body is the INDEX heading (P0 of doc.paragraphs)
ref = doc.paragraphs[0]._p

from docx.text.paragraph import Paragraph

def add_para(body, ref, align='left', before=0, after=0, line=276):
    """Insert a new paragraph before ref element and return Paragraph wrapper."""
    new_p = make_p(align, before, after, line)
    body.insert(list(body).index(ref), new_p)
    return Paragraph(new_p, body)

def add_pagebreak(body, ref):
    pb = make_page_break_p()
    body.insert(list(body).index(ref), pb)


# ═══════════════════════════════════════════════════════════════
# PAGE 1: COVER PAGE
# ═══════════════════════════════════════════════════════════════

# Title (centered, bold, large)
p = add_para(body, ref, align='center', before=2400, after=200, line=360)
add_run(p, TITLE, bold=True, size=14)

# Disease code
p = add_para(body, ref, align='center', before=200, after=400, line=276)
add_run(p, DISEASE_CODE, bold=True, italic=True, size=12)

# SYNOPSIS
p = add_para(body, ref, align='center', before=200, after=200, line=276)
add_run(p, 'SYNOPSIS', bold=True, size=18, underline=True)

# Subtitle
p = add_para(body, ref, align='center', before=200, after=400, line=276)
add_run(p, 'SUBMITTED AS PARTIAL FULFILMENT FOR THE DEGREE OF', bold=True, size=12)

p = add_para(body, ref, align='center', before=0, after=400, line=276)
add_run(p, 'AYURVEDA VACHASPATI [M.D. (AYU)] IN ROGA NIDANA EVUM VIKRITI VIGYAN', bold=True, size=12)

# SCHOLAR
p = add_para(body, ref, align='center', before=400, after=100, line=276)
add_run(p, 'SCHOLAR', bold=True, size=12, underline=True)

p = add_para(body, ref, align='center', before=0, after=400, line=276)
add_run(p, SCHOLAR_NAME, bold=True, size=13)

# GUIDE
p = add_para(body, ref, align='center', before=200, after=100, line=276)
add_run(p, 'GUIDE:-', bold=True, size=12, underline=True)

p = add_para(body, ref, align='center', before=0, after=80, line=276)
add_run(p, GUIDE_NAME, bold=True, size=12)

p = add_para(body, ref, align='center', before=0, after=80, line=276)
add_run(p, GUIDE_DESIG, italic=True, size=11)

p = add_para(body, ref, align='center', before=0, after=400, line=276)
add_run(p, '(' + DEPARTMENT + ')', italic=True, size=11)

# CO-GUIDE
p = add_para(body, ref, align='center', before=200, after=100, line=276)
add_run(p, 'CO-GUIDE:-', bold=True, size=12, underline=True)

p = add_para(body, ref, align='center', before=0, after=80, line=276)
add_run(p, COGUIDE_NAME, bold=True, size=12)

p = add_para(body, ref, align='center', before=0, after=400, line=276)
add_run(p, COGUIDE_DESIG, italic=True, size=11)

# Department/College/University footer
p = add_para(body, ref, align='center', before=400, after=80, line=276)
add_run(p, DEPARTMENT, bold=True, size=12)

p = add_para(body, ref, align='center', before=0, after=80, line=276)
add_run(p, COLLEGE + ', ' + COLLEGE_LOC, bold=True, size=12)

p = add_para(body, ref, align='center', before=0, after=400, line=276)
add_run(p, UNIVERSITY, bold=True, size=12)

# Enrollment & Date row
p = add_para(body, ref, align='left', before=400, after=100, line=276)
add_run(p, 'ENROLLMENT NO.: __________________________                                                  DATE: __________________', bold=True, size=11)

# Page break before next page
add_pagebreak(body, ref)


# ═══════════════════════════════════════════════════════════════
# PAGE 2: UNIVERSITY FORWARDING & RECOMMENDATION
# ═══════════════════════════════════════════════════════════════

p = add_para(body, ref, align='center', before=2400, after=200, line=276)
add_run(p, UNIVERSITY.split(',')[0].upper(), bold=True, size=14, underline=True)

p = add_para(body, ref, align='center', before=0, after=2400, line=276)
add_run(p, 'GORAKHPUR, U.P.', bold=True, size=14)

p = add_para(body, ref, align='left', before=400, after=200, line=276)
add_run(p, 'Forwarded And Recommended By:', bold=True, size=12)

p = add_para(body, ref, align='left', before=400, after=100, line=276)
add_run(p, HOD_NAME, bold=True, size=12)

p = add_para(body, ref, align='left', before=0, after=100, line=276)
add_run(p, 'M.D. (AY.) Professor and H.O.D.', italic=True, size=11)

p = add_para(body, ref, align='left', before=0, after=100, line=276)
add_run(p, DEPARTMENT + ',', size=11)

p = add_para(body, ref, align='left', before=0, after=100, line=276)
add_run(p, COLLEGE + ',', size=11)

p = add_para(body, ref, align='left', before=0, after=400, line=276)
add_run(p, COLLEGE_LOC, size=11)

add_pagebreak(body, ref)


# ═══════════════════════════════════════════════════════════════
# PAGE 3: APPLICATION LETTER
# ═══════════════════════════════════════════════════════════════

p = add_para(body, ref, align='left', before=400, after=100, line=276)
add_run(p, 'FROM:', bold=True, size=12)

p = add_para(body, ref, align='left', before=200, after=100, line=276)
add_run(p, SCHOLAR_NAME_TC + '   1st Year M.D. (AY.)', bold=True, size=12)

p = add_para(body, ref, align='left', before=0, after=100, line=276)
add_run(p, DEPARTMENT, size=11)

p = add_para(body, ref, align='left', before=0, after=100, line=276)
add_run(p, COLLEGE + ',', size=11)

p = add_para(body, ref, align='left', before=0, after=400, line=276)
add_run(p, COLLEGE_LOC, size=11)

p = add_para(body, ref, align='left', before=300, after=100, line=276)
add_run(p, 'To,', bold=True, size=12)

p = add_para(body, ref, align='left', before=0, after=100, line=276)
add_run(p, 'The Registrar,', size=11)

p = add_para(body, ref, align='left', before=0, after=200, line=276)
add_run(p, UNIVERSITY, size=11)

p = add_para(body, ref, align='left', before=200, after=200, line=276)
add_run(p, 'Through proper channel,', italic=True, size=11)

p = add_para(body, ref, align='left', before=200, after=100, line=276)
add_run(p, 'The Principal,', size=11)

p = add_para(body, ref, align='left', before=0, after=300, line=276)
add_run(p, COLLEGE + ', ' + COLLEGE_LOC, size=11)

p = add_para(body, ref, align='left', before=200, after=200, line=276)
add_run(p, 'Respected Sir,', size=12)

p = add_para(body, ref, align='left', before=200, after=200, line=276)
add_run(p, 'Subject: ', bold=True, size=12)
add_run(p, 'Submission of complete proforma for the registration of subject for dissertation.', size=12)

p = add_para(body, ref, align='both', before=200, after=200, line=276)
add_run(p, 'I request you to kindly register the below-mentioned subject against my name for the submission of the dissertation to ', size=12)
add_run(p, UNIVERSITY, size=12)
add_run(p, ' as partial fulfilment of M.D. (AYU.) in Roga Nidana Evum Vikriti Vigyana. Title of Dissertation Herewith, ', size=12)
add_run(p, TITLE, bold=True, size=12)
add_run(p, '. ' + DISEASE_CODE, bold=True, size=12)

p = add_para(body, ref, align='both', before=200, after=200, line=276)
add_run(p, 'I am enclosing the complete proforma for registration.', size=12)

p = add_para(body, ref, align='left', before=300, after=200, line=276)
add_run(p, 'Thanking you,', size=12)

p = add_para(body, ref, align='left', before=400, after=100, line=276)
add_run(p, 'Date: __________________', bold=True, size=11)

p = add_para(body, ref, align='left', before=0, after=400, line=276)
add_run(p, 'Place: ' + COLLEGE_LOC, bold=True, size=11)

p = add_para(body, ref, align='right', before=400, after=100, line=276)
add_run(p, 'Yours sincerely,', size=12)

p = add_para(body, ref, align='right', before=400, after=100, line=276)
add_run(p, '(' + SCHOLAR_NAME_TC + ')', bold=True, size=12)

add_pagebreak(body, ref)


# ═══════════════════════════════════════════════════════════════
# PAGE 4: SYNOPSIS DETAILS FORM
# ═══════════════════════════════════════════════════════════════

p = add_para(body, ref, align='center', before=200, after=100, line=276)
add_run(p, UNIVERSITY.split(',')[0].upper(), bold=True, size=13, underline=True)

p = add_para(body, ref, align='center', before=0, after=300, line=276)
add_run(p, DEPARTMENT.upper(), bold=True, size=12)

p = add_para(body, ref, align='center', before=200, after=400, line=276)
add_run(p, 'SYNOPSIS', bold=True, size=16, underline=True)

# Form fields
form_fields = [
    ('Name of the Candidate', SCHOLAR_NAME),
    ('Name of Course', 'M.D. (AY) Roga Nidana Evum Vikriti Vigyana'),
    ('Year and month of registration', '[YEAR & MONTH PLACEHOLDER]'),
    ('Year and month of examination', '[YEAR & MONTH PLACEHOLDER]'),
]

for label, value in form_fields:
    p = add_para(body, ref, align='left', before=200, after=100, line=276)
    add_run(p, f'{label:50s}', bold=True, size=12)
    add_run(p, ' : ', bold=True, size=12)
    add_run(p, value, size=12)

# Title field (multi-line)
p = add_para(body, ref, align='left', before=200, after=100, line=276)
add_run(p, f'{"Title of the proposed thesis":50s}', bold=True, size=12)
add_run(p, ' : ', bold=True, size=12)
add_run(p, TITLE, bold=True, size=12)

p = add_para(body, ref, align='left', before=100, after=200, line=276)
add_run(p, ' ' * 52, size=12)
add_run(p, '   ' + DISEASE_CODE, bold=True, italic=True, size=12)

# Supervisor & Co-Supervisor
p = add_para(body, ref, align='left', before=300, after=100, line=276)
add_run(p, f'{"Name and Designation of Supervisor":50s}', bold=True, size=12)
add_run(p, ' : ', bold=True, size=12)
add_run(p, GUIDE_NAME, bold=True, size=12)

p = add_para(body, ref, align='left', before=0, after=100, line=276)
add_run(p, ' ' * 52, size=12)
add_run(p, '   ' + GUIDE_DESIG, italic=True, size=11)

p = add_para(body, ref, align='left', before=0, after=200, line=276)
add_run(p, ' ' * 52, size=12)
add_run(p, '   ' + DEPARTMENT, italic=True, size=11)

p = add_para(body, ref, align='left', before=300, after=100, line=276)
add_run(p, f'{"Name and Designation of Co-Supervisor":50s}', bold=True, size=12)
add_run(p, ' : ', bold=True, size=12)
add_run(p, COGUIDE_NAME, bold=True, size=12)

p = add_para(body, ref, align='left', before=0, after=400, line=276)
add_run(p, ' ' * 52, size=12)
add_run(p, '   ' + COGUIDE_DESIG, italic=True, size=11)

# Footer
p = add_para(body, ref, align='center', before=600, after=80, line=276)
add_run(p, DEPARTMENT, bold=True, size=11)

p = add_para(body, ref, align='center', before=0, after=80, line=276)
add_run(p, COLLEGE + ', ' + COLLEGE_LOC, bold=True, size=11)

p = add_para(body, ref, align='center', before=0, after=200, line=276)
add_run(p, UNIVERSITY, bold=True, size=11)

add_pagebreak(body, ref)

print("Front pages (1-4) inserted.")


# ═══════════════════════════════════════════════════════════════
# UPDATE INDEX PAGE NUMBERS (shift by +4 for added front pages)
# ═══════════════════════════════════════════════════════════════

idx_table = doc.tables[0]

def shift_page(page_str, delta):
    """Shift page numbers in '5' or '5-7' format by delta"""
    if '-' in page_str:
        parts = page_str.split('-')
        return f"{int(parts[0]) + delta}-{int(parts[1]) + delta}"
    else:
        try:
            return str(int(page_str) + delta)
        except ValueError:
            return page_str

def set_cell_text(cell, text, size=11, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    p = cell.paragraphs[0]
    p.alignment = align
    for child in list(p._p):
        if child.tag != qn('w:pPr'):
            p._p.remove(child)
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)

# Skip header row, update each data row's page number
for row_idx in range(1, len(idx_table.rows)):
    cell = idx_table.rows[row_idx].cells[2]
    current_page = cell.text.strip()
    new_page = shift_page(current_page, 4)
    set_cell_text(cell, new_page, size=11, align=WD_ALIGN_PARAGRAPH.CENTER)

print("INDEX page numbers updated (+4).")


# ═══════════════════════════════════════════════════════════════
# BACK PAGES — Add at the end
# ═══════════════════════════════════════════════════════════════

# We need to find the LAST paragraph and insert AFTER it
# First add page break, then back content, then again page break, etc.

# Get last element to append after
def append_para(body, align='left', before=0, after=0, line=276):
    new_p = make_p(align, before, after, line)
    body.append(new_p)
    return Paragraph(new_p, body)

def append_pagebreak(body):
    pb = make_page_break_p()
    body.append(pb)

# Add page break first
append_pagebreak(body)

# ─── PAGE: PROPOSED CONTENTS OF THE DISSERTATION ───
p = append_para(body, align='center', before=400, after=300, line=276)
add_run(p, 'PROPOSED CONTENTS OF THE DISSERTATION', bold=True, size=14, underline=True)

p = append_para(body, align='both', before=200, after=200, line=276)
add_run(p, 'The present research work will be presented in the form of the thesis including the following contents:', size=12)

contents_list = [
    'Title page',
    'Dedication (Optional)',
    'Declaration',
    'Supervisor\u2019s Certificate (Signed by Supervisor and Co-Supervisor)',
    'Bonafide Certificate (Signed by Supervisor, Co-Supervisor, HOD, Director/Principal)',
    'Index (Contents Table)',
    'Acknowledgement',
    'List of Abbreviations (if any)',
    'Abstract',
    'Introduction',
    'Review of Literature',
    'Material and Methods',
    'Observations and Results',
    'Discussion',
    'Summary and Conclusion',
    'Recommendations',
    'References / Bibliography',
    'Appendices:',
]

for idx, item in enumerate(contents_list, 1):
    p = append_para(body, align='left', before=40, after=40, line=276)
    add_run(p, f'{idx}. ', bold=True, size=12)
    add_run(p, item, size=12)

# Sub-items under Appendices
sub_items = [
    'I. Case Proforma',
    'II. IEC approval certificate',
    'III. CTRI Registration number',
    'IV. At least one published research paper in a reputed journal with an ISSN number related to the subject of thesis.',
    'V. PDF Soft copy of dissertation/project (DVD enclosed) for hosting in the University Digital Repository / examiners.',
]

for sub in sub_items:
    p = append_para(body, align='left', before=20, after=20, line=276)
    add_run(p, '              ' + sub, size=11)

# Signature line
p = append_para(body, align='left', before=600, after=200, line=276)
add_run(p, 'SCHOLAR' + ' ' * 30 + 'GUIDE' + ' ' * 30 + 'CO-GUIDE', bold=True, size=12)

p = append_para(body, align='left', before=400, after=200, line=276)
add_run(p, '_______________' + ' ' * 18 + '_______________' + ' ' * 18 + '_______________', size=12)

p = append_para(body, align='left', before=80, after=200, line=276)
add_run(p, '(' + SCHOLAR_NAME_TC + ')' + ' ' * 12 + '(' + GUIDE_NAME + ')' + ' ' * 6 + '(' + COGUIDE_NAME + ')', bold=True, size=11)

append_pagebreak(body)


# ─── PAGE: HINDI PATIENT CONSENT FORM ───
p = append_para(body, align='center', before=200, after=200, line=276)
add_run(p, '\u0905\u0927\u094d\u092f\u092f\u0928 \u0939\u0947\u0924\u0941 \u0938\u0939\u092e\u0924\u093f', bold=True, size=14, underline=True)

p = append_para(body, align='center', before=200, after=200, line=276)
add_run(p, 'PROFORMA FOR REGISTRATION OF SUBJECT FOR DISSERTATION FOR AYURVEDA VACHASPATI [M.D. (AYU.)]', bold=True, size=11)

p = append_para(body, align='left', before=300, after=100, line=276)
add_run(p, '\u0905\u0927\u094d\u092f\u092f\u0928 \u0935\u093f\u0937\u092f:', bold=True, size=12)

p = append_para(body, align='both', before=100, after=100, line=276)
add_run(p, TITLE, bold=True, italic=True, size=11)

p = append_para(body, align='both', before=100, after=300, line=276)
add_run(p, '\u092a\u093e\u0923\u094d\u0921\u0941 \u0930\u094b\u0917 \u0915\u0947 \u090f\u0924\u093f\u092f\u094b\u0917\u0928\u0947\u0938\u093f\u0938 \u092e\u0947