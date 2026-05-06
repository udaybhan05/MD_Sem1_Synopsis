from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

doc = Document('Synopsis_Murvadya_Churna_Pandu_RogaV8.docx')

def add_run(p, text, bold=False, italic=False, size=12, font='Times New Roman'):
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>')
    rPr.append(rFonts)
    return run

def clear_para(p):
    for child in list(p._p):
        if child.tag != qn('w:pPr'):
            p._p.remove(child)

def rewrite(p, parts):
    clear_para(p)
    for text, bold, italic in parts:
        add_run(p, text, bold=bold, italic=italic)

def del_row(table, idx):
    tbl = table._tbl
    tr = table.rows[idx]._tr
    tbl.remove(tr)

def set_cell(cell, text, bold=False, size=12):
    for para in cell.paragraphs:
        for child in list(para._p):
            if child.tag != qn('w:pPr'):
                para._p.remove(child)
        run = para.add_run(text)
        run.bold = bold
        run.font.size = Pt(size)
        run.font.name = 'Times New Roman'
        rPr = run._r.get_or_add_rPr()
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>')
        rPr.append(rFonts)


# ═══════════════════════════════════════════════════════════════
# CHANGE 5/6/7: TABLE MODIFICATIONS (tables don't shift para indices)
# ═══════════════════════════════════════════════════════════════

# --- Table 1 (Panduta): 5 grades → 4 grades ---
t = doc.tables[1]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Severe pallor — Panduta present in all parts including Haridra Varna; present all over the body')
del_row(t, 5)
print("Table 1 (Panduta): Reduced to 4 grades")

# --- Table 2 (Daurbalya): 5 grades → 4 grades ---
t = doc.tables[2]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Can perform only mild activity or unable to perform even routine work')
del_row(t, 5)
print("Table 2 (Daurbalya): Reduced to 4 grades")

# --- Table 3 (Rukshata): 5 grades → 4 grades ---
t = doc.tables[3]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Excessive Rukshata; skin fissures and cracks visible prominently')
del_row(t, 5)
print("Table 3 (Rukshata): Reduced to 4 grades")

# --- Table 5 (Aruchi): 5 grades → 4 grades ---
t = doc.tables[5]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Absence of desire for food; not eating even after persuading; nausea and vomiting')
del_row(t, 5)
print("Table 5 (Aruchi): Reduced to 4 grades")

# --- Table 8 (Shwasa/CHANGE 6): Fix content + reduce to 4 grades ---
t = doc.tables[8]
set_cell(t.rows[1].cells[0], '0')
set_cell(t.rows[1].cells[1], 'No breathlessness')
set_cell(t.rows[2].cells[0], '1')
set_cell(t.rows[2].cells[1], 'Breathlessness only on heavy exertion (climbing stairs, running, heavy exercise)')
set_cell(t.rows[3].cells[0], '2')
set_cell(t.rows[3].cells[1], 'Breathlessness on moderate or routine activity (walking, light household work)')
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Breathlessness even at rest or on minimal exertion; continuous breathing difficulty')
del_row(t, 5)
print("Table 8 (Shwasa): Fixed content + reduced to 4 grades")

# --- Table 9 (Hridrava): 5 grades → 4 grades ---
t = doc.tables[9]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Continuous rapid palpitations even at rest; severe and uncontrollable; limiting daily activity')
del_row(t, 5)
print("Table 9 (Hridrava): Reduced to 4 grades")

# --- Table 10 (Bhrama/CHANGE 7): Fix content ---
t = doc.tables[10]
set_cell(t.rows[1].cells[0], '0')
set_cell(t.rows[1].cells[1], 'No giddiness or vertigo')
set_cell(t.rows[2].cells[0], '1')
set_cell(t.rows[2].cells[1], 'Occasional mild giddiness on sudden change of posture')
set_cell(t.rows[3].cells[0], '2')
set_cell(t.rows[3].cells[1], 'Frequent giddiness; feels unsteady while walking or standing')
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Severe vertigo even at rest; unable to stand or walk without support')
print("Table 10 (Bhrama): Fixed content to giddiness/vertigo")

# --- Table 13 (Shrama/Sadana): 5 grades → 4 grades ---
t = doc.tables[13]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Excessive fatigue even in doing little work or at rest; bedridden')
del_row(t, 5)
print("Table 13 (Shrama): Reduced to 4 grades")

# --- Table 14 (Jarana Shakti): 5 grades → 4 grades ---
t = doc.tables[14]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Excessive fatigue; digests food in 8-12 hours or takes more than 12 hours')
del_row(t, 5)
print("Table 14 (Jarana Shakti): Reduced to 4 grades")

# --- Table 18 (Laghuta): 5 grades → 4 grades ---
t = doc.tables[18]
set_cell(t.rows[4].cells[0], '3')
set_cell(t.rows[4].cells[1], 'Feeling of Laghuta within 10-12 hours after food or no particular feeling of Laghuta in whole day')
del_row(t, 5)
print("Table 18 (Laghuta): Reduced to 4 grades")

# --- Table 20 (Trishna Pravritti): Add grade 3 ---
t = doc.tables[20]
new_row = t.add_row()
set_cell(new_row.cells[0], '3')
set_cell(new_row.cells[1], 'No particular feeling of thirst throughout the day')
print("Table 20 (Trishna Pravritti): Added grade 3")


# ═══════════════════════════════════════════════════════════════
# CHANGE 4: MERGE 3rd & 4th NEED FOR RESEARCH BULLETS (P49+P50)
# Process from bottom first to avoid index shift
# ═══════════════════════════════════════════════════════════════

body = doc.element.body

# Remove P50 (4th bullet - cost-effective)
body.remove(doc.paragraphs[50]._p)
print("Removed P50 (4th bullet)")

# Rewrite P49 with merged content
rewrite(doc.paragraphs[49], [
    ("• ", True, False),
    ("Murvadya Churna", False, True),
    (" possesses potent ", False, False),
    ("Deepana-Pachana", False, True),
    (" and ", False, False),
    ("Rasayana", False, True),
    (" properties that directly address ", False, False),
    ("Agni Mandya", False, True),
    (" — the root cause of ", False, False),
    ("Pandu Roga", False, True),
    (" — making it an ideal drug for this study. It is cost-effective, easy to prepare and administer orally, making it accessible to common patients and suitable for widespread clinical application.", False, False),
])
print("Merged P49+P50 into single bullet")


# ═══════════════════════════════════════════════════════════════
# CHANGE 3: ADD WHO NORMAL Hb RANGE TO ANAEMIA (Modern Perspective)
# ═══════════════════════════════════════════════════════════════

p43 = doc.paragraphs[43]
old_text = p43.text.strip()
rewrite(p43, [
    ("In modern science, ", False, False),
    ("Pandu Roga", False, True),
    (" closely resembles Anaemia. It is ignored in most developing countries even though it is one of the most prevalent public health problems and has serious consequences. Anaemia is a condition in which the number of red blood cells or the haemoglobin concentration within them is lower than normal. Haemoglobin is needed to carry oxygen and if you have too few red blood cells or not enough haemoglobin, there will be a decreased capacity of the blood to carry oxygen to the body tissues (WHO). According to WHO, the normal haemoglobin level is \u226513 g/dl for adult males and \u226512 g/dl for non-pregnant adult females. Anaemia is defined as Hb below 13 g/dl in males and below 12 g/dl in non-pregnant females. This results in symptoms such as fatigue, weakness, dizziness and shortness of breath, among others.", False, False),
])
print("Added WHO normal Hb range to Anaemia Modern Perspective")


# ═══════════════════════════════════════════════════════════════
# CHANGE 2: ADD "APPROXIMATELY" TO PREVALENCE DATA
# ═══════════════════════════════════════════════════════════════

# P39 (Prevalence in India)
rewrite(doc.paragraphs[39], [
    ("According to NFHS-5 (2019-21), approximately 57% of women (15-49 years), approximately 67.1% of children under 5 years and approximately 25% of men (15-49 years) are anaemic in India. The prevalence is higher in rural and tribal areas, with states like Bihar, Jharkhand and Uttar Pradesh reporting among the highest rates. The Government of India has launched the Anaemia Mukt Bharat programme to address this through iron-folic acid supplementation and dietary diversification.", False, False),
])
print("P39 (India): Added approximately")

# P41 (Global Prevalence)
rewrite(doc.paragraphs[41], [
    ("Globally, anaemia affects approximately 1.62 billion people (approximately 24.8% of world population) per WHO. Approximately 42% of children under 5 and approximately 40% of pregnant women worldwide are anaemic. Iron Deficiency Anaemia accounts for approximately 75% of all cases. South Asia and Sub-Saharan Africa are the worst-affected regions.", False, False),
])
print("P41 (Global): Added approximately")


# ═══════════════════════════════════════════════════════════════
# CHANGE 1: SHORTEN INTRODUCTION (~70%)
# Only modifying text paragraphs; slokas & references untouched
# ═══════════════════════════════════════════════════════════════

# P1: Shorten Ayurveda general intro (671 → ~460)
rewrite(doc.paragraphs[1], [
    ("Ayurveda is a science of life that deals with every aspect of ", False, False),
    ("Ayu", False, True),
    (" (life span). It is a complete holistic science covering the origin, growth and maintenance of life, dealing with the treatment of diseases through a systematic time-tested approach. In Ayurveda, the majority of diseases are the result of improper diet and disturbed digestive patterns. Unwholesome diet, which is the key factor for the imbalance of ", False, False),
    ("Agni", False, True),
    (" (digestive fire), is the main causative factor for ", False, False),
    ("Dosha", False, True),
    (" vitiation and subsequent disease manifestation.", False, False),
])
print("P1: Shortened")

# P3: Shorten Agni description (549 → ~370)
rewrite(doc.paragraphs[3], [
    ("In Ayurveda, ", False, False),
    ("Agni", False, True),
    (" is considered the most fundamental factor governing health and disease. ", False, False),
    ("Acharya Charaka", False, True),
    (" has stated that longevity, complexion, strength, health, enthusiasm, lustre, immunity, energy and vital breath \u2014 all depend on ", False, False),
    ("Agni", False, True),
    (". When ", False, False),
    ("Agni", False, True),
    (" gets extinguished, the person dies; if it functions properly, the person lives a long healthy life; if vitiated, the person becomes diseased. Hence, ", False, False),
    ("Agni", False, True),
    (" is regarded as the ", False, False),
    ("Mula", False, True),
    (" (root cause) of all living beings.", False, False),
])
print("P3: Shortened Agni")

# P6: Shorten 13 types of Agni (540 → ~330)
rewrite(doc.paragraphs[6], [
    ("According to classical texts, there are 13 types of ", False, False),
    ("Agni", False, True),
    (" in the human body: one ", False, False),
    ("Jatharagni", False, True),
    (" (the primary digestive fire), five ", False, False),
    ("Bhutagni", False, True),
    (" (elemental fires for transformation of five elements in food), and seven ", False, False),
    ("Dhatvagni", False, True),
    (" (tissue-level metabolic fires for nourishment of ", False, False),
    ("Dhatus", False, True),
    ("). Among these, ", False, False),
    ("Jatharagni", False, True),
    (" is the most important, as all other ", False, False),
    ("Agnis", False, True),
    (" depend upon it.", False, False),
])
print("P6: Shortened 13 Agnis")

# P9: Shorten food digestion via Agni (556 → ~320)
rewrite(doc.paragraphs[9], [
    ("When food is ingested, it is converted into micro-fine essence with the help of ", False, False),
    ("Jatharagni", False, True),
    (". After proper digestion, this essence termed ", False, False),
    ("Ahara Rasa", False, True),
    (" undergoes further transformation into ", False, False),
    ("Rasa Dhatu", False, True),
    (" and subsequently ", False, False),
    ("Rakta Dhatu", False, True),
    (" (blood tissue) through the sequential ", False, False),
    ("Dhatuposhan Krama", False, True),
    (". Any impairment of ", False, False),
    ("Agni", False, True),
    (" directly impacts the formation of these tissues, giving rise to various diseases.", False, False),
])
print("P9: Shortened digestion")

# P10: Shorten Vagbhata reference (279 → ~130)
rewrite(doc.paragraphs[10], [
    ("According to ", False, False),
    ("Acharya Vagbhata", False, True),
    (", ", False, False),
    ("Mandagni", False, True),
    (" is the root cause of all diseases. Its correction leads to the cure of all diseases:", False, False),
])
print("P10: Shortened Vagbhata")

# P14: Light trim Pandu Roga (627 → ~420)
rewrite(doc.paragraphs[14], [
    ("In Ayurvedic classics, ", False, False),
    ("Pandu Roga", False, True),
    (" (\u092a\u093e\u0923\u094d\u0921\u0941 \u0930\u094b\u0917) is described as a disease of ", False, False),
    ("Rasa-Raktavaha Srotas", False, True),
    (" and is a ", False, False),
    ("Pitta Pradhana Tridoshaja Vyadhi", False, True),
    (". The word \"", False, False),
    ("Pandu", False, True),
    ("\" denotes a colour which is a mixture of white and yellow, resembling the colour of ", False, False),
    ("Ketaki Pushpa", False, True),
    (" (Pandanus flower). It is classified as a ", False, False),
    ("Varnopalakshita Roga", False, True),
    (" \u2014 a disease characterized by the change in body colour. The description is available in three forms: ", False, False),
    ("Pandu", False, True),
    (" as a symptom, ", False, False),
    ("Pandu", False, True),
    (" as a complication, and ", False, False),
    ("Pandu", False, True),
    (" as a separate disease entity.", False, False),
])
print("P14: Trimmed Pandu Roga")

# P29: Trim Sushruta reference (300 → ~130)
rewrite(doc.paragraphs[29], [
    ("Acharya Sushruta", False, True),
    (" has also described ", False, False),
    ("Pandu Roga", False, True),
    (" in ", False, False),
    ("Sushruta Samhita, Uttara Tantra", False, True),
    (" Chapter 44 (", False, False),
    ("Pandu Roga Pratishedha", False, True),
    (").", False, False),
])
print("P29: Shortened Sushruta")

# P31: Moderate trim Role of Agni (618 → ~380)
rewrite(doc.paragraphs[31], [
    ("The role of ", False, False),
    ("Agni", False, True),
    (" in the etiopathogenesis of ", False, False),
    ("Pandu Roga", False, True),
    (" is pivotal. The disease process begins with ", False, False),
    ("Agni Mandya", False, True),
    (" (impaired digestive fire) leading to formation of ", False, False),
    ("Ama", False, True),
    (" (metabolic toxins). This ", False, False),
    ("Ama", False, True),
    (" obstructs the ", False, False),
    ("Srotas", False, True),
    (" and impairs the ", False, False),
    ("Dhatuposhan Krama", False, True),
    (". When ", False, False),
    ("Jatharagni", False, True),
    (" is weakened, ", False, False),
    ("Rasa Dhatu", False, True),
    (" formation becomes defective, consequently impairing ", False, False),
    ("Raktadhatvagni", False, True),
    (" and leading to deficient ", False, False),
    ("Rakta Dhatu", False, True),
    (" \u2014 the hallmark of ", False, False),
    ("Pandu Roga", False, True),
    (". This can be represented as a ", False, False),
    ("Samprapti Chakra", False, True),
    (":", False, False),
])
print("P31: Shortened Role of Agni")


# ═══════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════
import os
doc.save('Synopsis_Murvadya_Churna_Pandu_RogaV9.docx')
print(f"\nAll changes applied. Saved V9. Size: {os.path.getsize('Synopsis_Murvadya_Churna_Pandu_RogaV9.docx') / 1024:.1f} KB")
