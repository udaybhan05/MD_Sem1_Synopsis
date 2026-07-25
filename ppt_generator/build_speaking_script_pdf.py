"""Generate a slide-by-slide speaking script PDF for the Pandu Roga synopsis presentation.
Each entry maps to one slide of the PPT so the presenter can read it while showing that slide.
"""
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, HRFlowable,
                                PageBreak, Table, TableStyle)

MAROON = HexColor("#6E1B25")
GOLD = HexColor("#A58238")
DARK = HexColor("#1F1F1F")

# (slide number, short title, spoken script in simple English)
SCRIPTS = [
 (1, "Title & Introduction",
  "Respected Chairperson, my guide Professor Doctor Avadhesh Kumar sir, my respected co-guides, "
  "honourable teachers, and dear friends. A very good morning to all of you. I am Doctor Sneha Patel, "
  "M.D. scholar in the Department of Roga Nidana evum Vikriti Vigyana. Today I am presenting my synopsis "
  "titled \u2014 \u2018To assess the role of Agni in the etiopathogenesis of Pandu Roga, along with CBC parameters, "
  "and its Upashayatmak Parikshan with Murvadya Churna.\u2019 This work is being carried out under the guidance "
  "of Professor Doctor Avadhesh Kumar sir, and my co-guides Doctor Jai Shankar Prasad sir and Doctor Sanjay Prakash sir."),

 (2, "Presentation Outline",
  "Before I begin, let me give you a brief outline of my presentation. I will start with a short introduction. "
  "Then I will explain the concept of Agni and Pandu Roga in Ayurveda. After that, I will discuss the prevalence "
  "of anaemia in the modern view, the need for this research, and why I have selected Murvadya Churna. "
  "I will then present my hypothesis and plan of study, the materials and methods, the assessment criteria and "
  "investigations, the dosage and contents of the drug, and finally the observation, result, discussion, summary, "
  "conclusion, ethical points and references."),

 (3, "Introduction",
  "Let me begin with the introduction. Ayurveda explains health and disease through the balanced working of the "
  "body, the senses, the mind and the soul. In daily practice, most diseases are caused by wrong food, wrong "
  "lifestyle, and a disturbed Agni, that is, our digestive fire. When our food and lifestyle are not suitable, "
  "Agni becomes weak. This leads to poor digestion, imbalance of the Doshas, and improper formation of the body "
  "tissues. This idea is very important in Pandu Roga, because here we clearly see a disturbance in the Rasa and "
  "Rakta Dhatu, that is, the blood-forming tissues."),

 (4, "Agni \u2014 Introduction",
  "Now I will explain Agni. This verse is from Charaka Samhita. In Ayurveda, Agni is considered the most important "
  "factor for our health and disease. Acharya Charaka says that our lifespan, complexion, strength, health, energy, "
  "immunity and even our life breath \u2014 all depend on Agni. When Agni is completely extinguished, the person dies. "
  "When Agni works properly, the person lives a long and healthy life. And when Agni is disturbed, the person becomes "
  "diseased. That is why Agni is called the very root of life."),

 (5, "Types of Agni",
  "According to the classics, there are thirteen types of Agni in our body. One is Jatharagni, the main digestive "
  "fire. Five are Bhutagni, and seven are Dhatvagni, which work at the tissue level. Among all of these, Jatharagni "
  "is the most important, because all the other Agnis depend on it. When we eat, Jatharagni converts the food into "
  "a fine essence called Ahara Rasa. This essence is then converted, step by step, into Rasa Dhatu, and then into "
  "Rakta Dhatu, that is, blood. So if Agni is weak at any level, the formation of these tissues is affected, and "
  "this gives rise to disease."),

 (6, "Pandu Roga \u2014 Introduction",
  "Now coming to Pandu Roga. In the Ayurvedic classics, Pandu Roga is described as a disease of the Rasa and Rakta "
  "carrying channels, and it is mainly a Pitta-dominant tridosha disease. The word \u2018Pandu\u2019 means a pale colour, "
  "a mix of white and yellow, like the colour of the Ketaki flower. So Pandu Roga is a disease that is recognised "
  "by the change in body colour. It is described in three ways \u2014 Pandu as a symptom, Pandu as a complication, "
  "and Pandu as a separate disease."),

 (7, "Types & Causes of Pandu Roga",
  "Acharya Charaka has described five types of Pandu Roga \u2014 Vataja, Pittaja, Kaphaja, Sannipataja, and the fifth "
  "one caused by eating mud, called Mrittika Bhakshana Janya. In all these types, aggravation of Pitta is the common "
  "factor. The disease begins when Pitta gets aggravated due to wrong food and wrong lifestyle. On this slide are "
  "the causative factors described by Acharya Charaka."),

 (8, "Samprapti (Disease Process)",
  "This slide explains how the disease develops. The aggravated Pitta is pushed by Vata into the ten vessels "
  "connected to the heart, and from there it spreads all over the body. This Pitta settles between the skin and the "
  "muscles, and it vitiates Kapha, Vata, blood, skin and muscle. As a result, the body shows different "
  "discolourations \u2014 pale yellow, yellow, and even greenish. This whole condition is called Pandu Roga."),

 (9, "Symptoms of Pandu Roga",
  "These are the general signs and symptoms of Pandu Roga. The patient may have ringing in the ears, weak digestion, "
  "general weakness, dislike for food, tiredness, giddiness, body ache, fever, breathlessness, heaviness in the body, "
  "loss of appetite, swelling around the eyes, greenish complexion, hair fall, cramps in the calf muscles, and pain "
  "and weakness in the lower back, thighs and feet."),

 (10, "Samprapti Ghataka \u2014 Part 1",
  "This table shows the components of the disease process, that is the Samprapti Ghataka. The main Dosha is "
  "Pitta-dominant tridosha. The affected tissues are Rasa, Rakta, Mamsa, Meda and Twak. There is weakness of both "
  "the main digestive fire and the tissue-level fire, especially of Rasa and Rakta. Ama, that is undigested material, "
  "is formed. The affected channels are the Rasa, Rakta and Anna carrying channels, and the type of channel damage "
  "is obstruction, or Sanga."),

 (11, "Samprapti Ghataka \u2014 Part 2",
  "Continuing the same disease process \u2014 the site of origin is the stomach and the large intestine. The disease "
  "then travels through the ten vessels connected to the heart and spreads to the whole body. Its main seat is "
  "between the skin and the muscle. It becomes visible in the skin, the nails and the eyes. It travels through the "
  "middle and outer pathways of the body, and by nature it is a chronic, long-standing disease."),

 (12, "Prevalence (NFHS-5)",
  "Now let us look at how common this problem is. According to the National Family Health Survey, NFHS-5, done "
  "between 2019 and 2021, anaemia is very widespread in India, and this closely matches Pandu Roga of Ayurveda. "
  "About 57 percent of women between 15 and 49 years are anaemic. Among children under five years it is as high as "
  "67 percent. And about 25 percent of men in the same age group are also affected."),

 (13, "Prevalence (WHO)",
  "This slide shows the global data from the World Health Organization. About 25 percent of the world population is "
  "anaemic. Among children under five years, it is around 42 percent, and among pregnant women it is about 40 percent. "
  "Most importantly, iron deficiency is the single largest cause, contributing about 75 percent of all anaemia cases."),

 (14, "Anaemia \u2014 Modern View",
  "In modern medicine, Pandu Roga is very similar to anaemia, because both show the same features \u2014 paleness, "
  "weakness, tiredness, giddiness and breathlessness. Anaemia means that the haemoglobin or the red blood cell count "
  "is not enough to carry sufficient oxygen to the body. According to WHO, anaemia is present when haemoglobin is "
  "below 13 grams in adult males, and below 12 grams in non-pregnant adult females. So these modern criteria help us "
  "to assess Pandu Roga using the CBC report, along with the Ayurvedic clinical features."),

 (15, "Need for This Research",
  "Now, why is this research needed? First, anaemia is still very common in India and across the world, so assessing "
  "Pandu Roga with CBC parameters is very relevant today. Second, earlier studies have tested different medicines, "
  "but the combined assessment of Agni, CBC parameters and Upashaya is not studied enough. Third, since weak Agni "
  "plays a key role in Pandu Roga, there is a need to clinically test Murvadya Churna, which can correct Agni and "
  "nourish the tissues. And finally, this study will help us understand whether an improvement in Agni is also "
  "reflected in the symptoms and in the blood report."),

 (16, "Previous Research \u2014 Part 1",
  "These are some of the previous research works done in this field. Kotangale and Bhosle, in 2023, studied Murvadya "
  "Churna Vati in Pandu Vyadhi with reference to iron deficiency anaemia, and reported improvement in symptoms and "
  "blood parameters. Thorat, in 2022, did an observational study on different types of Pandu Roga with blood indices "
  "in 500 patients. And Chetan and Timmapur, in 2019, did a literary study describing the role of causes, weak Agni, "
  "Ama, and the channels in Pandu Roga."),

 (17, "Previous Research \u2014 Part 2",
  "Here are a few more related studies. Urvi Dave, in 2007, studied Pandu and managed it with Punarnava Mandura. "
  "Mandar, in 2005, did a comparative study of Lauha Bhasma and Navayasa Lauha in Pandu Roga. Ashwini, also in 2005, "
  "studied Vidangadi Lauha and Punarnava Mandura. Saraswja Nisha, in 2012, compared Vidangadi Lauha and Navayasa "
  "Lauha. And Madhu Agrawal, in 2011, studied Darvyadi Lauha in Pandu Roga. All of these were related to iron "
  "deficiency anaemia."),

 (18, "Aims & Objectives",
  "These are the aims and objectives of my study. First, to assess the role of Agni in the development of Pandu Roga. "
  "Second, to evaluate the Upashaya, that is the therapeutic response, of Pandu Roga with Murvadya Churna. Third, to "
  "study the causes, types, signs and symptoms in relation to this drug. And fourth, to see the effect of Murvadya "
  "Churna on the CBC parameters, such as haemoglobin, RBC count, PCV, MCV, MCH and MCHC."),

 (19, "Why Murvadya Churna",
  "Now, why have I selected Murvadya Churna? This verse is from Gada Nigraha. There are many formulations described "
  "by our Acharyas, but for this study I have chosen Murvadya Churna. It is described in the Gada Nigraha, under the "
  "treatment of Pandu Roga. It contains three drugs in equal parts \u2014 Murva, Bala, and Chitrak."),

 (20, "Why Murvadya Churna \u2014 Murva & Bala",
  "Let me explain the drug in more detail. It is described in the seventh chapter of Gada Nigraha, in shloka number 32. "
  "It contains Murva, Bala and Chitrak in equal parts. Murva has a bitter taste and hot potency. It is useful in blood "
  "impurities, in Ama, and in channel blockage, which are all important in the pathology of Pandu Roga. Bala is "
  "strengthening, nourishing and rejuvenating. It helps in weakness, loss of Ojas, and poor nourishment of the tissues."),

 (21, "Why Murvadya Churna \u2014 Chitrak & Anupana",
  "Chitrak is well known for kindling the digestive fire and improving digestion. It helps to correct weak Agni, which "
  "is a key factor in Pandu Roga. So when these three drugs are combined, they support Agni, improve tissue nourishment, "
  "and help reduce the symptoms of Pandu Roga. And when the medicine is taken with lukewarm water, it further supports "
  "digestion and absorption."),

 (22, "Hypothesis",
  "Now the hypothesis of my study. The null hypothesis states that there is no significant role of Agni in Pandu Roga, "
  "and that Murvadya Churna has no significant effect. The alternative hypothesis states the opposite \u2014 that Agni "
  "does play a significant role in Pandu Roga, and that Murvadya Churna has a significant beneficial effect. Through this "
  "study, I will try to test which of these holds true."),

 (23, "Plan of Study",
  "This is my plan of study. It will include a literary review, the clinical study, observation and results, discussion, "
  "and finally summary and conclusion. In the literary review, I will explain the Ayurvedic concepts from the classical "
  "texts, and I will also include the modern concepts from textbooks of pathology and medicine, research articles and "
  "other sources."),

 (24, "Material & Methods",
  "Now the materials and methods. This is a clinical study. Patients of Pandu Roga will be registered from the OPD and "
  "IPD of the Government Ayurveda College and Hospital, Varanasi. They will be selected on the basis of clinical features, "
  "and the diagnosis will be confirmed by laboratory tests. A total of 60 patients will be selected, regardless of sex, "
  "occupation, religion or caste. A special proforma will be prepared for detailed history taking and examination, based "
  "on both Ayurvedic and modern science."),

 (25, "Inclusion Criteria",
  "These are the inclusion criteria. Patients showing the signs and symptoms of Pandu Roga, between the age of 16 and 70 "
  "years, will be included, regardless of sex, occupation, religion or caste. Patients with haemoglobin between 8 and 11 "
  "grams, and those with a low RBC count, PCV, MCV, MCH and MCHC, will be included. Both married and unmarried patients "
  "are eligible."),

 (26, "Exclusion Criteria",
  "These are the exclusion criteria. Patients below 16 years and above 70 years will be excluded. Patients with haemoglobin "
  "below 8 grams will not be included. Any bleeding disorder, or a hereditary condition such as Thalassemia, Sickle cell "
  "anaemia, Leukaemia or Aplastic anaemia, will be excluded. Patients with other major diseases like heart disease or "
  "chronic kidney disease, congenital problems, mentally ill patients, and pregnant or lactating women will also be excluded."),

 (27, "Assessment \u2014 Etiological Factors",
  "Now the assessment criteria. The patient will be assessed on several aspects. The first is the etiological factors, "
  "according to Ayurveda. The dietary causes include wrong food combinations, unsuitable food, and excessive intake of "
  "alkaline, sour, salty and hot foods, and also eating mud. The lifestyle causes include excessive exercise and sleeping "
  "in the daytime. And the mental causes include desire, worry, fear, anger and grief."),

 (28, "Subjective Criteria (Symptoms List)",
  "The second part is the subjective criteria, based on the signs and symptoms. I will assess thirteen symptoms \u2014 "
  "paleness of the skin, general weakness, dryness, leg cramps, loss of appetite, excessive sleep, heaviness, "
  "breathlessness, palpitation, giddiness, thirst, fever, and fatigue. Each of these will be given a grade based on how "
  "severe it is."),

 (29, "Grading \u2014 Pallor & Weakness",
  "On this slide I have shown the grading for the first two symptoms. For Panduta, that is paleness \u2014 grade 0 is "
  "normal colour, grade 1 is mild pallor in the skin and nails, grade 2 is moderate pallor in the skin, eyes and tongue, "
  "and grade 3 is severe pallor all over the body. For Daurbalya, that is weakness \u2014 it starts from no weakness at "
  "grade 0, and increases up to grade 3, where the patient cannot even do routine work."),

 (30, "Grading \u2014 Dryness & Leg Cramps",
  "Here is the grading for dryness and leg cramps. For Rukshata, that is dryness \u2014 it is graded from no dryness at "
  "grade 0, up to severe dryness with visible cracks in the skin at grade 3. For Pindikodweshtan, that is calf cramps \u2014 "
  "grade 0 is absent, and it increases up to grade 3, where the cramps occur even during rest or sleep."),

 (31, "Grading \u2014 Anorexia & Excessive Sleep",
  "This slide shows the grading for loss of appetite and excessive sleep. For Aruchi, that is loss of appetite \u2014 it "
  "goes from a normal appetite at grade 0, up to a complete loss of desire for food, with nausea, at grade 3. For "
  "Nidraluta, that is excessive sleep \u2014 it is graded by the number of sleeping hours and the associated drowsiness, "
  "up to grade 3."),

 (32, "Grading \u2014 Heaviness & Breathlessness",
  "Here is the grading for heaviness and breathlessness. For Gaurava, that is heaviness \u2014 it goes from no heaviness "
  "at grade 0, up to constant heaviness for most of the day at grade 3. For Shwasa, that is breathlessness \u2014 grade 0 "
  "is none, grade 1 is on heavy exertion, grade 2 is on routine activity, and grade 3 is breathlessness even at rest."),

 (33, "Grading \u2014 Palpitation & Giddiness",
  "This slide shows the grading for palpitation and giddiness. For Hridrava, that is palpitation \u2014 it goes from a "
  "normal heartbeat at grade 0, up to continuous rapid palpitation even at rest at grade 3. For Bhrama, that is giddiness "
  "\u2014 grade 0 is none, up to grade 3, where the patient cannot stand or walk without support."),

 (34, "Grading \u2014 Thirst & Fever",
  "Here is the grading for thirst and fever. For Trishna, that is thirst \u2014 it goes from normal at grade 0, up to "
  "grade 3, where the thirst is not satisfied even after drinking a lot of fluids. For Jwara, that is fever \u2014 grade 0 "
  "is no fever, and it increases up to grade 3, with a continuous rise in body temperature."),

 (35, "Grading \u2014 Fatigue",
  "This slide shows the grading for fatigue, that is Shrama or Sadana. Grade 0 is no fatigue. Grade 1 is mild fatigue in "
  "routine work. Grade 2 is moderate fatigue. And grade 3 is excessive fatigue, even with little work, where the patient "
  "is almost bedridden."),

 (36, "Agni Bala \u2014 Assessment Points",
  "Now I will assess the strength of Agni, that is Agni Bala. This is a special and important part of my study. It will be "
  "assessed through several points \u2014 the power to digest, clear belching, enthusiasm after food, proper bowel movement, "
  "the feeling of lightness, hunger, thirst, the capacity to eat, and the appetite. Each of these tells us how well the "
  "Agni is working."),

 (37, "Agni Bala \u2014 Digestion & Belching",
  "Here is the grading for the first two points of Agni. For Jarana Shakti, the power of digestion \u2014 grade 0 means "
  "food is digested normally within 3 to 4 hours, and it worsens up to grade 3, where digestion takes more than 12 hours. "
  "For Udgarashuddhi, that is clear belching \u2014 it is graded by how many hours after the meal a clear belching is felt."),

 (38, "Agni Bala \u2014 Enthusiasm & Bowel",
  "This slide shows the grading for enthusiasm and bowel movement. For Utsaha, that is enthusiasm after food \u2014 grade 0 "
  "means the person is active for routine work soon after eating, and it worsens up to grade 3. For Vegotsarga, that is "
  "passing of stool \u2014 grade 0 means it happens at the proper time without difficulty, up to grade 3, where there is "
  "constipation and much difficulty."),

 (39, "Agni Bala \u2014 Lightness & Hunger",
  "Here is the grading for lightness and hunger. For Laghuta, that is the feeling of lightness after food \u2014 grade 0 "
  "means lightness is felt within 4 to 6 hours, and it worsens up to grade 3. For Kshudha, that is hunger \u2014 grade 0 "
  "means hunger returns in 4 to 6 hours after a meal, and it is delayed up to grade 3."),

 (40, "Agni Bala \u2014 Thirst & Capacity to Eat",
  "This slide shows two more points. For Trishna, that is thirst after food \u2014 grade 0 means thirst is felt within 3 "
  "hours, and it is delayed up to grade 3. Then for Abhyavaharana Shakti, that is the capacity to eat \u2014 based on the "
  "score, the patient is graded as Pravara meaning good, Madhyama meaning moderate, or Avara meaning poor."),

 (41, "Agni Bala \u2014 Appetite (Ruchi)",
  "Here is the grading for Ruchi, that is the appetite or the desire for food. Grade 0 means full desire for food at both "
  "lunch and dinner, regularly. Grade 1 means full desire at one time and partial at the other. Grade 2 means eating at "
  "both times but without any desire. And grade 3 means eating only once, or not eating at all, for three or more days."),

 (42, "Objective Criteria \u2014 CBC / Hb Grading",
  "Now the objective criteria, that is the CBC. The haemoglobin values before and after the treatment will be compared. "
  "According to the WHO grading \u2014 grade 0 means no anaemia, grade 1 is mild anaemia, grade 2 is moderate anaemia with "
  "haemoglobin between 8 and 11, and grade 3 is severe anaemia with haemoglobin below 8. This gives us a clear, measurable "
  "result to compare."),

 (43, "Investigations",
  "These are the investigations I will do. Routine blood tests, including CBC and ESR. Biochemical tests, including random "
  "blood sugar, kidney function and liver function tests. I will also assess the Deha Prakriti, that is the body "
  "constitution of each patient, using an Ayurvedic proforma, to see if any particular Prakriti is more prone to this "
  "disease. And the patients will be advised to follow the Pathya and Apathya, that is the do's and don'ts, given in "
  "Ayurveda for Pandu Roga."),

 (44, "Posology (Dosage)",
  "This slide shows the posology, that is the dosage details. The drug is Murvadya Churna, taken from Gada Nigraha. Its "
  "actions are Deepana, Pachana, blood purifying, tridosha balancing, strengthening and rejuvenating. The dose is 3 grams, "
  "twice daily, taken with lukewarm water after meals, by the oral route. The duration of the treatment is 30 days, with a "
  "follow-up every 15 days."),

 (45, "Contents of Murvadya Churna",
  "Here are the contents of Murvadya Churna. The first drug is Murva, whose root is used. It does Deepana, Pachana and blood "
  "purification. The second is Bala, whose root is used. It is strengthening, rejuvenating and nourishing. The third is "
  "Chitrak, whose root is used. It kindles the digestive fire and helps in digestion. All three drugs are taken in equal parts."),

 (46, "Observation",
  "Now the observation. The assessment of Agni will be done before and after the Upashaya, using a related questionnaire. "
  "The overall effect of the treatment will be assessed after 15 days, based on the relief in the signs and symptoms, using "
  "a scoring pattern in a specially designed proforma."),

 (47, "Result",
  "The results will be graded as follows. Marked improvement means more than 75 percent relief. Moderate improvement means "
  "51 to 75 percent relief. Mild improvement means 25 to 50 percent relief. And no improvement means less than 25 percent "
  "relief in the signs and symptoms."),

 (48, "Statistical Analysis",
  "For the statistical analysis, all the data will be tabulated and analysed. Since this is a single-arm study, the values "
  "before and after treatment will be compared using the paired t-test, or the Wilcoxon signed-rank test, whichever is "
  "suitable. A p-value of less than 0.05 will be considered statistically significant. The data will be presented first as "
  "general observations like age and sex, and then as the results of the therapy in both the symptoms and the lab reports."),

 (49, "Discussion",
  "The observations will then be discussed on the basis of the Ayurvedic concepts, the clinical changes seen in the patients, "
  "and the modern laboratory parameters. The role of Agni, the response to Murvadya Churna, and the changes in the CBC "
  "parameters will all be interpreted together."),

 (50, "Summary & Conclusion",
  "In the summary and conclusion, the study will be summarised on the basis of the clinical observations, the subjective "
  "symptoms and the objective CBC values. A final conclusion will be drawn about the role of Agni in Pandu Roga, and the "
  "usefulness of Murvadya Churna in the Upashaya of this disease."),

 (51, "Ethical Considerations",
  "Now the ethical considerations. The study will begin only after clearance from the Institutional Ethics Committee at "
  "Varanasi. It will also be registered with CTRI before starting. The drug will be procured and standardised from the "
  "college pharmacy. Written informed consent will be taken from every patient at the time of registration. And if any "
  "patient's condition worsens during treatment, he or she will be withdrawn from the study."),

 (52, "Departmental Collaboration",
  "If required, I will take cooperation from the other departments of the college, after taking permission from the concerned "
  "authority. These include the departments of Rog Nidan, Kayachikitsa, Shalya Chikitsa, Ras Shastra and Bhaishajya Kalpana, "
  "Shalakya Tantra, Panchakarma, Kriya Sharir, Rachana Sharir, Samhita, Swasthavritta and Dravya Guna."),

 (53, "Time Limit",
  "The study will be completed within the time limit provided by the Research Advisory Committee, Varanasi."),

 (54, "References \u2014 Part 1",
  "These are my references. The first set includes the main classical Ayurvedic texts \u2014 Charaka Samhita, Sushruta "
  "Samhita, Ashtanga Hridaya, and Gada Nigraha \u2014 along with the specific chapters and verses I have used in this study."),

 (55, "References \u2014 Part 2",
  "This slide continues the references. It includes Dravyaguna Vijnana, Bhavaprakasha Nighantu, the English translation of "
  "Charaka Samhita, Madhava Nidana, and Harrison's textbook of internal medicine."),

 (56, "References \u2014 Part 3",
  "These references are the modern sources \u2014 Mohan's Textbook of Pathology, the WHO guidelines on haemoglobin cut-offs "
  "and anaemia, the National Family Health Survey, and the Anaemia Mukt Bharat guidelines of the Government of India."),

 (57, "References \u2014 Part 4",
  "And these are the recent research papers and dissertations related to Murvadya Churna and Pandu Roga that I have referred "
  "to for this study."),

 (58, "Thank You",
  "That brings me to the end of my presentation. I sincerely thank my guide, my co-guides, and all the respected teachers "
  "and members of the panel for your valuable time and attention. I am now happy to take any questions and suggestions. "
  "Thank you very much."),
]


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def build(path):
    doc = SimpleDocTemplate(path, pagesize=A4,
                            leftMargin=20*mm, rightMargin=20*mm,
                            topMargin=18*mm, bottomMargin=16*mm,
                            title="Presentation Speaking Script")
    ss = getSampleStyleSheet()
    title_style = ParagraphStyle("T", parent=ss["Title"], fontName="Times-Bold",
                                 fontSize=22, textColor=MAROON, leading=27, alignment=TA_CENTER)
    subtitle = ParagraphStyle("ST", parent=ss["Normal"], fontName="Times-Italic",
                              fontSize=12.5, textColor=DARK, leading=17, alignment=TA_CENTER)
    howto = ParagraphStyle("HT", parent=ss["Normal"], fontName="Times-Roman",
                           fontSize=11.5, textColor=DARK, leading=16, alignment=TA_CENTER)
    slide_head = ParagraphStyle("SH", parent=ss["Normal"], fontName="Times-Bold",
                                fontSize=13.5, textColor=MAROON, leading=17, spaceBefore=4, spaceAfter=4)
    body = ParagraphStyle("B", parent=ss["Normal"], fontName="Times-Roman",
                          fontSize=12.5, textColor=DARK, leading=18.5, alignment=TA_JUSTIFY,
                          spaceAfter=2)

    story = []
    story.append(Spacer(1, 40*mm))
    story.append(Paragraph("Presentation Speaking Script", title_style))
    story.append(Spacer(1, 5*mm))
    story.append(Paragraph("Slide-by-slide reading notes for the MD Ayurveda Synopsis presentation", subtitle))
    story.append(Spacer(1, 3*mm))
    story.append(Paragraph("\u201cTo Assess the Role of Agni in Etiopathogenesis of Pandu Roga along with CBC "
                           "Parameters and its Upashayatmak Parikshan with Murvadya Churna\u201d", subtitle))
    story.append(Spacer(1, 12*mm))
    story.append(Paragraph("Presented by Dr. Sneha Patel, M.D. (Ay.) Scholar", subtitle))
    story.append(Spacer(1, 18*mm))
    story.append(HRFlowable(width="60%", thickness=1, color=GOLD, hAlign="CENTER"))
    story.append(Spacer(1, 6*mm))
    story.append(Paragraph("How to use this script: keep this file open on your other screen. "
                           "The heading number matches the slide number. While a slide is shown on the projector, "
                           "read the matching part here in a calm, natural voice. You do not need to read the Sanskrit "
                           "verses word for word \u2014 you may recite them if you wish, then read the simple explanation.", howto))
    story.append(PageBreak())

    for num, ttl, text in SCRIPTS:
        story.append(Paragraph(f"SLIDE {num} \u2014 {esc(ttl)}", slide_head))
        story.append(HRFlowable(width="100%", thickness=0.6, color=GOLD, spaceBefore=1, spaceAfter=6))
        story.append(Paragraph(esc(text), body))
        story.append(Spacer(1, 7*mm))

    doc.build(story)
    print("PDF written:", path)


if __name__ == "__main__":
    build("/Users/udaysingh/Documents/Ayurveda_MD_Synopsis/Presentation_Speaking_Script.pdf")
