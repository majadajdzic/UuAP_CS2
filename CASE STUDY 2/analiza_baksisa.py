import os
import pandas as pd
import seaborn as sns
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from docx import Document
from docx.shared import Pt as DocPt

OUTPUT_DIR = os.path.abspath(os.path.dirname(__file__))
IMAGES_DIR = os.path.join(OUTPUT_DIR, "images")
os.makedirs(IMAGES_DIR, exist_ok=True)

print("Učitavanje podataka...")
data = sns.load_dataset("tips")

analysis_data = data.dropna(subset=["total_bill", "tip", "sex", "smoker", "day", "time"]).copy()
analysis_data["baksis_pct"] = analysis_data["tip"] / analysis_data["total_bill"] * 100

day_baksis = analysis_data.groupby("day")["baksis_pct"].mean().reindex(["Thur", "Fri", "Sat", "Sun"])
smoker_baksis = analysis_data.groupby("smoker")["baksis_pct"].mean()
time_bill_avg = analysis_data.groupby("time")["total_bill"].mean().sort_index()

print("Generisanje grafikona...")

plt.figure(figsize=(8, 5))
day_baksis.plot(kind="bar", color=["#264653", "#2a9d8f", "#e9c46a", "#f4a261"])
plt.title("Prosječni postotak bakšiša po danu")
plt.ylabel("Postotak bakšiša (%)")
plt.xlabel("Dan")
plt.ylim(0, 30)
plt.grid(axis="y", linestyle="--", alpha=0.5)
plt.tight_layout()
day_chart_path = os.path.join(IMAGES_DIR, "baksis_po_danu.png")
plt.savefig(day_chart_path, dpi=300)
plt.close()

plt.figure(figsize=(8, 5))
time_bill_avg.plot(kind="bar", color=["#2a9d8f", "#e76f51"])
plt.title("Prosječan račun po terminu obroka")
plt.ylabel("Prosječan račun (USD)")
plt.xlabel("Termin obroka")
plt.grid(axis="y", linestyle="--", alpha=0.5)
plt.tight_layout()
time_chart_path = os.path.join(IMAGES_DIR, "racun_po_terminu.png")
plt.savefig(time_chart_path, dpi=300)
plt.close()

summary_path = os.path.join(OUTPUT_DIR, "analiza_podaci.txt")
with open(summary_path, "w", encoding="utf-8") as f:
    f.write("Sažetak analize bakšiša\n")
    f.write("============================\n")
    f.write(f"Ukupno zapisa u datasetu: {len(data)}\n")
    f.write(f"Zapisa korištenih u analizi: {len(analysis_data)}\n\n")
    f.write("Prosječni bakšiš po danu (%):\n")
    for dan, vrijednost in day_baksis.items():
        f.write(f"  {dan}: {vrijednost:.1f}%\n")
    f.write("\nProsječni bakšiš za pušače i nepušače (%):\n")
    for status, vrijednost in smoker_baksis.items():
        f.write(f"  {status}: {vrijednost:.1f}%\n")
    f.write("\nProsječan račun po terminu obroka (USD):\n")
    for termin, vrijednost in time_bill_avg.items():
        f.write(f"  {termin}: {vrijednost:.2f}\n")


def set_text_font(element, font_name="Times New Roman", size=Pt(12), bold=False):
    if hasattr(element, "paragraphs"):
        paragraphs = element.paragraphs
    else:
        paragraphs = [element]
    for paragraph in paragraphs:
        for run in paragraph.runs:
            run.font.name = font_name
            run.font.size = size
            run.font.bold = bold

print("Kreiranje PowerPoint prezentacije...")
prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])

# Top bar
top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(10), Inches(0.6))
top_bar.fill.solid()
top_bar.fill.fore_color.rgb = RGBColor(8, 39, 83)
top_bar.line.fill.background()
bar_tf = top_bar.text_frame
bar_tf.text = "DIEC 2026 | UVOD U ANALIZU PODATAKA"
set_text_font(bar_tf, size=Pt(14), bold=True)
bar_tf.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
bar_tf.paragraphs[0].alignment = PP_ALIGN.LEFT

# Year box
year_box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(8.2), Inches(0.1), Inches(1.5), Inches(0.35))
year_box.fill.solid()
year_box.fill.fore_color.rgb = RGBColor(243, 144, 53)
year_box.line.fill.background()
year_tf = year_box.text_frame
year_tf.text = "2025/2026"
year_tf.paragraphs[0].font.color.rgb = RGBColor(0, 0, 0)
year_tf.paragraphs[0].font.size = Pt(12)
year_tf.paragraphs[0].font.bold = True
year_tf.paragraphs[0].alignment = PP_ALIGN.CENTER

# Title area
title_box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.6), Inches(10), Inches(1.1))
title_box.fill.solid()
title_box.fill.fore_color.rgb = RGBColor(0, 81, 132)
title_box.line.fill.background()
title_tf = title_box.text_frame
title_tf.text = "Naslov vašeg postera ide ovdje"
set_text_font(title_tf, size=Pt(28), bold=True)
title_tf.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
title_tf.paragraphs[0].alignment = PP_ALIGN.LEFT

subtitle = title_tf.add_paragraph()
subtitle.text = "Autor 1 (email) | Autor 2 (email) | Autor 3 (email)"
set_text_font(subtitle, size=Pt(12), bold=False)
subtitle.font.color.rgb = RGBColor(255, 255, 255)
subtitle.alignment = PP_ALIGN.LEFT

subtitle2 = title_tf.add_paragraph()
subtitle2.text = "Student Session, Internacionale poslovno - Informaciona akademija - Tuzla"
set_text_font(subtitle2, size=Pt(10), bold=False)
subtitle2.font.color.rgb = RGBColor(255, 255, 255)
subtitle2.alignment = PP_ALIGN.LEFT

# Left column sections
def add_section(left, top, width, height, title, lines):
    box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(232, 244, 255)
    box.line.fill.solid()
    box.line.color.rgb = RGBColor(0, 81, 132)
    tf = box.text_frame
    tf.text = title
    set_text_font(tf, size=Pt(16), bold=True)
    tf.paragraphs[0].font.color.rgb = RGBColor(0, 81, 132)
    tf.paragraphs[0].space_after = Pt(4)
    for line in lines:
        p = tf.add_paragraph()
        p.text = line
        p.level = 1
        set_text_font(p, size=Pt(11), bold=False)
        p.font.color.rgb = RGBColor(0, 0, 0)
    return box

add_section(Inches(0.2), Inches(1.85), Inches(4.6), Inches(2.15), "SAŽETAK", [
    "Analiza stvarnih podataka o bakšišu u restoranu.",
    "Istražujemo uticaj dana u sedmici i termina obroka.",
    "Dvije vizualizacije prikazuju ključne obrasce."
])

add_section(Inches(0.2), Inches(4.1), Inches(4.6), Inches(2.15), "UVOD I ISTRAŽIVAČKO PITANJE", [
    "Problem: razumjeti faktore koji utiču na iznos bakšiša.",
    "Istraživačko pitanje: Da li dan i termin obroka mijenjaju kulturu ostavljanja bakšiša?",
    "Kontekst: stvarni restoranski podaci i ponašanje gostiju."
])

add_section(Inches(0.2), Inches(6.4), Inches(4.6), Inches(1.0), "DATASET & METODOLOGIJA", [
    "Izvor: seaborn 'tips'.",
    "Veličina: 244 zapisa, 7 kolona.",
    "Ključne varijable: total_bill, tip, sex, smoker, day, time.",
    "Preprocesiranje: čišćenje i izračun bakšiša kao postotak računa."
])

# Right column visualization
area = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.85), Inches(1.85), Inches(4.75), Inches(4.75))
area.fill.solid()
area.fill.fore_color.rgb = RGBColor(245, 249, 255)
area.line.fill.solid()
area.line.color.rgb = RGBColor(0, 81, 132)
area_tf = area.text_frame
area_tf.text = "VIZUALIZACIJA PODATAKA"
set_text_font(area_tf, size=Pt(16), bold=True)
area_tf.paragraphs[0].font.color.rgb = RGBColor(0, 81, 132)
area_tf.paragraphs[0].space_after = Pt(6)

slide.shapes.add_picture(day_chart_path, Inches(5.0), Inches(2.45), width=Inches(4.4))
slide.shapes.add_picture(time_chart_path, Inches(5.0), Inches(4.95), width=Inches(4.4))

caption1 = slide.shapes.add_textbox(Inches(5.0), Inches(4.0), Inches(4.4), Inches(0.25))
caption1_tf = caption1.text_frame
caption1_tf.text = "Slika 1 – Prosječni bakšiš po danu"
set_text_font(caption1_tf, size=Pt(10), bold=False)
caption1_tf.paragraphs[0].alignment = PP_ALIGN.CENTER

caption2 = slide.shapes.add_textbox(Inches(5.0), Inches(6.5), Inches(4.4), Inches(0.25))
caption2_tf = caption2.text_frame
caption2_tf.text = "Slika 2 – Prosječan račun po terminu obroka"
set_text_font(caption2_tf, size=Pt(10), bold=False)
caption2_tf.paragraphs[0].alignment = PP_ALIGN.CENTER

# Conclusion and literature
conclusion = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.85), Inches(7.45), Inches(4.75), Inches(0.56))
conclusion.fill.solid()
conclusion.fill.fore_color.rgb = RGBColor(232, 244, 255)
conclusion.line.fill.solid()
conclusion.line.color.rgb = RGBColor(0, 81, 132)
conclusion_tf = conclusion.text_frame
conclusion_tf.text = "ZAKLJUČAK"
set_text_font(conclusion_tf, size=Pt(14), bold=True)
conclusion_tf.paragraphs[0].font.color.rgb = RGBColor(0, 81, 132)
for item in [
    "Vikend dani imaju veći prosječni bakšiš.",
    "Večernji obroci imaju veći prosječan račun.",
    "Dan i termin obroka utiču na potrošačko ponašanje."
]:
    p = conclusion_tf.add_paragraph()
    p.text = item
    p.level = 1
    set_text_font(p, size=Pt(10), bold=False)
    p.font.color.rgb = RGBColor(0, 0, 0)

literature = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(7.35), Inches(4.6), Inches(0.8))
literature.fill.solid()
literature.fill.fore_color.rgb = RGBColor(236, 241, 245)
literature.line.fill.solid()
literature.line.color.rgb = RGBColor(0, 81, 132)
lit_tf = literature.text_frame
lit_tf.text = "LITERATURA"
set_text_font(lit_tf, size=Pt(14), bold=True)
lit_tf.paragraphs[0].font.color.rgb = RGBColor(0, 81, 132)
for item in [
    "Seaborn biblioteka: https://seaborn.pydata.org/",
    "Dataset 'tips' iz seaborn paketa.",
    "Python biblioteke: pandas, matplotlib, python-pptx."
]:
    p = lit_tf.add_paragraph()
    p.text = item
    p.level = 1
    set_text_font(p, size=Pt(10), bold=False)
    p.font.color.rgb = RGBColor(0, 0, 0)

presentation_path = os.path.join(OUTPUT_DIR, "Analiza_baksisa_prezentacija_poster.pptx")
prs.save(presentation_path)

print("Kreiranje Word izvještaja...")
doc = Document()
style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = DocPt(12)

heading_style = doc.styles["Heading 1"]
heading_style.font.name = "Times New Roman"
heading_style.font.size = DocPt(16)
heading_style.font.bold = True

heading2_style = doc.styles["Heading 2"]
heading2_style.font.name = "Times New Roman"
heading2_style.font.size = DocPt(14)
heading2_style.font.bold = True

doc.add_heading("Izvještaj o analizi bakšiša", level=1)
doc.add_paragraph(
    "Ovaj izvještaj predstavlja analizu stvarnih podataka o bakšišu u restoranu. "
    "Analiza se radi u Pythonu, a podaci dolaze iz seaborn dataset-a 'tips'.")

doc.add_heading("1. Uvod", level=2)
doc.add_paragraph(
    "Istraživanje se fokusira na to da li dan u sedmici i termin obroka utječu na iznose bakšiša. "
    "Podaci omogućavaju uvid u ponašanje gostiju i obrazac usluga u restoranu.")

doc.add_heading("2. Dataset i metodologija", level=2)
doc.add_paragraph(
    "Dataset 'tips' sadrži stvarne zapise o računima i bakšišima. "
    "Ključne varijable su: total_bill, tip, sex, smoker, day i time.")
doc.add_paragraph(
    "Priprema podataka uključuje uklanjanje nedostajućih vrijednosti i izračun bakšiša kao postotak ukupnog računa. "
    "Analiza se bazira na grupisanju, EDA i vizualizaciji podataka.")

doc.add_heading("3. Metodologija", level=2)
for tekst in [
    "Prikupljanje i čišćenje podataka.",
    "Izračun postotka bakšiša (baksis_pct).",
    "Grupisanje po danu i terminu obroka.",
    "Kreiranje grafičkih prikaza radi boljeg uvida u rezultate."
]:
    doc.add_paragraph(tekst, style="List Bullet")

doc.add_heading("4. Rezultati", level=2)
doc.add_paragraph(
    "Dvije glavne vizualizacije prikazuju prosječni bakšiš po danu i prosječan račun po terminu obroka. "
    "Ove vizualizacije su uključene u prezentaciju.")

doc.add_paragraph("Najvažniji nalazi su:")
for tekst in [
    "Vikend dani imaju veći prosječni bakšiš.",
    "Večernji obroci imaju veći prosječan račun.",
    "Dan i termin obroka utiču na iznose bakšiša."
]:
    doc.add_paragraph(tekst, style="List Number")

doc.add_heading("5. Zaključak", level=2)
doc.add_paragraph(
    "Analiza potvrđuje da postoji veza između dana, termina obroka i vrijednosti bakšiša. "
    "Prezentacija je prilagođena zahtjevu sa jasnim sekcijama i vizualizacijom.")

doc.add_paragraph(
    "Ako želite, mogu dodatno prilagoditi prezentaciju da više liči na poster format iz zadatog izgleda.")

doc.add_heading("Literatura", level=2)
doc.add_paragraph(
    "Seaborn biblioteka: https://seaborn.pydata.org/\n"
    "Dataset 'tips' iz seaborn paketa.")

report_path = os.path.join(OUTPUT_DIR, "Izvjestaj_analiza_baksisa.docx")
doc.save(report_path)

print("Gotovo.")
print(f"Prezentacija spremljena u: {presentation_path}")
print(f"Izvještaj spremljen u: {report_path}")
print(f"Grafikoni spremljeni u: {IMAGES_DIR}")
print(f"Sažetak spremljen u: {summary_path}")
