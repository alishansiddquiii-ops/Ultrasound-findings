from datetime import datetime
from zoneinfo import ZoneInfo
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Inches, Pt
import os

date = datetime.now(ZoneInfo("Asia/Kolkata")).strftime("%d/%m/%Y")

doc = Document()
normal_font = Pt(10)
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = normal_font

section = doc.sections[0]
usable_width = section.page_width - section.left_margin - section.right_margin

patient_name = input("ENTER PATIENT NAME: ").upper()
patient_age = input("ENTER PATIENT AGE: ")
patient_ref = input("ENTER REFFERED BY: ").upper()
patient_sex = input("ENTER PATIENT SEX: ").lower()

if patient_sex == "m":
  patient_sex = "MALE"
else:
  patient_sex = "FEMALE"

table = doc.add_table(rows=1, cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.autofit = False

left_width = usable_width - Inches(1.8)
right_width = Inches(1.8)

left_cell, right_cell = table.rows[0].cells
left_cell.width = left_width
right_cell.width = right_width


left_p = left_cell.paragraphs[0]
left_p.paragraph_format.space_after = Pt(0)
r_left = left_p.add_run(f"PATIENT NAME: {patient_name}\nREFERRED BY: {patient_ref}")
r_left.bold = True


right_p = right_cell.paragraphs[0]
right_p.alignment = 2  
right_p.paragraph_format.space_after = Pt(0)
r_right = right_p.add_run(f"AGE/SEX: {patient_age}/{patient_sex}\nDATE: {date}")
r_right.bold = True

if os.path.exists("./abdomen.docx"):
  os.remove("./abdomen.docx")

doc.save("./abdomen.docx")
