"""Printable consent pack: verbal survey consent script, sensor household consent form, heat-health card."""
import pathlib

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Cm, Pt, RGBColor

import consent_text as C

ROOT = pathlib.Path(__file__).resolve().parents[1]
doc = Document()
sec = doc.sections[0]
sec.left_margin = sec.right_margin = Cm(2.0)
sec.top_margin = sec.bottom_margin = Cm(1.6)
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(11)
st.paragraph_format.space_after = Pt(5)


def p(text="", bold=False, size=None, color=None, italic=False, after=None):
    para = doc.add_paragraph()
    r = para.add_run(text)
    r.bold, r.italic = bold, italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    if after is not None:
        para.paragraph_format.space_after = Pt(after)
    return para


def bullets(items, style="List Bullet"):
    for it in items:
        d = doc.add_paragraph(style=style)
        if isinstance(it, tuple):
            d.add_run(it[0] + ": ").bold = True
            d.add_run(it[1])
        else:
            d.add_run(it)
        d.paragraph_format.space_after = Pt(3)


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


NOTE = "[Bracketed] items are filled in by the implementing organisation."

# ---------------------------------------------------------------- A. survey script
p("A. Household survey: verbal consent script", bold=True, size=15, after=2)
p("Read aloud, word for word, before the first question. Version 1.0 · matches KoBo form heatwatch_hh_v1. " + NOTE,
  italic=True, size=9, color="5B6670")
for para_text in C.SURVEY_SCRIPT_EN:
    p(para_text)
p("Enumerator rules", bold=True, size=12, color="0F766E")
bullets(["Interview only an adult (18+) who lives in the household. Never interview a child alone.",
         "Ask for a private place if possible; health questions should not be overheard.",
         "Record consent in the form. If the answer is No, thank the person and leave; do not ask again later.",
         "Do not interview anyone who is unwell, during a family emergency, or who seems unsure: come back another day or skip the household.",
         "Never write names, phone numbers or house numbers anywhere in the form, including the notes field.",
         "After the interview, give the heat-health card (section C). If someone reports danger signs, explain where the nearest "
         "health centre is and that 108 is the ambulance number."])

# ---------------------------------------------------------------- B. sensor form
page_break()
p("B. Indoor temperature logger: household consent form", bold=True, size=15, after=2)
p("Two copies: one for the household, one filed offline (never scanned to the shared drive). " + NOTE, italic=True, size=9, color="5B6670")
p("Household code: ______________")
bullets(C.SENSOR_FORM_EN)
p("I have had this form read or explained to me, my questions have been answered, and I agree to have the device placed in my home.")
t = doc.add_table(rows=4, cols=2)
t.style = "Table Grid"
for i, label in enumerate(("Name of householder", "Signature or thumbprint", "Witness, if the householder cannot read", "Staff member and date")):
    t.rows[i].cells[0].text = label
    t.rows[i].height = Cm(1.1)
    t.rows[i].cells[0].width, t.rows[i].cells[1].width = Cm(6.5), Cm(10.5)
p("")
p("Withdrawal: device removed on ____/____/______.   Keep readings already collected?   Yes / No")

# ---------------------------------------------------------------- C. heat card
page_break()
p("C. Heat-health card (give after every interview)", bold=True, size=15, after=2)
p("Print on card and cut out. Content based on standard heat-health advice; check against the current state and NDMA heat "
  "action guidance before printing.", italic=True, size=9, color="5B6670")
p("Stay safe in the heat", bold=True, size=13)
bullets(C.HEAT_CARD_EN)

out = ROOT / "docs" / "Consent_Script_and_Forms.docx"
doc.save(out)
print("saved", out)
