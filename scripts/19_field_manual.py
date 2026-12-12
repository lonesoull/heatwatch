"""Field manual for enumerators and the daily data-check routine."""
import pathlib

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Cm, Pt, RGBColor

ROOT = pathlib.Path(__file__).resolve().parents[1]
doc = Document()
s = doc.sections[0]
s.left_margin = s.right_margin = Cm(1.9)
s.top_margin = s.bottom_margin = Cm(1.6)
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10.5)
st.paragraph_format.space_after = Pt(3)
for name, size in (("Heading 1", 13), ("Heading 2", 11)):
    h = doc.styles[name]
    h.font.name, h.font.size, h.font.bold = "Calibri", Pt(size), True
    h.font.color.rgb = RGBColor.from_string("0F766E")
    h.paragraph_format.space_before = Pt(9)
    h.paragraph_format.space_after = Pt(3)


def p(t, bold=False, italic=False, size=None, color=None):
    para = doc.add_paragraph()
    r = para.add_run(t)
    r.bold, r.italic = bold, italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return para


def bl(items, style="List Bullet"):
    for it in items:
        para = doc.add_paragraph(style=style)
        if isinstance(it, tuple):
            para.add_run(it[0]).bold = True
            para.add_run(it[1])
        else:
            para.add_run(it)
        para.paragraph_format.space_after = Pt(2)


def table(head, rows, widths, size=9.5):
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Light Grid Accent 1"
    for i, h in enumerate(head):
        t.rows[0].cells[i].text = ""
        t.rows[0].cells[i].paragraphs[0].add_run(h).bold = True
    for row in rows:
        c = t.add_row().cells
        for i, v in enumerate(row):
            c[i].text = str(v)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
            for para in row.cells[i].paragraphs:
                for r in para.runs:
                    r.font.size = Pt(size)


p("HeatWatch household survey: field manual", bold=True, size=18)
p("For enumerators, the field coordinator and the data assistant · Version 1.0 (draft) · form heatwatch_hh_v1", italic=True,
  size=9.5, color="5B6670")
p("Read with: Consent_Script_and_Forms.docx and Data_Management_Plan.docx.", italic=True, size=9.5, color="5B6670")

doc.add_heading("1. Who does what", level=1)
table(["Role", "Responsibilities"], [
    ("Enumerator (E01–E06)", "Finds households, reads the consent script, runs the interview on the phone, syncs data daily, fills the tally sheet."),
    ("Field coordinator", "Assigns localities and quotas, accompanies new enumerators on day 1, runs back-checks, handles incidents."),
    ("Data assistant", "Daily download and quality checks, feedback to the team each morning, progress against quotas, data security."),
], [4.5, 12.7])

doc.add_heading("2. Before you go out", level=1)
bl(["Phone charged, power bank charged, KoBoCollect installed, the current form version downloaded and tested once.",
    "Printed consent script, 20 heat-health cards, ID card, tally sheet, pen.",
    "Water (at least 2 litres), ORS sachets, cap or umbrella. You will be working in the heat too.",
    "Today's locality and quota from the field coordinator."])
doc.add_heading("Phone setup (once)", level=2)
bl(["KoBoCollect → Settings → Server: enter the project server URL and your enumerator login (given by the coordinator).",
    "Get Blank Form → heatwatch_hh_v1. Open it once and check it loads.",
    "The form works offline. Data stays on the phone until you send it, so do not delete or reinstall the app."], style="List Number")

doc.add_heading("3. Which households to visit", level=1)
bl([("Quotas: ", "60 % of interviews come from localities ranked 'High' on the vulnerability index; the coordinator gives the number per locality."),
    ("Start point: ", "begin at the landmark the coordinator names (temple, ration shop, school). Walk with buildings on your right."),
    ("Interval: ", "approach every 3rd dwelling. In a building with several homes, count each home as a dwelling."),
    ("One interview per household. ", "A household is people who usually live and eat together here."),
    ("Who answers: ", "an adult (18+) household member who knows about the home; ideally the person who manages the house."),
    ("If no one is home, the person refuses, or no adult is available: ", "mark it on the tally sheet and go to the next dwelling. Do not return to a refusal."),
    ("Limit: ", "no more than 8 interviews per enumerator per day, and no more than 3 in the same lane.")])

doc.add_heading("4. Approach and consent", level=1)
bl(["Greet respectfully, show your ID, and explain in one sentence why you are there.",
    "Read the consent script on the phone screen word for word. It appears just before the consent question.",
    "Ask for a place where others cannot overhear the health questions.",
    "If the answer is No, select No: the form ends. Thank them and leave.",
    "Do not interview anyone who is unwell, in a family emergency, or unsure. Come back another day or skip the household."])

doc.add_heading("5. Running the interview: notes on tricky questions", level=1)
table(["Question", "How to ask and record it"], [
    ("Household size", "Count people who usually live and eat here, including those away for less than 6 months. Exclude guests."),
    ("Aged 60+ / aged 0–6 / outdoor workers", "Count members. The form will not accept numbers above household size; if it refuses, re-check the household size."),
    ("Occupation", "The main earner's main work in the last 12 months."),
    ("Roof", "Look at the roof yourself if you can. Concrete with a tin sheet on top counts as 'metal'."),
    ("Floor level", "'Top floor' means the home sits directly under the roof of a multi-storey building. A single-storey house is 'Ground floor'."),
    ("Cooling devices", "Tick only devices that work. If none, choose 'None' alone."),
    ("Heat rating (day/night)", "Read the scale: 1 comfortable, 3 hot, 5 unbearable. Ask about April–June."),
    ("Cooling spend", "Extra money in a hot month: higher electricity bill for fans and coolers, ice, cold drinks. Accept an estimate; record rupees, not ranges."),
    ("Symptoms", "Anyone in the household, during last April–June. Read each option. If none, choose 'None' alone."),
    ("Work days lost", "Total for all household members in the last hot season. Estimate if needed."),
    ("Notes", "Only things that help interpret the answers. Never names, phone numbers or addresses."),
], [4.5, 12.7])
p("After the interview, give the heat-health card. If someone describes danger signs (confusion, fainting, very hot dry skin), "
  "tell them where the nearest health centre is and that 108 is the ambulance number.", italic=True, size=10)

doc.add_heading("6. Your safety in the heat", level=1)
bl(["Work 8:00–12:00 and 15:00–18:00. No fieldwork 12:00–15:00 from April to June.",
    "Drink water every 30 minutes; use ORS on hot days. Work in pairs within sight of each other.",
    "Stop and rest in shade if you feel dizzy, sick or confused; call the coordinator.",
    "Leave any situation that feels unsafe. Report dog bites, accidents or threats to the coordinator the same day."])

doc.add_heading("7. End of each day", level=1)
bl(["Send finalised forms: KoBoCollect → Send Finalized Form, on Wi-Fi or mobile data. Check the 'Sent' count matches your interviews.",
    "Give the tally sheet to the coordinator (counts only: approached, interviewed, refused, not home, not eligible).",
    "Charge the phone and power bank. Never delete forms from the phone until the coordinator confirms they reached the server."], style="List Number")

doc.add_heading("8. Daily data checks (data assistant)", level=1)
p("Every evening, export the data from KoBo (XML values and headers; select_multiple as one column) and run the checks. "
  "The same rules run in scripts/14 and in the Survey_QC sheet.")
table(["Check", "Rule", "Action"], [
    ("Duplicates", "Same hh_id submitted twice", "Keep the first; tell the enumerator to send once"),
    ("Too short", "Interview under 4 minutes", "Exclude; discuss with the enumerator next morning"),
    ("Consent", "Any record without consent = yes", "Delete from the analysis file"),
    ("Patterns by enumerator", "Same answers in a row, all 'None', many 5s or 1s, much shorter interviews than others", "Accompany the enumerator the next day"),
    ("Free text", "Names, numbers or addresses in notes", "Remove the text; remind the team"),
    ("Progress", "Interviews per locality vs quota", "Adjust tomorrow's assignments"),
], [3.3, 7.4, 6.5])
doc.add_heading("Back-checks", level=2)
p("Within 3 days, the coordinator revisits 10 % of interviewed households (chosen at random) and repeats 4 questions: "
  "household size, roof type, cooling devices and power cuts. More than one mismatch in a back-check means the enumerator is "
  "retrained and their recent interviews are reviewed.")

doc.add_heading("9. Daily timetable (April–June)", level=1)
table(["Time", "Activity"], [
    ("7:30", "Team briefing: yesterday's data feedback, today's localities and quotas"),
    ("8:00–12:00", "Interviews"),
    ("12:00–15:00", "Rest, lunch, sync forms where there is signal"),
    ("15:00–18:00", "Interviews"),
    ("18:00–18:30", "Send forms, hand in tally sheets"),
    ("Evening", "Data assistant runs the checks and prepares feedback"),
], [3.5, 13.7])

doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
doc.add_heading("Annex A. Daily tally sheet (no names)", level=1)
table(["Date", "Enum.", "Locality", "Approached", "Interviewed", "Refused", "Not home", "Not eligible"],
      [("", "", "", "", "", "", "", "")] * 8, [2.0, 1.5, 3.4, 2.0, 2.0, 1.8, 2.0, 2.5])
doc.add_heading("Annex B. Back-check form", level=1)
table(["hh_id", "Date", "Coordinator", "Household size", "Roof", "Devices", "Power cuts", "Mismatches"],
      [("", "", "", "", "", "", "", "")] * 6, [2.4, 1.8, 2.4, 2.0, 1.8, 2.2, 2.0, 2.6])

out = ROOT / "docs" / "Field_Manual_Enumerators.docx"
doc.save(out)
print("saved", out)
