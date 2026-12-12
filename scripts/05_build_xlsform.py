"""Build the KoBoToolbox XLSForm (survey / choices / settings) from survey_schema.py."""
import pathlib

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

import survey_schema as S

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / "survey"
OUT.mkdir(exist_ok=True)

wb = Workbook()
sv = wb.active
sv.title = "survey"
cols = ["type", "name", "label", "hint", "required", "relevant", "constraint", "constraint_message", "calculation", "appearance"]
sv.append(cols)
blank = [""] * (len(cols) - 2)
for meta in ("start", "end", "today"):
    sv.append([meta, meta] + blank)

rows = [("text", "enumerator", "Enumerator code (e.g. E01)", "Code only, not your name", "regex(., '^E[0-9]{2}$')",
         "Format E01-E99", "", True)]
rows += [(typ, name, label, hint, constraint, cmsg, relevant, required)
         for name, typ, label, hint, constraint, cmsg, relevant, required in S.QUESTIONS]
for typ, name, label, hint, constraint, cmsg, relevant, required in rows:
    appearance = "likert" if typ == "select_one scale5" else ("minimal" if typ == "select_one occupation" else "")
    sv.append([typ, name, label, hint, "true" if required else "", relevant, constraint, cmsg, "", appearance])
    if name == "n_age0_6":  # calculated fields after the household roster questions
        for cname, ctype, clabel, expr in S.CALCULATED:
            sv.append([ctype, cname, clabel, "", "", "", "", "", expr, ""])
sv.append(["note", "end_note", "Thank you. Please end the interview.", "", "", "${consent}='no'", "", "", "", ""])

ch = wb.create_sheet("choices")
ch.append(["list_name", "name", "label"])
for lname, opts in S.CHOICES.items():
    for code, lab in opts:
        ch.append([lname, code, lab])

st = wb.create_sheet("settings")
st.append(["form_title", "form_id", "version"])
st.append(["HeatWatch household heat survey", "heatwatch_hh_v1", "2026121203"])

for ws in wb.worksheets:
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0F766E")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 22
sv.column_dimensions["C"].width = 60

out = OUT / "HeatWatch_household_survey_XLSForm.xlsx"
wb.save(out)
print("saved", out, "| questions:", sum(1 for r in rows if r[0] != "note"))
