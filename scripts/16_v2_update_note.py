"""One-page v2 update note for MSSRF. Numbers read from the pipeline. Fill [bracketed] blanks before sending."""
import json
import pathlib

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Cm, Pt, RGBColor

ROOT = pathlib.Path(__file__).resolve().parents[1]
PRO = ROOT / "data" / "processed"
sv = json.loads((PRO / "survey_summary.json").read_text())
sn = json.loads((PRO / "sensor_summary.json").read_text())
STN = json.loads((PRO / "station_check.json").read_text())
CA, KK, NG = STN["43279099999"], STN["43346099999"], STN["43347099999"]
ll = pd.read_csv(PRO / "locality_lst.csv")
ll = ll[ll.status == "ok"]
hot = ll.sort_values("lst_mean_c", ascending=False).iloc[0]
cool = ll[ll.site == "perungudi"].sort_values("lst_mean_c").iloc[0]
night_red = round((sn["pairs"]["perungudi"]["night_reduction"] + sn["pairs"]["poompuhar"]["night_reduction"]) / 2, 1)
hold = round(sn["pairs"]["perungudi"]["control_night_mean"] - sn["pairs"]["perungudi"]["outdoor_night_mean"], 1)

doc = Document()
s = doc.sections[0]
s.left_margin = s.right_margin = Cm(1.7)
s.top_margin = s.bottom_margin = Cm(1.2)
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(10)
st.paragraph_format.space_after = Pt(2)


def p(text="", bold=False, size=None, color=None, italic=False):
    para = doc.add_paragraph()
    r = para.add_run(text)
    r.bold, r.italic = bold, italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return para


def h(text):
    para = p(text, bold=True, size=12, color="0F766E")
    para.paragraph_format.space_before = Pt(5)


def b(lead, text):
    para = doc.add_paragraph(style="List Bullet")
    para.add_run(lead).bold = True
    para.add_run(text)
    para.paragraph_format.space_after = Pt(2)


p("HeatWatch v2: what's new", bold=True, size=15)
p("Perungudi and Poompuhar · [Date] · Prince Avinash · independent prototype, not an MSSRF document", italic=True, size=9.5, color="5B6670")

h("Summary")
p("Version 2 checks the climate findings against real weather stations, adds satellite exposure for each locality, adds "
  "bilingual consent materials, and runs the survey and indoor-sensor parts of the system end to end. Survey responses and "
  "indoor readings are simulated (no field data exists yet) and labelled as such everywhere, so real data can replace them "
  "without changing anything else.")

h("1. Real: weather-station check")
b("Underestimate: ", f"against four NOAA station records, the grid runs {-CA['comparison']['tmax_bias_grid_minus_stn']:.1f}–{-NG['comparison']['tmax_bias_grid_minus_stn']:.1f} °C cooler on "
                    f"daily maximum and 3.5–6 °C cooler on the hottest days, so all danger-day counts are conservative.")
b("Trends: ", f"warm nights rise at Chennai airport ({CA['station_trends']['warm']['early']:.0f} → {CA['station_trends']['warm']['late']:.0f} a year) "
              f"and Karaikal ({KK['station_trends']['warm']['early']:.0f} → {KK['station_trends']['warm']['late']:.0f}). Chennai airport also shows hot days rising "
              f"({CA['station_trends']['hot']['early']:.0f} → {CA['station_trends']['hot']['late']:.0f}), which the grid missed; Karaikal does not.")

h("2. Real: surface temperature for each locality")
b("Method: ", "mean Landsat land surface temperature (Mar–Jun, 2021–2026) over land pixels in a 1 km circle around each "
              f"OpenStreetMap locality point; {len(ll)} localities across both sites.")
b("Result: ", f"{hot.locality} is hottest at {hot.lst_mean_c} °C; {cool.locality} is the coolest Perungudi locality at "
              f"{cool.lst_mean_c} °C. These values now drive the exposure part of the vulnerability index.")

h("3. Simulated: household survey pipeline, with consent materials")
ps, qs = sv["sites"]["perungudi"], sv["sites"]["poompuhar"]
b("Test: ", f"{sv['raw_rows']} submissions in the exact KoBoToolbox export format, including a duplicate and a 2.5-minute "
            f"interview. The cleaning rules removed both, leaving {sv['n']} households.")
b("Output: ", f"the Survey_Summary sheet and dashboard filled automatically (for example, {ps['pct_symptoms']}% and "
              f"{qs['pct_symptoms']}% of simulated households report a heat symptom). These figures describe the simulation, not the sites.")
b("Consent: ", "verbal survey script, sensor household consent form and heat-health card; the script is built into the KoBo form.")

h("4. Simulated: indoor sensor pilot, driven by real weather")
a = sn["pairs"]["perungudi"]
b("Test: ", "four virtual loggers in two pairs of asbestos-roof homes, one of each with a reflective roof coating, using a "
            "heat-balance model and real weather for 1–14 May 2026. All three planted faults were caught by the quality rules.")
b("Output: ", f"Indicator 1.2 is now calculated live from the sensor sheet: a {sn['indicator_1_2']} °C cut in the indoor afternoon "
              f"peak, but only {night_red} °C at night, while indoor nights stay about {hold} °C warmer than outdoors.")
b("Why it matters: ", "nights are where the 35-year trend is clearest. If real loggers confirm this pattern, the cooling pilots "
                      "should test night ventilation and shading alongside roof coatings.")

h("What is real and what is simulated")
t = doc.add_table(rows=1, cols=2)
t.style = "Light Grid Accent 1"
t.alignment = WD_TABLE_ALIGNMENT.CENTER
t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Real", "Simulated (to be replaced)"
rows = [("35-year weather analysis, checked against 3 datasets and 4 stations", "30 household survey responses"),
        ("Satellite heat maps and locality exposure", "Indoor temperature readings (outdoor weather is real)"),
        ("Survey form, codebook, cleaning rules, workbook formulas", "Project tracker figures (sample data)")]
for r in rows:
    c = t.add_row().cells
    c[0].text, c[1].text = r
for row in t.rows:
    for cell in row.cells:
        for para in cell.paragraphs:
            for run in para.runs:
                run.font.size = Pt(9.5)

h("Next")
p("Pilot the KoBo form with 5 households per site; deploy 3 real loggers after a 24-hour side-by-side calibration; "
  "digitise locality boundaries to replace the 1 km circles. Dashboard: https://lonesoull.github.io/heatwatch/dashboard/ · code: github.com/lonesoull/heatwatch")
cr = p("Credits: contains modified Copernicus Climate Change Service information; weather data by Open-Meteo.com; NOAA NCEI GSOD; "
       "Landsat courtesy of USGS; locality positions © OpenStreetMap contributors.", italic=True, size=7.5, color="5B6670")
out = ROOT / "docs" / "HeatWatch_v2_Update_Note.docx"
doc.save(out)
print("saved", out)
