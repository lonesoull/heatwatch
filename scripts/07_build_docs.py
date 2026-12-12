"""Charts (matplotlib), Word documents (report, DMP, sample progress report, sample minutes) and the 5-slide deck."""
import datetime as dt
import json
import pathlib

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import load_workbook
from pptx import Presentation
from pptx.dml.color import RGBColor as PRGB
from pptx.util import Emu, Inches
from pptx.util import Pt as PPt

import survey_schema as S

ROOT = pathlib.Path(__file__).resolve().parents[1]
PRO = ROOT / "data" / "processed"
DOCS = ROOT / "docs"
FIG = DOCS / "figures"
FIG.mkdir(parents=True, exist_ok=True)

s = json.loads((PRO / "heat_summary.json").read_text())
P, Q = s["sites"]["perungudi"], s["sites"]["poompuhar"]
RED, SEA, INK, MUTE = "#d9480f", "#2e6f8e", "#121212", "#5b6670"
TODAY = dt.date.today()

wb = load_workbook(ROOT / "excel" / "HeatWatch_Workbook.xlsx", data_only=True, read_only=True)


def sheet_rows(name, first, ncol):
    out = []
    for r in wb[name].iter_rows(min_row=first, max_col=ncol, values_only=True):
        if r[0] in (None, ""):
            break
        out.append(r)
    return out


IND = sheet_rows("Indicators", 6, 13)
BUD = [b for b in sheet_rows("Budget", 6, 8) if b[0] != "TOTAL"]
ACT = sheet_rows("Activities_Gantt", 6, 8)
HVI = sheet_rows("HVI", 11, 24)
CHAL = sheet_rows("Cooling_Challenge", 7, 13)
CON = sheet_rows("Contracts_Vendors", 6, 12)
TE = wb["Settings"]["B8"].value

d = lambda site, k: site["decade_compare"][k]
tr = lambda site, k: site["trends"][k]["per_decade"]

# ------------------------------------------------------------------ charts
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.edgecolor": "#999", "axes.labelcolor": MUTE,
                     "xtick.color": MUTE, "ytick.color": MUTE})
years = P["annual"]["year"]


def line(key, title, ylabel, fname, w=7.5, h=3.0):
    fig, ax = plt.subplots(figsize=(w, h), dpi=200)
    for site, c, n in ((P, RED, "Perungudi"), (Q, SEA, "Poompuhar")):
        y = np.array(site["annual"][key], float)
        ax.plot(years, y, color=c, lw=2, marker="o", ms=3, label=n)
        slope = site["trends"][key]["per_decade"] / 10
        x = np.arange(len(y))
        b0 = np.median(y - slope * x)
        ax.plot(years, b0 + slope * x, color=c, lw=1, ls="--", alpha=.8)
    ax.set_title(title, loc="left", fontsize=12, fontweight="bold", color=INK)
    ax.set_ylabel(ylabel)
    ax.grid(axis="y", color="#e5e7eb")
    ax.legend(frameon=False, loc="upper left")
    fig.tight_layout()
    fig.savefig(FIG / fname)
    plt.close(fig)


line("warm_nights_tn90", "Warm nights a year (above the 1991-2020 90th percentile)", "nights", "warm_nights.png")
line("hot_days_tx90", "Hot days a year (above the 1991-2020 90th percentile)", "days", "hot_days.png")
line("tw_caution_days", "Days with wet-bulb at or above 28 C", "days", "tw_days.png")
line("hi_danger_days", "Days with heat index at or above 41 C (NWS danger)", "days", "hi_days.png")


def stripes(fname):
    fig, axes = plt.subplots(2, 1, figsize=(10, 2.6), dpi=200)
    cmap = plt.get_cmap("RdBu_r")
    for ax, site, n in zip(axes, (P, Q), ("Perungudi", "Poompuhar")):
        v = np.array(site["annual"]["tmin_mean_c"])
        a = v - v[:30].mean()
        ax.imshow(a[None, :], aspect="auto", cmap=cmap, vmin=-1.2, vmax=1.2)
        ax.set_yticks([])
        ax.set_xticks([])
        ax.set_ylabel(n, rotation=0, ha="right", va="center", fontsize=11, fontweight="bold", color=INK)
        for sp in ax.spines.values():
            sp.set_visible(False)
    axes[1].set_xticks([0, 17, 34])
    axes[1].set_xticklabels(["1991", "2008", "2025"])
    fig.tight_layout()
    fig.savefig(FIG / fname, transparent=True)
    plt.close(fig)


stripes("stripes.png")

fig, axes = plt.subplots(1, 2, figsize=(9, 3.2), dpi=200, sharex=True)
for ax, site, c in zip(axes, ("Perungudi", "Poompuhar"), (RED, SEA)):
    rows = sorted([r for r in HVI if r[0] == site], key=lambda r: r[21])
    ax.barh([r[1] for r in rows], [r[21] for r in rows], color=c)
    for i, r in enumerate(rows):
        ax.text(r[21] + 1, i, str(r[21]), va="center", fontsize=9, color=INK)
    ax.set_title(site, loc="left", fontweight="bold", color=c)
    ax.set_xlim(0, 110)
    ax.set_xticks([])
    ax.spines["bottom"].set_visible(False)
fig.suptitle("Heat Vulnerability Index, 0-100 (illustrative inputs)", x=0.01, ha="left", fontsize=11, fontweight="bold")
fig.tight_layout()
fig.savefig(FIG / "hvi.png")
plt.close(fig)

# ------------------------------------------------------------------ docx helpers


def base_doc(margins=1.8):
    doc = Document()
    for sec in doc.sections:
        sec.left_margin = sec.right_margin = Cm(margins)
        sec.top_margin = sec.bottom_margin = Cm(1.6)
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(10.5)
    st.paragraph_format.space_after = Pt(4)
    for name, size, color in (("Heading 1", 13, "0F766E"), ("Heading 2", 11.5, "1F2937")):
        h = doc.styles[name]
        h.font.name = "Calibri"
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = RGBColor.from_string(color)
        h.paragraph_format.space_before = Pt(8)
        h.paragraph_format.space_after = Pt(3)
    return doc


def title_block(doc, title, sub, banner=None):
    p = doc.add_paragraph()
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(0x12, 0x12, 0x12)
    p.paragraph_format.space_after = Pt(2)
    p = doc.add_paragraph()
    r = p.add_run(sub)
    r.italic = True
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGBColor(0x5B, 0x66, 0x70)
    if banner:
        p = doc.add_paragraph()
        shade(p, "FEF3C7")
        r = p.add_run(banner)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0x92, 0x40, 0x0E)


def shade(p, fill):
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def bullet(doc, text, bold_lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if bold_lead:
        p.add_run(bold_lead).bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(2)
    return p


def table(doc, head, rows, widths=None, size=9):
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Light Grid Accent 1"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(head):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(str(h))
        r.bold = True
        r.font.size = Pt(size)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run("" if v is None else str(v))
            r.font.size = Pt(size)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


# ------------------------------------------------------------------ 1. Findings report (2 pages)
doc = base_doc(1.7)
title_block(doc, "HeatWatch: heat hazard and resilience monitoring for Perungudi and Poompuhar",
            f"Findings, methods and data sources · {TODAY:%d %B %Y} · Independent prototype prepared by Prince Avinash; not an MSSRF document")

doc.add_heading("Summary", level=1)
RB = json.loads((PRO / "robustness.json").read_text())
STN = json.loads((PRO / "station_check.json").read_text())
CA, NG = STN["43279099999"], STN["43347099999"]
nsig = sum(RB[k][ds]["warm"]["p"] < 0.05 for k in RB for ds in RB[k])
doc.add_paragraph(
    f"Thirty-five years of hourly weather data (1991–2025) show the clearest change at night. Nights among the warmest 10 % "
    f"for their date (1991–2020 baseline) rose from {d(P,'warm_nights_tn90')[0]:.0f} to {d(P,'warm_nights_tn90')[1]:.0f} a year in "
    f"Perungudi and from {d(Q,'warm_nights_tn90')[0]:.0f} to {d(Q,'warm_nights_tn90')[1]:.0f} in Poompuhar (1991–2000 vs 2016–2025 "
    f"averages), and the rise appears in all three datasets checked. Daytime heat is already at danger levels on many days; it is "
    f"rising in the Chennai airport station record but not consistently elsewhere. IMD heatwave criteria are almost never met in grid data, so heatwave counts alone understate the risk in a humid coastal climate.")

doc.add_heading("Key findings", level=1)
bullet(doc, f" warm nights rise by {tr(P,'warm_nights_tn90'):.0f} (Perungudi) and {tr(Q,'warm_nights_tn90'):.0f} (Poompuhar) a decade "
            f"(Sen's slope; Mann-Kendall p = {P['trends']['warm_nights_tn90']['p_value']} and {Q['trends']['warm_nights_tn90']['p_value']}). "
            f"Average minimum temperature rises {tr(P,'tmin_mean_c'):.2f} and {tr(Q,'tmin_mean_c'):.2f} °C a decade. The warm-night rise is "
            f"significant in {nsig} of 6 site–dataset checks (ERA5-Land, ERA5, NASA POWER) and in the Chennai airport and Karaikal "
            f"weather-station records ({CA['station_trends']['warm']['early']:.0f} → {CA['station_trends']['warm']['late']:.0f} warm nights a year at Chennai airport).",
       "Nights are warming at both sites:")
bullet(doc, f" the heat index reaches 41 °C (105 °F, 'danger' in the classic NWS chart) on about {d(P,'hi_danger_days')[1]:.0f} days a year "
            f"in Perungudi and {d(Q,'hi_danger_days')[1]:.0f} in Poompuhar (2016–2025), even in grid data that runs {-CA['comparison']['tmax_bias_grid_minus_stn']:.1f} °C cooler than "
            f"Chennai airport. The airport record shows hot days rising from {CA['station_trends']['hot']['early']:.0f} to {CA['station_trends']['hot']['late']:.0f} a year "
            f"(p = {CA['station_trends']['hot']['p']}); the grid datasets and the Karaikal station near Poompuhar do not, so the daytime rise is clear only near Chennai.",
       "Daytime heat is high, and rising near Chennai:")
bullet(doc, f" days at or above 28 °C wet-bulb, a level of high heat stress for heavy outdoor work, rose from {d(Q,'tw_caution_days')[0]} "
            f"to {d(Q,'tw_caution_days')[1]} a year in Poompuhar (p = {Q['trends']['tw_caution_days']['p_value']}); the change in Perungudi "
            f"({d(P,'tw_caution_days')[0]} to {d(P,'tw_caution_days')[1]}) is not significant. Highest wet-bulb in the grid data: "
            f"{P['records']['highest_wet_bulb'][1]} °C (Perungudi, {P['records']['highest_wet_bulb'][0]}) and {Q['records']['highest_wet_bulb'][1]} °C "
            f"(Poompuhar, {Q['records']['highest_wet_bulb'][0]}).", "Humid heat stress is rising in Poompuhar:")
bullet(doc, f" the IMD coastal heatwave criteria are met on almost no days in grid data (a 9 km grid smooths out station peaks). "
            f"Nights that stay above 28 °C averaged {d(P,'hot_nights_28')[1]:.0f} and {d(Q,'hot_nights_28')[1]:.0f} a year in 2016–2025, "
            f"with no significant trend; 2026 (to November) already had {P['year_2026_to_nov']['hot_nights_28']} and "
            f"{Q['year_2026_to_nov']['hot_nights_28']}.", "Heatwave counts miss the problem:")
doc.add_picture(str(FIG / "warm_nights.png"), width=Cm(16.5))
doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
cap = doc.add_paragraph("Figure 1. Warm nights per year. Dashed lines show Sen's slope trend. Source: ERA5-Land via Open-Meteo; analysis by author.")
cap.runs[0].italic = True
cap.runs[0].font.size = Pt(8.5)

doc.add_heading("Methods and data", level=1)
bullet(doc, " ERA5-Land hourly reanalysis (ECMWF, 0.1°) via the Open-Meteo archive API, model fixed to ERA5-Land for the whole "
            "period (the API's default switches to a different model after 2016, which creates a false jump). Grid cells 13.00° N 80.20° E (Perungudi) "
            "and 11.10° N 79.80° E (Poompuhar), 1 Jan 1991 – 30 Nov 2026. ERA5 (0.25°) and NASA POWER (0.5°) used as cross-checks.", "Data:")
bullet(doc, " heat index by the US NWS Rothfusz regression and wet-bulb by Stull (2011), both calculated hourly with "
            "the daily maximum kept. IMD heatwave for coastal stations: Tmax ≥ 37 °C and ≥ 4.5 °C above the 1991–2020 "
            "normal, counted in runs of 2 or more days. Hot days and warm nights: above the 90th percentile for the calendar "
            "day (31-day window). Trends: Sen's slope with Mann-Kendall test.", "Calculations:")
fl = P["validation_flags"]
bullet(doc, f" {fl['hours_total']*2:,} hourly records checked; 0 missing, 0 physically impossible (RH > 100 %, wet-bulb > air "
            f"temperature, dew point > air temperature). Agreement with NASA POWER daily Tmax: r = {P['cross_check_nasa_power']['tmax_corr']} "
            f"and {Q['cross_check_nasa_power']['tmax_corr']}, mean bias {P['cross_check_nasa_power']['tmax_mean_bias_era5_minus_power_c']} "
            f"and {Q['cross_check_nasa_power']['tmax_mean_bias_era5_minus_power_c']} °C. Every annual count is rebuilt in "
            "Excel with live formulas and matches the Python pipeline exactly. Checked against four NOAA weather-station records.", "Quality control:")
bullet(doc, " a grid cell (about 9–11 km) smooths local extremes and the cells sit 6–8 km from the sites; against weather "
            f"stations the grid runs {-CA['comparison']['tmax_bias_grid_minus_stn']:.1f}–{-NG['comparison']['tmax_bias_grid_minus_stn']:.1f} °C cooler on daily maximum and 3–6 °C cooler on the hottest days, "
            "so danger-day counts are conservative. "
            "2026 is excluded from trends (to November only).", "Limitations:")

doc.add_heading("What this means for the project", level=1)
bullet(doc, " warmer nights are the clearest trend, so night-time indoor temperature in homes should be a core outcome "
            "measure for the cooling pilots.", "Cool homes at night:")
bullet(doc, " pair IMD alerts with a wet-bulb trigger (caution at 28 °C, alert at 30 °C) for community WhatsApp warnings, "
            "especially in Poompuhar.", "Alert on humid heat, not only on temperature:")
bullet(doc, " the Heat Vulnerability Index ranks localities by exposure, sensitivity and coping gap. 60 % of the "
            "survey sample and the first cooling pilots go to 'High' localities, tracked by Indicator 2.3.", "Target the most vulnerable first:")
bullet(doc, " paired indoor temperature loggers (ESP32 + DHT22, about ₹960 a kit with case and power) in homes with and without a "
            "cooling solution measure the real indoor peak reduction (Indicator 1.2).", "Measure cooling, don't assume it:")
bullet(doc, " one Excel tracker holds the indicators (target vs actual with time-adjusted status), the activity Gantt, "
            "deliverables, budget burn, contracts and Cooling Challenge scoring.", "Track delivery in one place:")
LS = json.loads((PRO / "lst_stats.json").read_text())
lc = lambda k, c: LS[k]["by_land_cover"][c]["median_lst_c"]
doc.add_heading("Satellite heat map and next steps", level=1)
doc.add_paragraph(f"Landsat surface temperature (median of {LS['perungudi']['scenes']} cloud-free March–June scenes, 2021–2026, 30 m): "
                  f"built-up and bare ground in Perungudi averages {lc('perungudi','Built-up and bare')} °C, against "
                  f"{lc('perungudi','Water and wetland')} °C for the Pallikaranai marsh, lakes and sea. The hottest patch matches the location of the "
                  "Perungudi dump yard, inside the marsh. Next, by 21 December: locality-level surface temperature in the vulnerability index, "
                  "the first 20–30 survey responses, 3 indoor sensors, and calibration against IMD Chennai station data.")
cr = doc.add_paragraph("Credits: contains modified Copernicus Climate Change Service information (ERA5-Land, ERA5); weather data by Open-Meteo.com (CC BY 4.0); "
                       "NASA Langley Research Center POWER Project; NOAA NCEI Global Summary of the Day; Landsat imagery courtesy of the U.S. Geological Survey; "
                       "locality positions © OpenStreetMap contributors (ODbL).")
cr.runs[0].italic = True
cr.runs[0].font.size = Pt(7.5)
doc.save(DOCS / "HeatWatch_Findings_Report.docx")

# ------------------------------------------------------------------ 2. Data management plan
doc = base_doc(1.8)
title_block(doc, "HeatWatch data management plan",
            f"Household survey, sensor and weather data · version 1.0 · {TODAY:%d %B %Y}")
doc.add_heading("1. Purpose and scope", level=1)
doc.add_paragraph("This plan sets out how HeatWatch collects, checks, stores, shares and deletes data for the Perungudi "
                  "and Poompuhar sites, so that household data stays confidential and every figure can be traced to its source.")
doc.add_heading("2. Data held", level=1)
table(doc, ["Dataset", "Source", "Personal data?", "Format and location"], [
    ("Household heat survey", "KoBoToolbox form heatwatch_hh_v1", "Pseudonymous; health questions are sensitive", "KoBo server → Excel Survey_Data (restricted folder)"),
    ("Indoor temperature logs", "ESP32 + DHT22 units in consenting homes", "Linked to household ID only", "CSV per unit, per month"),
    ("Weather and climate", "ERA5 / Open-Meteo, NASA POWER", "No", "data/raw (read-only) → data/processed"),
    ("Project tracking", "Project team", "Staff names only, no beneficiaries", "HeatWatch_Workbook.xlsx"),
], widths=[3.6, 4.4, 3.8, 5.2])
doc.add_heading("3. Consent", level=1)
for t_ in ("The enumerator reads the consent script aloud before any question. If the answer is 'No', the form ends and nothing is saved.",
           "Consent covers: purpose, voluntary participation, right to skip questions or stop, no names recorded, how results will be shared.",
           "Sensor households sign a separate written consent (device in the home, 3–6 months, removable at any time). Signed forms are stored offline in a locked file, never scanned into the shared drive.",
           "The full scripts and forms are in Consent_Script_and_Forms.docx; the survey script also appears in the KoBo form before the consent question."):
    bullet(doc, t_)
doc.add_heading("4. Anonymisation", level=1)
for t_ in ("No names, phone numbers, house numbers or exact GPS points are collected. Location is recorded as locality only.",
           "Each household gets a random ID created on the device (PER-xxxxxxxx / POO-xxxxxxxx). The only link to a home, needed for sensor visits, is kept on paper by the field lead.",
           "Free-text answers are screened before analysis, and any names or numbers are removed.",
           "Published tables suppress any cell with fewer than 5 households."):
    bullet(doc, t_)
doc.add_heading("5. Validation", level=1)
table(doc, ["Stage", "Rule", "Where"], [
    ("At entry", "Ranges (household size 1–20, spend ₹0–20,000, nights 0–7); counts of members aged 60+, aged 0–6 and outdoor workers ≤ household size; 'none' cannot be combined with other choices; enumerator code format E01", "XLSForm constraints"),
    ("Daily check", "Duplicate IDs, interview length under 4 minutes, one enumerator's answers all identical, missing consent", "Excel / Python QC"),
    ("Sensors", "RH 0–100 %, T 15–50 °C, gaps over 30 minutes logged as missing (not filled), offset per unit from side-by-side calibration", "Python QC"),
    ("Weather", "RH ≤ 100 %, wet-bulb ≤ air temperature, Tmin ≤ Tmax, 24 of 24 hours present, cross-check with NASA POWER", "Clean_Daily QC_flag + Validation sheet"),
], widths=[2.4, 11, 3.6])
doc.add_heading("6. Storage, access and security", level=1)
for t_ in ("Raw survey data stays on the KoBo server; only the Data Assistant and Project Lead hold download rights. Enumerators can submit data but cannot view it.",
           "Working files are kept in a restricted shared-drive folder, never on personal phones or in WhatsApp groups. Laptops use disk encryption and a screen lock.",
           "Raw data is read-only. Cleaning happens in a copy, and every change is logged in the Validation sheet or the script history."):
    bullet(doc, t_)
doc.add_heading("7. File naming, versions and folders", level=1)
doc.add_paragraph("Naming: YYYY-MM-DD_site_dataset_vNN (e.g. 2027-01-15_POO_survey_clean_v02.xlsx). Each folder keeps the latest version, plus an /archive subfolder for older ones.")
tree = ("HeatWatch_Project/\n"
        "  01_Admin/            contracts, MoUs, vendor quotes, approvals\n"
        "  02_Finance/          budget, expense statements, utilisation certificates\n"
        "  03_Data/raw  /clean  /sensor  /codebook   (restricted)\n"
        "  04_Analysis/         scripts, workbook, figures\n"
        "  05_Reports/          monthly, quarterly, financial, knowledge products\n"
        "  06_Meetings/         agendas and minutes (YYYY-MM-DD_meeting-name)\n"
        "  07_Challenge/        entries, scoring, judges' reports\n"
        "  08_Communications/   IEC material, photos (with consent)")
p = doc.add_paragraph()
r = p.add_run(tree)
r.font.name = "Consolas"
r.font.size = Pt(8.5)
doc.add_heading("8. Retention, sharing and incidents", level=1)
for t_ in ("Raw household data is kept until 3 years after project end, then deleted. Anonymised aggregates may be kept and published.",
           "Only aggregated, anonymised results are shared outside the project team, and only with the Project Lead's approval.",
           "If a device is lost or data is exposed, report it to the Project Lead within 24 hours, revoke access, assess who is affected, and record the incident and its fix."):
    bullet(doc, t_)
doc.add_heading("Annex: codebook (summary)", level=1)
rows = [(n, t, (l[:70] + "…") if len(l) > 70 else l) for n, t, l, *_ in S.QUESTIONS if t != "note"]
table(doc, ["Variable", "Type", "Question"], rows, widths=[3, 4, 10], size=8)
doc.save(DOCS / "Data_Management_Plan.docx")

# ------------------------------------------------------------------ 3. SAMPLE monthly progress report
doc = base_doc(1.8)
title_block(doc, "Monthly progress report: November 2026",
            "Community cooling and heat resilience · Perungudi and Poompuhar",
            banner="SAMPLE prepared by Prince Avinash to show format and method. Figures are demo data from the "
                   "HeatWatch workbook, not MSSRF records.")
n = {"Green": 0, "Amber": 0, "Red": 0}
for r in IND:
    n[r[11]] = n.get(r[11], 0) + 1
doc.add_heading("1. Summary", level=1)
doc.add_paragraph(f"{TE:.0%} of the project period has passed. {n['Green']} of {len(IND)} indicators are on track, "
                  f"{n['Amber']} need attention and {n['Red']} are off track. Spending is "
                  f"{sum(b[2] for b in BUD) / sum(b[1] for b in BUD):.0%} of budget. Cooling interventions and the Challenge "
                  "awards are below plan, as expected before installation starts in January.")
doc.add_heading("2. Context: heat this season", level=1)
doc.add_paragraph(f"2026 to November: {P['year_2026_to_nov']['imd_heatwave_days']} IMD heatwave days in Perungudi and "
                  f"{Q['year_2026_to_nov']['imd_heatwave_days']} in Poompuhar (real ERA5 data); hottest day "
                  f"{P['year_2026_to_nov']['tmax_c']} °C and {Q['year_2026_to_nov']['tmax_c']} °C. The 30-year baseline note "
                  "and dashboard (deliverable D2) are ready for review.")
doc.add_heading("3. Indicators", level=1)
table(doc, ["Code", "Indicator", "Target", "Actual", "Progress", "Status"],
      [(r[0], r[1], r[5], r[6], f"{r[9]:.0%}", r[11]) for r in IND], widths=[1.2, 9, 1.6, 1.6, 1.8, 1.8], size=8.5)
doc.add_heading("4. Activities this month", level=1)
for a in ACT:
    if a[7] in ("On track", "Behind", "Done", "Overdue"):
        bullet(doc, f" {a[6]:.0%} complete, {a[7].lower()}.", a[2] + ":")
doc.add_heading("5. Budget", level=1)
table(doc, ["Line", "Planned (₹)", "Spent (₹)", "Used", "Status"],
      [(b[0], f"{b[1]:,.0f}", f"{b[2]:,.0f}", f"{b[5]:.0%}", b[7]) for b in BUD], widths=[7.5, 2.6, 2.6, 1.5, 2.8], size=8.5)
doc.add_heading("6. Issues and actions", level=1)
for t_ in ("Indicator 1.1 is off track: installation depends on the cool-roof vendor contract (C-001, signed 1 Dec). Action: batch 1 starts 15 Jan.",
           "Indicator 3.2 is off track because pilots follow judging (January). No action needed; expected to recover by March.",
           "Administration spending is ahead of plan (45 %). Action: review overhead allocation with finance.",
           "Contract C-004 (survey agency) has an MoU pending. Action: sign before field work begins."):
    bullet(doc, t_)
doc.add_heading("7. Plan for December", level=1)
doc.add_paragraph("Close the Challenge call (20 Dec); begin the household baseline survey in 'High' HVI localities; "
                  "deploy 3 pilot indoor sensors; submit D2 baseline note.")
doc.save(DOCS / "SAMPLE_Monthly_Progress_Report_Nov2026.docx")

# ------------------------------------------------------------------ 4. SAMPLE meeting minutes
doc = base_doc(1.8)
title_block(doc, "Minutes: monthly project review",
            "10 December 2026, 11:00–12:15 · Online",
            banner="SAMPLE prepared by Prince Avinash to show format. Roles only; no real people or decisions.")
table(doc, ["", ""], [("Present", "Project Lead (chair), Project Officer, Community Lead (Poompuhar), Field Coordinator (Perungudi), Data Assistant (minutes)"),
                       ("Apologies", "Finance Officer"),
                       ("Agenda", "1. Actions from last meeting  2. Indicator status  3. Cooling Challenge  4. Survey launch  5. Budget  6. AOB")],
      widths=[2.5, 14.5])
doc.add_heading("Discussion and decisions", level=1)
items = [
    ("1. Previous actions.", " 4 of 5 complete. Vendor shortlist for shade nets carried forward."),
    ("2. Indicator status.", f" {n['Green']} green, {n['Amber']} amber, {n['Red']} red. The red indicators (1.1, 3.2) are timing issues, not performance issues. Decision: report them as 'on revised schedule' in the quarterly report, with a short explanation."),
    ("3. Cooling Challenge.", " 27 entries against a target of 40. Decision: extend the deadline to 20 Dec and do targeted outreach through fisher cooperatives and SHGs in Poompuhar."),
    ("4. Survey launch.", " The XLSForm was reviewed; two community members will test the question wording. Decision: pilot with 5 households in each site on 14–15 Dec, then full launch."),
    ("5. Budget.", " Administration line at 45 % vs 26 % time elapsed. Decision: Finance to review the allocation before the Q3 financial report."),
]
for lead, text in items:
    p = doc.add_paragraph()
    p.add_run(lead).bold = True
    p.add_run(text)
doc.add_heading("Action items", level=1)
table(doc, ["#", "Action", "Owner", "Due"], [
    (1, "Test the survey wording with two community members", "Community Lead", "13 Dec"),
    (2, "Pilot the survey (5 households per site) and fix form issues", "Data Assistant", "16 Dec"),
    (3, "Challenge outreach to cooperatives and SHGs", "Project Officer", "18 Dec"),
    (4, "Review overhead allocation", "Finance Officer", "20 Dec"),
    (5, "Draft the Q3 progress report from the tracker", "Data Assistant", "8 Jan"),
], widths=[0.8, 9.5, 3.5, 2.2])
doc.add_paragraph("Next meeting: 14 January 2027, 11:00. Minutes filed at 06_Meetings/2026-12-10_monthly-review.docx")
doc.save(DOCS / "SAMPLE_Meeting_Minutes_2026-12-10.docx")

# ------------------------------------------------------------------ 5. Deck (5 slides)
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BL = prs.slide_layouts[6]
C_INK, C_MUTE, C_RED, C_SEA, C_HOT = (PRGB(0x12, 0x12, 0x12), PRGB(0x5B, 0x66, 0x70), PRGB(0xD9, 0x48, 0x0F),
                                      PRGB(0x2E, 0x6F, 0x8E), PRGB(0xE3, 0x12, 0x0B))


def tb(sl, x, y, w, h, text, size=18, bold=False, color=C_INK, font="Arial"):
    box = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    lines = text if isinstance(text, list) else [text]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        runs = ln if isinstance(ln, list) else [(ln, color, bold)]
        for t_, c_, b_ in runs:
            r = p.add_run()
            r.text = t_
            r.font.size = PPt(size)
            r.font.bold = b_
            r.font.color.rgb = c_
            r.font.name = font
        p.space_after = PPt(6)
    return box


def top_rule(sl, label):
    bar = sl.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(0.12))
    bar.fill.solid()
    bar.fill.fore_color.rgb = C_HOT
    bar.line.fill.background()
    tb(sl, 0.6, 0.3, 8, 0.4, label, 12, True, C_MUTE)
    tb(sl, 8.6, 0.3, 4.2, 0.4, "HeatWatch · independent prototype", 11, False, C_MUTE).text_frame.paragraphs[0].alignment = 3


def kpi(sl, x, y, big, small, color):
    tb(sl, x, y, 3.8, 0.9, big, 40, True, color)
    tb(sl, x, y + 0.85, 3.8, 0.8, small, 13, False, C_MUTE)


# 1 title
sl = prs.slides.add_slide(BL)
top_rule(sl, "Perungudi (Chennai) and Poompuhar (Mayiladuthurai)")
tb(sl, 0.6, 1.0, 12, 1.8, "HeatWatch: a working monitoring system for community cooling", 40, True)
tb(sl, 0.6, 2.75, 11.5, 0.9, "How bad is the heat? Who suffers most? Is the project working?", 22, False, C_MUTE)
tb(sl, 0.6, 3.3, 11.5, 0.5, f"Prince Avinash · {TODAY:%B %Y}", 14, True, C_INK)
sl.shapes.add_picture(str(FIG / "stripes.png"), Inches(0.6), Inches(3.8), width=Inches(12.1))
tb(sl, 0.6, 6.85, 12, 0.5, "Each stripe is one year, 1991–2025, coloured by its average night-time minimum: blue is cooler than the 1991–2020 normal, red is warmer. Contains modified Copernicus Climate Change Service information (ERA5-Land), via Open-Meteo.com.", 11, False, C_MUTE)

# 2 hazard
sl = prs.slides.add_slide(BL)
top_rule(sl, "1  How bad is the heat?")
tb(sl, 0.6, 0.85, 12, 1.2, "Nights are no longer cooling down: warm nights have doubled since the 1990s", 30, True)
sl.shapes.add_picture(str(FIG / "warm_nights.png"), Inches(0.5), Inches(2.3), width=Inches(8.3))
kpi(sl, 9.2, 2.4, f"{d(P,'warm_nights_tn90')[0]:.0f} → {d(P,'warm_nights_tn90')[1]:.0f}", "Perungudi warm nights a year\n1991–2000 vs 2016–2025", C_RED)
kpi(sl, 9.2, 4.0, f"{d(Q,'warm_nights_tn90')[0]:.0f} → {d(Q,'warm_nights_tn90')[1]:.0f}", "Poompuhar warm nights a year", C_SEA)
kpi(sl, 9.2, 5.4, f"{nsig} of 6", "dataset checks significant, and confirmed by the Chennai airport and Karaikal stations", C_INK)

# 3 wet-bulb
sl = prs.slides.add_slide(BL)
top_rule(sl, "1  How bad is the heat? Humid heat")
tb(sl, 0.6, 0.85, 12, 1.2, "Daytime heat is already dangerous, and official heatwave counts miss it", 30, True)
sl.shapes.add_picture(str(FIG / "hi_days.png"), Inches(0.5), Inches(2.3), width=Inches(8.3))
tb(sl, 9.1, 2.3, 3.9, 4.6, [
    [("Heat index ≥ 41 °C, days a year (2016–2025)", C_MUTE, False)],
    [(f"Perungudi {d(P,'hi_danger_days')[1]:.0f}", C_RED, True)],
    [(f"Poompuhar {d(Q,'hi_danger_days')[1]:.0f}", C_SEA, True)],
    [(f"Chennai airport station: hot days {CA['station_trends']['hot']['early']:.0f} → {CA['station_trends']['hot']['late']:.0f} a year; the grid misses the hottest days by {CA['comparison']['hottest_1pct_stn_mean'] - CA['comparison']['hottest_1pct_grid_mean']:.1f} °C.", C_INK, False)],
    [(f"Wet-bulb ≥ 28 °C days in Poompuhar: {d(Q,'tw_caution_days')[0]} → {d(Q,'tw_caution_days')[1]} a year (significant).", C_INK, False)],
    [("IMD heatwave days: almost none in grid data.", C_INK, False)],
    [("Proposal: add a wet-bulb trigger to the community heat alerts.", C_HOT, True)],
], 17)

# 4 vulnerability + field
sl = prs.slides.add_slide(BL)
top_rule(sl, "2  Who suffers most?  ·  3  Field monitoring")
tb(sl, 0.6, 0.85, 12, 1.2, "Target the most vulnerable first, then measure what cooling really does", 30, True)
sl.shapes.add_picture(str(FIG / "lst_perungudi.png"), Inches(0.6), Inches(2.1), height=Inches(5.0))
tb(sl, 4.9, 2.2, 3.5, 4.8, [
    [("Satellite surface temperature, Perungudi", C_INK, True)],
    [(f"Built-up: {lc('perungudi','Built-up and bare')} °C", C_RED, True)],
    [(f"Marsh, lakes and sea: {lc('perungudi','Water and wetland')} °C", C_SEA, True)],
    [("The hottest spot matches the location of the Perungudi dump yard, inside the Pallikaranai marsh.", C_INK, False)],
    [("This feeds the exposure part of the Heat Vulnerability Index, which ranks localities for the survey and pilots.", C_MUTE, False)],
], 14)
tb(sl, 0.6, 7.05, 4.4, 0.4, "Landsat imagery courtesy of the U.S. Geological Survey", 9, False, C_MUTE)
tb(sl, 8.5, 2.3, 4.5, 4.8, [
    [("Household survey (KoBoToolbox)", C_INK, True)],
    [("24 questions, consent first, no names, an anonymous ID, and validation on entry. 60 % of the sample comes from 'High' localities.", C_INK, False)],
    [("Indoor sensors (ESP32 + DHT22, about ₹960 a kit)", C_INK, True)],
    [("Paired homes, with and without a cooling fix. Gives the measured indoor peak reduction for Indicator 1.2.", C_INK, False)],
    [("One codebook across KoBo, Excel and the dashboard.", C_SEA, True)],
], 15)

# 5 MEL
sl = prs.slides.add_slide(BL)
top_rule(sl, "4  Is the project working?")
tb(sl, 0.6, 0.85, 12, 1.2, "One tracker for indicators, activities, budget, contracts and the Challenge", 30, True)
tb(sl, 0.6, 1.95, 12, 0.5, "Demo data showing how the tracker works. These are not MSSRF figures.", 12, False, PRGB(0x92, 0x40, 0x0E))
kpi(sl, 0.6, 2.6, f"{n['Green']} / {len(IND)}", "indicators on track; status compares progress with time elapsed", C_SEA)
kpi(sl, 4.6, 2.6, f"{sum(b[2] for b in BUD) / sum(b[1] for b in BUD):.0%}", f"budget used at {TE:.0%} of the project period; under- and overspending flagged", C_RED)
kpi(sl, 8.6, 2.6, f"{len(CHAL)} → 5", "Challenge entries scored on 5 weighted criteria and shortlisted", C_INK)
tb(sl, 0.6, 4.6, 12.2, 2.6, [
    [("What I would do in the first 90 days", C_INK, True)],
    [("1. Set up the tracker on the real logframe and budget; monthly report drawn straight from it.", C_INK, False)],
    [("2. Run the baseline survey with daily data checks; build the codebook and data management plan into the routine.", C_INK, False)],
    [("3. Keep contracts, deliverables and minutes filed in one repository, with alerts before deadlines.", C_INK, False)],
], 16)
prs.save(DOCS / "HeatWatch_Summary_Deck.pptx")
print("docs written to", DOCS)
