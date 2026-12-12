"""Build HeatWatch_Workbook.xlsx: real weather data with live formulas, HVI, project trackers.

Pivot tables are added afterwards by 04_excel_finish.ps1 (Excel COM), which also recalculates.
"""
import datetime as dt
import json
import pathlib

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

import survey_schema as S

ROOT = pathlib.Path(__file__).resolve().parents[1]
PRO = ROOT / "data" / "processed"
RAW = ROOT / "data" / "raw"
OUT = ROOT / "excel"
OUT.mkdir(exist_ok=True)

TEAL, DARK, SAND, RED, AMBER, GREEN = "0F766E", "1F2937", "F5F0E6", "C2410C", "D97706", "15803D"
HFILL = PatternFill("solid", fgColor=TEAL)
HFONT = Font(bold=True, color="FFFFFF")
TITLE = Font(bold=True, size=16, color=DARK)
SUB = Font(italic=True, size=10, color="6B7280")
DEMO_FILL = PatternFill("solid", fgColor="FDE68A")
INPUT_FILL = PatternFill("solid", fgColor="E0F2FE")
THIN = Side(style="thin", color="D1D5DB")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

wb = Workbook()
# Indian digit grouping (lakh / crore); a plain "#,##,##0" format is shown with Western grouping by Excel
INR = r"[>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;##,##0"


def header(ws, row, cols, widths=None):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.fill, cell.font = HFILL, HFONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 32
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


def title(ws, text, sub, demo=False):
    ws["A1"] = text
    ws["A1"].font = TITLE
    ws["A2"] = sub
    ws["A2"].font = SUB
    if demo:
        ws["A3"] = ("DEMO / SAMPLE DATA - illustrative values to show the method. "
                    "These are NOT MSSRF records. Replace with real project data.")
        ws["A3"].font = Font(bold=True, color="92400E")
        ws["A3"].fill = DEMO_FILL
        ws.merge_cells("A3:L3")


def add_table(ws, ref, name, style="TableStyleMedium2"):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)


# ---------------------------------------------------------------- data prep
daily = {k: pd.read_csv(PRO / f"daily_{k}.csv", parse_dates=["date"]) for k in ("perungudi", "poompuhar")}
power = {k: pd.read_csv(RAW / f"power_daily_{k}.csv", parse_dates=["date"]) for k in daily}
summary = json.loads((PRO / "heat_summary.json").read_text())


def smooth(series):
    s = pd.concat([series.iloc[-15:], series, series.iloc[:15]]).rolling(31, center=True).mean()
    return s.iloc[15:-15]


normals = {}
for k, d in daily.items():
    b = d[(d.year >= 1991) & (d.year <= 2020)]
    normals[k] = pd.DataFrame({
        "tmax": smooth(b.groupby("doy").tmax_c.mean()),
        "tx90": smooth(b.groupby("doy").tmax_c.quantile(0.9)),
        "tn90": smooth(b.groupby("doy").tmin_c.quantile(0.9)),
    }).round(4)

# ---------------------------------------------------------------- README
ws = wb.active
ws.title = "README"
title(ws, "HeatWatch - Perungudi & Poompuhar: data workbook",
      "Independent prototype by Prince Avinash. Not an MSSRF product. Built " + dt.date.today().isoformat())
rows = [
    ("Sheet", "What it holds", "Data status"),
    ("Settings", "Report date, site coordinates, thresholds used by every formula", "Inputs"),
    ("Raw_Daily", "Daily values aggregated from hourly ERA5-Land reanalysis (Open-Meteo, model fixed to era5_land), 1991-Nov 2026", "REAL"),
    ("Clean_Daily", "Same data as an Excel Table + formula columns: IMD heatwave test, hot nights, wet-bulb flags, QC flag, NASA POWER cross-check", "REAL"),
    ("Normals", "1991-2020 day-of-year climate normals (Tmax mean, 90th percentiles), 31-day smoothed", "REAL"),
    ("Annual_Summary", "Per-year counts built with COUNTIFS / MAXIFS / AVERAGEIFS + charts + trend per decade", "REAL"),
    ("Pivot_Monthly / Pivot_Decade", "PivotTables on Clean_Daily: monthly climatology and change by decade", "REAL"),
    ("Validation", "Data quality checks and the ERA5-Land vs NASA POWER comparison (CORREL, bias)", "REAL"),
    ("Station_Check", "Grid vs 4 NOAA weather stations: bias on the hottest days, and station-only trends", "REAL"),
    ("Robustness", "Do the trends hold in ERA5-Land, ERA5 and NASA POWER? Warm nights: yes. Hot days: no", "REAL"),
    ("Satellite_LST", "Landsat land surface temperature by land cover, with maps", "REAL"),
    ("Heat_Calculator", "Type a temperature and humidity: heat index and wet-bulb with risk category", "Tool"),
    ("HVI", "Heat Vulnerability Index: REAL satellite exposure + SIMULATED survey inputs, editable weights, rank", "Mixed"),
    ("Logframe", "Goal > outcomes > indicators", "DEMO"),
    ("Indicators", "Target vs actual with time-adjusted Green/Amber/Red status", "DEMO"),
    ("Activities_Gantt", "Activity tracker with a formula-driven Gantt chart", "DEMO"),
    ("Deliverables", "Deliverable tracker with days-to-due and overdue flags", "DEMO"),
    ("Budget", "Planned vs spent, variance, utilisation, burn-rate check", "DEMO"),
    ("SoE / UC", "Statement of expenditure and utilisation certificate, linked to Budget by formulas", "DEMO"),
    ("Contracts_Vendors", "Contracts and vendors with expiry alerts and payment status", "DEMO"),
    ("Cooling_Challenge", "Entry scoring: weighted criteria, rank, shortlist", "DEMO"),
    ("Survey_Data", "KoBoToolbox export format; now holds 30 SIMULATED households to test the pipeline", "SIMULATED"),
    ("Survey_QC", "Submissions removed by the QC rules, and why", "SIMULATED"),
    ("Sensor_Data / Sensor_Summary", "Indoor logger readings (SIMULATED, real outdoor weather) and the pilot result feeding Indicator 1.2", "SIMULATED"),
    ("Survey_Summary", "Live summary of Survey_Data (COUNTIFS), fills automatically", "SIMULATED"),
    ("Codebook", "Every survey variable: type, allowed values, validation rule", "Reference"),
    ("", "", ""),
    ("Sources", "ERA5-Land hourly reanalysis (0.1 deg, about 9 km) via the Open-Meteo archive API, model fixed to era5_land. Grid cells: 13.00 N 80.20 E (Perungudi), 11.10 N 79.80 E (Poompuhar). Cross-checks: NASA POWER daily (0.5 deg) and ERA5 (0.25 deg)", ""),
    ("Credits", "Contains modified Copernicus Climate Change Service information (ERA5-Land, ERA5); neither the European Commission nor ECMWF is responsible for any use of it. "
                "Weather data by Open-Meteo.com (CC BY 4.0). NASA Langley Research Center POWER Project. NOAA NCEI Global Summary of the Day. "
                "Landsat imagery courtesy of the U.S. Geological Survey (via Microsoft Planetary Computer). Locality positions (c) OpenStreetMap contributors, ODbL.", ""),
    ("Methods", "Heat index: NWS Rothfusz regression (hourly, daily max). Wet-bulb: Stull 2011 (hourly, daily max). "
                "IMD heatwave for coastal stations: Tmax >= 37 C and departure >= 4.5 C, on >= 2 consecutive days.", ""),
    ("Caveat", "Grid data smooths local extremes: station Tmax in Chennai can run 1-3 C higher than the grid, so IMD heatwave counts are near zero here. "
               "Daytime trends differ between datasets; night-time warming is consistent across all three (see Robustness).", ""),
]
for r, row in enumerate(rows, 5):
    for c, v in enumerate(row, 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if r == 5:
            cell.fill, cell.font = HFILL, HFONT
        elif c == 3 and v.startswith("DEMO"):
            cell.fill = DEMO_FILL
ws.column_dimensions["A"].width = 26
ws.column_dimensions["B"].width = 100
ws.column_dimensions["C"].width = 14

# ---------------------------------------------------------------- Settings
ws = wb.create_sheet("Settings")
title(ws, "Settings", "Blue cells are inputs. Every formula in the workbook reads from here.")
settings = [
    ("Report date", "=TODAY()", "Report_Date", "Used for status, overdue and time-elapsed formulas"),
    ("Project start (demo)", dt.date(2026, 7, 1), "Project_Start", ""),
    ("Project end (demo)", dt.date(2028, 3, 31), "Project_End", ""),
    ("Time elapsed", "=MAX(0,MIN(1,(Report_Date-Project_Start)/(Project_End-Project_Start)))", "Time_Elapsed", "Share of project period passed"),
    ("IMD coastal Tmax threshold (C)", 37, "HW_Tmax", "IMD: coastal stations"),
    ("IMD departure threshold (C)", 4.5, "HW_Dep", "Heatwave"),
    ("IMD severe departure (C)", 6.5, "HW_Severe", "Plains criterion, for reference only: IMD defines no severe category for coastal stations"),
    ("Hot night threshold Tmin (C)", 28, "HotNight", "Night does not cool below this"),
    ("Wet-bulb caution (C)", 28, "TW_Caution", "Heavy outdoor work becomes risky"),
    ("Wet-bulb danger (C)", 31, "TW_Danger", "Body struggles to shed heat even at rest for vulnerable people"),
    ("Heat index danger (C)", 41, "HI_Danger", "105 F: start of 'Danger' in the classic NWS heat index chart"),
    ("RAG green if progress >= x of expected", 0.9, "RAG_Green", ""),
    ("RAG amber if progress >= x of expected", 0.6, "RAG_Amber", ""),
    ("Perungudi lat / lon", "12.961, 80.242", None, "ERA5 grid cell centre nearest"),
    ("Poompuhar lat / lon", "11.143, 79.855", None, ""),
]
header(ws, 4, ["Setting", "Value", "Name", "Note"], [40, 18, 16, 60])
for r, (k, v, name, note) in enumerate(settings, 5):
    ws.cell(row=r, column=1, value=k)
    c = ws.cell(row=r, column=2, value=v)
    if not str(v).startswith("="):
        c.fill = INPUT_FILL
    if isinstance(v, dt.date):
        c.number_format = "dd-mmm-yyyy"
    if name == "Report_Date":
        c.number_format = "dd-mmm-yyyy"
    if name == "Time_Elapsed":
        c.number_format = "0%"
    ws.cell(row=r, column=3, value=name or "")
    ws.cell(row=r, column=4, value=note)
    if name:
        wb.defined_names[name] = DefinedName(name, attr_text=f"Settings!$B${r}")

# ---------------------------------------------------------------- Raw_Daily
ws = wb.create_sheet("Raw_Daily")
cols = ["Date", "Site", "Tmax_C", "Tmin_C", "Tmean_C", "RH_mean_pct", "RH_min_pct", "HI_max_C", "Tw_max_C"]
header(ws, 1, cols, [12, 11, 9, 9, 9, 11, 11, 10, 10])
raw = pd.concat([d.assign(site=summary["sites"][k]["meta"]["name"]) for k, d in daily.items()], ignore_index=True)
for i, rec in enumerate(raw[["date", "site", "tmax_c", "tmin_c", "tmean_c", "rh_mean_pct", "rh_min_pct",
                             "hi_max_c", "tw_max_c"]].itertuples(index=False), 2):
    ws.append([rec[0].date(), *rec[1:]])
    ws.cell(row=i, column=1).number_format = "yyyy-mm-dd"
ws.freeze_panes = "A2"
N = len(raw)
LAST = N + 1

# ---------------------------------------------------------------- Normals
ws = wb.create_sheet("Normals")
header(ws, 1, ["DOY", "Perungudi_Tmax_normal", "Perungudi_TX90", "Perungudi_TN90",
               "Poompuhar_Tmax_normal", "Poompuhar_TX90", "Poompuhar_TN90"], [6, 14, 14, 14, 14, 14, 14])
for doy in range(1, 366):
    p, q = normals["perungudi"].loc[doy], normals["poompuhar"].loc[doy]
    ws.append([doy, p.tmax, p.tx90, p.tn90, q.tmax, q.tx90, q.tn90])
ws.freeze_panes = "A2"

# ---------------------------------------------------------------- Clean_Daily
ws = wb.create_sheet("Clean_Daily")
cc = ["Date", "Site", "Year", "Month", "DOY", "Tmax_C", "Tmin_C", "RH_mean", "RH_min", "HI_max_C", "Tw_max_C",
      "Tmax_normal", "Departure", "IMD_criteria", "IMD_heatwave_day", "IMD_severe", "Hot_day_TX90",
      "Hot_night_28", "Warm_night_TN90", "Tw_caution", "Tw_danger", "HI_danger", "Decade", "QC_flag",
      "POWER_Tmax", "POWER_Tmin"]
header(ws, 1, cc, [11, 10, 6, 6, 5, 7, 7, 7, 7, 8, 8, 8, 8, 7, 8, 7, 7, 7, 8, 7, 7, 7, 7, 7, 8, 8])
pw = pd.concat([p.assign(site=summary["sites"][k]["meta"]["name"]) for k, p in power.items()])
pw = pw.set_index(["date", "site"])
for i, rec in enumerate(raw.itertuples(index=False), 2):
    key = (rec.date, rec.site)
    ptx = pw.T2M_MAX.get(key, None)
    ptn = pw.T2M_MIN.get(key, None)
    ptx = None if ptx is None or pd.isna(ptx) else float(ptx)
    ptn = None if ptn is None or pd.isna(ptn) else float(ptn)
    P = 'B{r}="Perungudi"'.format(r=i)
    row = [
        rec.date.date(), rec.site, f"=YEAR(A{i})", f"=MONTH(A{i})", f"=MIN(A{i}-DATE(C{i},1,0),365)",
        rec.tmax_c, rec.tmin_c, rec.rh_mean_pct, rec.rh_min_pct, rec.hi_max_c, rec.tw_max_c,
        f"=IF({P},INDEX(Normals!$B$2:$B$366,E{i}),INDEX(Normals!$E$2:$E$366,E{i}))",
        f"=ROUND(F{i}-L{i},2)",
        f"=--AND(F{i}>=HW_Tmax,M{i}>=HW_Dep)",
        f"=IF(N{i}=1,--OR(AND(N{i-1}=1,B{i-1}=B{i}),AND(N{i+1}=1,B{i+1}=B{i})),0)",
        f"=--AND(O{i}=1,M{i}>=HW_Severe)",
        f"=--(F{i}>IF({P},INDEX(Normals!$C$2:$C$366,E{i}),INDEX(Normals!$F$2:$F$366,E{i})))",
        f"=--(G{i}>=HotNight)",
        f"=--(G{i}>IF({P},INDEX(Normals!$D$2:$D$366,E{i}),INDEX(Normals!$G$2:$G$366,E{i})))",
        f"=--(K{i}>=TW_Caution)", f"=--(K{i}>=TW_Danger)", f"=--(J{i}>=HI_Danger)",
        f'=FLOOR(C{i},10)&"s"',
        f'=IF(OR(H{i}>100,I{i}<0,K{i}>F{i},G{i}>F{i},F{i}>50,G{i}<5,COUNT(F{i}:K{i})<6),"CHECK","OK")',
        ptx, ptn,
    ]
    ws.append(row)
    ws.cell(row=i, column=1).number_format = "yyyy-mm-dd"
add_table(ws, f"A1:Z{LAST}", "tblDaily", "TableStyleLight9")
ws.freeze_panes = "C2"

CD = "Clean_Daily!"


def rng(col):
    return f"{CD}${col}$2:${col}${LAST}"


# ---------------------------------------------------------------- Annual_Summary
ws = wb.create_sheet("Annual_Summary")
title(ws, "Annual heat summary, 1991-2025", "Every number is a live formula over Clean_Daily. Trend row: linear SLOPE x 10 = change per decade.")
metrics = [
    ("Mean Tmax (C)", "AVERAGEIFS({F},{B},$site,{C},$A{r})", "0.0"),
    ("Hottest day (C)", "MAXIFS({F},{B},$site,{C},$A{r})", "0.0"),
    ("Mean Tmin (C)", "AVERAGEIFS({G},{B},$site,{C},$A{r})", "0.0"),
    ("Max heat index (C)", "MAXIFS({J},{B},$site,{C},$A{r})", "0.0"),
    ("Max wet-bulb (C)", "MAXIFS({K},{B},$site,{C},$A{r})", "0.0"),
    ("IMD heatwave days", "SUMIFS({O},{B},$site,{C},$A{r})", "0"),
    ("Hot days >90th pct", "SUMIFS({Q},{B},$site,{C},$A{r})", "0"),
    ("Nights Tmin>=28C", "SUMIFS({R},{B},$site,{C},$A{r})", "0"),
    ("Warm nights >90th pct", "SUMIFS({S},{B},$site,{C},$A{r})", "0"),
    ("Wet-bulb >=28C days", "SUMIFS({T},{B},$site,{C},$A{r})", "0"),
    ("Heat index >=41C days", "SUMIFS({V},{B},$site,{C},$A{r})", "0"),
]
refs = {c: rng(c) for c in "BCFGJKOQRSTV"}
blocks = {}
start_row = 5
for site in ("Perungudi", "Poompuhar"):
    ws.cell(row=start_row, column=1, value=site).font = Font(bold=True, size=13, color=TEAL)
    hr = start_row + 1
    header(ws, hr, ["Year"] + [m[0] for m in metrics])
    first = hr + 1
    for y in range(1991, 2026):
        r = first + (y - 1991)
        ws.cell(row=r, column=1, value=y)
        for j, (_, f, fmt) in enumerate(metrics, 2):
            formula = "=" + f.format(r=r, **refs).replace("$site", f'"{site}"')
            c = ws.cell(row=r, column=j, value=formula)
            c.number_format = fmt
    last = first + 34
    tr = last + 1
    ws.cell(row=tr, column=1, value="Trend / decade").font = Font(bold=True)
    av = last + 2
    ws.cell(row=av, column=1, value="1991-2000 avg").font = Font(bold=True)
    ws.cell(row=av + 1, column=1, value="2016-2025 avg").font = Font(bold=True)
    for j in range(2, len(metrics) + 2):
        L = get_column_letter(j)
        c = ws.cell(row=tr, column=j, value=f"=SLOPE({L}{first}:{L}{last},$A${first}:$A${last})*10")
        c.number_format = "+0.00;-0.00"
        c.font = Font(bold=True, color=RED)
        ws.cell(row=av, column=j, value=f"=AVERAGE({L}{first}:{L}{first + 9})").number_format = "0.0"
        ws.cell(row=av + 1, column=j, value=f"=AVERAGE({L}{last - 9}:{L}{last})").number_format = "0.0"
    ws.conditional_formatting.add(f"H{first}:H{last}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="F87171"))
    ws.conditional_formatting.add(f"I{first}:I{last}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="FB923C"))
    blocks[site] = (hr, first, last)
    start_row = av + 4
ws.column_dimensions["A"].width = 15
for j in range(2, 14):
    ws.column_dimensions[get_column_letter(j)].width = 12
ws.freeze_panes = "B5"


def line_chart(title_, col, ytitle, anchor, kind="line"):
    ch = LineChart() if kind == "line" else BarChart()
    ch.title, ch.y_axis.title, ch.height, ch.width = title_, ytitle, 7.5, 16
    for site, (hr, first, last) in blocks.items():
        data = Reference(ws, min_col=col, min_row=first, max_row=last)
        ch.add_data(data, titles_from_data=False)
        ch.series[-1].tx = None
        from openpyxl.chart.series import SeriesLabel
        ch.series[-1].tx = SeriesLabel(v=site)
    p, _, _ = blocks["Perungudi"]
    ch.set_categories(Reference(ws, min_col=1, min_row=blocks["Perungudi"][1], max_row=blocks["Perungudi"][2]))
    ch.series[0].graphicalProperties.line.solidFill = "C2410C"
    ch.series[1].graphicalProperties.line.solidFill = "0F766E"
    if kind == "bar":
        ch.series[0].graphicalProperties.solidFill = "C2410C"
        ch.series[1].graphicalProperties.solidFill = "0F766E"
    ws.add_chart(ch, anchor)


line_chart("Warm nights above the 1991-2020 90th percentile", 10, "nights / year", "O5")
line_chart("Days with wet-bulb >= 28 C (outdoor work risk)", 11, "days / year", "O21")
line_chart("Hottest wet-bulb of the year", 6, "deg C", "O37")
line_chart("IMD heatwave days", 7, "days / year", "O53", kind="bar")

# ---------------------------------------------------------------- Validation
ws = wb.create_sheet("Validation")
title(ws, "Data validation", "Live checks on Clean_Daily. Anything other than 0 needs a look before reporting.")
header(ws, 4, ["Check", "Rule", "Rows failing"], [42, 60, 14])
checks = [
    ("Rows flagged by QC_flag", "RH > 100, Tw > Tmax, Tmin > Tmax, Tmax > 50, Tmin < 5, missing value",
     f'=COUNTIF({rng("X")},"CHECK")'),
    ("Relative humidity above 100 %", "Physically impossible", f'=COUNTIF({rng("H")},">100")'),
    ("Wet-bulb above air temperature", "Physically impossible (Tw <= T always)",
     f"=SUMPRODUCT(--({rng('K')}>{rng('F')}))"),
    ("Tmin above Tmax", "Physically impossible", f"=SUMPRODUCT(--({rng('G')}>{rng('F')}))"),
    ("Blank Tmax", "Missing data", f'=COUNTBLANK({rng("F")})'),
    ("Duplicate date + site rows", "Each site-day appears once",
     f"=ROWS({rng('A')})-SUMPRODUCT(1/COUNTIFS({rng('A')},{rng('A')},{rng('B')},{rng('B')}))"),
    ("Days per site (expect equal)", "Completeness", f'=COUNTIF({rng("B")},"Perungudi")-COUNTIF({rng("B")},"Poompuhar")'),
]
for r, (a, b, f) in enumerate(checks, 5):
    ws.cell(row=r, column=1, value=a)
    ws.cell(row=r, column=2, value=b)
    c = ws.cell(row=r, column=3, value=f)
    c.number_format = "0"
ws.conditional_formatting.add("C5:C11", CellIsRule(operator="notEqual", formula=["0"], fill=PatternFill("solid", fgColor="FECACA")))
ws.conditional_formatting.add("C5:C11", CellIsRule(operator="equal", formula=["0"], fill=PatternFill("solid", fgColor="BBF7D0")))
ws["A14"] = "Cross-check: ERA5 vs NASA POWER (independent satellite/model product)"
ws["A14"].font = Font(bold=True, size=12, color=TEAL)
header(ws, 15, ["Site", "Tmax correlation (CORREL)", "Tmax mean bias ERA5-POWER (C)"])
pr = f"{CD}$B$2:$B${LAST}"
for r, site in enumerate(("Perungudi", "Poompuhar"), 16):
    first_row = 2 if site == "Perungudi" else 2 + len(daily["perungudi"])
    last_row = first_row + len(daily["perungudi" if site == "Perungudi" else "poompuhar"]) - 1
    ws.cell(row=r, column=1, value=site)
    ws.cell(row=r, column=2, value=f"=CORREL({CD}F{first_row}:F{last_row},{CD}Y{first_row}:Y{last_row})").number_format = "0.000"
    ws.cell(row=r, column=3, value=f'=AVERAGEIFS({CD}F{first_row}:F{last_row},{CD}Y{first_row}:Y{last_row},"<>")-AVERAGE({CD}Y{first_row}:Y{last_row})').number_format = "+0.00;-0.00"
ws["A19"] = ("Reading: correlation near 0.9 and bias within +/-0.5 C means two independent products agree "
             "on day-to-day temperature, so the ERA5 series is fit for trend analysis.")
ws["A19"].alignment = Alignment(wrap_text=True)
ws.merge_cells("A19:C20")
ws.row_dimensions[19].height = 30

# ---------------------------------------------------------------- Heat calculator
ws = wb.create_sheet("Heat_Calculator")
title(ws, "Heat calculator", "Type air temperature and relative humidity in the blue cells.")
ws["A5"], ws["B5"] = "Air temperature (C)", 36
ws["A6"], ws["B6"] = "Relative humidity (%)", 65
for c in ("B5", "B6"):
    ws[c].fill = INPUT_FILL
    ws[c].font = Font(bold=True, size=14)
ws["A8"], ws["B8"] = "Temperature (F)", "=B5*9/5+32"
ws["A9"], ws["B9"] = "Heat index - simple (F)", "=0.5*(B8+61+(B8-68)*1.2+B6*0.094)"
ws["A10"], ws["B10"] = "Heat index - Rothfusz (F)", ("=-42.379+2.04901523*B8+10.14333127*B6-0.22475541*B8*B6"
                                                      "-0.00683783*B8^2-0.05481717*B6^2+0.00122874*B8^2*B6"
                                                      "+0.00085282*B8*B6^2-0.00000199*B8^2*B6^2")
ws["A11"], ws["B11"] = "Humidity adjustment (F)", ("=IF(AND(B6<13,B8>=80,B8<=112),-((13-B6)/4)*SQRT((17-ABS(B8-95))/17),"
                                                    "IF(AND(B6>85,B8>=80,B8<=87),((B6-85)/10)*((87-B8)/5),0))")
ws["A13"], ws["B13"] = "HEAT INDEX (C)", "=ROUND(IF((B9+B8)/2<80,B9,B10+B11)-32)*5/9,1)"
ws["B13"] = "=ROUND((IF((B9+B8)/2<80,B9,B10+B11)-32)*5/9,1)"
ws["A14"], ws["B14"] = "WET-BULB TEMPERATURE (C)", ("=ROUND(B5*ATAN(0.151977*SQRT(B6+8.313659))+ATAN(B5+B6)"
                                                    "-ATAN(B6-1.676331)+0.00391838*B6^1.5*ATAN(0.023101*B6)-4.686035,1)")
ws["A16"], ws["B16"] = "Heat index risk", ('=IF(B13>=54,"Extreme danger",IF(B13>=41,"Danger",'
                                           'IF(B13>=32,"Extreme caution",IF(B13>=27,"Caution","Lower risk"))))')
ws["A17"], ws["B17"] = "Wet-bulb risk", ('=IF(B14>=31,"Dangerous - limit all exertion",IF(B14>=28,'
                                         '"High - rest breaks for outdoor work",IF(B14>=25,"Moderate","Lower risk")))')
for c in ("A13", "B13", "A14", "B14"):
    ws[c].font = Font(bold=True, size=13, color=RED)
ws["A19"] = "Heat index: US NWS Rothfusz regression. Wet-bulb: Stull (2011), valid for RH 5-99 %, error < 1 C."
ws["A19"].font = SUB
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 34

# ---------------------------------------------------------------- HVI
ws = wb.create_sheet("HVI")
title(ws, "Heat Vulnerability Index (HVI)",
      "Method: min-max normalise each indicator within its site, average by domain, weight, x100. "
      "Higher = more vulnerable. Use the rank to decide where to survey and pilot first.", demo=True)
ws["A5"], ws["B5"] = "Weight: Exposure", 0.4
ws["A6"], ws["B6"] = "Weight: Sensitivity", 0.35
ws["A7"], ws["B7"] = "Weight: Low coping capacity", 0.25
ws["A8"], ws["B8"] = "Weights total (must be 1)", "=SUM(B5:B7)"
for c in ("B5", "B6", "B7"):
    ws[c].fill = INPUT_FILL
hv_cols = ["Site", "Locality", "Land surface temp (C)", "Built-up %", "% aged 60+", "% aged 0-6",
           "% outdoor workers", "% asbestos/metal/thatch roof", "% no fan or cooler", "Green cover % (NDVI)",
           "n_LST", "n_Built", "n_60", "n_U6", "n_Out", "n_Roof", "n_NoFan", "n_Tree(inv)",
           "Exposure", "Sensitivity", "Coping gap", "HVI (0-100)", "Rank in site", "Priority"]
header(ws, 10, hv_cols, [10, 16, 10, 9, 8, 8, 9, 11, 9, 8] + [7] * 8 + [10, 10, 10, 10, 8, 10])
REAL_FILL = PatternFill("solid", fgColor="D1FAE5")
LL = pd.read_csv(PRO / "locality_lst.csv")
LL = LL[LL.status == "ok"]
SV = pd.read_csv(PRO / "survey_clean.csv")
loc = []
for _, l in LL.iterrows():
    g = SV[(SV.site == l.site) & (SV.area == l.locality)]
    if g.empty:
        g = SV[SV.site == l.site]
    mem = g.hh_size.sum()
    loc.append((l.site.title(), l.locality, l.lst_mean_c, l.builtup_pct,
                round(100 * g.n_over60.sum() / mem, 1), round(100 * g.n_age0_6.sum() / mem, 1),
                round(100 * g.n_outdoor.sum() / mem, 1), round(100 * g.roof.isin(["asbestos", "metal", "thatch"]).mean()),
                round(100 * (g.devices == "none").mean()), l.veg_pct))
first, last = 11, 10 + len(loc)
for r, row in enumerate(loc, first):
    for c, v in enumerate(row, 1):
        cell = ws.cell(row=r, column=c, value=v)
        if c >= 3:
            cell.fill = REAL_FILL if c in (3, 4, 10) else DEMO_FILL
    for k, src in enumerate("CDEFGHIJ"):
        tgt = 11 + k
        sr = f"${src}${first}:${src}${last}"
        mn = f"MINIFS({sr},$A${first}:$A${last},$A{r})"
        mx = f"MAXIFS({sr},$A${first}:$A${last},$A{r})"
        if src == "J":  # more trees = less vulnerable -> invert
            f = f"=IFERROR(({mx}-{src}{r})/({mx}-{mn}),0)"
        else:
            f = f"=IFERROR(({src}{r}-{mn})/({mx}-{mn}),0)"
        ws.cell(row=r, column=tgt, value=f).number_format = "0.00"
    ws.cell(row=r, column=19, value=f"=AVERAGE(K{r}:L{r})").number_format = "0.00"
    ws.cell(row=r, column=20, value=f"=AVERAGE(M{r}:O{r})").number_format = "0.00"
    ws.cell(row=r, column=21, value=f"=AVERAGE(P{r}:R{r})").number_format = "0.00"
    ws.cell(row=r, column=22, value=f"=ROUND(100*(S{r}*$B$5+T{r}*$B$6+U{r}*$B$7),0)")
    ws.cell(row=r, column=23, value=f"=COUNTIFS($A${first}:$A${last},A{r},$V${first}:$V${last},\">\"&V{r})+1")
    ws.cell(row=r, column=24, value=f'=IF(W{r}<=2,"High",IF(W{r}<=4,"Medium","Low"))')
ws.conditional_formatting.add(f"V{first}:V{last}", ColorScaleRule(start_type="num", start_value=0, start_color="FEF3C7",
                                                                    mid_type="num", mid_value=50, mid_color="FB923C",
                                                                    end_type="num", end_value=100, end_color="B91C1C"))
ws.conditional_formatting.add(f"X{first}:X{last}", CellIsRule(operator="equal", formula=['"High"'], fill=PatternFill("solid", fgColor="FECACA")))
ws[f"A{last + 2}"] = ("Green cells: REAL Landsat values (mean of land pixels in a 1 km circle around each OpenStreetMap locality point). "
                     "Yellow cells: SIMULATED survey averages per locality (2-5 households each); replace with Census 2011 tables or the real survey.")
ws[f"A{last + 2}"].font = SUB
ws[f"A{last + 3}"] = ("Use: survey quota - 60 % of households from 'High' localities; cooling pilots go to the top-ranked "
                     "localities first; Indicator 2.3 tracks the share of reached households in 'High' areas.")
ws[f"A{last + 3}"].font = SUB
ws.freeze_panes = "C11"
ch = BarChart()
ch.type = "bar"
ch.title, ch.height, ch.width = "HVI by locality (illustrative)", 9, 16
ch.add_data(Reference(ws, min_col=22, min_row=10, max_row=last), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=2, min_row=first, max_row=last))
ch.series[0].graphicalProperties.solidFill = "C2410C"
ch.legend = None
ws.add_chart(ch, f"B{last + 5}")

# ---------------------------------------------------------------- Logframe
ws = wb.create_sheet("Logframe")
title(ws, "Logframe", "Results chain: goal > outcomes > outputs > indicators. Indicator codes link to the Indicators sheet.", demo=True)
header(ws, 5, ["Level", "Statement", "Indicator codes", "Means of verification", "Assumptions"], [12, 70, 14, 40, 40])
lf = [
    ("Goal", "Reduce heat-related health and livelihood losses among vulnerable households in Perungudi and Poompuhar", "1.3", "Household survey (baseline, endline)", "No extreme event beyond planning range"),
    ("Outcome 1", "Vulnerable households adopt low-cost home cooling (cool roofs, shading, ventilation)", "1.1, 1.2", "Installation records; indoor sensor logs", "Owners/landlords allow roof works"),
    ("Outcome 2", "Communities act on heat risk information", "2.1, 2.2, 2.3", "Training registers; alert logs; survey", "Mobile network coverage at both sites"),
    ("Outcome 3", "Cooling Solutions Challenge surfaces and pilots affordable innovations", "3.1, 3.2", "Challenge database; pilot reports", "Enough local innovators apply"),
    ("Outcome 4", "Evidence informs local heat action planning", "4.1, 4.2", "Publications; meeting minutes", "GCC / panchayat engagement continues"),
    ("Output 1.1", "Baseline heat-hazard and vulnerability assessment completed", "-", "HeatWatch dashboard; report", ""),
    ("Output 1.2", "300 homes receive cooling interventions", "1.1", "Vendor delivery notes; photos", ""),
    ("Output 2.1", "Community heat volunteers trained and alert system running", "2.1, 2.2", "Registers; WhatsApp logs", ""),
]
for r, row in enumerate(lf, 6):
    for c, v in enumerate(row, 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.border = BOX
    ws.cell(row=r, column=1).font = Font(bold=True, color=TEAL)

# ---------------------------------------------------------------- Indicators
ws = wb.create_sheet("Indicators")
title(ws, "Indicator tracker", "Progress is compared with how much of the project time has passed "
      "(Settings > Time elapsed). Green >= 90 % of expected, Amber >= 60 %, else Red.", demo=True)
ic = ["Code", "Indicator", "Unit", "Direction", "Baseline", "Target", "Actual", "Site", "Source",
      "Progress to target", "Expected by now", "Status", "Comment"]
header(ws, 5, ic, [6, 52, 9, 10, 9, 9, 9, 11, 22, 11, 11, 10, 36])
ind = [
    ("1.1", "Households with a cooling intervention installed", "#", "Higher", 0, 300, 42, "Both", "Installation records", "Cool-roof batch 1 done in Poompuhar"),
    ("1.2", "Average peak indoor temperature reduction in intervention homes", "deg C", "Higher", 0, 3, "=Pilot_Peak_Reduction", "Both", "ESP32 indoor loggers", "SIMULATED 2-pair pilot, linked live to Sensor_Summary"),
    ("1.3", "Households reporting heat-related symptoms in the last hot season", "%", "Lower", 62, 40, 58, "Both", "Household survey", "Next survey round Jun"),
    ("2.1", "Community members trained in heat-health awareness", "#", "Higher", 0, 1500, 380, "Both", "Training registers", ""),
    ("2.2", "Heat alerts sent through community WhatsApp / SMS groups", "#", "Higher", 0, 20, 6, "Both", "Alert log", "Off-season; most alerts expected Apr-Jun"),
    ("2.3", "Share of reached households in 'High' HVI localities", "%", "Higher", 0, 70, 35, "Both", "HVI + beneficiary list", "Targeting to be tightened"),
    ("3.1", "Cooling Solutions Challenge entries received", "#", "Higher", 0, 40, 27, "Both", "Challenge database", "Deadline extended 2 weeks"),
    ("3.2", "Solutions piloted in homes", "#", "Higher", 0, 5, 0, "Both", "Pilot reports", "Pilots start after judging"),
    ("4.1", "Knowledge products published", "#", "Higher", 0, 6, 1, "-", "Website / reports", ""),
    ("4.2", "Engagements with GCC / panchayat on heat action planning", "#", "Higher", 0, 8, 2, "-", "Meeting minutes", ""),
]
for r, row in enumerate(ind, 6):
    vals = list(row[:9])
    for c, v in enumerate(vals, 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.border = BOX
        if c in (5, 6, 7):
            cell.fill = DEMO_FILL
    ws.cell(row=r, column=10, value=f'=IFERROR(MAX(0,IF(D{r}="Lower",(E{r}-G{r})/(E{r}-F{r}),(G{r}-E{r})/(F{r}-E{r}))),0)').number_format = "0%"
    ws.cell(row=r, column=11, value="=Time_Elapsed").number_format = "0%"
    ws.cell(row=r, column=12, value=f'=IF(K{r}=0,"Not due",IF(J{r}>=RAG_Green*K{r},"Green",IF(J{r}>=RAG_Amber*K{r},"Amber","Red")))')
    ws.cell(row=r, column=13, value=row[9])
    ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True)
endr = 5 + len(ind)
for word, color in (("Green", "BBF7D0"), ("Amber", "FDE68A"), ("Red", "FECACA")):
    ws.conditional_formatting.add(f"L6:L{endr}", CellIsRule(operator="equal", formula=[f'"{word}"'], fill=PatternFill("solid", fgColor=color)))
ws.conditional_formatting.add(f"J6:J{endr}", __import__("openpyxl").formatting.rule.DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="0F766E"))
ws[f"A{endr + 2}"] = "Status count"
ws[f"A{endr + 2}"].font = Font(bold=True)
for k, w in enumerate(("Green", "Amber", "Red"), endr + 3):
    ws.cell(row=k, column=1, value=w)
    ws.cell(row=k, column=2, value=f'=COUNTIF($L$6:$L${endr},"{w}")')

# ---------------------------------------------------------------- Activities + Gantt
ws = wb.create_sheet("Activities_Gantt")
title(ws, "Activity tracker and Gantt", "Bars are drawn by formulas from Start/End. Status updates itself from the report date.", demo=True)
months = pd.date_range("2026-07-01", "2028-03-01", freq="MS")
ac = ["ID", "Work package", "Activity", "Owner", "Start", "End", "% done", "Status"] + [m.strftime("%b-%y") for m in months]
header(ws, 5, ac, [5, 14, 42, 13, 11, 11, 7, 11] + [5.2] * len(months))
acts = [
    ("A1", "WP1 Evidence", "Heat hazard baseline (30-yr climate analysis)", "Data Assistant", "2026-10-01", "2026-12-15", 0.9),
    ("A2", "WP1 Evidence", "Satellite heat-island mapping", "Data Assistant", "2026-11-15", "2027-01-31", 0.3),
    ("A3", "WP1 Evidence", "Household baseline survey (KoBo)", "Field team", "2026-12-01", "2027-02-15", 0.15),
    ("A4", "WP1 Evidence", "Heat Vulnerability Index and targeting list", "Data Assistant", "2027-01-15", "2027-02-28", 0),
    ("A5", "WP2 Cooling", "Vendor selection for cool-roof materials", "Project Officer", "2026-11-01", "2026-12-31", 0.7),
    ("A6", "WP2 Cooling", "Cool-roof and shading installation, batch 1", "Field team", "2027-01-15", "2027-04-30", 0),
    ("A7", "WP2 Cooling", "Indoor temperature sensor deployment", "Data Assistant", "2027-02-01", "2027-06-30", 0),
    ("A8", "WP3 Community", "Heat volunteer training", "Community lead", "2027-01-01", "2027-05-31", 0),
    ("A9", "WP3 Community", "Heat alert WhatsApp groups (summer)", "Community lead", "2027-03-15", "2027-06-30", 0),
    ("A10", "WP4 Challenge", "Cooling Solutions Challenge call and outreach", "Project Officer", "2026-10-15", "2026-12-20", 0.85),
    ("A11", "WP4 Challenge", "Judging and shortlisting", "Panel", "2027-01-05", "2027-01-31", 0),
    ("A12", "WP4 Challenge", "Pilot winning solutions", "Field team", "2027-03-01", "2027-09-30", 0),
    ("A13", "WP5 MEL", "Quarterly progress reports", "Data Assistant", "2026-12-15", "2028-03-31", 0.05),
    ("A14", "WP5 MEL", "Endline survey and evaluation", "Data Assistant", "2027-11-01", "2028-02-28", 0),
    ("A15", "WP5 MEL", "Heat action plan dialogue with GCC / panchayat", "Project Lead", "2027-06-01", "2028-03-31", 0),
]
for r, a in enumerate(acts, 6):
    ws.cell(row=r, column=1, value=a[0])
    ws.cell(row=r, column=2, value=a[1])
    ws.cell(row=r, column=3, value=a[2])
    ws.cell(row=r, column=4, value=a[3])
    s, e = dt.date.fromisoformat(a[4]), dt.date.fromisoformat(a[5])
    ws.cell(row=r, column=5, value=s).number_format = "dd-mmm-yy"
    ws.cell(row=r, column=6, value=e).number_format = "dd-mmm-yy"
    c = ws.cell(row=r, column=7, value=a[6])
    c.number_format = "0%"
    c.fill = INPUT_FILL
    ws.cell(row=r, column=8, value=f'=IF(G{r}>=1,"Done",IF(Report_Date>F{r},"Overdue",IF(Report_Date<E{r},"Not started",IF(G{r}<(Report_Date-E{r})/(F{r}-E{r})-0.25,"Behind","On track"))))')
    for k, m in enumerate(months):
        col = 9 + k
        ms = m.date()
        me = (m + pd.offsets.MonthEnd(0)).date()
        ws.cell(row=r, column=col, value=f"=IF(AND($E{r}<=DATE({me.year},{me.month},{me.day}),$F{r}>=DATE({ms.year},{ms.month},{ms.day})),1,\"\")")
endr = 5 + len(acts)
lastcol = get_column_letter(8 + len(months))
ws.conditional_formatting.add(f"I6:{lastcol}{endr}", FormulaRule(formula=["I6=1"], fill=PatternFill("solid", fgColor="0F766E"), font=Font(color="0F766E")))
for word, color in (("Done", "BBF7D0"), ("On track", "D1FAE5"), ("Behind", "FDE68A"), ("Overdue", "FECACA"), ("Not started", "E5E7EB")):
    ws.conditional_formatting.add(f"H6:H{endr}", CellIsRule(operator="equal", formula=[f'"{word}"'], fill=PatternFill("solid", fgColor=color)))
ws.freeze_panes = "D6"

# ---------------------------------------------------------------- Deliverables
ws = wb.create_sheet("Deliverables")
title(ws, "Deliverables tracker", "Days to due and status update from the report date.", demo=True)
header(ws, 5, ["#", "Deliverable", "To (funder / partner)", "Owner", "Due date", "Submitted on", "Days to due", "Status"], [5, 44, 20, 16, 12, 13, 11, 12])
dl = [
    ("D1", "Inception report", "Funder", "Project Lead", "2026-11-15", "2026-11-14"),
    ("D2", "Heat hazard baseline note + dashboard", "Funder", "Data Assistant", "2026-12-20", None),
    ("D3", "Q3 FY26-27 progress report (narrative + financial)", "Funder", "Data Assistant", "2027-01-15", None),
    ("D4", "Household baseline survey dataset + codebook", "Internal", "Data Assistant", "2027-02-28", None),
    ("D5", "Cooling Challenge shortlist and judges' report", "Funder", "Project Officer", "2027-02-10", None),
    ("D6", "Vulnerability (HVI) atlas for both sites", "GCC / Panchayat", "Data Assistant", "2027-03-15", None),
    ("D7", "Mid-term review and learning brief", "Funder", "Project Lead", "2027-07-31", None),
    ("D8", "Indoor temperature evidence report", "Funder", "Data Assistant", "2027-10-31", None),
    ("D9", "Endline evaluation report", "Funder", "Project Lead", "2028-03-15", None),
]
for r, d in enumerate(dl, 6):
    for c, v in enumerate(d[:4], 1):
        ws.cell(row=r, column=c, value=v)
    ws.cell(row=r, column=5, value=dt.date.fromisoformat(d[4])).number_format = "dd-mmm-yy"
    sub = ws.cell(row=r, column=6, value=dt.date.fromisoformat(d[5]) if d[5] else None)
    sub.number_format = "dd-mmm-yy"
    sub.fill = INPUT_FILL
    ws.cell(row=r, column=7, value=f'=IF(F{r}<>"","-",E{r}-Report_Date)')
    ws.cell(row=r, column=8, value=f'=IF(F{r}<>"",IF(F{r}<=E{r},"Submitted on time","Submitted late"),IF(G{r}<0,"OVERDUE",IF(G{r}<=14,"Due soon","Upcoming")))')
endr = 5 + len(dl)
for word, color in (("Submitted on time", "BBF7D0"), ("Submitted late", "FDE68A"), ("OVERDUE", "FECACA"), ("Due soon", "FDE68A")):
    ws.conditional_formatting.add(f"H6:H{endr}", CellIsRule(operator="equal", formula=[f'"{word}"'], fill=PatternFill("solid", fgColor=color)))

# ---------------------------------------------------------------- Budget
ws = wb.create_sheet("Budget")
title(ws, "Budget: planned vs spent (INR)", "Utilisation is compared with time elapsed to flag under- and over-spending.", demo=True)
header(ws, 5, ["Budget line", "Planned total", "Spent to date", "Committed (POs)", "Remaining", "Utilisation", "Expected by now", "Burn status"], [40, 15, 15, 15, 15, 11, 12, 16])
bl = [
    ("Personnel", 2800000, 700000, 0),
    ("Field surveys and monitoring", 600000, 90000, 18000),
    ("Cooling interventions (materials and labour)", 2200000, 160000, 240000),
    ("Cooling Solutions Challenge awards", 1000000, 0, 0),
    ("Community training and awareness", 500000, 95000, 15000),
    ("Sensors and equipment", 300000, 9600, 0),
    ("Travel (Chennai - Poompuhar)", 400000, 150000, 0),
    ("Knowledge products and dissemination", 300000, 12000, 0),
    ("Administration and overheads", 400000, 180000, 0),
]
for r, b in enumerate(bl, 6):
    ws.cell(row=r, column=1, value=b[0])
    for c, v in enumerate(b[1:], 2):
        cell = ws.cell(row=r, column=c, value=v)
        cell.number_format = INR
        cell.fill = DEMO_FILL
    ws.cell(row=r, column=5, value=f"=B{r}-C{r}-D{r}").number_format = INR
    ws.cell(row=r, column=6, value=f"=IFERROR(C{r}/B{r},0)").number_format = "0%"
    ws.cell(row=r, column=7, value="=Time_Elapsed").number_format = "0%"
    ws.cell(row=r, column=8, value=f'=IF(F{r}>G{r}+0.15,"Overspending",IF(F{r}<G{r}-0.15,"Underspending","On track"))')
endr = 5 + len(bl)
tr = endr + 1
ws.cell(row=tr, column=1, value="TOTAL").font = Font(bold=True)
for c in "BCDE":
    ws[f"{c}{tr}"] = f"=SUM({c}6:{c}{endr})"
    ws[f"{c}{tr}"].number_format = INR
    ws[f"{c}{tr}"].font = Font(bold=True)
ws[f"F{tr}"] = f"=C{tr}/B{tr}"
ws[f"F{tr}"].number_format = "0%"
for word, color in (("Overspending", "FECACA"), ("Underspending", "FDE68A"), ("On track", "BBF7D0")):
    ws.conditional_formatting.add(f"H6:H{endr}", CellIsRule(operator="equal", formula=[f'"{word}"'], fill=PatternFill("solid", fgColor=color)))
ch = BarChart()
ch.type = "bar"
ch.grouping = "clustered"
ch.title, ch.height, ch.width = "Planned vs spent", 8, 18
ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=5, max_row=endr), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=6, max_row=endr))
ch.series[0].graphicalProperties.solidFill = "CBD5E1"
ch.series[1].graphicalProperties.solidFill = "0F766E"
ws.add_chart(ch, f"A{tr + 3}")

# ---------------------------------------------------------------- Statement of expenditure (SAMPLE)
BUD_FIRST, BUD_LAST, BUD_TOTAL = 6, 5 + len(bl), 6 + len(bl)
ws = wb.create_sheet("SoE")
title(ws, "Statement of expenditure (SoE)", "Quarterly format. Approved budget and cumulative spend link to the Budget sheet; only the previous-period column is typed in.", demo=True)
info = [("Project", "Community cooling and heat resilience, Perungudi and Poompuhar"), ("Grant reference", "[grant number]"),
        ("Reporting period", "1 Oct 2026 - 31 Dec 2026 (Q3 FY 2026-27)"), ("Currency", "INR")]
for i, (k, v) in enumerate(info, 5):
    ws.cell(row=i, column=1, value=k).font = Font(bold=True)
    ws.cell(row=i, column=2, value=v)
hr = 10
header(ws, hr, ["Budget line", "Approved budget", "Spent in earlier periods", "Spent this period", "Cumulative spend", "Balance",
                "Utilisation", "Explanation for variance (> 15 points from time elapsed)"], [40, 15, 16, 15, 15, 15, 11, 46])
prev_share = [0.55, 0.60, 0.40, 0, 0.50, 1.0, 0.55, 0.50, 0.55]
explain = ["", "", "Installation starts Jan 2027 after vendor contract C-001", "Awards paid after judging, Feb 2027", "",
           "Sensor kits bought; deployment from Feb 2027", "", "Most products scheduled for Q4", "Overhead allocation under review"]
for k in range(len(bl)):
    r = hr + 1 + k
    br = BUD_FIRST + k
    ws.cell(row=r, column=1, value=f"=Budget!A{br}")
    ws.cell(row=r, column=2, value=f"=Budget!B{br}")
    c = ws.cell(row=r, column=3, value=f"=ROUND(Budget!C{br}*{prev_share[k]},-2)")
    c.fill = INPUT_FILL
    ws.cell(row=r, column=4, value=f"=Budget!C{br}-C{r}")
    ws.cell(row=r, column=5, value=f"=C{r}+D{r}")
    ws.cell(row=r, column=6, value=f"=B{r}-E{r}")
    ws.cell(row=r, column=7, value=f"=IFERROR(E{r}/B{r},0)").number_format = "0%"
    ws.cell(row=r, column=8, value=explain[k])
    for col in range(2, 7):
        ws.cell(row=r, column=col).number_format = INR
tr = hr + 1 + len(bl)
ws.cell(row=tr, column=1, value="TOTAL").font = Font(bold=True)
for col in "BCDEF":
    c = ws[f"{col}{tr}"]
    c.value = f"=SUM({col}{hr + 1}:{col}{tr - 1})"
    c.number_format = INR
    c.font = Font(bold=True)
ws[f"G{tr}"] = f"=E{tr}/B{tr}"
ws[f"G{tr}"].number_format = "0%"
ws.cell(row=tr + 1, column=1, value="Check: cumulative spend equals the Budget sheet total")
ws.cell(row=tr + 1, column=2, value=f'=IF(ROUND(E{tr}-Budget!C{BUD_TOTAL},0)=0,"OK","MISMATCH")')
ws.conditional_formatting.add(f"B{tr + 1}", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="BBF7D0")))
ws.conditional_formatting.add(f"B{tr + 1}", CellIsRule(operator="equal", formula=['"MISMATCH"'], fill=PatternFill("solid", fgColor="FECACA")))
for k, (role, line) in enumerate((("Prepared by", "Data Assistant"), ("Checked by", "Finance Officer"), ("Approved by", "Project Lead")), tr + 3):
    ws.cell(row=k, column=1, value=f"{role}: {line}")
    ws.cell(row=k, column=3, value="Signature ____________________")
    ws.cell(row=k, column=6, value="Date ____________")
ws.sheet_properties.tabColor = "0F766E"
SOE_TOTAL = tr

# ---------------------------------------------------------------- Utilisation certificate (SAMPLE)
ws = wb.create_sheet("UC")
title(ws, "Utilisation certificate (UC)", "Generic NGO grant format; adapt to the funder's own template. Figures link to the SoE.", demo=True)
ws.column_dimensions["A"].width = 62
ws.column_dimensions["B"].width = 18
uc = [("Grant reference", "[grant number]", None), ("Period covered", "1 Jul 2026 - 31 Dec 2026", None),
      ("Unspent balance brought forward", 0, "money"), ("Grant received in the period (instalment 1)", 3000000, "money"),
      ("Interest earned on grant funds", 4500, "money"), ("Total funds available", "=SUM(B7:B9)", "money"),
      ("Expenditure in the period (from SoE)", f"=SoE!E{SOE_TOTAL}", "money"), ("Unspent balance at the end of the period", "=B10-B11", "money"),
      ("Share of available funds used", "=B11/B10", "pct")]
for i, (k, v, kind) in enumerate(uc, 5):
    ws.cell(row=i, column=1, value=k)
    c = ws.cell(row=i, column=2, value=v)
    if kind == "money":
        c.number_format = INR
    if kind == "pct":
        c.number_format = "0%"
    if i in (7, 8, 9):
        c.fill = INPUT_FILL
ws["A10"].font = ws["A12"].font = Font(bold=True)
ws["A15"] = r'="Certified that out of Rs "&TEXT(B10,"[>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;##,##0")&" available during the period, a sum of Rs "&TEXT(B11,"[>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;##,##0")&" has been utilised for the purposes for which the grant was sanctioned, and that the balance of Rs "&TEXT(B12,"[>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;##,##0")&" remaining unutilised at the end of the period will be carried forward to the next period."'
ws["A15"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A15:B18")
ws.row_dimensions[15].height = 30
checks = ["The conditions of the grant have been fulfilled.", "Expenditure is supported by vouchers and bank statements, verified by: [auditor].",
          "Assets bought from the grant are recorded in the asset register (sensor kits, C-003).",
          "Funds were kept in the designated account: [account details on the original only]."]
ws["A20"] = "Checks carried out"
ws["A20"].font = Font(bold=True)
for i, ctext in enumerate(checks, 21):
    ws.cell(row=i, column=1, value=f"[ ] {ctext}")
for i, role in enumerate(("Head of organisation", "Finance Officer", "Chartered Accountant (if required by funder)"), 27):
    ws.cell(row=i, column=1, value=f"{role}: signature ____________________   Date ________")
ws.sheet_properties.tabColor = "0F766E"

# ---------------------------------------------------------------- Contracts and vendors
ws = wb.create_sheet("Contracts_Vendors")
title(ws, "Contracts and vendors", "Expiry alert at 30 days. Paid share from the payment columns.", demo=True)
header(ws, 5, ["Contract #", "Vendor (sample)", "Service / goods", "Site", "Value (INR)", "Start", "End", "Paid to date", "% paid", "Days to expiry", "Alert", "Docs on file"],
       [10, 26, 34, 11, 13, 11, 11, 13, 8, 10, 14, 12])
cv = [
    ("C-001", "Vendor A (cool-roof coatings)", "Solar-reflective roof coating, 150 homes", "Both", 900000, "2026-12-01", "2027-05-31", 120000, "Yes"),
    ("C-002", "Vendor B (fabrication)", "Shade nets and frames", "Poompuhar", 260000, "2027-01-10", "2027-04-30", 0, "Yes"),
    ("C-003", "Vendor C (electronics)", "ESP32 + DHT22 kits incl. case and USB power (10)", "Both", 9600, "2026-11-20", "2026-12-31", 9600, "Yes"),
    ("C-004", "Survey agency (sample)", "Enumerators for baseline survey", "Both", 180000, "2026-12-05", "2027-02-28", 18000, "Pending MoU"),
    ("C-005", "Vendor D (printing)", "Heat-health IEC leaflets", "Both", 65000, "2026-11-01", "2026-12-20", 32500, "Yes"),
    ("C-006", "Venue / catering (sample)", "Challenge jury day", "Chennai", 45000, "2027-01-20", "2027-01-31", 0, "No"),
    ("C-007", "Vehicle hire (sample)", "Field travel Chennai-Poompuhar", "Poompuhar", 210000, "2026-10-15", "2027-03-31", 38000, "Yes"),
]
for r, v in enumerate(cv, 6):
    for c, x in enumerate(v[:5], 1):
        ws.cell(row=r, column=c, value=x)
    ws.cell(row=r, column=5).number_format = INR
    ws.cell(row=r, column=6, value=dt.date.fromisoformat(v[5])).number_format = "dd-mmm-yy"
    ws.cell(row=r, column=7, value=dt.date.fromisoformat(v[6])).number_format = "dd-mmm-yy"
    ws.cell(row=r, column=8, value=v[7]).number_format = INR
    ws.cell(row=r, column=9, value=f"=H{r}/E{r}").number_format = "0%"
    ws.cell(row=r, column=10, value=f"=G{r}-Report_Date")
    ws.cell(row=r, column=11, value=f'=IF(J{r}<0,"Expired",IF(J{r}<=30,"Expiring <30d",IF(L{r}<>"Yes","Docs missing","OK")))')
    ws.cell(row=r, column=12, value=v[8])
endr = 5 + len(cv)
for word, color in (("Expired", "FECACA"), ("Expiring <30d", "FDE68A"), ("Docs missing", "FDE68A"), ("OK", "BBF7D0")):
    ws.conditional_formatting.add(f"K6:K{endr}", CellIsRule(operator="equal", formula=[f'"{word}"'], fill=PatternFill("solid", fgColor=color)))
dv = DataValidation(type="list", formula1='"Yes,No,Pending MoU"', allow_blank=True)
ws.add_data_validation(dv)
dv.add(f"L6:L{endr + 20}")

# ---------------------------------------------------------------- Cooling Challenge
ws = wb.create_sheet("Cooling_Challenge")
title(ws, "Cooling Solutions Challenge - entry scoring", "Judges score 1-5 per criterion. Weighted score out of 100. Top 5 shortlisted.", demo=True)
crit = [("Cooling impact", 0.30), ("Affordability", 0.25), ("Feasibility at site", 0.20), ("Scalability", 0.15), ("Community fit", 0.10)]
ws["A5"] = "Weights"
ws["A5"].font = Font(bold=True)
for k, (n, w) in enumerate(crit):
    ws.cell(row=5, column=5 + k, value=w).fill = INPUT_FILL
    ws.cell(row=5, column=5 + k).number_format = "0%"
ws.cell(row=5, column=10, value="=SUM(E5:I5)").number_format = "0%"
header(ws, 6, ["Entry", "Solution (sample)", "Applicant type", "Site fit", *[c[0] for c in crit], "Weighted score", "Rank", "Shortlist", "Cost / home (INR)"],
       [7, 40, 15, 11, 10, 10, 10, 10, 10, 11, 7, 10, 12])
ent = [
    ("E01", "Lime-wash solar-reflective roof paint", "Startup", "Both", 4, 5, 5, 4, 4, 1800),
    ("E02", "Coconut-coir roof insulation panels", "Self-help group", "Poompuhar", 4, 4, 4, 3, 5, 3200),
    ("E03", "Passive wind-catcher for single-room homes", "Student team", "Perungudi", 3, 3, 2, 3, 3, 6500),
    ("E04", "Evaporative clay-pot cooler (zeer) for homes", "Artisan", "Both", 2, 5, 4, 4, 4, 900),
    ("E05", "Recycled Tetra Pak roof sheeting underlay", "NGO", "Both", 3, 4, 4, 4, 3, 2400),
    ("E06", "Solar-powered ceiling fan with battery", "Startup", "Poompuhar", 3, 2, 3, 3, 4, 8900),
    ("E07", "Green vertical shade screens on west walls", "Architect collective", "Perungudi", 3, 3, 3, 2, 4, 4500),
    ("E08", "Modular bamboo shade canopy for fish-drying yards", "Fisher cooperative", "Poompuhar", 4, 4, 3, 3, 5, 3800),
    ("E09", "Phase-change material ceiling tiles", "University lab", "Perungudi", 5, 1, 2, 2, 2, 14000),
    ("E10", "Night-flush ventilation kit (timer + exhaust fan)", "Startup", "Both", 3, 3, 4, 4, 3, 3500),
    ("E11", "Reflective window film for asbestos-roof homes", "Individual", "Both", 2, 4, 5, 3, 3, 1200),
    ("E12", "Community cool-room in anganwadi centres", "Panchayat member", "Poompuhar", 4, 3, 3, 3, 5, 52000),
]
first, last = 7, 6 + len(ent)
for r, e in enumerate(ent, first):
    for c, v in enumerate(e[:4], 1):
        ws.cell(row=r, column=c, value=v)
    for k in range(5):
        cell = ws.cell(row=r, column=5 + k, value=e[4 + k])
        cell.fill = DEMO_FILL
    ws.cell(row=r, column=10, value=f"=ROUND(SUMPRODUCT(E{r}:I{r},$E$5:$I$5)/5*100,1)")
    ws.cell(row=r, column=11, value=f"=RANK.EQ(J{r},$J${first}:$J${last})+COUNTIF($J${first}:J{r},J{r})-1")
    ws.cell(row=r, column=12, value=f'=IF(K{r}<=5,"YES","")')
    ws.cell(row=r, column=13, value=e[9]).number_format = INR
ws.conditional_formatting.add(f"J{first}:J{last}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="34D399"))
ws.conditional_formatting.add(f"L{first}:L{last}", CellIsRule(operator="equal", formula=['"YES"'], fill=PatternFill("solid", fgColor="BBF7D0")))
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", showErrorMessage=True, error="Score must be 1-5")
ws.add_data_validation(dv)
dv.add(f"E{first}:I{last + 30}")

# ---------------------------------------------------------------- Survey template, summary, codebook
ws = wb.create_sheet("Survey_Data")
title(ws, "Survey data (paste KoBoToolbox export here)",
      "Export from KoBo with 'XML values and headers' and select_multiple as one column. Columns match the XLSForm names. No names or phone numbers.")
qs = [q for q in S.QUESTIONS if q[1] != "note"]
names = ["hh_id", "submission_date"] + [q[0] for q in qs]
header(ws, 5, names, [12, 12] + [12] * len(qs))
list_sheet = wb.create_sheet("Lists")
lc = 1
for lname, opts in S.CHOICES.items():
    list_sheet.cell(row=1, column=lc, value=lname).font = Font(bold=True)
    for k, (code, _) in enumerate(opts, 2):
        list_sheet.cell(row=k, column=lc, value=code)
    L = get_column_letter(lc)
    wb.defined_names[f"list_{lname}"] = DefinedName(f"list_{lname}", attr_text=f"Lists!${L}$2:${L}${len(opts) + 1}")
    lc += 1
list_sheet.sheet_state = "hidden"
for k, q in enumerate(qs, 3):
    L = get_column_letter(k)
    t = q[1]
    if t.startswith("select_one"):
        dv = DataValidation(type="list", formula1=f"=list_{t.split()[1]}", allow_blank=True)
    elif t == "integer":
        hi = {"sleep_nights": 7, "cooling_spend": 20000, "days_lost": 120, "hh_size": 20}.get(q[0], 20)
        dv = DataValidation(type="whole", operator="between", formula1="0", formula2=str(hi), showErrorMessage=True,
                            error=q[5] or "Out of range")
    else:
        continue
    ws.add_data_validation(dv)
    dv.add(f"{L}6:{L}1000")
ws.freeze_panes = "B6"
ws["A3"] = "SIMULATED responses (30 households) generated to test this workbook. Not field data: replace with the real KoBo export."
ws["A3"].font = Font(bold=True, color="92400E")
ws["A3"].fill = DEMO_FILL
SVD = pd.read_csv(PRO / "survey_clean.csv", parse_dates=["_submission_time"])
for r, rec in enumerate(SVD.rename(columns=lambda c: c.lstrip("_")).itertuples(index=False), 6):
    vals = {"hh_id": rec.hh_id, "submission_date": rec.submission_time.date()}
    for n in names[2:]:
        v = getattr(rec, n)
        vals[n] = None if (isinstance(v, float) and np.isnan(v)) else (v.item() if hasattr(v, "item") else v)
    for c, n in enumerate(names, 1):
        cell = ws.cell(row=r, column=c, value=vals[n])
        if n == "submission_date":
            cell.number_format = "dd-mmm-yy"

ws = wb.create_sheet("Survey_QC")
title(ws, "Survey QC log", "Submissions removed before analysis, and why. Same rules run on the real export.")
header(ws, 4, ["_uuid", "hh_id", "Rule triggered"], [40, 16, 50])
for r, rec in enumerate(pd.read_csv(PRO / "survey_qc_log.csv").rename(columns={"_uuid": "uuid"}).itertuples(index=False), 5):
    ws.cell(row=r, column=1, value=rec.uuid)
    ws.cell(row=r, column=2, value=rec.hh_id)
    ws.cell(row=r, column=3, value=rec.rule)

ws = wb.create_sheet("Survey_Summary")
title(ws, "Survey summary (fills automatically from Survey_Data)", "Counts only households with consent = yes.")
SD = "Survey_Data!"
col = {n: get_column_letter(i) for i, n in enumerate(names, 1)}


def sr(n):
    return f"{SD}${col[n]}$6:${col[n]}$1000"


header(ws, 5, ["Measure", "Perungudi", "Poompuhar", "All"], [56, 13, 13, 13])
meas = [
    ("Households interviewed (consented)", "COUNTIFS({site},{S},{consent},\"yes\")", "0"),
    ("Average household size", "IFERROR(AVERAGEIFS({hh_size},{site},{S},{consent},\"yes\"),\"-\")", "0.0"),
    ("% households with someone aged 60+", "IFERROR(COUNTIFS({site},{S},{consent},\"yes\",{n_over60},\">0\")/COUNTIFS({site},{S},{consent},\"yes\"),\"-\")", "0%"),
    ("% with asbestos / metal / thatch roof", "IFERROR((COUNTIFS({site},{S},{roof},\"asbestos\")+COUNTIFS({site},{S},{roof},\"metal\")+COUNTIFS({site},{S},{roof},\"thatch\"))/COUNTIFS({site},{S},{consent},\"yes\"),\"-\")", "0%"),
    ("% with no fan or cooler", "IFERROR(COUNTIFS({site},{S},{devices},\"none\")/COUNTIFS({site},{S},{consent},\"yes\"),\"-\")", "0%"),
    ("% rating night-time home heat 4-5", "IFERROR((COUNTIFS({site},{S},{heat_night},\"4\")+COUNTIFS({site},{S},{heat_night},\"5\"))/COUNTIFS({site},{S},{consent},\"yes\"),\"-\")", "0%"),
    ("Avg nights/week with disturbed sleep", "IFERROR(AVERAGEIFS({sleep_nights},{site},{S}),\"-\")", "0.0"),
    ("% reporting any heat symptom (Indicator 1.3)", "IFERROR(1-COUNTIFS({site},{S},{symptoms},\"none\")/COUNTIFS({site},{S},{consent},\"yes\"),\"-\")", "0%"),
    ("Avg extra cooling spend per summer month (Rs)", "IFERROR(AVERAGEIFS({cooling_spend},{site},{S}),\"-\")", "#,##0"),
    ("Avg work days lost to heat", "IFERROR(AVERAGEIFS({days_lost},{site},{S}),\"-\")", "0.0"),
    ("% received a heat warning", "IFERROR(COUNTIFS({site},{S},{heard_alert},\"yes\")/COUNTIFS({site},{S},{consent},\"yes\"),\"-\")", "0%"),
    ("% interested in a cooling pilot", "IFERROR(COUNTIFS({site},{S},{pilot_interest},\"yes\")/COUNTIFS({site},{S},{consent},\"yes\"),\"-\")", "0%"),
]
fields = {n: sr(n) for n in names}
for r, (m, f, fmt) in enumerate(meas, 6):
    ws.cell(row=r, column=1, value=m)
    for c, s in ((2, '"perungudi"'), (3, '"poompuhar"'), (4, '"*"')):
        ws.cell(row=r, column=c, value="=" + f.format(S=s, **fields)).number_format = fmt
ws["A20"] = "Note: select_multiple answers are space-separated in KoBo exports, so 'none' counts use exact match (no other option allowed with 'none' by form constraint)."
ws["A20"].font = SUB

ws = wb.create_sheet("Codebook")
title(ws, "Codebook", "Variable dictionary for the household survey. Same names in KoBo, Excel and the dashboard.")
header(ws, 4, ["Variable", "Type", "Question / label", "Allowed values", "Validation rule", "Required", "Sensitivity"], [16, 20, 60, 60, 36, 9, 12])
r = 5
for name, typ, label, expr in S.CALCULATED:
    for c, v in enumerate([name, typ, label, "", expr, "auto", "Pseudonymous ID" if name == "hh_id" else "Low"], 1):
        ws.cell(row=r, column=c, value=v)
    r += 1
for q in qs:
    allowed = ""
    if q[1].startswith("select"):
        allowed = "; ".join(f"{a}={b}" for a, b in S.CHOICES[q[1].split()[1]])
    sens = "Health (special)" if q[0] in ("symptoms", "days_lost") else ("Free text - check" if q[1] == "text" else "Low")
    for c, v in enumerate([q[0], q[1], q[2], allowed, q[4], "yes" if q[7] else "no", sens], 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    r += 1

# ---------------------------------------------------------------- Sensors (SIMULATED)
sens_path = PRO / "sensor_clean.csv"
if sens_path.exists():
    SN = pd.read_csv(sens_path, parse_dates=["ts"])
    ws = wb.create_sheet("Sensor_Data")
    header(ws, 1, ["unit", "site", "home", "timestamp", "date", "night (22-06)", "temp_C", "rh_pct", "wetbulb_C"], [6, 11, 28, 17, 11, 11, 8, 8, 10])
    for r, rec in enumerate(SN.itertuples(index=False), 2):
        h = rec.ts.hour
        ws.append([rec.unit, rec.site, rec.home, rec.ts.to_pydatetime(), rec.ts.date(), int(h >= 22 or h < 6),
                   round(float(rec.t), 2), float(rec.rh), float(rec.tw)])
        ws.cell(row=r, column=4).number_format = "yyyy-mm-dd hh:mm"
        ws.cell(row=r, column=5).number_format = "yyyy-mm-dd"
    SL = len(SN) + 1
    ws.freeze_panes = "A2"
    ws = wb.create_sheet("Sensor_Summary")
    title(ws, "Indoor sensor pilot (SIMULATED readings, REAL outdoor weather 1-14 May 2026)",
          "Daily peaks by MAXIFS, night means by AVERAGEIFS over Sensor_Data. Offsets already removed; QC-flagged readings excluded.")
    ws["A3"] = "SIMULATED: indoor readings come from a heat-balance model, not real sensors. Replace Sensor_Data with logger output."
    ws["A3"].font = Font(bold=True, color="92400E")
    ws["A3"].fill = DEMO_FILL
    units = ["S01", "S02", "S03", "S04"]
    header(ws, 5, ["Date"] + [f"{u} peak" for u in units], [12, 11, 11, 11, 11])
    dates = sorted(SN.ts.dt.date.unique())
    rng_ = lambda c: f"Sensor_Data!${c}$2:${c}${SL}"
    for i, dd in enumerate(dates, 6):
        ws.cell(row=i, column=1, value=dd).number_format = "dd-mmm"
        for k, u in enumerate(units, 2):
            ws.cell(row=i, column=k, value=f'=_xlfn.MAXIFS({rng_("G")},{rng_("A")},"{u}",{rng_("E")},$A{i})').number_format = "0.0"
    lastd = 5 + len(dates)
    s0 = lastd + 2
    header(ws, s0, ["Measure", "S01 plain (Perungudi)", "S02 coated (Perungudi)", "S03 plain (Poompuhar)", "S04 coated (Poompuhar)"])
    ws.cell(row=s0 + 1, column=1, value="Average daily peak (C)")
    ws.cell(row=s0 + 2, column=1, value="Average night temperature (C)")
    for k, u in enumerate(units, 2):
        L = get_column_letter(k)
        ws.cell(row=s0 + 1, column=k, value=f"=AVERAGE({L}6:{L}{lastd})").number_format = "0.0"
        ws.cell(row=s0 + 2, column=k, value=f'=AVERAGEIFS({rng_("G")},{rng_("A")},"{u}",{rng_("F")},1)').number_format = "0.0"
    ws.cell(row=s0 + 4, column=1, value="Peak reduction, Perungudi pair (C)")
    ws.cell(row=s0 + 4, column=2, value=f"=B{s0 + 1}-C{s0 + 1}").number_format = "0.0"
    ws.cell(row=s0 + 5, column=1, value="Peak reduction, Poompuhar pair (C)")
    ws.cell(row=s0 + 5, column=2, value=f"=D{s0 + 1}-E{s0 + 1}").number_format = "0.0"
    ws.cell(row=s0 + 6, column=1, value="Night reduction, average of pairs (C)")
    ws.cell(row=s0 + 6, column=2, value=f"=AVERAGE(B{s0 + 2}-C{s0 + 2},D{s0 + 2}-E{s0 + 2})").number_format = "0.0"
    ws.cell(row=s0 + 7, column=1, value="INDICATOR 1.2: average peak reduction (C)").font = Font(bold=True, color=RED)
    c = ws.cell(row=s0 + 7, column=2, value=f"=ROUND(AVERAGE(B{s0 + 4}:B{s0 + 5}),1)")
    c.number_format = "0.0"
    c.font = Font(bold=True, color=RED)
    wb.defined_names["Pilot_Peak_Reduction"] = DefinedName("Pilot_Peak_Reduction", attr_text=f"Sensor_Summary!$B${s0 + 7}")
    ws.column_dimensions["A"].width = 40
    for name in ("Sensor_Data", "Sensor_Summary", "Survey_QC"):
        wb[name].sheet_properties.tabColor = "6366F1"

# ---------------------------------------------------------------- Station check
stn_path = PRO / "station_check.json"
if stn_path.exists():
    STN = json.loads(stn_path.read_text())
    ws = wb.create_sheet("Station_Check", wb.sheetnames.index("Validation") + 1)
    title(ws, "Weather-station check (NOAA Global Summary of the Day)",
          "Grid (ERA5-Land at the station's location) vs station, and trends from the station records alone. REAL data.")
    header(ws, 5, ["Station", "Site", "km to site", "Days compared", "Tmax r", "Tmax bias grid-stn (C)", "Tmin bias grid-stn (C)",
                   "Hottest 1% station (C)", "Hottest 1% grid (C)", "Days >=37C station", "Days >=37C grid"],
           [30, 11, 9, 10, 8, 12, 12, 12, 12, 12, 12])
    r = 6
    for sid, s in STN.items():
        c = s["comparison"]
        for k, v in enumerate([s["name"], s["site"].title(), s["km_to_site"], c["days"], c["tmax_corr"], c["tmax_bias_grid_minus_stn"],
                               c["tmin_bias_grid_minus_stn"], c["hottest_1pct_stn_mean"], c["hottest_1pct_grid_mean"],
                               c["stn_days_ge_37"], c["grid_days_ge_37"]], 1):
            ws.cell(row=r, column=k, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="Trends from station records (first 10 complete years vs 2016-2025; Sen's slope per decade)").font = Font(bold=True, color=TEAL)
    r += 1
    header(ws, r, ["Station", "Years used", "Early period", "Warm nights early", "Warm nights 2016-25", "Trend/dec", "p",
                   "Hot days early", "Hot days 2016-25", "Trend/dec", "p", "Tmax trend C/dec", "p", "Tmin trend C/dec", "p", "Trend usable?"])
    r += 1
    for sid, s in STN.items():
        t = s["station_trends"]
        vals = [s["name"], t["years_used"], t["early_label"], t["warm"]["early"], t["warm"]["late"], t["warm"]["per_decade"], t["warm"]["p"],
                t["hot"]["early"], t["hot"]["late"], t["hot"]["per_decade"], t["hot"]["p"], t["tmax"]["per_decade"], t["tmax"]["p"],
                t["tmin"]["per_decade"], t["tmin"]["p"], "Yes" if t["trend_ok"] else "No: under 20 years"]
        for k, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=k, value=v)
            if k in (6, 10, 12, 14) and vals[k] < 0.05 and t["trend_ok"]:
                cell.font = Font(bold=True, color=RED)
        r += 1
    ws.cell(row=r + 1, column=1, value="Reading: the grid runs cooler than every station, most on the hottest days. Warm nights rise at both long stations; hot days rise at Chennai airport but fall at Karaikal.").font = SUB
    ws.sheet_properties.tabColor = "C2410C"

# ---------------------------------------------------------------- Robustness
rob_path = PRO / "robustness.json"
if rob_path.exists():
    RB = json.loads(rob_path.read_text())
    ws = wb.create_sheet("Robustness", wb.sheetnames.index("Validation") + 1)
    title(ws, "Robustness: do the trends hold in three independent datasets?",
          "1991-2000 vs 2016-2025 averages and Sen's slope per decade (Mann-Kendall p). Bold = significant at p < 0.05. REAL data.")
    header(ws, 5, ["Site", "Dataset", "Hot days/yr (1990s)", "Hot days/yr (2016-25)", "Trend/decade", "p",
                   "Warm nights/yr (1990s)", "Warm nights/yr (2016-25)", "Trend/decade", "p", "Tmin trend C/decade", "p"],
           [11, 13, 11, 11, 10, 8, 12, 12, 10, 8, 12, 8])
    r = 6
    for key, nm in (("perungudi", "Perungudi"), ("poompuhar", "Poompuhar")):
        for ds, v in RB[key].items():
            vals = [nm, ds, v["hot"]["d1990s"], v["hot"]["d2016_25"], v["hot"]["per_decade"], v["hot"]["p"],
                    v["warm"]["d1990s"], v["warm"]["d2016_25"], v["warm"]["per_decade"], v["warm"]["p"],
                    v["tmin"]["per_decade"], v["tmin"]["p"]]
            for c, x in enumerate(vals, 1):
                cell = ws.cell(row=r, column=c, value=x)
                if c in (5, 9, 11) and vals[c] < 0.05:
                    cell.font = Font(bold=True, color=RED)
            r += 1
    ws.cell(row=r + 1, column=1, value="Reading: warm nights and Tmin rise in all three datasets. Hot days rise only in ERA5 at Perungudi, so the daytime trend is uncertain.").font = SUB
    ws.sheet_properties.tabColor = "C2410C"

# ---------------------------------------------------------------- Satellite LST
lst_path = PRO / "lst_stats.json"
if lst_path.exists():
    from openpyxl.drawing.image import Image as XLImage
    LS = json.loads(lst_path.read_text())
    ws = wb.create_sheet("Satellite_LST", wb.sheetnames.index("HVI"))
    title(ws, "Satellite land surface temperature (Landsat 8/9, 30 m)",
          "Median of cloud-free Mar-Jun scenes 2021-2026 via Microsoft Planetary Computer. Land cover from NDVI / MNDWI. REAL data.")
    header(ws, 5, ["Site", "Land cover", "Share of frame %", "Median LST (C)", "Difference vs water/wetland (C)"], [12, 22, 16, 16, 26])
    r = 6
    for key, name in (("perungudi", "Perungudi"), ("poompuhar", "Poompuhar")):
        wr = r + 0
        for k, (cname, v) in enumerate(LS[key]["by_land_cover"].items()):
            ws.cell(row=r, column=1, value=name)
            ws.cell(row=r, column=2, value=cname)
            ws.cell(row=r, column=3, value=v["share_pct"])
            ws.cell(row=r, column=4, value=v["median_lst_c"])
            ws.cell(row=r, column=5, value=f"=D{r}-D{wr}").number_format = "+0.0;-0.0;0.0"
            r += 1
    ws.cell(row=r + 1, column=1, value="Scenes used")
    ws.cell(row=r + 1, column=2, value=f"Perungudi {LS['perungudi']['scenes']}, Poompuhar {LS['poompuhar']['scenes']}")
    ws.cell(row=r + 2, column=1, value="Note")
    ws.cell(row=r + 2, column=2, value="'Water and wetland' includes the sea. LST is ground temperature, hotter than air temperature.")
    for k, key in enumerate(("perungudi", "poompuhar")):
        img = XLImage(str(ROOT / "docs" / "figures" / f"lst_{key}.png"))
        img.width, img.height = 420, int(420 * img.height / img.width)
        ws.add_image(img, f"{'A' if k == 0 else 'E'}{r + 4}")
    ws.sheet_properties.tabColor = "C2410C"

# sheet tab colours
for name in wb.sheetnames:
    w = wb[name]
    if name in ("Raw_Daily", "Clean_Daily", "Normals", "Annual_Summary", "Validation"):
        w.sheet_properties.tabColor = "C2410C"
    elif name in ("HVI", "Logframe", "Indicators", "Activities_Gantt", "Deliverables", "Budget", "Contracts_Vendors", "Cooling_Challenge"):
        w.sheet_properties.tabColor = "0F766E"
    elif name.startswith("Survey") or name == "Codebook":
        w.sheet_properties.tabColor = "6366F1"

# newer functions need the _xlfn prefix in the file or Excel shows #NAME?
import re
NEWFN = re.compile(r"(?<![\w.])(MAXIFS|MINIFS|RANK\.EQ)\(")
for w in wb.worksheets:
    for row in w.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and NEWFN.search(c.value):
                c.value = NEWFN.sub(lambda m: "_xlfn." + m.group(1) + "(", c.value)

out = OUT / "HeatWatch_Workbook_base.xlsx"
wb.save(out)
print("saved", out, "rows", N)
