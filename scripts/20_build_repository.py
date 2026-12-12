"""Build the project document repository described in the data management plan (section 7).

Copies (never moves) the current outputs into a numbered folder tree, renames them to the convention
YYYY-MM-DD_SITE_name_vNN.ext, writes a README in every folder, and builds the document register
(Document_Register.xlsx + INDEX.md). Rerun after any rebuild; the repository is regenerated from scratch.
Requires the SoE/UC/Challenge PDFs from 21_export_sheets.ps1 (exported first if present).
"""
import datetime as dt
import pathlib
import shutil

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = pathlib.Path(__file__).resolve().parents[1]
REPO = ROOT / "HeatWatch_Project_Repository"
D = dt.date.today().isoformat()

FOLDERS = {
    "01_Admin": "Contracts, MoUs, vendor quotes, approvals. Contract and vendor register: workbook sheet Contracts_Vendors.",
    "02_Finance": "Budget, statements of expenditure, utilisation certificates. Source: workbook sheets Budget, SoE, UC.",
    "03_Data/raw": "RESTRICTED. Downloads exactly as received. Read-only: never edit, clean a copy instead.",
    "03_Data/clean": "RESTRICTED. Cleaned datasets produced by the scripts. Household data: access for the Data Assistant and Project Lead only.",
    "03_Data/sensor": "RESTRICTED. Indoor logger data linked to household codes only.",
    "03_Data/codebook": "Survey form (XLSForm) and the variable codebook.",
    "04_Analysis": "Workbook, scripts and figures. Every number in the reports can be rebuilt from here.",
    "05_Reports/monthly": "Monthly progress reports.",
    "05_Reports/knowledge": "Findings reports, summaries and update notes for partners and funders.",
    "06_Meetings": "Agendas and minutes, named YYYY-MM-DD_meeting-name.",
    "07_Challenge": "Cooling Solutions Challenge: entries, scoring, judges' reports.",
    "08_Communications": "Dashboard snapshot, IEC material, photos (with consent only).",
    "09_Field": "Field manual, consent scripts and forms, tally sheets.",
}

# (source relative to ROOT, folder, new name stem, site, access, data status, description)
FILES = [
    ("data/raw/era5land_hourly_perungudi.csv", "03_Data/raw", "era5land-hourly", "PER", "Restricted", "Real", "ERA5-Land hourly weather, 1991-2026"),
    ("data/raw/era5land_hourly_poompuhar.csv", "03_Data/raw", "era5land-hourly", "POO", "Restricted", "Real", "ERA5-Land hourly weather, 1991-2026"),
    ("data/raw/power_daily_perungudi.csv", "03_Data/raw", "nasa-power-daily", "PER", "Restricted", "Real", "NASA POWER daily cross-check"),
    ("data/raw/power_daily_poompuhar.csv", "03_Data/raw", "nasa-power-daily", "POO", "Restricted", "Real", "NASA POWER daily cross-check"),
    ("data/simulated/survey_kobo_export_SIMULATED.csv", "03_Data/raw", "survey-kobo-export-SIMULATED", "BOTH", "Restricted", "Simulated", "Survey export as received (simulated)"),
    ("data/simulated/sensor_raw_SIMULATED.csv", "03_Data/sensor", "sensor-raw-SIMULATED", "BOTH", "Restricted", "Simulated", "Logger readings as received (simulated)"),
    ("data/processed/daily_perungudi.csv", "03_Data/clean", "weather-daily-clean", "PER", "Internal", "Real", "Daily heat metrics with QC"),
    ("data/processed/daily_poompuhar.csv", "03_Data/clean", "weather-daily-clean", "POO", "Internal", "Real", "Daily heat metrics with QC"),
    ("data/processed/locality_lst.csv", "03_Data/clean", "locality-surface-temp", "BOTH", "Internal", "Real", "Landsat surface temperature per locality"),
    ("data/processed/survey_clean.csv", "03_Data/clean", "survey-clean-SIMULATED", "BOTH", "Restricted", "Simulated", "Survey after QC (simulated)"),
    ("data/processed/survey_qc_log.csv", "03_Data/clean", "survey-qc-log-SIMULATED", "BOTH", "Restricted", "Simulated", "Submissions removed by QC"),
    ("data/processed/sensor_clean.csv", "03_Data/sensor", "sensor-clean-SIMULATED", "BOTH", "Restricted", "Simulated", "Logger readings after QC (simulated)"),
    ("survey/HeatWatch_household_survey_XLSForm.xlsx", "03_Data/codebook", "survey-xlsform", "BOTH", "Internal", "Tool", "KoBoToolbox form"),
    ("excel/HeatWatch_Workbook.xlsx", "04_Analysis", "heatwatch-workbook", "BOTH", "Internal", "Mixed", "Main workbook: data, checks, HVI, trackers, finance"),
    ("docs/figures/warm_nights.png", "04_Analysis", "fig-warm-nights", "BOTH", "Public", "Real", "Figure: warm nights per year"),
    ("docs/figures/lst_perungudi.png", "04_Analysis", "fig-lst-map", "PER", "Public", "Real", "Figure: surface temperature map"),
    ("docs/figures/lst_poompuhar.png", "04_Analysis", "fig-lst-map", "POO", "Public", "Real", "Figure: surface temperature map"),
    ("docs/HeatWatch_Findings_Report.docx", "05_Reports/knowledge", "findings-report", "BOTH", "Public", "Real", "2-page findings report"),
    ("docs/HeatWatch_Summary_Deck.pptx", "05_Reports/knowledge", "summary-deck", "BOTH", "Public", "Mixed", "5-slide summary"),
    ("docs/HeatWatch_Summary_Deck.pdf", "05_Reports/knowledge", "summary-deck", "BOTH", "Public", "Mixed", "5-slide summary (PDF)"),
    ("docs/HeatWatch_v2_Update_Note.docx", "05_Reports/knowledge", "v2-update-note", "BOTH", "Public", "Mixed", "One-page v2 update"),
    ("docs/SAMPLE_Monthly_Progress_Report_Nov2026.docx", "05_Reports/monthly", "progress-report-2026-11-SAMPLE", "BOTH", "Internal", "Sample", "Monthly progress report format"),
    ("docs/SAMPLE_Meeting_Minutes_2026-12-10.docx", "06_Meetings", None, "BOTH", "Internal", "Sample", "Monthly review minutes format"),
    ("docs/Data_Management_Plan.docx", "03_Data/codebook", "data-management-plan", "BOTH", "Internal", "Policy", "Consent, anonymisation, storage, retention"),
    ("docs/Field_Manual_Enumerators.docx", "09_Field", "field-manual", "BOTH", "Internal", "Tool", "Enumerator field manual and daily checks"),
    ("docs/Consent_Script_and_Forms.docx", "09_Field", "consent-pack", "BOTH", "Internal", "Tool", "Consent script, sensor form, heat card"),
    ("dashboard/index.html", "08_Communications", "dashboard-snapshot", "BOTH", "Public", "Mixed", "Dashboard as a single HTML file"),
    ("docs/exports/SoE.pdf", "02_Finance", "statement-of-expenditure-Q3-SAMPLE", "BOTH", "Internal", "Sample", "Statement of expenditure (from workbook)"),
    ("docs/exports/UC.pdf", "02_Finance", "utilisation-certificate-SAMPLE", "BOTH", "Internal", "Sample", "Utilisation certificate (from workbook)"),
    ("docs/exports/Contracts_Vendors.pdf", "01_Admin", "contracts-vendor-register-SAMPLE", "BOTH", "Internal", "Sample", "Contracts and vendor register"),
    ("docs/exports/Cooling_Challenge.pdf", "07_Challenge", "challenge-scoring-SAMPLE", "BOTH", "Internal", "Sample", "Entry scoring and shortlist"),
]

if REPO.exists():
    shutil.rmtree(REPO)
for f, text in FOLDERS.items():
    (REPO / f / "archive").mkdir(parents=True, exist_ok=True)
    (REPO / f / "README.txt").write_text(f"{f}\n\n{text}\n\nNaming: YYYY-MM-DD_SITE_name_vNN.ext (SITE = PER, POO or BOTH). "
                                         "Keep only the latest version here; move older versions to /archive.\n", encoding="utf-8")

register = []
for i, (src, folder, stem, site, access, status, desc) in enumerate(FILES, 1):
    s = ROOT / src
    if not s.exists():
        print("missing, skipped:", src)
        continue
    name = s.name if stem is None else f"{D}_{site}_{stem}_v01{s.suffix}"
    shutil.copy2(s, REPO / folder / name)
    register.append((f"HW-{i:03d}", desc, folder, name, "v01", D, "Data Assistant", access, status, round(s.stat().st_size / 1024)))
shutil.copytree(ROOT / "scripts", REPO / "04_Analysis" / "scripts", ignore=shutil.ignore_patterns("__pycache__"))

wb = Workbook()
ws = wb.active
ws.title = "Register"
head = ["Doc ID", "Description", "Folder", "File name", "Version", "Date", "Owner", "Access", "Data status", "Size (KB)"]
ws.append(head)
for r in register:
    ws.append(list(r))
ws.add_table(Table(displayName="tblRegister", ref=f"A1:J{len(register) + 1}",
                   tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)))
for col, w in zip("ABCDEFGHIJ", (9, 44, 22, 56, 8, 11, 15, 11, 11, 9)):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
rules = wb.create_sheet("Rules")
for row in (["Rule", "Detail"],
            ["Naming", "YYYY-MM-DD_SITE_name_vNN.ext, SITE = PER / POO / BOTH; meetings: YYYY-MM-DD_meeting-name"],
            ["Versions", "Latest version in the folder; older versions in /archive; never overwrite a version number"],
            ["Access", "Restricted = Data Assistant + Project Lead; Internal = project team; Public = may be shared outside"],
            ["Raw data", "Read-only; clean a copy, never the original"],
            ["Register", "Every new file gets a Doc ID row here on the day it is filed"]):
    rules.append(row)
rules.column_dimensions["A"].width, rules.column_dimensions["B"].width = 12, 100
for w in (ws, rules):
    for c in w[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0F766E")
wb.save(REPO / "Document_Register.xlsx")

lines = [f"# HeatWatch project repository\n", f"Generated {D}. {len(register)} registered files. Full register: Document_Register.xlsx.\n",
         "Data status: Real = measured or observed; Simulated = generated to test the pipeline; Sample = format demo, not project records.\n",
         "| Doc ID | Folder | File | Access | Status |", "|---|---|---|---|---|"]
lines += [f"| {r[0]} | {r[2]} | {r[3]} | {r[7]} | {r[8]} |" for r in register]
(REPO / "INDEX.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
print("repository built:", len(register), "files,", len(FOLDERS), "folders")
