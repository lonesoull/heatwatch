# HeatWatch: heat-resilience monitoring for Perungudi and Poompuhar

A working prototype of a monitoring system for a community cooling project in two Tamil Nadu sites: Perungudi (Chennai) and Poompuhar (Mayiladuthurai). It answers three questions: **How bad is the heat? Who suffers most? Is the project working?**

> Independent prototype built by Prince Avinash. Not an MSSRF product, and not affiliated with any organisation named in the data.

**Live dashboard:** https://lonesoull.github.io/heatwatch/dashboard/ (or open `dashboard/index.html` locally)

## Findings (real data)

| | Perungudi | Poompuhar |
|---|---|---|
| Warm nights a year (warmest 10 % for the date), 1991–2000 → 2016–2025 | **32 → 66** | **28 → 69** |
| Chennai airport / Karaikal weather station, warm nights | 40 → 73 | 37 → 68 (from 2005) |
| Days with heat index ≥ 41 °C a year (2016–2025) | 44 | 17 |
| Days with wet-bulb ≥ 28 °C a year | 8 → 10 (not significant) | 2 → 5 (significant) |
| Satellite surface temperature, built-up vs marsh/water | 42.9 vs 29.4 °C | — |

- Nights are warming at both sites, in three gridded datasets and two weather-station records.
- Daytime warming is clear only in the Chennai airport record; the grid data misses it.
- Gridded data runs 1.7–3.2 °C cooler than weather stations on daily maximum and 3–6 °C cooler on the hottest days, so danger-day counts are conservative.
- The weather API's default setting switches models after 2016, which creates a false daytime trend; this analysis fixes the model to ERA5-Land for the whole period.

## What is real, simulated and sample

| Real | Simulated (to test the pipeline) | Sample (format demos) |
|---|---|---|
| Weather analysis, station check, satellite maps, locality exposure, survey form, codebook, all formulas | 30 survey households, indoor sensor readings | Project tracker, budget, statement of expenditure, utilisation certificate, minutes, progress report |

## Contents

| Folder | What is in it |
|---|---|
| `scripts/` | The pipeline, numbered in run order (see below) |
| `excel/HeatWatch_Workbook.xlsx` | 26,000 daily rows with live formulas, PivotTables, validation, station and robustness checks, vulnerability index, trackers, SoE and UC |
| `dashboard/index.html` | Single-file dashboard (no server needed) |
| `survey/` | KoBoToolbox XLSForm |
| `docs/` | Findings report, deck, data management plan, field manual, consent pack, interview prep, samples |
| `data/processed/` | Cleaned and derived datasets |
| `v2/` | Earth Engine script and ESP32 sensor firmware |

## Reproduce

Python 3.11+ on Windows with Microsoft Office (Excel is used for PivotTables and PDF exports).

```powershell
pip install -r requirements.txt
cd scripts
python 01_fetch_weather.py; python 02_heat_metrics.py; python 11_robustness.py; python 17_station_check.py
python 09_landsat_lst.py; python 10_lst_maps.py; python 13_locality_lst.py
python 14_simulate_survey.py; python 15_simulate_sensors.py
python 03_build_excel.py; powershell -ExecutionPolicy Bypass -File .\04_excel_finish.ps1; python check_excel.py
python 05_build_xlsform.py; python 06_build_dashboard.py; python 07_build_docs.py
python 16_v2_update_note.py; python 18_consent_docs.py; python 19_field_manual.py
powershell -ExecutionPolicy Bypass -File .\21_export_sheets.ps1; python scrub_metadata.py; python 20_build_repository.py
```

To use real field data, replace `data/simulated/survey_kobo_export_SIMULATED.csv` with a KoBo export (XML values and headers, select_multiple as one column) and the sensor CSV with logger output, then rerun from step 14.

## Methods in brief

- Heat index: US NWS Rothfusz regression; wet-bulb: Stull (2011); both hourly, daily maximum kept.
- IMD coastal heatwave: Tmax ≥ 37 °C and ≥ 4.5 °C above the 1991–2020 normal, on 2+ consecutive days.
- Warm nights / hot days: above the 1991–2020 calendar-day 90th percentile (31-day window).
- Trends: Sen's slope with the Mann-Kendall test; a finding needs the same direction in independent datasets.
- Surface temperature: Landsat 8/9 Collection 2 Level-2, median of cloud-free March–June scenes, 2021–2026.

## Credits and licences

- Contains modified Copernicus Climate Change Service information (ERA5-Land, ERA5). Neither the European Commission nor ECMWF is responsible for any use of this information.
- Weather data by [Open-Meteo.com](https://open-meteo.com/) (CC BY 4.0).
- NASA Langley Research Center POWER Project, funded through the NASA Earth Science Directorate Applied Science Program.
- NOAA National Centers for Environmental Information, Global Summary of the Day.
- Landsat imagery courtesy of the U.S. Geological Survey, accessed through Microsoft Planetary Computer.
- Locality positions © [OpenStreetMap contributors](https://www.openstreetmap.org/copyright), ODbL.

Code: MIT licence (see `LICENSE`). Data remain under their sources' licences.
