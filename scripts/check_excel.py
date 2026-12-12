"""Check the finished workbook: no formula errors, and Excel results match the Python pipeline."""
import pathlib
from collections import Counter

import pandas as pd
from openpyxl import load_workbook

ROOT = pathlib.Path(__file__).resolve().parents[1]
wb = load_workbook(ROOT / "excel" / "HeatWatch_Workbook.xlsx", data_only=True, read_only=True)
errs = Counter()
examples = {}
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("#") and v.rstrip("!?/0A").upper() in ("#NAME", "#VALUE", "#REF", "#DIV", "#N", "#NUM", "#NULL", "#SPILL", "#CALC") or (isinstance(v, str) and v in ("#NAME?", "#VALUE!", "#REF!", "#DIV/0!", "#N/A", "#NUM!", "#SPILL!")):
                errs[ws.title] += 1
                examples.setdefault(ws.title, c.coordinate + " " + v)
print("errors:", dict(errs), examples)

a = pd.read_csv(ROOT / "data" / "processed" / "annual_summary.csv")
ws = wb["Annual_Summary"]
vals = [[c.value for c in r] for r in ws.iter_rows(min_row=1, max_row=100)]
for site in ("Perungudi", "Poompuhar"):
    start = next(i for i, r in enumerate(vals) if r[0] == site) + 2
    xl = pd.DataFrame(vals[start:start + 35], columns=vals[start - 1][:len(vals[start])]).iloc[:, :12]
    py = a[a.site == site].reset_index(drop=True)
    for xc, pc in (("IMD heatwave days", "imd_heatwave_days"), ("Hot days >90th pct", "hot_days_tx90"),
                   ("Nights Tmin>=28C", "hot_nights_28"), ("Wet-bulb >=28C days", "tw_caution_days"),
                   ("Max wet-bulb (C)", "tw_annual_max_c")):
        diff = (pd.to_numeric(xl[xc]) - py[pc]).abs().max()
        print(site, xc, "max abs diff vs python:", round(float(diff), 4))
for name in ("Validation", "Indicators", "HVI", "Budget", "Heat_Calculator", "Pivot_Decade"):
    ws = wb[name]
    print("---", name)
    for r in ws.iter_rows(min_row=4, max_row=22, max_col=12, values_only=True):
        if any(v is not None for v in r):
            print([v for v in r if v is not None][:10])
