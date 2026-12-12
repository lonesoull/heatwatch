"""Export data for the dashboard (from the pipeline and the finished workbook) and inject it into the HTML."""
import datetime as dt
import json
import pathlib

import pandas as pd
from openpyxl import load_workbook

ROOT = pathlib.Path(__file__).resolve().parents[1]
PRO = ROOT / "data" / "processed"
DASH = ROOT / "dashboard"

s = json.loads((PRO / "heat_summary.json").read_text())
data = {"asof": dt.date.today().isoformat(), "sites": {}}
for key, site in s["sites"].items():
    d = pd.read_csv(PRO / f"daily_{key}.csv", parse_dates=["date"])
    d = d[d.year >= 1991]
    cal = {}
    for col, short in (("tmin_c", "tmin"), ("tmax_c", "tmax"), ("tw_max_c", "tw"), ("hi_max_c", "hi")):
        piv = d.pivot_table(index="year", columns="doy", values=col)
        cal[short] = [[None if pd.isna(v) else round(float(v), 1) for v in row] for row in piv.values]
    cal["years"] = [int(y) for y in piv.index]
    data["sites"][key] = {
        "meta": site["meta"], "annual": site["annual"], "monthly": site["monthly"], "trends": site["trends"],
        "decade": site["decade_compare"], "records": site["records"], "y2026": site["year_2026_to_nov"],
        "xcheck": site["cross_check_nasa_power"], "flags": site["validation_flags"], "cal": cal,
    }

wb = load_workbook(ROOT / "excel" / "HeatWatch_Workbook.xlsx", data_only=True, read_only=True)


def rows(sheet, first, ncol, stop_blank=True):
    out = []
    for r in wb[sheet].iter_rows(min_row=first, max_col=ncol, values_only=True):
        if stop_blank and r[0] in (None, ""):
            break
        out.append([v.isoformat()[:10] if isinstance(v, (dt.date, dt.datetime)) else v for v in r])
    return out


data["indicators"] = rows("Indicators", 6, 13)
data["hvi"] = [[r[0], r[1], r[2], r[4], r[7], r[8], r[21], r[22], r[23]] for r in rows("HVI", 11, 24)]
data["budget"] = rows("Budget", 6, 8)
data["budget"] = [b for b in data["budget"] if b[0] != "TOTAL"]
data["activities"] = rows("Activities_Gantt", 6, 8)
data["deliverables"] = rows("Deliverables", 6, 8)
data["contracts"] = rows("Contracts_Vendors", 6, 12)
data["challenge"] = rows("Cooling_Challenge", 7, 13)
data["time_elapsed"] = wb["Settings"]["B8"].value

for k, fn in (("survey", "survey_summary.json"), ("sensor", "sensor_summary.json"), ("stations", "station_check.json")):
    if (PRO / fn).exists():
        data[k] = json.loads((PRO / fn).read_text())

if (PRO / "robustness.json").exists():
    data["rob"] = json.loads((PRO / "robustness.json").read_text())

lst_path = PRO / "lst_stats.json"
if lst_path.exists():
    import base64
    import io
    from PIL import Image
    lst = json.loads(lst_path.read_text())
    for key in lst:
        im = Image.open(ROOT / "docs" / "figures" / f"lst_{key}.png").convert("RGB")
        im.thumbnail((900, 1200))
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=82, optimize=True)
        lst[key]["img"] = "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()
        lst[key].pop("dates", None)
    data["lst"] = lst

js = json.dumps(data, separators=(",", ":"), default=str)
tpl = (DASH / "index.template.html").read_text(encoding="utf-8-sig")
html = tpl.replace("/*DATA*/null", js)
(DASH / "index.html").write_text(html, encoding="utf-8")
print("dashboard written", len(html) // 1024, "KB; time elapsed", data["time_elapsed"])
