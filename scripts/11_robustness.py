"""Robustness check: do the trends hold in three independent, homogeneous datasets?

ERA5-Land (main, 0.1 deg), ERA5 (0.25 deg, Open-Meteo models=era5, daily) and NASA POWER (MERRA-2 based, 0.5 deg).
Same definitions as the main pipeline (TX90p / TN90p vs 1991-2020, 31-day window), Sen's slope + Mann-Kendall.
Output: data/processed/robustness.json and a printed table.
"""
import json
import pathlib
import sys
import time

import numpy as np
import pandas as pd
import requests

sys.path.insert(0, str(pathlib.Path(__file__).parent))
from importlib import import_module

hm = import_module("02_heat_metrics")

ROOT = pathlib.Path(__file__).resolve().parents[1]
RAW, PRO = ROOT / "data" / "raw", ROOT / "data" / "processed"
H = {"User-Agent": "heatwatch-prototype/1.0"}


def era5_daily(key, s):
    out = RAW / f"era5_daily_{key}.csv"
    if not out.exists():
        js = requests.get("https://archive-api.open-meteo.com/v1/archive", headers=H, timeout=300, params={
            "latitude": s["lat"], "longitude": s["lon"], "start_date": "1991-01-01", "end_date": "2025-12-31",
            "daily": "temperature_2m_max,temperature_2m_min", "timezone": "Asia/Kolkata", "models": "era5"}).json()
        pd.DataFrame({"date": js["daily"]["time"], "tmax": js["daily"]["temperature_2m_max"],
                      "tmin": js["daily"]["temperature_2m_min"]}).to_csv(out, index=False)
        time.sleep(2)
    d = pd.read_csv(out, parse_dates=["date"]).set_index("date")
    return d


def indices(d):
    d = d.copy()
    d["year"], d["doy"] = d.index.year, np.minimum(d.index.dayofyear, 365)
    b = d[(d.year >= 1991) & (d.year <= 2020)]
    sm = lambda x: pd.concat([x.iloc[-15:], x, x.iloc[:15]]).rolling(31, center=True).mean().iloc[15:-15]
    tx90 = sm(b.groupby("doy").tmax.quantile(0.9))
    tn90 = sm(b.groupby("doy").tmin.quantile(0.9))
    d["hot"] = d.tmax > d.doy.map(tx90)
    d["warm"] = d.tmin > d.doy.map(tn90)
    a = d[d.year <= 2025].groupby("year").agg(hot=("hot", "sum"), warm=("warm", "sum"), tmax=("tmax", "mean"),
                                               tmin=("tmin", "mean"))
    res = {}
    for c in a.columns:
        sl, p = hm.sen_mk(a.index, a[c])
        res[c] = {"per_decade": round(sl * 10, 2), "p": round(p, 4),
                  "d1990s": round(float(a.loc[1991:2000, c].mean()), 1), "d2016_25": round(float(a.loc[2016:2025, c].mean()), 1)}
    return res


out = {}
for key, s in hm.SITES.items():
    main = pd.read_csv(PRO / f"daily_{key}.csv", parse_dates=["date"]).set_index("date").rename(columns={"tmax_c": "tmax", "tmin_c": "tmin"})
    pw = pd.read_csv(RAW / f"power_daily_{key}.csv", parse_dates=["date"]).set_index("date").rename(columns={"T2M_MAX": "tmax", "T2M_MIN": "tmin"})
    out[key] = {"ERA5-Land": indices(main[["tmax", "tmin"]]), "ERA5": indices(era5_daily(key, s)),
                "NASA POWER": indices(pw[["tmax", "tmin"]].dropna())}
    print("\n", s["name"])
    for ds, r in out[key].items():
        print(f"  {ds:11s}", "  ".join(f"{k}: {v['d1990s']}->{v['d2016_25']} ({v['per_decade']:+}/dec, p={v['p']})" for k, v in r.items()))
(PRO / "robustness.json").write_text(json.dumps(out, indent=1))
