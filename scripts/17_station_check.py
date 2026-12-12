"""Check the grid data against real weather stations (NOAA Global Summary of the Day, GSOD).

1. Fair comparison: station vs ERA5-Land at the station's own location (Open-Meteo, model fixed) -> bias, correlation,
   and how much the grid misses on the hottest days.
2. Independent trends from the station records alone: warm nights, hot days, IMD coastal heatwave days.
GSOD notes: MAX/MIN in deg F (9999.9 = missing); years with < 80 % valid days are excluded from trends; counts are
scaled to 365 valid days so missing days do not bias them. Percentile baselines use 1991-2020, or 1999-2020 for
Karaikal, whose record starts in 1999.
Outputs: data/raw/gsod_<id>.csv, data/raw/era5land_daily_<id>.csv, data/processed/station_check.json
"""
import json
import math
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
STATIONS = {
    "43279099999": {"name": "Chennai airport (Meenambakkam)", "site": "perungudi", "lat": 12.994, "lon": 80.181, "base": (1991, 2020)},
    "43278099999": {"name": "Chennai Nungambakkam", "site": "perungudi", "lat": 13.067, "lon": 80.200, "base": (1991, 2020)},
    "43346099999": {"name": "Karaikal", "site": "poompuhar", "lat": 10.917, "lon": 79.833, "base": (1999, 2020)},
    "43347099999": {"name": "Nagapattinam", "site": "poompuhar", "lat": 10.767, "lon": 79.850, "base": (1991, 2020)},
}


def gsod(sid):
    out = RAW / f"gsod_{sid}.csv"
    if out.exists():
        return pd.read_csv(out, parse_dates=["date"])
    frames = []
    for y in range(1991, 2026):
        r = requests.get(f"https://www.ncei.noaa.gov/data/global-summary-of-the-day/access/{y}/{sid}.csv", headers=H, timeout=120)
        if r.status_code == 200 and len(r.text) > 100:
            from io import StringIO
            frames.append(pd.read_csv(StringIO(r.text), usecols=["DATE", "MAX", "MIN", "TEMP"]))
        time.sleep(0.2)
    d = pd.concat(frames)
    f2c = lambda s: np.where(s.astype(float) > 900, np.nan, (s.astype(float) - 32) * 5 / 9)
    d = pd.DataFrame({"date": pd.to_datetime(d.DATE), "tmax": f2c(d.MAX).round(2), "tmin": f2c(d.MIN).round(2)})
    d.to_csv(out, index=False)
    return d


def era5land(sid, s):
    out = RAW / f"era5land_daily_{sid}.csv"
    if not out.exists():
        js = requests.get("https://archive-api.open-meteo.com/v1/archive", headers=H, timeout=300, params={
            "latitude": s["lat"], "longitude": s["lon"], "start_date": "1991-01-01", "end_date": "2025-12-31",
            "daily": "temperature_2m_max,temperature_2m_min", "timezone": "Asia/Kolkata", "models": "era5_land"}).json()
        pd.DataFrame({"date": js["daily"]["time"], "tmax": js["daily"]["temperature_2m_max"],
                      "tmin": js["daily"]["temperature_2m_min"]}).to_csv(out, index=False)
        time.sleep(1)
    return pd.read_csv(out, parse_dates=["date"])


def smooth(x):
    return pd.concat([x.iloc[-15:], x, x.iloc[:15]]).rolling(31, center=True, min_periods=10).mean().iloc[15:-15]


def indices(d, base):
    d = d.dropna(subset=["tmax", "tmin"]).drop_duplicates("date").reset_index(drop=True)
    d = d[(d.tmin < d.tmax) & d.tmax.between(15, 48) & d.tmin.between(10, 35)]   # plausibility screen
    d["year"], d["doy"] = d.date.dt.year, np.minimum(d.date.dt.day_of_year, 365)
    b = d[d.year.between(*base)]
    norm = smooth(b.groupby("doy").tmax.mean())
    tx90 = smooth(b.groupby("doy").tmax.quantile(.9))
    tn90 = smooth(b.groupby("doy").tmin.quantile(.9))
    d["hot"] = d.tmax > d.doy.map(tx90)
    d["warm"] = d.tmin > d.doy.map(tn90)
    d["dep"] = d.tmax - d.doy.map(norm)
    d["crit"] = (d.tmax >= 37) & (d.dep >= 4.5)
    d = d.sort_values("date")
    consec = d.date.diff().dt.days.eq(1)
    run_id = ((d.crit != d.crit.shift()) | ~consec).cumsum()
    d["hw"] = d.crit & (d.groupby(run_id).crit.transform("sum") >= 2)
    g = d[d.year <= 2025].groupby("year")
    a = pd.DataFrame({"valid_days": g.size(), "hot": g.hot.sum(), "warm": g.warm.sum(), "hw": g.hw.sum(),
                      "tmax": g.tmax.mean(), "tmin": g.tmin.mean(), "tmax_max": g.tmax.max()})
    a = a[a.valid_days >= 292]
    for c in ("hot", "warm", "hw"):
        a[c] = a[c] * 365 / a.valid_days
    res = {"years_used": int(len(a)), "first_year": int(a.index.min()), "last_year": int(a.index.max()),
           "trend_ok": bool(len(a) >= 20), "early_label": f"{int(a.index.min())}-{int(a.index.min()) + 9}"}
    for c in ("warm", "hot", "hw", "tmin", "tmax"):
        sl, p = hm.sen_mk(a.index, a[c])
        early = a.loc[:a.index.min() + 9, c].mean()
        late = a.loc[2016:2025, c].mean()
        res[c] = {"per_decade": round(sl * 10, 2), "p": round(p, 4), "early": round(float(early), 1),
                  "late": round(float(late), 1)}
    res["hottest_day"] = [str(d.loc[d.tmax.idxmax(), "date"].date()), round(float(d.tmax.max()), 1)]
    return res


out = {}
for sid, s in STATIONS.items():
    st = gsod(sid)
    gr = era5land(sid, s)
    j = st.merge(gr, on="date", suffixes=("_stn", "_grid")).dropna()
    j = j[(j.tmin_stn < j.tmax_stn) & j.tmax_stn.between(15, 48)]
    p99 = j.tmax_stn.quantile(.99)
    top = j[j.tmax_stn >= p99]
    comp = {"days": int(len(j)),
            "tmax_corr": round(float(j.tmax_stn.corr(j.tmax_grid)), 2),
            "tmax_bias_grid_minus_stn": round(float((j.tmax_grid - j.tmax_stn).mean()), 2),
            "tmin_corr": round(float(j.tmin_stn.corr(j.tmin_grid)), 2),
            "tmin_bias_grid_minus_stn": round(float((j.tmin_grid - j.tmin_stn).mean()), 2),
            "hottest_1pct_stn_mean": round(float(top.tmax_stn.mean()), 1),
            "hottest_1pct_grid_mean": round(float(top.tmax_grid.mean()), 1),
            "stn_days_ge_37": int((j.tmax_stn >= 37).sum()), "grid_days_ge_37": int((j.tmax_grid >= 37).sum())}
    out[sid] = {**s, "km_to_site": None, "comparison": comp, "station_trends": indices(st, s["base"])}
    site = {"perungudi": (12.961, 80.242), "poompuhar": (11.143, 79.855)}[s["site"]]
    out[sid]["km_to_site"] = round(111 * math.hypot(s["lat"] - site[0], (s["lon"] - site[1]) * math.cos(math.radians(site[0]))), 0)
    t = out[sid]["station_trends"]
    print(f"\n{s['name']} ({out[sid]['km_to_site']} km)  {t['first_year']}-{t['last_year']}, {t['years_used']} complete years")
    print("  vs grid:", comp)
    for c in ("warm", "hot", "hw", "tmin", "tmax"):
        print(f"  {c:5s} {t[c]['early']} -> {t[c]['late']}  {t[c]['per_decade']:+}/dec  p={t[c]['p']}")
    print("  hottest", t["hottest_day"])
(PRO / "station_check.json").write_text(json.dumps(out, indent=1))
