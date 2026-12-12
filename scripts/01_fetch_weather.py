"""Fetch hourly ERA5-Land weather (Open-Meteo archive, model fixed to era5_land) and daily NASA POWER data for both sites.

Outputs (data/raw/):
  era5land_hourly_<site>.csv   hourly temperature, relative humidity, dew point
  power_daily_<site>.csv   NASA POWER daily Tmax/Tmin/RH (independent cross-check)
"""
import pathlib
import time

import pandas as pd
import requests

ROOT = pathlib.Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
RAW.mkdir(parents=True, exist_ok=True)

SITES = {
    "perungudi": {"name": "Perungudi (Chennai)", "lat": 12.9610, "lon": 80.2420},
    "poompuhar": {"name": "Poompuhar (Mayiladuthurai)", "lat": 11.1430, "lon": 79.8550},
}
START, END = "1991-01-01", "2026-11-30"
HEADERS = {"User-Agent": "heatwatch-prototype/1.0"}


def get(url, params, tries=4):
    for i in range(tries):
        r = requests.get(url, params=params, headers=HEADERS, timeout=300)
        if r.status_code == 200:
            return r.json()
        print("  retry", i + 1, r.status_code, r.text[:200])
        time.sleep(10 * (i + 1))
    r.raise_for_status()


def fetch_era5(key, s):
    out = RAW / f"era5land_hourly_{key}.csv"
    if out.exists():
        print("exists", out.name)
        return
    frames = []
    # chunk by 6 years to keep responses small
    for y0 in range(1991, 2027, 6):
        y1 = min(y0 + 5, 2026)
        start = f"{y0}-01-01"
        end = f"{y1}-12-31" if y1 < 2026 else END
        print(f"ERA5 {key} {start}..{end}")
        js = get(
            "https://archive-api.open-meteo.com/v1/archive",
            {
                "latitude": s["lat"],
                "longitude": s["lon"],
                "start_date": start,
                "end_date": end,
                "hourly": "temperature_2m,relative_humidity_2m,dew_point_2m",
                "timezone": "Asia/Kolkata",
                # fix the model: the default "best_match" switches away from ERA5-Land after 2016
                # (checked: identical in 2010 and 2016, +0.5 C on average in 2022), which would break the homogeneity needed for trend analysis
                "models": "era5_land",
            },
        )
        h = js["hourly"]
        print("   grid", js["latitude"], js["longitude"], "elev", js.get("elevation"))
        frames.append(pd.DataFrame(h))
        time.sleep(2)
    df = pd.concat(frames, ignore_index=True)
    df.columns = ["time", "t2m_c", "rh_pct", "dew_c"]
    df.to_csv(out, index=False)
    print("saved", out.name, len(df))


def fetch_power(key, s):
    out = RAW / f"power_daily_{key}.csv"
    if out.exists():
        print("exists", out.name)
        return
    print(f"POWER {key}")
    js = get(
        "https://power.larc.nasa.gov/api/temporal/daily/point",
        {
            "parameters": "T2M_MAX,T2M_MIN,RH2M",
            "community": "RE",
            "longitude": s["lon"],
            "latitude": s["lat"],
            "start": "19910101",
            "end": "20251231",
            "format": "JSON",
        },
    )
    p = js["properties"]["parameter"]
    df = pd.DataFrame(p)
    df.index = pd.to_datetime(df.index, format="%Y%m%d")
    df.index.name = "date"
    df = df.replace(-999, pd.NA)
    df.to_csv(out)
    print("saved", out.name, len(df))


if __name__ == "__main__":
    for k, s in SITES.items():
        fetch_era5(k, s)
        fetch_power(k, s)
