"""Turn hourly ERA5 into daily heat metrics, validate, and summarise.

Methods
- Heat index: NWS Rothfusz regression with Steadman simple formula below 80 F and
  NWS low/high humidity adjustments. Computed hourly, daily max kept.
- Wet-bulb temperature: Stull (2011) empirical formula, valid for RH 5-99 % and
  T -20..50 C (error < 1 C). Computed hourly, daily max kept.
- IMD heatwave (coastal stations): Tmax >= 37 C AND departure from normal >= 4.5 C
  (severe: >= 6.5 C). Normal = 1991-2020 day-of-year mean Tmax, 31-day smoothed.
  A heatwave spell needs >= 2 consecutive qualifying days (IMD declaration rule).
- Hot night: Tmin >= 28 C; also warm nights above the 1991-2020 90th percentile (TN90p).
- Trends: Sen's slope with Mann-Kendall significance (no scipy needed).
"""
import json
import math
import pathlib

import numpy as np
import pandas as pd

ROOT = pathlib.Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
PRO = ROOT / "data" / "processed"
PRO.mkdir(parents=True, exist_ok=True)

SITES = {
    "perungudi": {"name": "Perungudi", "district": "Chennai", "lat": 12.9610, "lon": 80.2420},
    "poompuhar": {"name": "Poompuhar", "district": "Mayiladuthurai", "lat": 11.1430, "lon": 79.8550},
}
LAST_FULL_YEAR = 2025
HOT_NIGHT_C = 28.0
TW_DANGER_C = 31.0  # wet-bulb level where outdoor work becomes dangerous
TW_CAUTION_C = 28.0


def heat_index_c(t_c, rh):
    t = t_c * 9 / 5 + 32
    simple = 0.5 * (t + 61.0 + (t - 68.0) * 1.2 + rh * 0.094)
    hi = (-42.379 + 2.04901523 * t + 10.14333127 * rh - 0.22475541 * t * rh
          - 0.00683783 * t * t - 0.05481717 * rh * rh + 0.00122874 * t * t * rh
          + 0.00085282 * t * rh * rh - 0.00000199 * t * t * rh * rh)
    low = (rh < 13) & (t >= 80) & (t <= 112)
    hi = np.where(low, hi - ((13 - rh) / 4) * np.sqrt(np.clip((17 - np.abs(t - 95)) / 17, 0, None)), hi)
    high = (rh > 85) & (t >= 80) & (t <= 87)
    hi = np.where(high, hi + ((rh - 85) / 10) * ((87 - t) / 5), hi)
    use_simple = (simple + t) / 2 < 80
    hi = np.where(use_simple, simple, hi)
    return (hi - 32) * 5 / 9


def wet_bulb_stull(t, rh):
    rh = np.clip(rh, 5, 99)
    return (t * np.arctan(0.151977 * np.sqrt(rh + 8.313659)) + np.arctan(t + rh)
            - np.arctan(rh - 1.676331) + 0.00391838 * rh ** 1.5 * np.arctan(0.023101 * rh)
            - 4.686035)


def sen_mk(years, values):
    """Sen's slope (units/yr) and two-sided Mann-Kendall p-value."""
    x = np.asarray(years, float)
    y = np.asarray(values, float)
    m = ~np.isnan(y)
    x, y = x[m], y[m]
    n = len(y)
    slopes = [(y[j] - y[i]) / (x[j] - x[i]) for i in range(n) for j in range(i + 1, n)]
    slope = float(np.median(slopes))
    s = sum(np.sign(y[j] - y[i]) for i in range(n) for j in range(i + 1, n))
    _, counts = np.unique(y, return_counts=True)
    var = (n * (n - 1) * (2 * n + 5) - sum(c * (c - 1) * (2 * c + 5) for c in counts)) / 18
    z = 0.0 if s == 0 else (s - np.sign(s)) / math.sqrt(var)
    p = math.erfc(abs(z) / math.sqrt(2))
    return slope, p


def process(key, meta):
    h = pd.read_csv(RAW / f"era5land_hourly_{key}.csv", parse_dates=["time"])
    h["hi_c"] = heat_index_c(h.t2m_c, h.rh_pct)
    h["tw_c"] = wet_bulb_stull(h.t2m_c, h.rh_pct)
    h["date"] = h.time.dt.normalize()

    # validation flags on hourly data
    flags = {
        "hours_total": int(len(h)),
        "missing_temperature": int(h.t2m_c.isna().sum()),
        "missing_humidity": int(h.rh_pct.isna().sum()),
        "rh_out_of_range": int(((h.rh_pct < 0) | (h.rh_pct > 100)).sum()),
        "wetbulb_above_air_temp": int((h.tw_c > h.t2m_c + 0.05).sum()),
        "dewpoint_above_air_temp": int((h.dew_c > h.t2m_c + 0.05).sum()),
        "temp_outside_plausible_10_50C": int(((h.t2m_c < 10) | (h.t2m_c > 50)).sum()),
    }

    g = h.groupby("date")
    d = pd.DataFrame({
        "tmax_c": g.t2m_c.max(),
        "tmin_c": g.t2m_c.min(),
        "tmean_c": g.t2m_c.mean(),
        "rh_mean_pct": g.rh_pct.mean(),
        "rh_min_pct": g.rh_pct.min(),
        "hi_max_c": g.hi_c.max(),
        "tw_max_c": g.tw_c.max(),
        "hours": g.t2m_c.count(),
    }).round(2)
    d.index.name = "date"
    d = d[d.hours == 24].drop(columns="hours")
    d["year"] = d.index.year
    d["month"] = d.index.month
    d["doy"] = np.minimum(d.index.dayofyear, 365)

    base = d[(d.year >= 1991) & (d.year <= 2020)]
    clim = base.groupby("doy").tmax_c.mean()
    clim = pd.concat([clim.iloc[-15:], clim, clim.iloc[:15]]).rolling(31, center=True).mean().iloc[15:-15]
    tn90 = base.groupby("doy").tmin_c.quantile(0.9)
    tn90 = pd.concat([tn90.iloc[-15:], tn90, tn90.iloc[:15]]).rolling(31, center=True).mean().iloc[15:-15]
    tx90 = base.groupby("doy").tmax_c.quantile(0.9)
    tx90 = pd.concat([tx90.iloc[-15:], tx90, tx90.iloc[:15]]).rolling(31, center=True).mean().iloc[15:-15]

    d["tmax_normal_c"] = d.doy.map(clim).round(2)
    d["tmax_departure_c"] = (d.tmax_c - d.tmax_normal_c).round(2)
    d["imd_hw_criteria"] = (d.tmax_c >= 37) & (d.tmax_departure_c >= 4.5)
    d["imd_severe_criteria"] = (d.tmax_c >= 37) & (d.tmax_departure_c >= 6.5)
    run = (d.imd_hw_criteria != d.imd_hw_criteria.shift()).cumsum()
    runlen = d.groupby(run).imd_hw_criteria.transform("sum")
    d["imd_heatwave_day"] = d.imd_hw_criteria & (runlen >= 2)
    d["hot_day_tx90"] = d.tmax_c > d.doy.map(tx90)
    d["hot_night_28"] = d.tmin_c >= HOT_NIGHT_C
    d["warm_night_tn90"] = d.tmin_c > d.doy.map(tn90)
    d["tw_caution_28"] = d.tw_max_c >= TW_CAUTION_C
    d["tw_danger_31"] = d.tw_max_c >= TW_DANGER_C
    d["hi_danger_41"] = d.hi_max_c >= 41  # NWS "danger" category
    d["site"] = meta["name"]

    full = d[d.year <= LAST_FULL_YEAR]
    a = full.groupby("year").agg(
        tmax_mean_c=("tmax_c", "mean"),
        tmin_mean_c=("tmin_c", "mean"),
        tmax_annual_max_c=("tmax_c", "max"),
        hi_annual_max_c=("hi_max_c", "max"),
        tw_annual_max_c=("tw_max_c", "max"),
        imd_heatwave_days=("imd_heatwave_day", "sum"),
        imd_criteria_days=("imd_hw_criteria", "sum"),
        hot_days_tx90=("hot_day_tx90", "sum"),
        hot_nights_28=("hot_night_28", "sum"),
        warm_nights_tn90=("warm_night_tn90", "sum"),
        tw_caution_days=("tw_caution_28", "sum"),
        tw_danger_days=("tw_danger_31", "sum"),
        hi_danger_days=("hi_danger_41", "sum"),
    ).round(2)
    a.insert(0, "site", meta["name"])

    trends = {}
    for col in a.columns[1:]:
        slope, p = sen_mk(a.index, a[col])
        trends[col] = {"per_decade": round(slope * 10, 3), "p_value": round(p, 4),
                       "significant": bool(p < 0.05)}

    mon = full.groupby("month").agg(
        tmax_c=("tmax_c", "mean"), tmin_c=("tmin_c", "mean"), rh_mean_pct=("rh_mean_pct", "mean"),
        hi_max_c=("hi_max_c", "mean"), tw_max_c=("tw_max_c", "mean"),
    ).round(2)

    # cross-check against NASA POWER
    p = pd.read_csv(RAW / f"power_daily_{key}.csv", parse_dates=["date"]).set_index("date")
    j = d.join(p, how="inner").dropna(subset=["T2M_MAX"])
    xcheck = {
        "days_compared": int(len(j)),
        "tmax_corr": round(float(j.tmax_c.corr(j.T2M_MAX)), 3),
        "tmax_mean_bias_era5_minus_power_c": round(float((j.tmax_c - j.T2M_MAX).mean()), 2),
        "tmin_corr": round(float(j.tmin_c.corr(j.T2M_MIN)), 3),
        "tmin_mean_bias_era5_minus_power_c": round(float((j.tmin_c - j.T2M_MIN).mean()), 2),
    }

    d.to_csv(PRO / f"daily_{key}.csv")
    return d, a, mon, trends, flags, xcheck


def main():
    summary = {"generated": pd.Timestamp.now().strftime("%Y-%m-%d"), "sites": {}}
    annual_all, daily_all = [], []
    for key, meta in SITES.items():
        d, a, mon, trends, flags, xcheck = process(key, meta)
        annual_all.append(a)
        daily_all.append(d)
        first = a.loc[1991:2000]
        last = a.loc[2016:2025]
        recent = d[d.year == 2026]
        summary["sites"][key] = {
            "meta": meta,
            "period": f"1991-{LAST_FULL_YEAR}",
            "trends": trends,
            "decade_compare": {c: [round(float(first[c].mean()), 2), round(float(last[c].mean()), 2)]
                               for c in a.columns[1:]},
            "records": {
                "hottest_day": [str(d.tmax_c.idxmax().date()), float(d.tmax_c.max())],
                "highest_heat_index": [str(d.hi_max_c.idxmax().date()), float(d.hi_max_c.max())],
                "highest_wet_bulb": [str(d.tw_max_c.idxmax().date()), float(d.tw_max_c.max())],
            },
            "annual": a.reset_index().drop(columns="site").to_dict(orient="list"),
            "monthly": mon.reset_index().to_dict(orient="list"),
            "year_2026_to_nov": {
                "imd_heatwave_days": int(recent.imd_heatwave_day.sum()),
                "hot_nights_28": int(recent.hot_night_28.sum()),
                "tw_danger_days": int(recent.tw_danger_31.sum()),
                "tmax_c": float(recent.tmax_c.max()) if len(recent) else None,
            },
            "validation_flags": flags,
            "cross_check_nasa_power": xcheck,
        }
        print(meta["name"], json.dumps(flags), json.dumps(xcheck))
        print(a[["tmax_annual_max_c", "imd_heatwave_days", "hot_days_tx90", "hot_nights_28",
                 "warm_nights_tn90", "tw_annual_max_c", "tw_danger_days", "hi_danger_days"]].tail(6))
        print({k: v for k, v in trends.items() if v["significant"]})
    pd.concat(annual_all).to_csv(PRO / "annual_summary.csv")
    (PRO / "heat_summary.json").write_text(json.dumps(summary, indent=1, default=float))


if __name__ == "__main__":
    main()
