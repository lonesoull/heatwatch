"""SIMULATED indoor sensor pilot: what 4 ESP32 + DHT22 loggers would record over 14 hot days.

Driven by REAL outdoor weather (ERA5-Land hourly, 1-14 May 2026) but the indoor readings are MODELLED, not measured.
Two pairs of similar asbestos-roof homes, one per site; in each pair one home has a solar-reflective roof coating.

Indoor model (one thermal node, 10-minute steps):
  dTin/dt = (Tout - Tin) / tau + G_roof * S(t) + q_internal
  S(t) = sun on the roof, sin curve 06:00-18:00 (0..1); tau = 3 h by day, 5 h at night (windows partly closed).
  G_roof: 1.3 C/h for plain asbestos; the coating halves the roof heat gain (0.65 C/h), within the range reported
  for cool roofs on light roofs in Indian cities. Indoor RH uses the outdoor dew point at the indoor temperature.
Sensor effects added: noise (sd 0.15 C), per-unit calibration offset, one 2-hour Wi-Fi gap, one electrical spike,
one RH > 100 reading, so the QC rules from the data management plan have something to catch.
Outputs: data/simulated/sensor_raw_SIMULATED.csv, data/processed/sensor_clean.csv, sensor_summary.json
"""
import json
import pathlib

import numpy as np
import pandas as pd

ROOT = pathlib.Path(__file__).resolve().parents[1]
RAW, SIM, PRO = ROOT / "data" / "raw", ROOT / "data" / "simulated", ROOT / "data" / "processed"
SIM.mkdir(parents=True, exist_ok=True)
rng = np.random.default_rng(42)
START, END = "2026-04-29", "2026-05-14 23:50"  # 2 days spin-up, report 1-14 May
UNITS = [("S01", "perungudi", "plain asbestos roof", 1.30, +0.3), ("S02", "perungudi", "asbestos + reflective coating", 0.65, -0.2),
         ("S03", "poompuhar", "plain asbestos roof", 1.30, +0.1), ("S04", "poompuhar", "asbestos + reflective coating", 0.65, +0.4)]


def stull(t, rh):
    rh = np.clip(rh, 5, 99)
    return (t * np.arctan(0.151977 * np.sqrt(rh + 8.313659)) + np.arctan(t + rh) - np.arctan(rh - 1.676331)
            + 0.00391838 * rh ** 1.5 * np.arctan(0.023101 * rh) - 4.686035)


def rh_from_dew(t, td):
    es = lambda x: 6.112 * np.exp(17.62 * x / (243.12 + x))
    return np.clip(100 * es(td) / es(t), 0, 100)


frames = []
for uid, site, desc, G, offset in UNITS:
    w = pd.read_csv(RAW / f"era5land_hourly_{site}.csv", parse_dates=["time"]).set_index("time").loc[START:END]
    w = w.resample("10min").interpolate()
    h = w.index.hour + w.index.minute / 60
    sun = np.clip(np.sin(np.pi * (h - 6) / 12), 0, None)
    tau = np.where((h >= 6) & (h < 19), 3.0, 5.0)
    tin = np.empty(len(w))
    tin[0] = w.t2m_c.iloc[0] + 1
    dt = 1 / 6
    for i in range(1, len(w)):
        tin[i] = tin[i - 1] + dt * ((w.t2m_c.iloc[i - 1] - tin[i - 1]) / tau[i - 1] + G * sun[i - 1] + 0.12)
    d = pd.DataFrame({"unit": uid, "site": site, "home": desc, "t_out": w.t2m_c.values, "dew_out": w.dew_c.values,
                      "t_true": tin}, index=w.index)
    d["t"] = (d.t_true + offset + rng.normal(0, .15, len(d))).round(1)
    d["rh"] = rh_from_dew(d.t, d.dew_out).round(0)
    frames.append(d.loc["2026-05-01":])

raw = pd.concat(frames)
raw.index.name = "ts"
raw = raw.reset_index()
# sensor faults
raw = raw[~((raw.unit == "S03") & (raw.ts >= "2026-05-07 13:00") & (raw.ts < "2026-05-07 15:00"))]  # Wi-Fi gap
raw.loc[(raw.unit == "S02") & (raw.ts == "2026-05-05 03:20"), "t"] = 85.0                           # spike
raw.loc[(raw.unit == "S04") & (raw.ts == "2026-05-10 05:40"), "rh"] = 104                           # bad RH
raw.insert(0, "_data_status", "SIMULATED")
raw[["_data_status", "unit", "ts", "t", "rh"]].to_csv(SIM / "sensor_raw_SIMULATED.csv", index=False)

# ---------------------------------------------------------------- QC (same rules as the data management plan)
s = pd.read_csv(SIM / "sensor_raw_SIMULATED.csv", parse_dates=["ts"])
units = {u[0]: u for u in UNITS}
s["qc"] = np.where((s.t < 15) | (s.t > 50) | (s.rh < 0) | (s.rh > 100), "CHECK", "OK")
gaps = []
for u, g in s.groupby("unit"):
    dtm = g.ts.diff().dt.total_seconds().div(60)
    for i in g.index[dtm > 30]:
        gaps.append({"unit": u, "from": str(g.ts.shift().loc[i]), "to": str(g.ts.loc[i]), "minutes": int(dtm.loc[i])})
clean = s[s.qc == "OK"].copy()
clean["site"] = clean.unit.map(lambda u: units[u][1])
clean["home"] = clean.unit.map(lambda u: units[u][2])
clean["t"] = clean.t - clean.unit.map(lambda u: units[u][4])   # remove offset found in side-by-side calibration
clean["tw"] = stull(clean.t, clean.rh).round(1)
clean.to_csv(PRO / "sensor_clean.csv", index=False)

# ---------------------------------------------------------------- daily metrics and the pilot result
clean["date"] = clean.ts.dt.date
hr = clean.ts.dt.hour
clean["night"] = (hr >= 22) | (hr < 6)
daily = clean.groupby(["unit", "date"]).agg(peak=("t", "max"), night_mean=("t", lambda x: np.nan),
                                            hours_32=("t", lambda x: (x >= 32).sum() / 6), tw_max=("tw", "max")).reset_index()
nm = clean[clean.night].groupby(["unit", "date"]).t.mean().rename("night_mean")
daily = daily.drop(columns="night_mean").merge(nm.reset_index(), on=["unit", "date"], how="left")
out_w = pd.concat([pd.read_csv(RAW / f"era5land_hourly_{k}.csv", parse_dates=["time"]).set_index("time").loc["2026-05-01":"2026-05-14 23:00"]
                   .assign(site=k) for k in ("perungudi", "poompuhar")])
summary = {"status": "SIMULATED (indoor) / REAL (outdoor weather)", "period": "1-14 May 2026",
           "qc": {"readings": int(len(s)), "flagged": s[s.qc == "CHECK"][["unit", "ts", "t", "rh"]].astype(str).to_dict("records"),
                  "gaps_over_30_min": gaps}, "pairs": {}}
for site, (ctrl, trt) in {"perungudi": ("S01", "S02"), "poompuhar": ("S03", "S04")}.items():
    a = daily[daily.unit == ctrl].set_index("date")
    b = daily[daily.unit == trt].set_index("date")
    o = out_w[out_w.site == site].t2m_c
    summary["pairs"][site] = {
        "outdoor_peak_mean": round(float(o.resample("D").max().mean()), 1),
        "control_peak_mean": round(float(a.peak.mean()), 1), "coated_peak_mean": round(float(b.peak.mean()), 1),
        "peak_reduction": round(float((a.peak - b.peak).mean()), 1),
        "night_reduction": round(float((a.night_mean - b.night_mean).mean()), 1),
        "control_hours_32": round(float(a.hours_32.mean()), 1), "coated_hours_32": round(float(b.hours_32.mean()), 1),
        "control_night_mean": round(float(a.night_mean.mean()), 1), "outdoor_night_mean": round(float(o[(o.index.hour >= 22) | (o.index.hour < 6)].mean()), 1),
    }
summary["indicator_1_2"] = round(float(np.mean([p["peak_reduction"] for p in summary["pairs"].values()])), 1)
# hourly profile for the dashboard (mean diurnal cycle)
prof = clean.assign(h=clean.ts.dt.hour).groupby(["unit", "h"]).t.mean().round(2).unstack(0)
op = out_w.assign(h=out_w.index.hour).groupby(["site", "h"]).t2m_c.mean().round(2).unstack(0)
summary["profile"] = {"hour": list(range(24)), **{u: prof[u].tolist() for u in prof.columns},
                      "out_perungudi": op["perungudi"].tolist(), "out_poompuhar": op["poompuhar"].tolist()}
daily.to_csv(PRO / "sensor_daily.csv", index=False)
(PRO / "sensor_summary.json").write_text(json.dumps(summary, indent=1, default=str))
print(json.dumps({k: v for k, v in summary.items() if k != "profile"}, indent=1, default=str))
