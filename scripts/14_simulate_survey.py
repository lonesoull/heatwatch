"""SIMULATED household survey: 30 households in the exact KoBoToolbox export format ("XML values and headers",
select_multiple as one space-separated column), plus 2 faulty submissions so the QC step has something to catch.

THIS IS NOT FIELD DATA. It exists to test the pipeline (QC -> workbook -> dashboard) before real interviews.
Every distribution below is an assumption, written down so it can be challenged; replace the output file with a
real KoBo export of the same form and nothing else needs to change.

Outputs: data/simulated/survey_kobo_export_SIMULATED.csv   (raw, 32 rows)
         data/processed/survey_clean.csv, survey_qc_log.csv, survey_summary.json
"""
import json
import pathlib
import uuid

import numpy as np
import pandas as pd

import survey_schema as S

ROOT = pathlib.Path(__file__).resolve().parents[1]
SIM = ROOT / "data" / "simulated"
PRO = ROOT / "data" / "processed"
SIM.mkdir(parents=True, exist_ok=True)
rng = np.random.default_rng(20261214)

# ----------------------------------------------------------------------------- assumptions (site-specific)
A = {
    "perungudi": {
        "areas": ["Perungudi", "Kottivakkam", "Palavakkam", "Thoraipakkam", "Pallikaranai", "Kandanchavadi"],
        "n": 18,
        "occupation": {"construction": .30, "domestic": .20, "vendor": .20, "salaried": .20, "other": .10},
        "roof": {"concrete": .50, "asbestos": .30, "metal": .12, "tiled": .05, "other": .03},
        "p_none_device": .06, "p_cooler": .15, "p_ac": .05, "power": {"never": .2, "sometimes": .5, "often": .25, "daily": .05},
        "p_alert": .30,
    },
    "poompuhar": {
        "areas": ["Poompuhar", "Vanagiri", "Sayavanam", "Melaperumpallam", "Thiruvengadu"],
        "n": 12,
        "occupation": {"fishing": .50, "agri": .20, "vendor": .15, "domestic": .10, "other": .05},
        "roof": {"concrete": .35, "asbestos": .20, "tiled": .20, "thatch": .15, "metal": .10},
        "p_none_device": .12, "p_cooler": .05, "p_ac": .0, "power": {"never": .05, "sometimes": .35, "often": .45, "daily": .15},
        "p_alert": .15,
    },
}
HOT_ROOF = {"asbestos": 1.0, "metal": 1.3, "thatch": 0.3, "tiled": 0.4, "concrete": 0.6, "other": 0.5}


def pick(d):
    k = list(d)
    return rng.choice(k, p=np.array(list(d.values())) / sum(d.values()))


def multi(opts, probs, none_code):
    chosen = [o for o, p in zip(opts, probs) if rng.random() < p]
    return " ".join(chosen) if chosen else none_code


rows = []
start0 = pd.Timestamp("2026-12-14 09:00")
for site, a in A.items():
    for i in range(a["n"]):
        hh = int(np.clip(rng.poisson(3.6) + 1, 1, 10))
        over60 = int(min(hh, rng.binomial(2, .28)))
        age06 = int(min(hh - over60, rng.binomial(2, .30)))
        occ = pick(a["occupation"])
        outdoor = int(min(hh - over60 - age06, rng.binomial(2, .55 if occ in ("fishing", "construction", "agri", "vendor") else .2)))
        roof = pick(a["roof"])
        floor = rng.choice(["ground", "middle", "top"], p=[.55, .15, .30] if site == "perungudi" else [.9, .02, .08])
        heat = HOT_ROOF[roof] + (0.5 if floor == "top" else 0) + rng.normal(0, .5)
        nodev = rng.random() < a["p_none_device"] + (0.08 if roof in ("thatch", "asbestos") else 0)
        devices = "none" if nodev else multi(["ceiling_fan", "pedestal_fan", "cooler", "ac"], [.85, .45, a["p_cooler"], a["p_ac"]], "ceiling_fan")
        heat_day = int(np.clip(round(3.2 + heat * 1.1 + rng.normal(0, .5)), 1, 5))
        heat_night = int(np.clip(round(2.8 + heat * 1.0 + (0.6 if nodev else 0) + rng.normal(0, .6)), 1, 5))
        sleep = int(np.clip(round((heat_night - 1) * 1.4 + rng.normal(0, 1)), 0, 7))
        coping = multi(["wet_cloth", "sleep_outside", "bathing", "cooler_place", "shift_work", "cold_drinks"],
                       [.45, .25 if site == "poompuhar" else .12, .6, .2, .3 if outdoor else .05, .55], "nothing")
        spend = int(round(np.clip(rng.lognormal(np.log(650 if site == "perungudi" else 420), .55), 0, 6000), -1))
        n_sym = rng.binomial(3, .25 + .08 * (heat_night >= 4) + .05 * (outdoor > 0))
        sym = ["headache", "dizziness", "thirst", "fatigue", "cramps", "rash", "fainting"]
        p_sym = np.array([.22, .12, .25, .22, .07, .10, .02])
        symptoms = " ".join(rng.choice(sym, size=n_sym, replace=False, p=p_sym / p_sym.sum())) if n_sym else "none"
        days_lost = int(np.clip(rng.poisson(4 if outdoor else 1) + (3 if outdoor and heat_day >= 4 else 0), 0, 60))
        t0 = start0 + pd.Timedelta(days=int(rng.integers(0, 6)), minutes=int(rng.integers(0, 480)))
        rec = {
            "start": t0, "end": t0 + pd.Timedelta(minutes=float(rng.normal(11, 2.5))), "today": t0.date(),
            "enumerator": f"E0{1 + int(rng.integers(0, 4)) if site == 'perungudi' else 5 + int(rng.integers(0, 2))}",
            "consent": "yes", "site": site, "area": rng.choice(a["areas"]), "hh_size": hh, "n_over60": over60,
            "n_age0_6": age06, "hh_id": f"{'PER' if site == 'perungudi' else 'POO'}-{uuid.UUID(int=int(rng.integers(0, 2**63)) << 64).hex[:8]}",
            "vuln_members": over60 + age06, "n_outdoor": outdoor, "occupation": occ, "roof": roof, "floor_level": floor,
            "cross_vent": "yes" if rng.random() < (.55 if site == "perungudi" else .65) else "no",
            "devices": devices, "power_cuts": pick(a["power"]), "heat_day": heat_day, "heat_night": heat_night,
            "sleep_nights": sleep, "coping": coping, "cooling_spend": spend, "symptoms": symptoms,
            "days_lost": days_lost, "heard_alert": "yes" if rng.random() < a["p_alert"] else "no",
            "pilot_interest": "yes" if rng.random() < .6 + .07 * (heat_night - 3) else "no", "notes": "",
        }
        rec["_uuid"] = str(uuid.UUID(bytes=rng.bytes(16), version=4))
        rec["_submission_time"] = rec["end"] + pd.Timedelta(minutes=int(rng.integers(5, 300)))
        rows.append(rec)

raw = pd.DataFrame(rows)
# two faulty submissions of the kind field teams really produce
dup = raw.iloc[[3]].copy()
dup["_uuid"] = str(uuid.UUID(bytes=rng.bytes(16), version=4))  # same household sent twice from a phone
dup["_submission_time"] = dup["_submission_time"] + pd.Timedelta(minutes=2)
fast = raw.iloc[[20]].copy()
fast["hh_id"] = "POO-f00df00d"
fast["_uuid"] = str(uuid.UUID(bytes=rng.bytes(16), version=4))
fast["end"] = fast["start"] + pd.Timedelta(minutes=2.5)  # interview too short to be real
raw = pd.concat([raw, dup, fast], ignore_index=True)
raw.insert(0, "_data_status", "SIMULATED")
raw.to_csv(SIM / "survey_kobo_export_SIMULATED.csv", index=False)

# ----------------------------------------------------------------------------- QC (same code runs on real exports)
df = pd.read_csv(SIM / "survey_kobo_export_SIMULATED.csv", parse_dates=["start", "end", "_submission_time"])
log = []


def flag(idx, rule):
    for i in idx:
        log.append({"_uuid": df.at[i, "_uuid"], "hh_id": df.at[i, "hh_id"], "rule": rule})


dur = (df.end - df.start).dt.total_seconds() / 60
flag(df.index[df.duplicated("hh_id", keep="first")], "Duplicate household ID (later copy dropped)")
flag(df.index[dur < 4], "Interview under 4 minutes")
flag(df.index[df.consent != "yes"], "No consent")
for c in ("n_over60", "n_age0_6", "n_outdoor"):
    flag(df.index[df[c] > df.hh_size], f"{c} exceeds household size")
for c, none in (("devices", "none"), ("coping", "nothing"), ("symptoms", "none")):
    bad = df[c].astype(str).str.split().apply(lambda xs: none in xs and len(xs) > 1)
    flag(df.index[bad], f"'{none}' combined with other answers in {c}")
qc = pd.DataFrame(log)
drop = set(qc._uuid)
clean = df[~df._uuid.isin(drop)].copy()
qc.to_csv(PRO / "survey_qc_log.csv", index=False)
clean.to_csv(PRO / "survey_clean.csv", index=False)


# ----------------------------------------------------------------------------- summary
def has(col, code):
    return clean[col].astype(str).str.split().apply(lambda xs: code in xs)


out = {"status": "SIMULATED", "raw_rows": len(df), "dropped": len(drop), "qc_rules_triggered": qc.rule.value_counts().to_dict(),
       "n": int(len(clean)), "sites": {}}
for site, g in clean.groupby("site"):
    m = clean.site == site
    out["sites"][site] = {
        "n": int(len(g)),
        "pct_over60": round(float((g.n_over60 > 0).mean() * 100)),
        "pct_hot_roof": round(float(g.roof.isin(["asbestos", "metal", "thatch"]).mean() * 100)),
        "pct_no_fan": round(float(has("devices", "none")[m].mean() * 100)),
        "pct_night_4_5": round(float((g.heat_night >= 4).mean() * 100)),
        "sleep_nights": round(float(g.sleep_nights.mean()), 1),
        "pct_symptoms": round(float((~has("symptoms", "none")[m]).mean() * 100)),
        "spend_median": int(g.cooling_spend.median()),
        "days_lost": round(float(g.days_lost.mean()), 1),
        "pct_alert": round(float((g.heard_alert == "yes").mean() * 100)),
        "pct_pilot": round(float((g.pilot_interest == "yes").mean() * 100)),
    }
hot = clean.roof.isin(["asbestos", "metal"])
out["night_heat_by_roof"] = {"asbestos_or_metal": round(float((clean[hot].heat_night >= 4).mean() * 100)),
                             "other_roofs": round(float((clean[~hot].heat_night >= 4).mean() * 100)),
                             "n_hot": int(hot.sum()), "n_other": int((~hot).sum())}
sym_counts = {s: int(has("symptoms", s).sum()) for s in ["thirst", "headache", "fatigue", "dizziness", "rash", "cramps", "fainting"]}
out["symptom_counts"] = sym_counts
(PRO / "survey_summary.json").write_text(json.dumps(out, indent=1))
print(json.dumps(out, indent=1))
