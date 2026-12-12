"""Real exposure for the HVI: mean Landsat land surface temperature per locality.

Locality points come from OpenStreetMap (Nominatim search, public place names only, 1 request/second).
Without digitised boundaries, each locality is approximated by a 1 km circle around its OSM point;
water and wetland pixels are excluded so the value describes the land people live on.
Output: data/processed/locality_lst.csv
"""
import json
import pathlib
import time

import numpy as np
import pandas as pd
import requests
from rasterio.warp import transform as rio_transform

ROOT = pathlib.Path(__file__).resolve().parents[1]
PRO = ROOT / "data" / "processed"
H = {"User-Agent": "heatwatch-prototype/1.0"}
CACHE = PRO / "geocode_cache.json"

LOCALITIES = {
    "perungudi": ["Perungudi", "Kottivakkam", "Palavakkam", "Thoraipakkam", "Pallikaranai", "Kandanchavadi"],
    "poompuhar": ["Poompuhar", "Vanagiri", "Sayavanam", "Melaperumpallam", "Thiruvengadu"],
}
REGION = {"perungudi": "Chennai, Tamil Nadu, India", "poompuhar": "Mayiladuthurai, Tamil Nadu, India"}


def geocode(name, region):
    cache = json.loads(CACHE.read_text()) if CACHE.exists() else {}
    q = f"{name}, {region}"
    if q not in cache:
        r = requests.get("https://nominatim.openstreetmap.org/search", headers=H, timeout=60,
                         params={"q": q, "format": "json", "limit": 1})
        r.raise_for_status()
        js = r.json()
        cache[q] = [float(js[0]["lat"]), float(js[0]["lon"]), js[0].get("display_name", "")] if js else None
        CACHE.write_text(json.dumps(cache, indent=1))
        time.sleep(1.1)
    return cache[q]


rows = []
for key, names in LOCALITIES.items():
    z = np.load(PRO / f"lst_{key}.npz")
    lst, cls = z["lst"], z["cls"]
    a, b, c, d, e, f = z["transform"]
    h, w = lst.shape
    xs = c + a * (np.arange(w) + 0.5)
    ys = f + e * (np.arange(h) + 0.5)
    X, Y = np.meshgrid(xs, ys)
    for n in names:
        g = geocode(n, REGION[key])
        if not g:
            rows.append({"site": key, "locality": n, "status": "not found"})
            continue
        lat, lon, disp = g
        xx, yy = rio_transform("EPSG:4326", str(z["crs"]), [lon], [lat])
        x, y = xx[0], yy[0]
        m = ((X - x) ** 2 + (Y - y) ** 2 <= 1000 ** 2) & (cls != 0) & np.isfinite(lst)
        inside = m.sum() > 200
        rows.append({"site": key, "locality": n, "lat": round(lat, 4), "lon": round(lon, 4),
                     "land_pixels": int(m.sum()), "status": "ok" if inside else "outside satellite frame",
                     "lst_mean_c": round(float(np.nanmean(lst[m])), 1) if inside else None,
                     "builtup_pct": round(float((cls[m] == 2).mean() * 100), 0) if inside else None,
                     "veg_pct": round(float((cls[m] == 1).mean() * 100), 0) if inside else None,
                     "osm_name": disp[:90]})
df = pd.DataFrame(rows)
df.to_csv(PRO / "locality_lst.csv", index=False)
print(df[["site", "locality", "lat", "lon", "status", "lst_mean_c", "builtup_pct", "veg_pct", "osm_name"]].to_string())
