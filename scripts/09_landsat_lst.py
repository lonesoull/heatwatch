"""Landsat 8/9 Collection 2 Level-2 land surface temperature for both sites.

Source: Microsoft Planetary Computer STAC (no account needed; assets are signed with a public SAS token).
Method: all pre-monsoon (Mar-Jun) scenes 2021-2026 with < 40 % cloud; mask cloud, shadow, dilated
cloud, cirrus and snow using QA_PIXEL; convert ST_B10 to deg C (x 0.00341802 + 149.0 - 273.15);
take the per-pixel median. NDVI and MNDWI from surface reflectance classify each pixel as
water/wetland, vegetation or built-up/bare so temperatures can be compared by land cover.
Outputs: data/processed/lst_<site>.npz, lst_stats.json
"""
import json
import pathlib
from concurrent.futures import ThreadPoolExecutor

import numpy as np
import rasterio
import requests
from rasterio.warp import transform_bounds
from rasterio.windows import from_bounds

ROOT = pathlib.Path(__file__).resolve().parents[1]
PRO = ROOT / "data" / "processed"
STAC = "https://planetarycomputer.microsoft.com/api/stac/v1/search"
TOKEN = "https://planetarycomputer.microsoft.com/api/sas/v1/token/landsat-c2-l2"
H = {"User-Agent": "heatwatch-prototype/1.0"}

SITES = {
    "perungudi": (80.180, 12.900, 80.285, 13.010),
    "poompuhar": (79.800, 11.095, 79.885, 11.190),
}


def search(bbox):
    feats = []
    for yr in range(2021, 2027):
        body = {"collections": ["landsat-c2-l2"], "bbox": list(bbox), "datetime": f"{yr}-03-01/{yr}-06-30",
                "query": {"eo:cloud_cover": {"lt": 40}, "platform": {"in": ["landsat-8", "landsat-9"]}},
                "limit": 100}
        r = requests.post(STAC, json=body, headers=H, timeout=120)
        r.raise_for_status()
        feats += r.json()["features"]
    return feats


def read(href, bbox, token, shape=None):
    with rasterio.Env(GDAL_DISABLE_READDIR_ON_OPEN="EMPTY_DIR", GDAL_HTTP_MAX_RETRY="3", GDAL_HTTP_RETRY_DELAY="2"):
        with rasterio.open(f"{href}?{token}") as src:
            b = transform_bounds("EPSG:4326", src.crs, *bbox)
            win = from_bounds(*b, src.transform).round_offsets().round_lengths()
            arr = src.read(1, window=win, boundless=True, fill_value=0,
                           out_shape=shape).astype("float32")
            return arr, str(src.crs), src.window_transform(win)


def main():
    token = requests.get(TOKEN, headers=H, timeout=60).json()["token"]
    stats = {}
    for key, bbox in SITES.items():
        feats = search(bbox)
        # keep one path/row family that fully covers the box: most frequent tile
        tiles = {}
        for f in feats:
            t = f["properties"].get("landsat:wrs_path"), f["properties"].get("landsat:wrs_row")
            tiles.setdefault(t, []).append(f)
        tile, use = max(tiles.items(), key=lambda kv: len(kv[1]))
        print(key, "scenes found", len(feats), "using tile", tile, len(use))
        scenes = sorted(use, key=lambda f: f["properties"]["datetime"])
        st0, crs, transform = read(scenes[0]["assets"]["lwir11"]["href"], bbox, token)
        shape = st0.shape

        def thermal(f):
            a = f["assets"]
            try:
                st, _, _ = read(a["lwir11"]["href"], bbox, token, shape)
                qa, _, _ = read(a["qa_pixel"]["href"], bbox, token, shape)
            except Exception as e:
                print("  skip", f["id"], str(e)[:80], flush=True)
                return None
            q = qa.astype("uint16")
            bad = (q & (1 << 1)) | (q & (1 << 2)) | (q & (1 << 3)) | (q & (1 << 4)) | (q & (1 << 5))
            ok = (bad == 0) & (st > 0)
            print("  read", f["properties"]["datetime"][:10], f"clear {ok.mean():.0%}", flush=True)
            if ok.mean() < 0.5:  # mostly cloudy over the box
                return None
            return f, np.where(ok, st * 0.00341802 + 149.0 - 273.15, np.nan), ok

        with ThreadPoolExecutor(8) as ex:
            good = [r for r in ex.map(thermal, scenes) if r is not None]
        stack = [g[1] for g in good]
        dates = [g[0]["properties"]["datetime"][:10] for g in good]

        def indices(g):  # land cover from the 6 clearest scenes only
            f, _, ok = g
            a = f["assets"]
            red, nir, grn, sw1 = (read(a[b]["href"], bbox, token, shape)[0] for b in ("red", "nir08", "green", "swir16"))
            sr = lambda x: x * 0.0000275 - 0.2
            r_, n_, g_, s_ = sr(red), sr(nir), sr(grn), sr(sw1)
            with np.errstate(invalid="ignore", divide="ignore"):
                return np.where(ok, (n_ - r_) / (n_ + r_), np.nan), np.where(ok, (g_ - s_) / (g_ + s_), np.nan)

        clearest = sorted(good, key=lambda g: -g[2].mean())[:6]
        with ThreadPoolExecutor(6) as ex:
            idx = list(ex.map(indices, clearest))
        nd, mw = [i[0] for i in idx], [i[1] for i in idx]
        print(key, "usable scenes", len(stack), flush=True)
        lst = np.nanmedian(np.array(stack), axis=0)
        ndvi = np.nanmedian(np.array(nd), axis=0)
        mndwi = np.nanmedian(np.array(mw), axis=0)
        cls = np.full(lst.shape, 2, "int8")             # 2 = built-up / bare
        cls[ndvi >= 0.35] = 1                             # 1 = vegetation
        cls[(mndwi > 0.0) & (ndvi < 0.35)] = 0            # 0 = water / wetland
        names = {0: "Water and wetland", 1: "Vegetation", 2: "Built-up and bare"}
        land = {}
        for c, n in names.items():
            m = (cls == c) & np.isfinite(lst)
            land[n] = {"share_pct": round(float(m.mean() * 100), 1),
                       "median_lst_c": round(float(np.nanmedian(lst[m])), 1) if m.any() else None}
        fin = lst[np.isfinite(lst)]
        stats[key] = {"scenes": len(dates), "dates": dates, "tile": list(tile), "crs": crs,
                      "bbox_lonlat": bbox, "pixel_m": 30,
                      "p10": round(float(np.percentile(fin, 10)), 1), "p50": round(float(np.percentile(fin, 50)), 1),
                      "p90": round(float(np.percentile(fin, 90)), 1), "max": round(float(fin.max()), 1),
                      "by_land_cover": land}
        np.savez_compressed(PRO / f"lst_{key}.npz", lst=lst, ndvi=ndvi, mndwi=mndwi, cls=cls,
                            transform=np.array(transform)[:6], crs=crs)
        print(key, json.dumps(stats[key]["by_land_cover"]), stats[key]["p10"], stats[key]["p90"])
    (PRO / "lst_stats.json").write_text(json.dumps(stats, indent=1))


if __name__ == "__main__":
    main()
