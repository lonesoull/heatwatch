"""Draw the heat-island maps from 09_landsat_lst.py output."""
import json
import pathlib

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = pathlib.Path(__file__).resolve().parents[1]
PRO = ROOT / "data" / "processed"
FIG = ROOT / "docs" / "figures"
stats = json.loads((PRO / "lst_stats.json").read_text())
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10})

for key, name in (("perungudi", "Perungudi"), ("poompuhar", "Poompuhar")):
    z = np.load(PRO / f"lst_{key}.npz")
    lst, cls = z["lst"], z["cls"]
    a, b, c, d, e, f = z["transform"]
    h, w = lst.shape
    extent = [c, c + a * w, f + e * h, f]
    s = stats[key]
    lo, hi = s["p10"] - 2, s["p90"] + 2
    fig, ax = plt.subplots(figsize=(7, 7 * h / w + 0.6), dpi=170)
    im = ax.imshow(lst, cmap="inferno", vmin=lo, vmax=hi, extent=extent, interpolation="nearest")
    ax.set_xticks([])
    ax.set_yticks([])
    for sp in ax.spines.values():
        sp.set_visible(False)
    # 2 km scale bar, bottom-left
    x0, y0 = extent[0] + (extent[1] - extent[0]) * 0.05, extent[2] + (extent[3] - extent[2]) * 0.05
    ax.plot([x0, x0 + 2000], [y0, y0], color="white", lw=4)
    ax.text(x0 + 1000, y0 + (extent[3] - extent[2]) * 0.02, "2 km", color="white", ha="center", fontsize=10, fontweight="bold")
    ax.text(extent[0] + (extent[1] - extent[0]) * 0.95, extent[3] - (extent[3] - extent[2]) * 0.05, "N ↑", color="white",
            ha="right", va="top", fontsize=12, fontweight="bold")
    cb = fig.colorbar(im, ax=ax, orientation="horizontal", fraction=0.04, pad=0.02)
    cb.set_label("Land surface temperature, °C (median of Mar–Jun Landsat scenes, 2021–2026)")
    fig.tight_layout()
    fig.savefig(FIG / f"lst_{key}.png")
    plt.close(fig)
    print(name, s["scenes"], "scenes", s["by_land_cover"])
