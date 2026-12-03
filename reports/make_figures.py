"""Static figures for the research paper (matplotlib). Run after pipeline.py."""
import json, sys
from pathlib import Path
import numpy as np, pandas as pd, matplotlib
matplotlib.use("Agg"); import matplotlib.pyplot as plt
ROOT = Path(__file__).resolve().parents[1]; sys.path.insert(0, str(ROOT))
from engine import score_scenarios, recommend, apply_capacity_cap
from geo import FACTORIES, STATE_XY
OUT = ROOT / "reports" / "figures"; OUT.mkdir(exist_ok=True, parents=True)
A = ROOT / "artifacts"
RASP, CARAMEL, MINT, COCOA, BLUEB, SAND = "#B3203F", "#D98E2B", "#3FA796", "#4A2C22", "#3B4A8F", "#E9DAC1"
FCOL = {"Lot's O' Nuts": CARAMEL, "Wicked Choccy's": RASP, "Sugar Shack": BLUEB, "Secret Factory": MINT, "The Other Factory": COCOA}
plt.rcParams.update({"font.family": "DejaVu Sans", "axes.spines.top": False, "axes.spines.right": False, "axes.edgecolor": "#8a6f63",
                     "axes.labelcolor": COCOA, "xtick.color": COCOA, "ytick.color": COCOA, "axes.titleweight": "bold", "axes.titlecolor": COCOA})
meta = json.load(open(A / "meta.json")); o = pd.read_csv(A / "clean_orders.csv"); scen = pd.read_csv(A / "scenarios.csv")
raw = pd.read_csv(ROOT / "data" / "Nassau_Candy_Distributor.csv")
rl = (pd.to_datetime(raw["Ship Date"], format="%d-%m-%Y") - pd.to_datetime(raw["Order Date"], format="%d-%m-%Y")).dt.days
MODES = ["Same Day", "First Class", "Second Class", "Standard Class"]

# 1 date-shift artefact
fig, ax = plt.subplots(1, 2, figsize=(9, 3.2))
ax[0].hist(rl, bins=60, color=CARAMEL); ax[0].set_title("Raw ship-minus-order days"); ax[0].set_xlabel("days"); ax[0].set_ylabel("orders")
ax[1].hist(o["Lead Days"], bins=np.arange(-.5, 9.5, 1), color=MINT, rwidth=.85); ax[1].set_title("After removing the date shift"); ax[1].set_xlabel("days")
fig.tight_layout(); fig.savefig(OUT / "fig1_dateshift.png", dpi=200); plt.close()

# 2 ship mode vs distance
fig, ax = plt.subplots(1, 2, figsize=(9, 3.3))
data = [o.loc[o["Ship Mode"] == m, "Lead Days"] for m in MODES]
bp = ax[0].boxplot(data, tick_labels=[m.replace(" ", "\n") for m in MODES], patch_artist=True, medianprops=dict(color=COCOA))
for p, c in zip(bp["boxes"], [MINT, BLUEB, CARAMEL, RASP]): p.set_facecolor(c); p.set_alpha(.8)
ax[0].set_title("Lead time by ship mode"); ax[0].set_ylabel("days")
s = o.sample(2500, random_state=1)
for m, c in zip(MODES, [MINT, BLUEB, CARAMEL, RASP]):
    d = s[s["Ship Mode"] == m]; ax[1].scatter(d["Distance"], d["Lead Days"] + np.random.default_rng(1).normal(0, .08, len(d)), s=5, alpha=.3, color=c, label=m)
ax[1].set_title("Lead time vs factory distance"); ax[1].set_xlabel("miles from factory"); ax[1].legend(fontsize=7, markerscale=3, frameon=False)
fig.tight_layout(); fig.savefig(OUT / "fig2_mode_distance.png", dpi=200); plt.close()

# 3 models
cmp = pd.read_csv(A / "model_comparison.csv"); imp = pd.read_csv(A / "feature_importance.csv").sort_values("Importance")
fig, ax = plt.subplots(1, 2, figsize=(9, 3.2))
x = np.arange(3); ax[0].bar(x - .2, cmp["RMSE"], .4, color=RASP, label="RMSE"); ax[0].bar(x + .2, cmp["MAE"], .4, color=CARAMEL, label="MAE")
ax[0].set_xticks(x, [m.replace(" ", "\n") for m in cmp["Model"]]); ax[0].set_ylim(0, 1.3); ax[0].legend(frameon=False); ax[0].set_title("Hold-out error (days)")
for i, r in cmp.iterrows(): ax[0].text(i, 1.12, f"R²={r.R2:.3f}", ha="center", fontsize=8, color=COCOA)
ax[1].barh(imp["Feature"], imp["Importance"], color=CARAMEL); ax[1].set_title("Permutation importance (Δ RMSE, days)")
fig.tight_layout(); fig.savefig(OUT / "fig3_models.png", dpi=200); plt.close()

# 4 route clusters
rc = pd.read_csv(A / "route_clusters.csv")
fig, ax = plt.subplots(figsize=(6.5, 3.6))
for (n, d), c in zip(rc.groupby("ClusterName"), [RASP, MINT, BLUEB, CARAMEL]):
    ax.scatter(d["Distance"], d["ExcessLead"], s=np.sqrt(d["Orders"]) * 8, alpha=.6, color=c, label=f"{n} ({len(d)})", edgecolor="white")
ax.axhline(0, color=SAND); ax.set_xlabel("average route distance (miles)"); ax.set_ylabel("lead time vs ship-mode norm (days)")
ax.set_title("Route clusters: factory × destination state"); ax.legend(fontsize=8, frameon=False)
fig.tight_layout(); fig.savefig(OUT / "fig4_clusters.png", dpi=200); plt.close()

# 5 map of recommended moves + 6 current vs proposed
g = score_scenarios(scen, meta, transit_days=.8, priority=.5); _, cand = recommend(g, top_n=0); best = apply_capacity_cap(g, cand, cap=.45)
fig, ax = plt.subplots(figsize=(7, 4))
dem = o.groupby("State/Province")["Units"].sum()
ax.scatter([STATE_XY[s][1] for s in dem.index], [STATE_XY[s][0] for s in dem.index], s=np.sqrt(dem.values) * 2.2 + 8, color=SAND, alpha=.8, label="customer demand")
for _, b in best.iterrows():
    a, z = FACTORIES[b["Current Factory"]], FACTORIES[b["Factory"]]
    ax.annotate("", xy=(z[1], z[0]), xytext=(a[1], a[0]), arrowprops=dict(arrowstyle="-|>", color=RASP, lw=1.5, alpha=.7, shrinkA=8, shrinkB=8))
for n, (la, lo) in FACTORIES.items():
    ax.scatter(lo, la, s=130, color=FCOL[n], edgecolor="white", zorder=5); ax.text(lo, la + 1.4, n, ha="center", fontsize=8, color=COCOA)
ax.set_xlim(-128, -58); ax.set_ylim(25, 56); ax.set_aspect(1.25); ax.axis("off"); ax.set_title("Recommended production moves")
fig.tight_layout(); fig.savefig(OUT / "fig5_map.png", dpi=200); plt.close()

fig, ax = plt.subplots(figsize=(7.2, 3.4)); b = best.sort_values("LeadRedPct"); y = np.arange(len(b))
ax.barh(y + .2, b["LeadCur"], .38, color=SAND, label="today"); ax.barh(y - .2, b["LeadAlt"], .38, color=[FCOL[f] for f in b["Factory"]], label="proposed")
ax.set_yticks(y, [p.replace("Wonka Bar - ", "").replace("Wonka Bar -", "") for p in b["Product"]])
for i, (_, r) in enumerate(b.iterrows()): ax.text(max(r.LeadCur, r.LeadAlt) + .05, i, f"{r.LeadRedPct:+.1f}%  ·  → {r.Factory}", va="center", fontsize=8, color=COCOA)
ax.set_xlim(0, 6.2); ax.set_xlabel("predicted lead time (days)"); ax.set_title("Predicted lead time, today vs proposed factory")
fig.tight_layout(); fig.savefig(OUT / "fig6_moves.png", dpi=200); plt.close()

# 7 sensitivity
ks = [0, .4, .8, 1.2, 1.6]; lr = []
for k in ks:
    g2 = score_scenarios(scen, meta, transit_days=k, priority=.5); _, c2 = recommend(g2, top_n=0); b2 = apply_capacity_cap(g2, c2, cap=.45)
    ords = b2["Orders"]; lr.append(100 * (np.average(b2["LeadCur"], weights=ords) - np.average(b2["LeadAlt"], weights=ords)) / np.average(b2["LeadCur"], weights=ords))
fig, ax = plt.subplots(figsize=(6, 3)); ax.bar([str(k) for k in ks], lr, color=CARAMEL)
for i, v in enumerate(lr): ax.text(i, v + .2, f"{v:.1f}%", ha="center", fontsize=9, color=COCOA)
ax.set_xlabel("assumed transit penalty (days per 1,000 mi)"); ax.set_ylabel("lead-time reduction (%)"); ax.set_title("Sensitivity to the transit assumption")
fig.tight_layout(); fig.savefig(OUT / "fig7_sensitivity.png", dpi=200); plt.close()
print("figures done", lr)
