# -*- coding: utf-8 -*-
"""
Comparació de quatre estratègies de partició amb trenta llavors i figura 40.

Desa base_rf_particions.csv amb els 150 resultats i dibuixa el R² i el RMSE
de cada estratègia, amb la llavor 42 marcada a part.
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import r2_score
from sklearn.model_selection import KFold, train_test_split

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "figures")
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
V = ["fc", "hc_med", "hc", "SAVI_mean", "hc_wc"]

INK, MUTED, RULE = "#1a2230", "#52514e", "#d4d7dc"
BLAU, TARONJA = "#2a78d6", "#eb6834"
GRIS = "#9aa3ad"
plt.rcParams.update({"font.family": "DejaVu Sans", "text.color": INK,
                     "axes.labelcolor": INK, "xtick.color": MUTED,
                     "ytick.color": MUTED, "axes.edgecolor": RULE})

d = pd.read_excel(U + "0d73fedb-DATASET_RAIMAT_entrenament.xlsx")
d = d.dropna(subset=V + ["LAI"]).reset_index(drop=True)
X, y = d[V], d["LAI"]


def M(n=100):
    return RandomForestRegressor(n_estimators=n, random_state=42)


def stats(p, v):
    p, v = np.asarray(p), np.asarray(v)
    e = p - v
    return r2_score(v, p), float(np.sqrt(np.mean(e ** 2))), float(np.mean(abs(e)))


def corre(nom, sd):
    if nom == "70/30":
        a, b, c, e = train_test_split(X, y, test_size=0.30, random_state=sd)
        return stats(M().fit(a, c).predict(b), e)
    if nom == "80/20":
        a, b, c, e = train_test_split(X, y, test_size=0.20, random_state=sd)
        return stats(M().fit(a, c).predict(b), e)
    if nom == "70/20/10":
        a, rest, c, ry = train_test_split(X, y, test_size=0.30, random_state=sd)
        _, te, _, tey = train_test_split(rest, ry, test_size=1 / 3, random_state=sd)
        return stats(M().fit(a, c).predict(te), tey)
    if nom == "80/20 + VC":
        a, _, c, _ = train_test_split(X, y, test_size=0.20, random_state=sd)
        r = [stats(M().fit(a.iloc[t], c.iloc[t]).predict(a.iloc[v]), c.iloc[v])
             for t, v in KFold(5, shuffle=True, random_state=sd).split(a)]
        return tuple(np.mean([x[i] for x in r]) for i in range(3))
    raise ValueError(nom)


NOMS = ["70/30", "80/20", "70/20/10", "80/20 + VC"]
files = []
for nom in NOMS:
    for sd in list(range(30)) + [42]:
        r2, rmse, mae = corre(nom, sd)
        files.append({"estrategia": nom, "llavor": sd, "R2": r2, "RMSE": rmse,
                      "MAE": mae})
t = pd.DataFrame(files)
t.to_csv(os.path.join(BASE, "base_rf_particions.csv"), index=False)

print("%-12s %-28s %s" % ("estratègia", "R² (30 llavors)", "RMSE (30 llavors)"))
for nom in NOMS:
    g = t[(t.estrategia == nom) & (t.llavor < 30)]
    q = t[(t.estrategia == nom) & (t.llavor == 42)].iloc[0]
    print("%-12s %.2f ± %.2f (%.2f a %.2f)   %.3f ± %.3f (%.3f a %.3f)   "
          "llavor 42: R² %.2f RMSE %.3f"
          % (nom, g.R2.mean(), g.R2.std(), g.R2.min(), g.R2.max(),
             g.RMSE.mean(), g.RMSE.std(), g.RMSE.min(), g.RMSE.max(),
             q.R2, q.RMSE))

fig, axs = plt.subplots(1, 2, figsize=(10.8, 4.6))
rng = np.random.default_rng(1)
for k, (col, etiq) in enumerate([("R2", "R² del conjunt avaluat"),
                                 ("RMSE", "RMSE (unitats de LAI)")]):
    a = axs[k]
    for i, nom in enumerate(NOMS):
        g = t[(t.estrategia == nom) & (t.llavor < 30)][col].to_numpy()
        c = TARONJA if nom.endswith("VC") else GRIS
        a.scatter(i + rng.uniform(-0.16, 0.16, len(g)), g, s=20, color=c,
                  alpha=0.65, edgecolor="white", linewidth=0.4, zorder=3)
        a.plot([i - 0.28, i + 0.28], [np.median(g)] * 2, color=INK, lw=1.8,
               zorder=4)
        q = t[(t.estrategia == nom) & (t.llavor == 42)].iloc[0][col]
        a.scatter([i], [q], s=62, marker="D", facecolor="white",
                  edgecolor=BLAU, linewidth=1.6, zorder=5)
    a.set_xticks(range(len(NOMS)))
    a.set_xticklabels(NOMS, fontsize=9)
    a.set_ylabel(etiq)
    a.set_title("%s. %s" % ("AB"[k], "Coeficient de determinació" if k == 0
                            else "Error quadràtic mitjà"),
                fontsize=10.5, color=INK, loc="left")
    a.grid(axis="y", color=RULE, lw=0.6, alpha=0.7)
    a.set_axisbelow(True)
    for s in ("top", "right"):
        a.spines[s].set_visible(False)

axs[0].scatter([], [], s=20, color=GRIS, label="partició simple")
axs[0].scatter([], [], s=20, color=TARONJA, label="validació creuada")
axs[0].plot([], [], color=INK, lw=1.8, label="mediana")
axs[0].scatter([], [], s=62, marker="D", facecolor="white", edgecolor=BLAU,
               linewidth=1.6, label="llavor 42")
axs[0].legend(loc="lower left", frameon=False, fontsize=8.5, ncol=2)
fig.tight_layout()
fig.savefig(os.path.join(OUT, "fig39_rf_particions.png"), dpi=300,
            bbox_inches="tight", facecolor="white")
print("\nfeta: fig39_rf_particions.png")
