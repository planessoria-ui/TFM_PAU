# -*- coding: utf-8 -*-
"""
Figures 40 i 41 del model de bosc aleatori.

  fig40_rf_ajust.png   LAI mesurat contra estimat en tres situacions:
                       ajust sobre els mateixos ceps, validació creuada i test
  fig41_rf_pesos.png   pes de cada variable al model final

Reprodueix els tres panells del full «Gràfics» de LAI_mesurat_vs_estimat.xlsx.
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats as st
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import r2_score
from sklearn.model_selection import KFold, cross_val_predict

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "figures")
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
V = ["fc", "hc_med", "hc", "SAVI_mean", "hc_wc"]

INK, MUTED, RULE = "#1a2230", "#52514e", "#d4d7dc"
BLAU, TARONJA, VERD = "#2a78d6", "#eb6834", "#1baf7a"
GRIS = "#9aa3ad"
plt.rcParams.update({"font.family": "DejaVu Sans", "text.color": INK,
                     "axes.labelcolor": INK, "xtick.color": MUTED,
                     "ytick.color": MUTED, "axes.edgecolor": RULE})

d = pd.read_excel(U + "0d73fedb-DATASET_RAIMAT_entrenament.xlsx")
d = d.dropna(subset=V + ["LAI"]).reset_index(drop=True)
X, y = d[V], d["LAI"]


def M():
    return RandomForestRegressor(n_estimators=100, random_state=42)


ajust = M().fit(X, y).predict(X)
vc = cross_val_predict(M(), X, y, cv=KFold(5, shuffle=True, random_state=42))
t = pd.read_excel(U + "9fceb28a-validacio_test_punts.xlsx")

PAN = [("a. Ajust sobre els mateixos ceps", y.to_numpy(), ajust, GRIS),
       ("b. Validació creuada de 5 parts", y.to_numpy(), vc, BLAU),
       ("c. Test de 76 ceps apartats", t["LAI"].to_numpy(),
        t["LAI_predit"].to_numpy(), TARONJA)]

fig, axs = plt.subplots(1, 3, figsize=(6.5, 2.55))
LIM = (1.5, 2.65)
for a, (tit, v, p, col) in zip(axs, PAN):
    e = p - v
    s = st.linregress(v, p)
    a.plot(LIM, LIM, ls="--", color=MUTED, lw=1.1, zorder=2, label="1:1")
    xx = np.linspace(v.min(), v.max(), 50)
    a.plot(xx, s.intercept + s.slope * xx, color=col, lw=1.6, zorder=4,
           label="recta d'ajust")
    a.scatter(v, p, s=7, color=col, alpha=0.6, edgecolor="white",
              linewidth=0.25, zorder=3)
    a.set_xlim(LIM)
    a.set_ylim(LIM)
    a.set_aspect("equal")
    a.set_xlabel("LAI mesurat (fIPAR diària)", fontsize=7)
    a.set_title(tit, fontsize=7.5, color=INK, loc="left")
    a.tick_params(labelsize=6.5)
    a.text(0.04, 0.96,
           "n = %d\nR² (1:1) = %.2f\npendent = %.2f\nRMSE = %.3f"
           % (len(v), r2_score(v, p), s.slope, np.sqrt(np.mean(e ** 2))),
           transform=a.transAxes, va="top", fontsize=6.3, color=INK,
           linespacing=1.35,
           bbox=dict(facecolor="white", edgecolor=RULE, linewidth=0.6,
                     boxstyle="round,pad=0.3"))
    a.legend(loc="lower right", frameon=False, fontsize=6.3,
             handlelength=1.6, borderpad=0.2, labelspacing=0.25)
    for sp in ("top", "right"):
        a.spines[sp].set_visible(False)
axs[0].set_ylabel("LAI estimat (bosc aleatori)", fontsize=7)
fig.tight_layout()
fig.savefig(os.path.join(OUT, "fig40_rf_ajust.png"), dpi=300,
            bbox_inches="tight", facecolor="white")
plt.close(fig)

rf = M().fit(X, y)
ordre = np.argsort(rf.feature_importances_)[::-1]
noms = [V[i] for i in ordre]
imp = [100 * rf.feature_importances_[i] for i in ordre]
fig, a = plt.subplots(figsize=(5.1, 2.3))
a.barh(range(len(noms))[::-1], imp, height=0.62, edgecolor="white",
       color=[BLAU, BLAU, "#7aa6d8", VERD, "#9fd8c0"])
a.set_yticks(range(len(noms))[::-1])
a.set_yticklabels(noms, fontsize=7.5)
a.set_xlabel("contribució a la reducció de l'error (%)", fontsize=7.5)
a.tick_params(labelsize=7.5)
a.set_xlim(0, 36)
for i, v in enumerate(imp):
    a.text(v + 0.7, len(noms) - 1 - i, "%.1f %%" % v, va="center",
           fontsize=7.5, color=MUTED)
for sp in ("top", "right"):
    a.spines[sp].set_visible(False)
fig.tight_layout()
fig.savefig(os.path.join(OUT, "fig41_rf_pesos.png"), dpi=300,
            bbox_inches="tight", facecolor="white")
plt.close(fig)

for tit, v, p, _ in PAN:
    s = st.linregress(v, p)
    print("%-34s n=%3d  R2(1:1) %.4f  r2 recta %.4f  pendent %.4f  "
          "RMSE %.4f  MAE %.4f  biaix %+.4f"
          % (tit, len(v), r2_score(v, p), s.rvalue ** 2, s.slope,
             np.sqrt(np.mean((p - v) ** 2)), np.mean(abs(p - v)),
             np.mean(p - v)))
print("\nfetes: fig40_rf_ajust.png, fig41_rf_pesos.png")
