# -*- coding: utf-8 -*-
"""
Figura 42: les dues execucions del TSEB-2T comparades.

  A  coeficient de cultiu de les vint mitjanes de tractament i data, amb el
     LAI mesurat per parcel·la contra el LAI del bosc aleatori per cep
  B  pendent de la relació entre el coeficient i la fracció de coberta dins
     de cada vol, amb les dues execucions
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "figures")

INK, MUTED, RULE = "#1a2230", "#52514e", "#d4d7dc"
COLVOL = ["#bcd2ee", "#7aa6d8", "#3d6fb0", "#143d73"]
MARCVOL = ["o", "s", "^", "D"]
BLAU, TARONJA = "#2a78d6", "#eb6834"
plt.rcParams.update({"font.family": "DejaVu Sans", "text.color": INK,
                     "axes.labelcolor": INK, "xtick.color": MUTED,
                     "ytick.color": MUTED, "axes.edgecolor": RULE})

VOLS = ["03/06/2026", "30/06/2026", "22/07/2026", "13/08/2026"]
ETIQ = ["03/06", "30/06", "23/07", "12/08"]
ETO = dict(zip(VOLS, [5.59, 6.66, 6.51, 5.98]))
ORD = ["C", "ELL", "EM", "ES", "ES+DV"]

n = pd.read_csv(os.path.join(BASE, "base_tseb_rf_2026.csv"))
o = pd.read_csv(os.path.join(BASE, "base_etp_diaria_2026.csv"))
r = pd.read_csv(os.path.join(BASE, "base_resultats_2026.csv"))

fila = []
for v in VOLS:
    for t in ORD:
        fila.append({
            "vol": v, "t": t,
            "fc": 100 * r[(r.vol == v) & (r.t == t)].fc_comb.mean(),
            "kc_v": o[(o.vol == v) & (o.t == t)].ETa_2T.mean() / ETO[v],
            "kc_n": n[(n.vol == v) & (n.t == t)].ETa_2T.mean() / ETO[v]})
d = pd.DataFrame(fila)

fig, axs = plt.subplots(1, 2, figsize=(6.5, 2.95))

a = axs[0]
lims = (0.43, 0.80)
a.plot(lims, lims, ls="--", color=MUTED, lw=1.1, zorder=2, label="1:1")
for i, v in enumerate(VOLS):
    g = d[d.vol == v]
    a.scatter(g.kc_v, g.kc_n, s=20, color=COLVOL[i], marker=MARCVOL[i],
              edgecolor=INK, linewidth=0.5, zorder=3, label=ETIQ[i])
s = stats.linregress(d.kc_v, d.kc_n)
a.set_xlim(lims)
a.set_ylim(lims)
a.set_aspect("equal")
a.set_xlabel("Kc amb el LAI mesurat per parcel·la", fontsize=7)
a.set_ylabel("Kc amb el LAI del bosc\naleatori per cep", fontsize=7)
a.set_title("A. Les vint mitjanes de tractament i data", fontsize=7.5,
            color=INK, loc="left")
a.tick_params(labelsize=6.5)
a.text(0.04, 0.96, "r = %.3f\npendent = %.2f\nbiaix = %+.3f\nn = 20"
       % (s.rvalue, s.slope, (d.kc_n - d.kc_v).mean()),
       transform=a.transAxes, va="top", fontsize=6.3, color=INK,
       linespacing=1.35,
       bbox=dict(facecolor="white", edgecolor=RULE, linewidth=0.6,
                 boxstyle="round,pad=0.3"))
a.legend(loc="lower right", frameon=False, fontsize=6.3, ncol=2,
         handletextpad=0.3, columnspacing=0.6, borderpad=0.2,
         labelspacing=0.25)
for sp in ("top", "right"):
    a.spines[sp].set_visible(False)

b = axs[1]
pv = [stats.linregress(d[d.vol == v].fc, d[d.vol == v].kc_v) for v in VOLS]
pn = [stats.linregress(d[d.vol == v].fc, d[d.vol == v].kc_n) for v in VOLS]
x = np.arange(4)
b.plot(x, [p.slope for p in pv], "-o", color=BLAU, lw=1.3, ms=4.5,
       label="LAI mesurat per parcel·la")
b.plot(x, [p.slope for p in pn], "-s", color=TARONJA, lw=1.3, ms=4.5,
       label="LAI del bosc aleatori per cep")
for i in range(4):
    b.annotate("%.4f" % pv[i].slope, (x[i], pv[i].slope), textcoords="offset points",
               xytext=(0, 7), ha="center", fontsize=6.3, color=BLAU)
    b.annotate("%.4f" % pn[i].slope, (x[i], pn[i].slope), textcoords="offset points",
               xytext=(0, -11), ha="center", fontsize=6.3, color=TARONJA)
b.set_xticks(x)
b.set_xticklabels(ETIQ, fontsize=7)
b.tick_params(labelsize=6.5)
b.set_ylim(0.006, 0.019)
b.set_ylabel("pendent de Kc contra fc (per unitat de %)", fontsize=7)
b.set_title("B. Pendent dins de cada vol", fontsize=7.5, color=INK, loc="left")
b.grid(axis="y", color=RULE, lw=0.6, alpha=0.7)
b.set_axisbelow(True)
b.legend(loc="upper right", frameon=False, fontsize=6.3,
         handlelength=1.6, borderpad=0.2, labelspacing=0.25)
for sp in ("top", "right"):
    b.spines[sp].set_visible(False)

fig.tight_layout()
fig.savefig(os.path.join(OUT, "fig42_tseb_rf.png"), dpi=300,
            bbox_inches="tight", facecolor="white")

print("r = %.4f  pendent %.3f  biaix %+.4f" % (s.rvalue, s.slope,
                                               (d.kc_n - d.kc_v).mean()))
for i, v in enumerate(VOLS):
    print("  %s  pendent  mesurat %.4f (R² %.3f)   bosc %.4f (R² %.3f)"
          % (ETIQ[i], pv[i].slope, pv[i].rvalue ** 2, pn[i].slope,
             pn[i].rvalue ** 2))
g = [stats.linregress(d.fc, d.kc_v), stats.linregress(d.fc, d.kc_n)]
print("agrupat: mesurat Kc = %.4f fc + %.3f (R² %.3f) | bosc Kc = %.4f fc + "
      "%.3f (R² %.3f)" % (g[0].slope, g[0].intercept, g[0].rvalue ** 2,
                          g[1].slope, g[1].intercept, g[1].rvalue ** 2))
print("\nfeta: fig42_tseb_rf.png")
