# -*- coding: utf-8 -*-
"""
Figures del capítol de resultats, refetes sobre les bases verificades.

  fig27_eta_kc.png       ETa i coeficient de cultiu per tractament i vol
  fig28_kc_vs_fipar.png  Kc contra fIPAR, una sèrie per vol
  fig29_psi_cwsi.png     potencial de tija i CWSI per tractament
  fig33_lai_fipar.png    índex d'àrea foliar i fIPAR diària
  fig34_ndvi.png         NDVI de dosser i NDVI contra potencial de tija
  fig35_kc_vs_fc.png     Kc contra fracció de coberta
  fig36_lai_metodes.png  els tres mètodes d'estimació del LAI
"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats
from PIL import Image

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "figures")

VOLS = ["03/06/2026", "30/06/2026", "22/07/2026", "13/08/2026"]
ETIQ = ["03/06", "30/06", "23/07", "12/08"]
ORDRE = ["ES+DV", "ES", "EM", "ELL", "C"]
NOM = {"ES+DV": "Esporga severa + desfullat", "ES": "Esporga severa",
       "EM": "Esporga mitjana", "ELL": "Esporga lleugera", "C": "Sense esporga"}
COLOR = {"C": "#2a78d6", "ELL": "#eb6834", "EM": "#1baf7a",
         "ES": "#eda100", "ES+DV": "#e87ba4"}
MARCA = {"C": "o", "ELL": "s", "EM": "^", "ES": "D", "ES+DV": "X"}
COLVOL = ["#bcd2ee", "#7aa6d8", "#3d6fb0", "#143d73"]
MARCVOL = ["o", "s", "^", "D"]
INK, MUTED, RULE = "#1a2230", "#52514e", "#d4d7dc"
plt.rcParams.update({"font.family": "DejaVu Sans", "text.color": INK,
                     "axes.labelcolor": INK, "xtick.color": MUTED,
                     "ytick.color": MUTED, "axes.edgecolor": RULE})

PSI = pd.DataFrame(
    {"03/06/2026": [-4.325, -4.725, -4.650, -4.675, -5.075],
     "30/06/2026": [-7.075, -7.025, -7.275, -7.1875, -7.625],
     "22/07/2026": [-9.0875, -9.8625, -9.2875, -8.275, -9.850],
     "13/08/2026": [-9.5857, -10.500, -11.025, -10.425, -9.600]},
    index=ORDRE) / 10.0           # de bars a MPa

d = pd.read_csv(os.path.join(BASE, "base_resultats_2026.csv"))
d["fc_pc"] = 100 * d["fc_comb"]
d["fIPAR_pc"] = 100 * d["fIPAR"]
d["fIPARi_pc"] = 100 * d["fIPAR_inst"]
m = d.groupby(["vol", "t"])[["fc_pc", "fIPAR_pc", "fIPARi_pc", "LAI",
                             "CANOPY_NDVI", "Kc", "KC_PM_nit", "Ks", "CWSI",
                             "ETa_2T"]].mean().reset_index()
m["psi"] = [PSI.loc[r.t, r.vol] for r in m.itertuples()]


def P(col, aggfunc="mean"):
    return d.pivot_table(index="t", columns="vol", values=col,
                         aggfunc=aggfunc).loc[ORDRE, VOLS]


def desa(fig, nom):
    fig.tight_layout()
    p = os.path.join(OUT, nom)
    fig.savefig(p, dpi=230, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(nom, Image.open(p).size)


def net(ax):
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.grid(axis="y", color=RULE, lw=0.6, alpha=0.8)
    ax.set_axisbelow(True)
    ax.tick_params(labelsize=9, length=3)


def serie(ax, piv, ylab, sd=None):
    x = np.arange(4)
    for t in ORDRE:
        y = piv.loc[t].values
        if sd is not None:
            ax.errorbar(x, y, yerr=sd.loc[t].values, fmt="none",
                        ecolor=COLOR[t], elinewidth=0.9, capsize=2.5, alpha=0.65)
        ax.plot(x, y, marker=MARCA[t], ms=5.5, lw=1.7, color=COLOR[t],
                label=NOM[t], mec="white", mew=0.8)
    ax.set_xticks(x); ax.set_xticklabels(ETIQ)
    ax.set_ylabel(ylab, fontsize=10)
    net(ax)


def nuvol(ax, xcol, xlab, ycol, ylab, anota=True):
    for k, v in enumerate(VOLS):
        s = m[m.vol == v]
        ax.scatter(s[xcol], s[ycol], s=52, color=COLVOL[k], marker=MARCVOL[k],
                   edgecolor="white", lw=0.8, zorder=3, label=ETIQ[k])
        r = stats.linregress(s[xcol], s[ycol])
        xx = np.linspace(s[xcol].min(), s[xcol].max(), 20)
        ax.plot(xx, r.intercept + r.slope * xx, color=COLVOL[k], lw=1.2,
                alpha=0.75, zorder=2)
    g = stats.linregress(m[xcol], m[ycol])
    xx = np.linspace(m[xcol].min(), m[xcol].max(), 40)
    ax.plot(xx, g.intercept + g.slope * xx, color=INK, lw=1.8, ls="--", zorder=4)
    if anota:
        ax.text(0.03, 0.96, "y = %.4f x + %.3f\nR² = %.3f  (n = 20)"
                % (g.slope, g.intercept, g.rvalue ** 2),
                transform=ax.transAxes, va="top", ha="left", fontsize=9,
                color=INK, bbox=dict(fc="white", ec=RULE, lw=0.7, pad=4))
    ax.set_xlabel(xlab, fontsize=10); ax.set_ylabel(ylab, fontsize=10)
    net(ax)


# --------------------------------------------------------------- 27
fig, ax = plt.subplots(1, 2, figsize=(11.2, 4.1))
serie(ax[0], P("ETa_2T"), "ETa (mm d⁻¹)", sd=P("ETa_2T", "std"))
ax[0].set_title("(A) Evapotranspiració real", fontsize=10.5, loc="left", color=INK)
serie(ax[1], P("Kc"), "Kc = ETa / ETo (–)")
ax[1].set_title("(B) Coeficient de cultiu", fontsize=10.5, loc="left", color=INK)
ax[1].legend(frameon=False, fontsize=8.5, loc="lower right", ncol=1)
desa(fig, "fig27_eta_kc.png")

# --------------------------------------------------------------- 28
fig, ax = plt.subplots(1, 2, figsize=(11.2, 4.3))
nuvol(ax[0], "fIPARi_pc", "fIPAR al migdia solar (%)", "Kc", "Kc = ETa / ETo (–)")
ax[0].set_title("(A) Lectura directa del ceptòmetre", fontsize=10.5, loc="left",
                color=INK)
nuvol(ax[1], "fIPAR_pc", "fIPAR diària (%)", "Kc", "Kc = ETa / ETo (–)")
ax[1].set_title("(B) Integrada al dia amb el model d'Oyarzún", fontsize=10.5,
                loc="left", color=INK)
ax[1].legend(frameon=False, fontsize=8.5, loc="lower right", title="Vol",
             title_fontsize=8.5)
desa(fig, "fig28_kc_vs_fipar.png")

# --------------------------------------------------------------- 35
fig, ax = plt.subplots(figsize=(6.6, 4.6))
nuvol(ax, "fc_pc", "Fracció de coberta (%)", "Kc", "Kc = ETa / ETo (–)")
ax.legend(frameon=False, fontsize=8.5, loc="lower right", title="Vol",
          title_fontsize=8.5)
desa(fig, "fig35_kc_vs_fc.png")

# --------------------------------------------------------------- 29
fig, ax = plt.subplots(1, 2, figsize=(11.2, 4.1))
serie(ax[0], PSI[VOLS], "Ψstem al migdia (MPa)")
ax[0].set_title("(A) Potencial hídric de tija", fontsize=10.5, loc="left", color=INK)
serie(ax[1], P("CWSI"), "CWSI = 1 − ETa/ETp (–)")
ax[1].set_title("(B) Índex d'estrès hídric", fontsize=10.5, loc="left", color=INK)
ax[1].legend(frameon=False, fontsize=8.5, loc="upper left")
for a in ax:
    a.axvspan(1.5, 2.0, color="#eda100", alpha=0.10, zorder=0)
ax[0].annotate("inici del reg\ndeficitari controlat", xy=(1.75, -0.45),
               fontsize=8, color=MUTED, ha="center")
desa(fig, "fig29_psi_cwsi.png")

# --------------------------------------------------------------- 33
fig, ax = plt.subplots(1, 2, figsize=(11.2, 4.1))
serie(ax[0], P("LAI"), "LAI (m² m⁻²)", sd=P("LAI", "std"))
ax[0].set_title("(A) Índex d'àrea foliar", fontsize=10.5, loc="left", color=INK)
serie(ax[1], 100 * P("fIPAR"), "fIPAR diària (%)")
ax[1].set_title("(B) Radiació interceptada", fontsize=10.5, loc="left", color=INK)
ax[1].legend(frameon=False, fontsize=8.5, loc="lower right")
desa(fig, "fig33_lai_fipar.png")

# --------------------------------------------------------------- 34
fig, ax = plt.subplots(1, 2, figsize=(11.2, 4.1))
serie(ax[0], P("CANOPY_NDVI"), "NDVI de dosser (–)", sd=P("CANOPY_NDVI", "std"))
ax[0].set_title("(A) Evolució al llarg de la campanya", fontsize=10.5,
                loc="left", color=INK)
for k, v in enumerate(VOLS):
    s = m[m.vol == v]
    ax[1].scatter(s["psi"], s["CANOPY_NDVI"], s=52, color=COLVOL[k],
                  marker=MARCVOL[k], edgecolor="white", lw=0.8, zorder=3,
                  label=ETIQ[k])
g = stats.linregress(m["psi"], m["CANOPY_NDVI"])
xx = np.linspace(m["psi"].min(), m["psi"].max(), 40)
ax[1].plot(xx, g.intercept + g.slope * xx, color=INK, lw=1.8, ls="--")
ax[1].text(0.03, 0.96, "r = %.3f  (n = 20)" % g.rvalue, transform=ax[1].transAxes,
           va="top", ha="left", fontsize=9, color=INK,
           bbox=dict(fc="white", ec=RULE, lw=0.7, pad=4))
ax[1].set_xlabel("Ψstem al migdia (MPa)", fontsize=10)
ax[1].set_ylabel("NDVI de dosser (–)", fontsize=10)
ax[1].set_title("(B) Contra l'estat hídric", fontsize=10.5, loc="left", color=INK)
ax[1].legend(frameon=False, fontsize=8.5, loc="lower right", title="Vol",
             title_fontsize=8.5)
net(ax[1])
ax[0].legend(frameon=False, fontsize=8.5, loc="lower left")
desa(fig, "fig34_ndvi.png")

# --------------------------------------------------------------- 36
lm = pd.read_csv(os.path.join(BASE, "base_lai_metodes_2026.csv"))
fig, ax = plt.subplots(1, 2, figsize=(11.2, 4.1))
METO = [("LAI_calculator", "Inversió de\nCampbell i Norman", "#eb6834"),
        ("LAI_ceptometre", "Inversió del\nceptòmetre", "#eda100"),
        ("LAI_cept_corr", "Inversió corregida\namb la recta empírica", "#1baf7a"),
        ("LAI_fipar", "Relació amb la\nfIPAR diària", "#2a78d6")]
pos = np.arange(len(METO))
mitj = [lm[c].mean() for c, _, _ in METO]
sd = [lm[c].std() for c, _, _ in METO]
ax[0].bar(pos, mitj, yerr=sd, color=[c for _, _, c in METO], width=0.62,
          error_kw=dict(ecolor=MUTED, lw=0.9, capsize=3), zorder=3)
for i, v in enumerate(mitj):
    ax[0].text(i, v + sd[i] + 0.06, "%.2f" % v, ha="center", fontsize=9, color=INK)
ax[0].set_xticks(pos)
ax[0].set_xticklabels([n for _, n, _ in METO], fontsize=8.2)
ax[0].set_ylabel("LAI (m² m⁻²)", fontsize=10)
ax[0].set_title("(A) Mitjana dels 118 ceps i els quatre vols", fontsize=10.5,
                loc="left", color=INK)
net(ax[0])
for c, n, col in METO[:3]:
    ax[1].scatter(lm["LAI_fipar"], lm[c], s=14, color=col, alpha=0.55,
                  edgecolor="none", label=n.replace("\n", " "), zorder=3)
lim = [0.3, 3.4]
ax[1].plot(lim, lim, color=INK, lw=1.3, ls="--", zorder=4)
ax[1].text(2.55, 2.75, "1:1", fontsize=9, color=INK)
ax[1].set_xlim(1.5, 2.65); ax[1].set_ylim(0.3, 3.4)
ax[1].set_xlabel("LAI de la relació amb la fIPAR diària (m² m⁻²)", fontsize=10)
ax[1].set_ylabel("LAI de les inversions (m² m⁻²)", fontsize=10)
ax[1].set_title("(B) Comparació cep a cep", fontsize=10.5, loc="left", color=INK)
ax[1].legend(frameon=False, fontsize=8, loc="upper left")
net(ax[1])
desa(fig, "fig36_lai_metodes.png")
