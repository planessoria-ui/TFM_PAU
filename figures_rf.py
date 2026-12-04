# -*- coding: utf-8 -*-
"""
Figures del model de bosc aleatori per al LAI.

  fig37_rf_esquema.png   com es parteixen les dades i què mesura cada prova
  fig38_rf_mecanica.png  com s'entrenen els arbres i com es combinen
  fig39_rf_test.png      LAI mesurat contra LAI estimat als ceps de test

Tots els números surten de l'execució de rf_lai.py sobre
DATASET_RAIMAT_entrenament.xlsx.
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "figures")
os.makedirs(OUT, exist_ok=True)

INK, MUTED, RULE = "#1a2230", "#52514e", "#d4d7dc"
BLAU, TARONJA, VERD = "#2a78d6", "#eb6834", "#1baf7a"
BLAU_C, TARONJA_C, GRIS_C = "#dce8f7", "#fbe3d8", "#f1f2f4"
FOSC = "#143d73"
plt.rcParams.update({"font.family": "DejaVu Sans", "text.color": INK,
                     "axes.labelcolor": INK, "xtick.color": MUTED,
                     "ytick.color": MUTED, "axes.edgecolor": RULE})


def caixa(ax, x, y, w, h, text, fc="white", ec=RULE, fs=9, tc=None,
          bold=False, lw=1.2):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.012,rounding_size=0.02",
                                facecolor=fc, edgecolor=ec, linewidth=lw, zorder=2))
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=fs,
            color=tc or INK, zorder=3,
            fontweight="bold" if bold else "normal", linespacing=1.45)


def fletxa(ax, p0, p1, color=MUTED, estil="-", lw=1.3):
    ax.add_patch(FancyArrowPatch(p0, p1, arrowstyle="-|>", mutation_scale=16,
                                 color=color, linewidth=lw, linestyle=estil,
                                 shrinkA=3, shrinkB=3, zorder=6))


def pas(ax, x, y, n):
    ax.add_patch(plt.Circle((x, y), 0.019, color=MUTED, zorder=4))
    ax.text(x, y, str(n), ha="center", va="center", fontsize=8.5,
            color="white", fontweight="bold", zorder=5)


def llenc(w=11.0, h=9.6):
    fig, ax = plt.subplots(figsize=(w, h))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    return fig, ax


# ------------------------------------------------------- Figura 37
fig, ax = llenc(11.0, 9.3)

caixa(ax, 0.24, 0.915, 0.52, 0.072,
      "379 parelles de cep i data amb LAI mesurat\n"
      "entrades: fc · hc_med · hc · hc_wc · SAVI_mean   →   sortida: LAI",
      fc=GRIS_C, fs=9.5)
ax.text(0.5, 0.886, "partició a l'atzar amb llavor fixada", ha="center",
        va="center", fontsize=8.5, color=MUTED, style="italic")
fletxa(ax, (0.44, 0.915), (0.30, 0.845))
fletxa(ax, (0.58, 0.915), (0.76, 0.845))

pas(ax, 0.055, 0.812, 1)
caixa(ax, 0.10, 0.782, 0.40, 0.062, "Entrenament i validació · 80 % · 303 ceps",
      fc=BLAU_C, ec=BLAU, tc=FOSC, bold=True, fs=10)
caixa(ax, 0.60, 0.782, 0.33, 0.062, "Test · 20 % · 76 ceps",
      fc="#efe4f6", ec="#7b4fa8", tc="#5d3883", bold=True, fs=10)
ax.text(0.765, 0.748, "reservats: no es miren fins al pas 3", ha="center",
        fontsize=8.5, color=MUTED, style="italic")

pas(ax, 0.055, 0.655, 2)
ax.text(0.10, 0.722, "Validació creuada de 5 parts", fontsize=10,
        fontweight="bold", color=INK)
for i in range(5):
    y = 0.672 - i * 0.042
    ax.text(0.155, y + 0.016, "Iteració %d" % (i + 1), ha="right", fontsize=8.5,
            color=MUTED)
    for j in range(5):
        x = 0.17 + j * 0.062
        val = (i == j)
        ax.add_patch(FancyBboxPatch((x, y), 0.054, 0.032,
                                    boxstyle="round,pad=0.004,rounding_size=0.008",
                                    facecolor=TARONJA_C if val else BLAU_C,
                                    edgecolor=TARONJA if val else BLAU,
                                    linewidth=1.0))
ax.add_patch(FancyBboxPatch((0.17, 0.418), 0.03, 0.022,
                            boxstyle="round,pad=0.003,rounding_size=0.006",
                            facecolor=BLAU_C, edgecolor=BLAU, linewidth=1.0))
ax.text(0.208, 0.429, "entrena", fontsize=8.5, va="center", color=MUTED)
ax.add_patch(FancyBboxPatch((0.285, 0.418), 0.03, 0.022,
                            boxstyle="round,pad=0.003,rounding_size=0.006",
                            facecolor=TARONJA_C, edgecolor=TARONJA, linewidth=1.0))
ax.text(0.323, 0.429, "valida", fontsize=8.5, va="center", color=MUTED)
ax.text(0.30, 0.388, "serveix per decidir variables i nombre d'arbres (100)",
        ha="center", fontsize=8.5, color=MUTED, style="italic")

fletxa(ax, (0.50, 0.59), (0.565, 0.59))
caixa(ax, 0.575, 0.525, 0.21, 0.13,
      "Validació\nR² = 0,35 ± 0,09\nRMSE = 0,135 ± 0,012",
      fc=TARONJA_C, ec=TARONJA, fs=9.5)

fletxa(ax, (0.765, 0.782), (0.765, 0.335), color="#7b4fa8", estil="--")

pas(ax, 0.055, 0.30, 3)
caixa(ax, 0.10, 0.268, 0.40, 0.064, "Model entrenat amb els 303 ceps", fc=BLAU_C,
      ec=BLAU, fs=9.5)
fletxa(ax, (0.50, 0.30), (0.60, 0.30))
caixa(ax, 0.60, 0.245, 0.33, 0.11,
      "Avaluació final, un sol cop\nR² = 0,31 · RMSE = 0,173\nRRMSE = 8,3 % · biaix = +0,034",
      fc="#efe4f6", ec="#7b4fa8", fs=9.5)
ax.text(0.30, 0.235, "un cop avaluat, s'entrena amb tots els ceps",
        ha="center", fontsize=8.5, color=MUTED, style="italic")

pas(ax, 0.055, 0.155, 5)
caixa(ax, 0.10, 0.12, 0.40, 0.072,
      "Model final · 100 arbres\nentrenat amb els 379 ceps", fc=FOSC, ec=FOSC,
      tc="white", bold=True, fs=10.5)
pas(ax, 0.565, 0.155, 4)
caixa(ax, 0.60, 0.112, 0.33, 0.088,
      "Vol nou: dels 379 ceps es deixa\nfora 1 de les 7 dates cada cop\n"
      "R² = 0,20 · RMSE = 0,161", fc=GRIS_C, fs=9.5)

fletxa(ax, (0.30, 0.12), (0.30, 0.058))
pas(ax, 0.055, 0.03, 6)
caixa(ax, 0.10, 0.0, 0.40, 0.058,
      "Predicció dels 925 ceps sense LAI mesurat", fc=TARONJA_C, ec=TARONJA,
      fs=9.5)
fletxa(ax, (0.50, 0.029), (0.60, 0.029))
caixa(ax, 0.60, 0.0, 0.33, 0.058, "Entrada del model TSEB-2T", fc=GRIS_C, fs=9.5)

fig.savefig(os.path.join(OUT, "fig37_rf_esquema.png"), dpi=300,
            bbox_inches="tight", facecolor="white")
plt.close(fig)

# ------------------------------------------------------- Figura 38
fig, ax = llenc(11.0, 9.3)

ax.text(0.0, 0.975, "1   Entrenament", fontsize=12, fontweight="bold", color=INK)
caixa(ax, 0.17, 0.885, 0.66, 0.068,
      "379 parelles de cep i data amb LAI mesurat\n"
      "entrades: fc · hc_med · hc · hc_wc · SAVI_mean      sortida: LAI",
      fc=GRIS_C, fs=9.5)
ax.text(0.5, 0.856, "mostreig a l'atzar amb reemplaçament: cada arbre veu una "
        "mostra diferent", ha="center", fontsize=8.5, color=MUTED, style="italic",
        zorder=8, bbox=dict(facecolor="white", edgecolor="none", pad=2.5))

cols = [0.085, 0.415, 0.745]
for x in cols:
    fletxa(ax, (0.5, 0.885), (x + 0.085, 0.827))
noms = ["Mostra 1", "Mostra 2", "Mostra 100"]
arbres = ["Arbre 1", "Arbre 2", "Arbre 100"]
arrel = ["fc ≤ 0,247 ?", "fc ≤ 0,246 ?", "hc ≤ 2,30 m ?"]
fulla = [("LAI 1,99", "LAI 2,19"), ("LAI 1,99", "LAI 2,18"),
         ("LAI 2,06", "LAI 2,27")]
peus = ["16 nivells · 216 fulles", "16 nivells · 228 fulles",
        "18 nivells · 219 fulles"]
for k, x in enumerate(cols):
    caixa(ax, x, 0.775, 0.17, 0.05, noms[k], fs=9.5)
    fletxa(ax, (x + 0.085, 0.775), (x + 0.085, 0.735))
    ax.text(x + 0.085, 0.715, arbres[k], ha="center", fontsize=10.5,
            fontweight="bold", color=FOSC)
    caixa(ax, x + 0.005, 0.638, 0.16, 0.05, arrel[k], fc=BLAU_C, ec=BLAU, fs=9.5)
    ax.plot([x + 0.085, x + 0.036], [0.638, 0.594], color=BLAU, lw=1.1, zorder=1)
    ax.plot([x + 0.085, x + 0.134], [0.638, 0.594], color=BLAU, lw=1.1, zorder=1)
    ax.text(x + 0.047, 0.608, "sí", fontsize=8.5, color=MUTED, zorder=7,
            bbox=dict(facecolor="white", edgecolor="none", pad=1))
    ax.text(x + 0.107, 0.608, "no", fontsize=8.5, color=MUTED, zorder=7,
            bbox=dict(facecolor="white", edgecolor="none", pad=1))
    caixa(ax, x - 0.005, 0.552, 0.082, 0.042, fulla[k][0], ec=BLAU, fs=8.5)
    caixa(ax, x + 0.093, 0.552, 0.082, 0.042, fulla[k][1], ec=BLAU, fs=8.5)
    ax.text(x + 0.036, 0.524, "⋮", ha="center", fontsize=11, color=BLAU)
    ax.text(x + 0.134, 0.524, "⋮", ha="center", fontsize=11, color=BLAU)
    ax.text(x + 0.085, 0.492, peus[k], ha="center", fontsize=8.5, color=MUTED)
ax.text(0.627, 0.705, ". . .", fontsize=13, color=MUTED)
ax.text(0.627, 0.565, ". . .", fontsize=13, color=MUTED)

ax.plot([0.0, 1.0], [0.44, 0.44], color=RULE, lw=1.1, ls=(0, (4, 4)))
ax.text(0.0, 0.395, "2   Predicció", fontsize=12, fontweight="bold", color=INK)
ax.text(0.5, 0.345, "el mateix cep passa per tots els arbres i es fa la mitjana",
        ha="center", fontsize=8.5, color=MUTED, style="italic")

caixa(ax, 0.0, 0.14, 0.155, 0.165,
      "Cep nou\nfc 0,329\nhc_med 1,43 m\nhc 1,89 m\nhc_wc 0,708\nSAVI 0,523",
      fc=GRIS_C, fs=9)
ax.plot([0.078, 0.078], [0.305, 0.325], color=MUTED, lw=1.2)
ax.plot([0.078, 0.87], [0.325, 0.325], color=MUTED, lw=1.2)
for k, x in enumerate([0.22, 0.47, 0.72]):
    fletxa(ax, (x + 0.075, 0.325), (x + 0.075, 0.268))
    caixa(ax, x, 0.198, 0.15, 0.07,
          "%s\nLAI %s" % (arbres[k], ["2,03", "2,19", "2,03"][k]),
          fc=BLAU_C, ec=BLAU, fs=9.5)
    ax.plot([x + 0.075, x + 0.075], [0.198, 0.165], color=MUTED, lw=1.2)
ax.text(0.655, 0.228, ". . .", fontsize=13, color=MUTED)
ax.plot([0.295, 0.795], [0.165, 0.165], color=MUTED, lw=1.2)
fletxa(ax, (0.545, 0.165), (0.545, 0.108))
caixa(ax, 0.30, 0.025, 0.49, 0.082,
      "mitjana dels 100 arbres  →  LAI estimat 2,06\n"
      "(de 1,76 a 2,31 segons l'arbre; mesurat amb el ceptòmetre: 2,03)",
      fc=TARONJA_C, ec=TARONJA, fs=9.5)

fig.savefig(os.path.join(OUT, "fig38_rf_mecanica.png"), dpi=300,
            bbox_inches="tight", facecolor="white")
plt.close(fig)

# ------------------------------------------------------- Figura 39
y_test, pred = np.load(os.path.join(BASE, "rf_test.npy"))
fig, axs = plt.subplots(1, 2, figsize=(10.6, 5.0))

a = axs[0]
a.scatter(y_test, pred, s=26, color=BLAU, alpha=0.75, edgecolor="white",
          linewidth=0.5, zorder=3)
lims = [min(y_test.min(), pred.min()) - 0.06, max(y_test.max(), pred.max()) + 0.06]
a.plot(lims, lims, ls="--", color=MUTED, lw=1.1, zorder=2, label="1:1")
a.set_xlim(lims)
a.set_ylim(lims)
a.set_xlabel("LAI mesurat (ceptòmetre i fIPAR diària)")
a.set_ylabel("LAI estimat (bosc aleatori)")
a.text(0.04, 0.96, "R² = 0,31\nRMSE = 0,173\nRRMSE = 8,3 %\nbiaix = +0,034\nn = 76",
       transform=a.transAxes, va="top", fontsize=9, color=INK,
       bbox=dict(facecolor="white", edgecolor=RULE, boxstyle="round,pad=0.4"))
a.legend(loc="lower right", frameon=False, fontsize=9)
a.set_title("A. Ceps de test", fontsize=10.5, color=INK, loc="left")
for s in ("top", "right"):
    a.spines[s].set_visible(False)

b = axs[1]
var = ["fc", "hc", "hc_med", "SAVI_mean", "hc_wc"]
imp = [30.6, 27.4, 16.2, 14.9, 10.9]
b.barh(range(len(var))[::-1], imp, color=[BLAU, BLAU, "#7aa6d8", VERD, "#9fd8c0"],
       height=0.62, edgecolor="white")
b.set_yticks(range(len(var))[::-1])
b.set_yticklabels(var)
b.set_xlabel("contribució a la reducció de l'error (%)")
b.set_xlim(0, 36)
for i, v in enumerate(imp):
    b.text(v + 0.8, len(var) - 1 - i, "%.1f %%" % v, va="center", fontsize=9,
           color=MUTED)
b.set_title("B. Pes de cada variable al model final", fontsize=10.5, color=INK,
            loc="left")
for s in ("top", "right"):
    b.spines[s].set_visible(False)

fig.tight_layout()
fig.savefig(os.path.join(OUT, "fig39_rf_test.png"), dpi=300,
            bbox_inches="tight", facecolor="white")
plt.close(fig)
print("fetes: fig37_rf_esquema.png, fig38_rf_mecanica.png, fig39_rf_test.png")
