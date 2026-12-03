# -*- coding: utf-8 -*-
"""
Corregeix les màscares saturades de ZV i CV al fitxer DATASET_RAIMAT.

Quan la màscara de dosser ocupa gairebé tota la cel·la del marc de plantació
(fracció de coberta geomètrica per damunt de 0,8) el valor no és real. Al vol
del 13 d'agost aquestes files ja venien corregides al fitxer d'origen; al del
20 de juliol, no. Aquí s'hi aplica el mateix criteri:

  - fracció de coberta: s'estima a partir del mateix cep al 13 d'agost,
    escalada per la raó entre les dues dates als ceps sense saturar.
  - amplada de copa: es refà a partir de la fracció de coberta corregida,
    perquè al fitxer encara surt de l'àrea saturada, també al 13 d'agost.
  - relació amplada/alçada: es recalcula amb l'alçada de hc_max.
"""
import csv
import os

import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill

BASE = os.path.dirname(os.path.abspath(__file__))
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
F_DS = os.path.join(BASE, "DATASET_RAIMAT_omplert.xlsx")
F_HC = U + "1c6d9476-hc_max_tots_els_vols_2.xlsx"
OUT = os.path.join(BASE, "DATASET_RAIMAT_omplert.xlsx")
LOG = os.path.join(BASE, "correccions_fc_saturades.csv")

MARC = 4.25
LLINDAR = 0.8
BT = {"2026-06-03": ("9af3f52a-biophysical_traits_YIELD4CAST2026_covercrop_"
                     "ZV_CV_03062026_1_2.csv", 2),
      "2026-06-29": ("82da2612-biophysical_traits_YIELD4CAST2026_covercrop_"
                     "ZV_CV_29062026_v2_complet_2.csv", 3),
      "2026-07-20": ("4cf1945f-biophysical_traits_YIELD4CAST2026_covercrop_"
                     "ZV_CV_20072026_v2_complet_2.csv", 4),
      "2026-08-13": ("032ef825-biophysical_traits_YIELD4CAST2026_covercrop_"
                     "ZV_CV_12082026_v2_complet_2.csv", 5)}


def num(s):
    if s is None:
        return None
    s = str(s).strip()
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def obre(p):
    for enc in ("utf-8-sig", "cp1252"):
        try:
            with open(U + p, encoding=enc) as fh:
                return [x for x in csv.DictReader(fh, delimiter=";")
                        if x.get("tree")]
        except UnicodeDecodeError:
            continue
    raise SystemExit("no s'ha pogut llegir " + p)


# --------------------------------------------------------------- dades
dades = {}
for data, (fitxer, _) in BT.items():
    for x in obre(fitxer):
        t = int(x["tree"])
        ca = num(x["CANOPY_AREA"])
        dades[(data, t)] = {"nom": x["Nom"], "fc": num(x["fc"]),
                            "geo": ca / MARC if ca is not None else None}

hw = openpyxl.load_workbook(F_HC, data_only=True)["Hoja1"]
HC = {int(hw.cell(i, 1).value): [hw.cell(i, c).value for c in range(2, 6)]
      for i in range(2, hw.max_row + 1) if hw.cell(i, 1).value is not None}
COL = {d: c for d, (_, c) in BT.items()}

arbres = sorted({t for _, t in dades})
sat = {d: {t for t in arbres
           if dades.get((d, t), {}).get("geo") is not None
           and dades[(d, t)]["geo"] >= LLINDAR} for d in BT}
net = [t for t in arbres if not any(t in sat[d] for d in BT)]
print("ceps: %d | sense cap màscara saturada: %d" % (len(arbres), len(net)))
for d in BT:
    print("   %s  saturades: %2d" % (d, len(sat[d])))

raons = [dades[("2026-07-20", t)]["fc"] / dades[("2026-08-13", t)]["fc"]
         for t in net
         if dades[("2026-08-13", t)]["fc"]]
K = float(np.median(raons))
print("\nraó 20/07 vs 13/08 als ceps nets: mediana %.4f (n=%d)" % (K, len(raons)))

# fracció de coberta corregida de cada cep i data
fc_bo = {}
for d in BT:
    for t in arbres:
        f = dades[(d, t)]["fc"]
        if t in sat[d] and d == "2026-07-20":
            ref = dades[("2026-08-13", t)]["fc"]
            f = ref * K if ref is not None else f
        fc_bo[(d, t)] = f

# --------------------------------------------------------------- full
wb = openpyxl.load_workbook(F_DS)
ws = wb["Hoja1"]
C = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
GROC = PatternFill("solid", fgColor="FFF2CC")
NEG = Font(bold=True)

# les files de ZV i CV segueixen, dins de cada data, l'ordre del fitxer
ordre = {d: [int(x["tree"]) for x in obre(f)] for d, (f, _) in BT.items()}
registre = []
for d in BT:
    files = [r for r in range(2, ws.max_row + 1)
             if ws.cell(r, C["assaig"]).value not in (None, "ADAPTEX")
             and str(ws.cell(r, C["date"]).value).startswith(d)]
    if len(files) != len(ordre[d]):
        raise SystemExit("files que no quadren a " + d)
    for r, t in zip(files, ordre[d]):
        if t not in sat[d]:
            continue
        k = t if t <= 106 else t - 1
        hc = HC[k][COL[d] - 2]
        f_nou = fc_bo[(d, t)]
        a = f_nou * MARC
        wc = 2 * np.sqrt(a / np.pi)
        rel = wc / hc if hc else None
        registre.append({"data": d, "tree": t, "zona": dades[(d, t)]["nom"],
                         "fc_abans": round(ws.cell(r, C["fc"]).value, 6),
                         "fc_despres": round(f_nou, 6),
                         "fc_geometrica": round(dades[(d, t)]["geo"], 6),
                         "wc_hc_abans": round(ws.cell(r, C["wc_hc"]).value, 6),
                         "wc_hc_despres": round(rel, 6),
                         "wc_despres": round(wc, 4), "hc_max": round(hc, 4)})
        for col, v in (("fc", f_nou), ("wc_hc", rel), ("hc_wc", rel)):
            cl = ws.cell(r, C[col], v)
            cl.fill = GROC

wb.save(OUT)
with open(LOG, "w", newline="", encoding="utf-8") as fh:
    w = csv.DictWriter(fh, fieldnames=list(registre[0]))
    w.writeheader()
    w.writerows(registre)

print("\nfiles corregides: %d" % len(registre))
import collections
for d, nn in sorted(collections.Counter(x["data"] for x in registre).items()):
    print("   %s  %d" % (d, nn))
print("\nDesat:", OUT)
print("Registre:", LOG)
