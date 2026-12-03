# -*- coding: utf-8 -*-
"""
Omple la columna hc_med (alçada mitjana del dosser) de DATASET_RAIMAT als
blocs que la tenien en blanc: ADAPTEX del 12 d'agost i els quatre vols de
zones de vigor, visió per computador i vols de dron.

L'alçada mitjana és la mitjana de l'alçada dels píxels de dosser dins del
polígon del cep. Del processat de biophysical_traits en surten dues columnes
que la contenen:

    CANOPY_VOLUME = suma de les alçades dels píxels de dosser x àrea de píxel
    CANOPY_AREA   = nombre de píxels de dosser x àrea de píxel

de manera que CANOPY_VOLUME / CANOPY_AREA és la mitjana de les alçades, en
metres. És el mateix que fVolc / fc, perquè totes dues es divideixen pel marc
de plantació.

Els tres vols d'ADAPTEX que ja tenien hc_med no es toquen.
"""
import csv
import os

import numpy as np
import openpyxl
from openpyxl.styles import PatternFill

BASE = os.path.dirname(os.path.abspath(__file__))
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
F_DS = U + "4715bce2-DATASET_RAIMAT_1_1_1_2_1_2_1_1_1_1_1_1_1_1_1_1_1_1_1_1.xlsx"
OUT = os.path.join(BASE, "DATASET_RAIMAT_hc_med.xlsx")
LOG = os.path.join(BASE, "hc_med_calculat.csv")

# data del full -> (fitxer de biophysical_traits, blocs als quals s'aplica)
ZV = {
    "2026-06-03": "9af3f52a-biophysical_traits_YIELD4CAST2026_covercrop_"
                  "ZV_CV_03062026_1_2.csv",
    "2026-06-29": "82da2612-biophysical_traits_YIELD4CAST2026_covercrop_"
                  "ZV_CV_29062026_v2_complet_2.csv",
    "2026-07-20": "4cf1945f-biophysical_traits_YIELD4CAST2026_covercrop_"
                  "ZV_CV_20072026_v2_complet_2.csv",
    "2026-08-13": "032ef825-biophysical_traits_YIELD4CAST2026_covercrop_"
                  "ZV_CV_12082026_v2_complet_2.csv",
}
AD = {"2026-08-12": "272820cb-biophysical_traits_YIELD4CAST2026_covercrop_"
                    "P25_12082026.csv"}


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


def load(f):
    for enc in ("utf-8-sig", "cp1252"):
        try:
            with open(U + f, encoding=enc) as fh:
                return [x for x in csv.DictReader(fh, delimiter=";")
                        if x.get("tree")]
        except UnicodeDecodeError:
            continue
    raise SystemExit("no s'ha pogut llegir " + f)


wb = openpyxl.load_workbook(F_DS)
ws = wb["Hoja1"]
C = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
GROC = PatternFill("solid", fgColor="FFF2CC")
registre = []


def omple(data, fitxer, adaptex):
    rows = load(fitxer)
    files = [r for r in range(2, ws.max_row + 1)
             if (ws.cell(r, C["assaig"]).value == "ADAPTEX") == adaptex
             and str(ws.cell(r, C["date"]).value).startswith(data)]
    if len(files) != len(rows):
        raise SystemExit("files que no quadren a %s: %d contra %d"
                         % (data, len(files), len(rows)))
    for r, x in zip(files, rows):
        fid = str(ws.cell(r, C["FID"]).value).strip()
        if fid != x["Nom"].strip():
            raise SystemExit("desquadrament a la fila %d: %s contra %s"
                             % (r, fid, x["Nom"]))
        if ws.cell(r, C["hc_med"]).value is not None:
            continue
        v, a = num(x.get("CANOPY_VOLUME")), num(x.get("CANOPY_AREA"))
        if not v or not a:
            registre.append({"data": data, "tree": x["tree"], "zona": fid,
                             "hc_med": "", "hc_max": ws.cell(r, C["hc"]).value,
                             "nota": "sense volum o area de dosser"})
            continue
        h = v / a
        ws.cell(r, C["hc_med"], h).fill = GROC
        registre.append({"data": data, "tree": x["tree"], "zona": fid,
                         "hc_med": round(h, 6),
                         "hc_max": ws.cell(r, C["hc"]).value, "nota": ""})


for d, f in ZV.items():
    omple(d, f, adaptex=False)
for d, f in AD.items():
    omple(d, f, adaptex=True)

wb.save(OUT)
with open(LOG, "w", newline="", encoding="utf-8") as fh:
    w = csv.DictWriter(fh, fieldnames=list(registre[0]))
    w.writeheader()
    w.writerows(registre)

print("files omplertes: %d (%d sense dada)"
      % (sum(1 for x in registre if x["hc_med"] != ""),
         sum(1 for x in registre if x["hc_med"] == "")))
for d in list(ZV) + list(AD):
    v = [x["hc_med"] for x in registre if x["data"] == d and x["hc_med"] != ""]
    hm = [x["hc_max"] for x in registre if x["data"] == d and x["hc_med"] != ""]
    print("   %s  n=%3d  hc_med %.3f m (de %.3f a %.3f)  hc_max %.3f  "
          "hc_med/hc_max %.3f"
          % (d, len(v), np.mean(v), min(v), max(v), np.mean(hm),
             np.mean(v) / np.mean(hm)))
print("\nDesat:", OUT)
print("Registre:", LOG)
