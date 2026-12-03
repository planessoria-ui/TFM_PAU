# -*- coding: utf-8 -*-
"""
Omple les files de ZV, CV i vols de DATASET_RAIMAT amb els paràmetres
estructurals i espectrals del processat del vol del 3 de juny de 2026.

L'alçada del dosser no surt del fitxer de biophysical_traits sinó del full
hc_max_tots_els_vols, com la resta de l'anàlisi.
"""
import csv
import os

import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
F_DS = U + "cbf4ede7-DATASET_RAIMAT_1_1_1_2_1_2_1_1_1_1_1_1_1_1_1_1_1_1_1_1.xlsx"
F_HC = U + "1c6d9476-hc_max_tots_els_vols_2.xlsx"
F_BT = (U + "032ef825-biophysical_traits_YIELD4CAST2026_covercrop_"
            "ZV_CV_12082026_v2_complet_2.csv")
OUT = os.path.join(BASE, "DATASET_RAIMAT_omplert.xlsx")

DATA = "2026-08-13"
# les mesures de ZV i CV del 13 d'agost es corresponen amb el vol del 12:
# és la columna de hc_max que millor s'hi ajusta per tots tres criteris
# (correlació 0,719, biaix +0,090 m i error quadràtic mitjà 0,302 m)
COL_HC_MAX = 5          # hc_max_12082026

# columna del full -> camp del fitxer de biophysical_traits
# wc_hc i hc_wc no es copien: es recalculen com wc / hc_max
MAPA = {"fc": "fc",
        "NDVI_mean": "CANOPY_NDVI",
        "NDVI_sd": "CANOPY_NDVI_std",
        "MTVI2_mean": "CANOPY_MTVI",
        "MTVI2_sd": "CANOPY_MTVI_std",
        "SAVI_mean": "CANOPY_SAVI",
        "SAVI_sd": "CANOPY_SAVI_std"}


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


# ------------------------------------------------------------- hc_max
hw = openpyxl.load_workbook(F_HC, data_only=True)["Hoja1"]
HC = {}
for i in range(2, hw.max_row + 1):
    t = hw.cell(i, 1).value
    if t is None:
        continue
    HC[int(t)] = hw.cell(i, COL_HC_MAX).value
print("hc_max: %d ceps, de l'arbre %d al %d" % (len(HC), min(HC), max(HC)))

# ------------------------------------------------- biophysical traits
def llegeix_csv(ruta):
    """Alguns fitxers surten en UTF-8 i altres en la codificació de Windows."""
    for enc in ("utf-8-sig", "cp1252"):
        try:
            with open(ruta, encoding=enc) as fh:
                return [x for x in csv.DictReader(fh, delimiter=";")
                        if x.get("tree")], enc
        except UnicodeDecodeError:
            continue
    raise SystemExit("no s'ha pogut llegir " + ruta)


bt, enc = llegeix_csv(F_BT)
print("biophysical_traits: %d ceps (codificació %s)" % (len(bt), enc))

# ------------------------------------------------------------ dataset
wb = openpyxl.load_workbook(F_DS)
ws = wb["Hoja1"]
CAPS = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
for k in MAPA:
    if k not in CAPS:
        raise KeyError("falta la columna " + k)
C_HC = CAPS["hc"]

files = [r for r in range(2, ws.max_row + 1)
         if ws.cell(r, CAPS["assaig"]).value != "ADAPTEX"
         and str(ws.cell(r, CAPS["date"]).value).startswith(DATA)]
print("files de ZV, CV i vols del %s: %d" % (DATA, len(files)))

if len(files) != len(bt):
    raise SystemExit("el nombre de files no coincideix amb el de ceps")

# comprovació: l'identificador de grup del full ha de coincidir amb el Nom
for r, x in zip(files, bt):
    fid = str(ws.cell(r, CAPS["FID"]).value).strip()
    if fid != x["Nom"].strip():
        raise SystemExit("desquadrament a la fila %d: FID %s contra Nom %s"
                         % (r, fid, x["Nom"]))
print("comprovació d'ordre: els 208 identificadors de grup coincideixen")

n_hc = n_falta = n_wc = 0
sense_hc = []
for r, x in zip(files, bt):
    for col, camp in MAPA.items():
        v = num(x.get(camp))
        if v is not None:
            ws.cell(r, CAPS[col], v)
        else:
            n_falta += 1
    # els dos fitxers numeren els mateixos 208 ceps de manera diferent: el
    # de biophysical_traits se salta el 107 i arriba al 209, i el de hc_max
    # va de l'1 al 208 sense salts, de manera que per damunt del 107 el seu
    # identificador va un enrere. Comprovat contra el nom de la zona dels
    # 208 ceps, que amb aquesta correspondència coincideix en tots.
    t = int(x["tree"])
    k = t if t <= 106 else t - 1
    h = HC.get(k)
    if h is not None:
        h = float(h)
        ws.cell(r, C_HC, h)
        n_hc += 1
        # la relació amplada/alçada es refà amb aquesta mateixa alçada i no
        # es copia la del fitxer de biophysical_traits, que la calcula amb
        # una alçada diferent
        wc = num(x.get("wc"))
        if wc is not None and h > 0:
            ws.cell(r, CAPS["wc_hc"], wc / h)
            ws.cell(r, CAPS["hc_wc"], wc / h)
            n_wc += 1
    else:
        sense_hc.append(t)

wb.save(OUT)
print("hc assignada des de hc_max: %d ceps" % n_hc)
print("wc_hc i hc_wc recalculades com wc / hc_max: %d ceps" % n_wc)
if sense_hc:
    print("ceps sense hc_max:", sense_hc)
if n_falta:
    print("valors buits al biophysical_traits:", n_falta)
print("\nDesat:", OUT)
