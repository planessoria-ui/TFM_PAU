# -*- coding: utf-8 -*-
"""
Base de resultats del TSEB-2T executat amb el LAI del bosc aleatori.

Ajunta, per cep i vol:
  - ET_DAILY_2T, T_DAILY_2T, E_DAILY_2T i flag_2T dels fitxers tseb_output_*_RF
  - Etp i Etp sense hores de nit dels fitxers output_etp_*_Rst400_RF
  - Kc = ETa / ETo, Ks = ETa / Etp i CWSI = 1 - Ks

L'ETo no es llegeix dels fitxers: els quatre porten 5,59, que només és la del
3 de juny. S'hi posen les quatre de la campanya.

Desa base_tseb_rf_2026.csv i escriu per pantalla la comparació amb la base
que teníem, feta amb el LAI de la relació empírica de la fIPAR.
"""
import csv
import os

import numpy as np
import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"

VOLS = [
    ("03/06/2026", 5.59, "637940d5-tseb_output_03062026_RF.xlsx",
     "4e99540b-output_etp_03062026_Rst400_RF.csv"),
    ("30/06/2026", 6.66, "4c2a67d0-tseb_output_30062026_RF.xlsx",
     "bc0b8ac0-output_etp_30062026_Rst400_RF.csv"),
    ("22/07/2026", 6.51, "e8cdfc6e-tseb_output_23072026_RF.xlsx",
     "690e0a06-output_etp_23072026_Rst400_RF.csv"),
    ("13/08/2026", 5.98, "10502b56-tseb_output_12082026_RF.xlsx",
     "f469bf05-output_etp_12082026_Rst400_RF.csv"),
]
ORD = ["C", "ELL", "EM", "ES", "ES+DV"]

vell = list(csv.DictReader(open(os.path.join(BASE, "base_etp_diaria_2026.csv"),
                                encoding="utf-8")))
TR = {int(x["tree"]): x["t"] for x in vell if x["vol"] == "03/06/2026"}
PAR = {int(x["tree"]): x["parcela"] for x in vell if x["vol"] == "03/06/2026"}

files = []
for vol, eto, f_tseb, f_etp in VOLS:
    wb = openpyxl.load_workbook(U + f_tseb, data_only=True)
    tr, en = wb["TSEB_TRANSPIRATION"], wb["TSEB_ENERGY_FLUXES"]
    CT = {tr.cell(1, c).value: c for c in range(1, tr.max_column + 1)}
    CE = {en.cell(1, c).value: c for c in range(1, en.max_column + 1)}
    d = {}
    for r in range(2, tr.max_row + 1):
        k = tr.cell(r, CT["tree"]).value
        if k is None:
            continue
        d[int(k)] = {"hour": tr.cell(r, CT["hour"]).value,
                     "ETa": tr.cell(r, CT["ET_DAILY_2T"]).value,
                     "T": tr.cell(r, CT["T_DAILY_2T"]).value,
                     "E": tr.cell(r, CT["E_DAILY_2T"]).value}
    for r in range(2, en.max_row + 1):
        k = en.cell(r, CE["tree"]).value
        if k is not None:
            d[int(k)]["flag"] = en.cell(r, CE["flag_2T"]).value
    for r in csv.reader(open(U + f_etp, encoding="utf-8-sig"), delimiter=";"):
        if len(r) > 16 and r[8].strip() and r[8] != "tree":
            k = int(float(r[8]))
            d[k]["Etp"] = float(r[9])
            d[k]["Etp_nit"] = float(r[10])
    for k, x in sorted(d.items()):
        files.append({"vol": vol, "tree": k, "t": TR[k], "parcela": PAR[k],
                      "hour": x["hour"], "ETo": eto, "ETa_2T": x["ETa"],
                      "T_2T": x["T"], "E_2T": x["E"], "flag_2T": x["flag"],
                      "Etp": x["Etp"], "Etp_nit": x["Etp_nit"],
                      "Kc": x["ETa"] / eto, "Ks": x["ETa"] / x["Etp_nit"],
                      "CWSI": 1 - x["ETa"] / x["Etp_nit"]})

with open(os.path.join(BASE, "base_tseb_rf_2026.csv"), "w", newline="",
          encoding="utf-8") as fh:
    w = csv.DictWriter(fh, fieldnames=list(files[0]))
    w.writeheader()
    w.writerows(files)
print("base_tseb_rf_2026.csv: %d files" % len(files))


def mitj(vol, t, camp, base=None):
    if base is None:
        return np.mean([x[camp] for x in files if x["vol"] == vol and x["t"] == t])
    return np.mean([float(x[camp]) for x in base
                    if x["vol"] == vol and x["t"] == t])


ET = ["03/06", "30/06", "23/07", "12/08"]
for camp, cvell in (("ETa_2T", "ETa_2T"), ("Kc", None), ("Ks", "Ks")):
    print("\n%s   vell -> nou" % camp)
    for t in ORD:
        li = []
        for (vol, eto, _, _), e in zip(VOLS, ET):
            n = mitj(vol, t, camp)
            if camp == "Kc":
                v = mitj(vol, t, "ETa_2T", vell) / eto
            else:
                v = mitj(vol, t, cvell, vell)
            li.append("%5.3f->%5.3f" % (v, n))
        print("   %-6s %s" % (t, "  ".join(li)))
