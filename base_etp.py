# -*- coding: utf-8 -*-
"""
Consolida els quatre fitxers d'ETp en dues bases: una d'horària (118 ceps x
24 h x 4 vols) i una de diària per cep, amb el tractament i la parcel·la, i
amb les columnes del fitxer al costat de les recalculades.
"""
import os
import numpy as np
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
F = {"03/06/2026": "d3153efd-output_etp_03062026_rst300_Rst400_rellenado_1_1.csv",
     "30/06/2026": "06781d19-output_etp_30062026_Rst400_rellenado_1_1.csv",
     "22/07/2026": "bd279f23-output_etp_23072026_Rst400_rellenado_1_1.csv",
     "13/08/2026": "c85098cc-output_etp_12082026_Rst400_rellenado_1_1.csv"}
VOLS = list(F)
ORDRE = ["ES+DV", "ES", "EM", "ELL", "C"]
DIA = (5, 20)          # finestra de dia que s'aplica a l'ETp

hor, dia = [], []
for v, f in F.items():
    d = pd.read_csv(U + f, sep=";")
    h = d.iloc[:, [1, 3, 4, 5, 6]].copy()
    h.columns = ["tree", "hour", "ETp_h", "ET_SW_h", "T_SW_h"]
    h["vol"] = v
    g = d.iloc[:118, [8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19]].copy()
    g.columns = ["tree", "Etp", "Etp_nit", "Etp_SW", "T_SW", "Eto",
                 "KC_PM", "KC_SW", "KC_PM_nit", "ETa_2T", "CWSI", "Ks"]
    g["tree"] = g["tree"].astype(int)
    g["vol"] = v
    hor.append(h)
    dia.append(g)

H = pd.concat(hor, ignore_index=True)
D = pd.concat(dia, ignore_index=True)

# recàlcul a partir de les hores
suma = (H[(H.hour >= DIA[0]) & (H.hour <= DIA[1])]
        .groupby(["vol", "tree"])["ETp_h"].sum().rename("Etp_nit_calc"))
D = D.merge(suma, on=["vol", "tree"])
D["KC_PM_nit_calc"] = D["Etp_nit_calc"] / D["Eto"]
D["Ks_calc"] = D["ETa_2T"] / D["Etp_nit_calc"]
D["CWSI_calc"] = 1 - D["Ks_calc"]

b = pd.read_csv(os.path.join(BASE, "base_biophysical_2026.csv"))
D = D.merge(b[["vol", "tree", "t", "parcela"]], on=["vol", "tree"])
H = H.merge(b[["vol", "tree", "t", "parcela"]], on=["vol", "tree"])

H.to_csv(os.path.join(BASE, "base_etp_horaria_2026.csv"), index=False)
D.to_csv(os.path.join(BASE, "base_etp_diaria_2026.csv"), index=False)

print("horària: %d files | diària: %d files" % (len(H), len(D)))
print()
for nom, col in [("ETp sense hores de nit (mm/d)", "Etp_nit"),
                 ("Kc potencial PM sense nit", "KC_PM_nit"),
                 ("ETa TSEB-2T (mm/d)", "ETa_2T"),
                 ("Ks", "Ks"), ("CWSI", "CWSI")]:
    print(nom)
    print(D.pivot_table(index="t", columns="vol", values=col)
           .loc[ORDRE, VOLS].round(4).to_string())
    print()
print("Recalculat (sense el sostre del 13/08 i amb el mateix denominador):")
for nom, col in [("Ks_calc", "Ks_calc"), ("CWSI_calc", "CWSI_calc")]:
    print(nom)
    print(D.pivot_table(index="t", columns="vol", values=col)
           .loc[ORDRE, VOLS].round(4).to_string())
    print()
