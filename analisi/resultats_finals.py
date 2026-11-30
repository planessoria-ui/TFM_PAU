# -*- coding: utf-8 -*-
"""Totes les xifres dels resultats finals, a partir de les bases verificades."""
import numpy as np, pandas as pd, openpyxl
from scipy import stats

U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
XL = U + "1eebaa8b-COMPARATIVA_LAI_Hoja1_completada_1_1_2.xlsx"
V = ["03/06/2026", "30/06/2026", "22/07/2026", "13/08/2026"]
ETO = {"03/06/2026": 5.59, "30/06/2026": 6.66, "22/07/2026": 6.51, "13/08/2026": 5.98}
O = ["ES+DV", "ES", "EM", "ELL", "C"]

bio = pd.read_csv("base_biophysical_2026.csv")
etp = pd.read_csv("base_etp_diaria_2026.csv")
inp = []
IN = {"03/06/2026": ("3b5f0d54-inputs_03062026.csv", ";"),
      "30/06/2026": ("c66eacfa-inputs_30062026.csv", ";"),
      "22/07/2026": ("c10b4369-inputs_23072026.csv", ","),
      "13/08/2026": ("01f31619-inputs_12082026.csv", ",")}
for v, (f, s) in IN.items():
    d = pd.read_csv(U + f, sep=s); d.columns = [c.strip() for c in d.columns]
    d["vol"] = v; d["tree"] = d["tree"].astype(int); inp.append(d[["vol", "tree", "fc", "LAI"]])
inp = pd.concat(inp)
inp.columns = ["vol", "tree", "fc_comb", "LAI"]

# fIPAR diària per cep, del full LAI_ADAPTEX (ordre tree 1..118)
ws = openpyxl.load_workbook(U + "54096d88-LAI_ADAPTEX.xlsx", data_only=True)["Hoja1"]
fip = []
for k, v in enumerate(V):
    for i, r in enumerate(range(3, 121)):
        fip.append({"vol": v, "tree": i + 1, "fIPAR": ws.cell(r, 3 + k).value})
fip = pd.DataFrame(fip)

d = (bio[["vol", "tree", "t", "parcela", "hc", "wc_hc", "fc", "CANOPY_NDVI"]]
     .merge(inp, on=["vol", "tree"]).merge(fip, on=["vol", "tree"])
     .merge(etp[["vol", "tree", "ETa_2T", "Etp_nit", "KC_PM_nit", "Ks", "CWSI"]],
            on=["vol", "tree"]))
d = d.rename(columns={"fc": "fc_geom"})
d["Kc"] = d["ETa_2T"] / d["vol"].map(ETO)
d.to_csv("base_resultats_2026.csv", index=False)

PSI = {"03/06/2026": {"ES+DV": -4.325, "ES": -4.725, "EM": -4.650, "ELL": -4.675, "C": -5.075},
       "30/06/2026": {"ES+DV": -7.075, "ES": -7.025, "EM": -7.275, "ELL": -7.1875, "C": -7.625},
       "22/07/2026": {"ES+DV": -9.0875, "ES": -9.8625, "EM": -9.2875, "ELL": -8.275, "C": -9.850},
       "13/08/2026": {"ES+DV": -9.5857, "ES": -10.500, "EM": -11.025, "ELL": -10.425, "C": -9.600}}

def tab(col, nd=4):
    return d.pivot_table(index="t", columns="vol", values=col).loc[O, V].round(nd)

print("### mitjanes de tots els ceps per vol")
print(d.groupby("vol")[["fc_comb", "fc_geom", "hc", "wc_hc", "fIPAR", "LAI",
                        "CANOPY_NDVI", "ETa_2T", "Kc", "Etp_nit", "KC_PM_nit",
                        "Ks", "CWSI"]].mean().loc[V].round(4).to_string())
print()
for c in ["hc", "fc_comb", "fc_geom", "wc_hc", "fIPAR", "LAI", "CANOPY_NDVI",
          "ETa_2T", "Kc", "KC_PM_nit", "Ks", "CWSI"]:
    print("###", c); print(tab(c).to_string()); print()

print("### potencial de tija (bars)")
psi = pd.DataFrame(PSI).loc[O, V]
print(psi.round(3).to_string()); print()

# ---- regressions sobre les 20 mitjanes de tractament x vol
m = d.groupby(["vol", "t"])[["fc_comb", "fIPAR", "LAI", "CANOPY_NDVI", "Kc",
                             "KC_PM_nit", "Ks", "CWSI", "ETa_2T", "hc"]].mean().reset_index()
m["psi"] = [PSI[r.vol][r.t] for r in m.itertuples()]
m["fIPAR_pc"] = 100 * m["fIPAR"]
m["fc_pc"] = 100 * m["fc_comb"]

def reg(x, y, nom):
    r = stats.linregress(m[x], m[y])
    print("  %-26s y = %.5f x %+.4f   R2 = %.4f   r = %.4f   n = %d"
          % (nom, r.slope, r.intercept, r.rvalue ** 2, r.rvalue, len(m)))
    return r

print("### regressions sobre les 20 mitjanes (tractament x vol)")
reg("fc_pc", "Kc", "Kc ~ fc(%)")
reg("fIPAR_pc", "Kc", "Kc ~ fIPAR(%)")
reg("LAI", "Kc", "Kc ~ LAI")
reg("fc_pc", "fIPAR_pc", "fIPAR(%) ~ fc(%)")
reg("CANOPY_NDVI", "Kc", "Kc ~ NDVI")
reg("psi", "CWSI", "CWSI ~ psi")
print()
print("### pendents de Kc ~ fc(%) vol a vol")
for v in V:
    s = m[m.vol == v]
    r = stats.linregress(s["fc_pc"], s["Kc"])
    print("  %s  pendent %.5f  ordenada %.4f  R2 %.4f" % (v, r.slope, r.intercept, r.rvalue ** 2))
print()
print("### pendents de Kc ~ fIPAR(%) vol a vol")
for v in V:
    s = m[m.vol == v]
    r = stats.linregress(s["fIPAR_pc"], s["Kc"])
    print("  %s  pendent %.5f  ordenada %.4f  R2 %.4f" % (v, r.slope, r.intercept, r.rvalue ** 2))
print()
print("### correlacions dins de cada vol (5 tractaments)")
for v in V:
    s = m[m.vol == v]
    print("  %s  NDVI-fc %.3f  NDVI-LAI %.3f  NDVI-Kc %.3f  CWSI-fIPAR %.3f  CWSI-psi %.3f"
          % (v, s.CANOPY_NDVI.corr(s.fc_comb), s.CANOPY_NDVI.corr(s.LAI),
             s.CANOPY_NDVI.corr(s.Kc), s.CWSI.corr(s.fIPAR), s.CWSI.corr(s.psi)))
print()
print("### correlacions entre vols (4 mitjanes de vol)")
mv = m.groupby("vol")[["fc_comb", "LAI", "fIPAR", "CANOPY_NDVI", "Kc", "CWSI", "psi"]].mean().loc[V]
for c in ["fc_comb", "LAI", "fIPAR", "Kc", "CWSI", "psi"]:
    print("  NDVI vs %-10s r = %+.3f" % (c, mv.CANOPY_NDVI.corr(mv[c])))
print()
print("### densitat de paret LAI/fc i caiguda del NDVI")
den = m.groupby("t").apply(lambda s: (s.LAI / s.fc_comb).mean(), include_groups=False).loc[O]
nd0 = d[d.vol == V[0]].groupby("t")["CANOPY_NDVI"].mean().loc[O]
nd3 = d[d.vol == V[3]].groupby("t")["CANOPY_NDVI"].mean().loc[O]
cai = 100 * (nd0 - nd3) / nd0
print(pd.DataFrame({"LAI/fc": den.round(2), "NDVI inicial": nd0.round(4),
                    "NDVI final": nd3.round(4), "caiguda %": cai.round(1)}).to_string())
print("  correlacio densitat-caiguda: r = %.3f" % den.corr(cai))
