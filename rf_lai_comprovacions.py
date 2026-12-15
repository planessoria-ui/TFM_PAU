# -*- coding: utf-8 -*-
"""
Comprovació dels números del document «Model Random Forest de LAI: funcionament,
partició de les dades i validació».

Es tornen a calcular, amb les mateixes dades i la mateixa configuració:

  1. les cinc parts de la validació creuada i el MAE de les tres avaluacions
  2. l'error segons el nombre d'arbres
  3. la comparació de quatre estratègies de partició amb trenta llavors
  4. la cerca en graella de 108 combinacions de paràmetres
  5. la validació deixant fora una data i deixant fora una campanya
"""
import os
import sys

import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import r2_score
from sklearn.model_selection import (GridSearchCV, GroupKFold, KFold,
                                     cross_val_predict, train_test_split)

U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
V = ["fc", "hc_med", "hc", "SAVI_mean", "hc_wc"]
T = "LAI"

d = pd.read_excel(U + "0d73fedb-DATASET_RAIMAT_entrenament.xlsx")
d = d.dropna(subset=V + [T]).reset_index(drop=True)
X, y = d[V], d[T]
print("ceps: %d | LAI %.2f ± %.2f (de %.2f a %.2f)"
      % (len(d), y.mean(), y.std(), y.min(), y.max()))


def stats(p, v):
    p, v = np.asarray(p), np.asarray(v)
    e = p - v
    rmse = float(np.sqrt(np.mean(e ** 2)))
    return (r2_score(v, p), rmse, float(np.mean(abs(e))), rmse / np.mean(v),
            float(np.mean(e)))


def M(n=100, seed=42):
    return RandomForestRegressor(n_estimators=n, random_state=seed)


# ------------------------------------------------- 1. parts i MAE
print("\n1. VALIDACIO CREUADA, PART A PART")
Xtv, Xte, ytv, yte = train_test_split(X, y, test_size=0.2, random_state=42)
r2s, rmses, maes = [], [], []
for i, (tr, va) in enumerate(KFold(5, shuffle=True, random_state=42).split(Xtv), 1):
    s = stats(M().fit(Xtv.iloc[tr], ytv.iloc[tr]).predict(Xtv.iloc[va]), ytv.iloc[va])
    r2s.append(s[0]); rmses.append(s[1]); maes.append(s[2])
    print("   part %d  n=%2d  R2 %.2f  RMSE %.3f  MAE %.3f"
          % (i, len(va), s[0], s[1], s[2]))
print("   mitjana  R2 %.2f ± %.2f  RMSE %.3f ± %.3f  MAE %.3f ± %.3f  RRMSE %.1f %%"
      % (np.mean(r2s), np.std(r2s), np.mean(rmses), np.std(rmses),
         np.mean(maes), np.std(maes), 100 * np.mean(rmses) / y.mean()))
s = stats(M().fit(Xtv, ytv).predict(Xte), yte)
print("   test     R2 %.2f  RMSE %.3f  MAE %.3f  RRMSE %.1f %%  biaix %+.2f"
      % (s[0], s[1], s[2], 100 * s[3], s[4]))

# ------------------------------------------------- 2. nombre d'arbres
print("\n2. NOMBRE D'ARBRES (5 parts, 5 repeticions, 379 ceps)")
for n in (1, 5, 10, 25, 50, 100, 200, 500):
    rr, mm = [], []
    for sd in range(5):
        p = cross_val_predict(M(n), X, y, cv=KFold(5, shuffle=True, random_state=sd))
        a = stats(p, y)
        rr.append(a[0]); mm.append(a[1])
    print("   %3d arbres  R2 %+.2f  RMSE %.3f  desv. R2 %.2f"
          % (n, np.mean(rr), np.mean(mm), np.std(rr)))

# ------------------------------------------------- 3. estratègies
print("\n3. ESTRATEGIES DE PARTICIO, 30 LLAVORS (0 a 29)")


def estrategia(nom, sd):
    if nom == "70/30":
        a, b, c, e = train_test_split(X, y, test_size=0.30, random_state=sd)
        return stats(M().fit(a, c).predict(b), e)
    if nom == "80/20":
        a, b, c, e = train_test_split(X, y, test_size=0.20, random_state=sd)
        return stats(M().fit(a, c).predict(b), e)
    if nom in ("70/20/10 val", "70/20/10 test"):
        a, rest, c, resty = train_test_split(X, y, test_size=0.30, random_state=sd)
        va, te, vay, tey = train_test_split(rest, resty, test_size=1 / 3,
                                            random_state=sd)
        m = M().fit(a, c)
        return stats(m.predict(va if nom.endswith("val") else te),
                     vay if nom.endswith("val") else tey)
    if nom == "80/20 + VC":
        a, _, c, _ = train_test_split(X, y, test_size=0.20, random_state=sd)
        r = [stats(M().fit(a.iloc[t], c.iloc[t]).predict(a.iloc[v]), c.iloc[v])
             for t, v in KFold(5, shuffle=True, random_state=sd).split(a)]
        return tuple(np.mean([x[i] for x in r]) for i in range(5))
    raise ValueError(nom)


for nom in ("70/30", "80/20", "70/20/10 val", "70/20/10 test", "80/20 + VC"):
    r = np.array([estrategia(nom, sd) for sd in range(30)])
    print("   %-14s R2 %.2f ± %.2f (%.2f a %.2f)   RMSE %.3f ± %.3f "
          "(%.3f a %.3f)   MAE %.3f"
          % (nom, r[:, 0].mean(), r[:, 0].std(ddof=1), r[:, 0].min(),
             r[:, 0].max(), r[:, 1].mean(), r[:, 1].std(ddof=1), r[:, 1].min(),
             r[:, 1].max(), r[:, 2].mean()))

# ------------------------------------------------- 4. cerca en graella
print("\n4. CERCA EN GRAELLA (108 combinacions, 5 parts, 303 ceps)")
graella = {"n_estimators": [50, 100, 300], "max_depth": [None, 10, 5],
           "min_samples_leaf": [1, 3, 5, 10], "max_features": [1.0, 0.6, 0.4]}
g = GridSearchCV(RandomForestRegressor(random_state=42), graella, cv=5,
                 scoring="neg_root_mean_squared_error", n_jobs=-1)
g.fit(Xtv, ytv)
res = pd.DataFrame(g.cv_results_).sort_values("rank_test_score")
print("   millor:", {k: v for k, v in g.best_params_.items()})
print("   RMSE de validacio  millor %.3f ± %.3f"
      % (-res.iloc[0].mean_test_score, res.iloc[0].std_test_score))
defecte = res[(res.param_n_estimators == 100) & (res.param_max_depth.isna()) &
              (res.param_min_samples_leaf == 1) & (res.param_max_features == 1.0)]
print("   RMSE de validacio  per defecte %.3f ± %.3f"
      % (-defecte.iloc[0].mean_test_score, defecte.iloc[0].std_test_score))
print("   vuit millors: de %.3f a %.3f"
      % (-res.iloc[0].mean_test_score, -res.iloc[7].mean_test_score))
s = stats(g.best_estimator_.fit(Xtv, ytv).predict(Xte), yte)
print("   la millor combinacio al test:  R2 %.2f  RMSE %.3f" % (s[0], s[1]))

# ------------------------------------------------- 5. data i campanya
print("\n5. DEIXANT FORA UNA DATA I UNA CAMPANYA")
dates = d["date"].astype(str).str[:10]
p = cross_val_predict(M(), X, y, cv=GroupKFold(n_splits=dates.nunique()),
                      groups=dates)
a = stats(p, y)
print("   per data (7 grups)   R2 %.2f  RMSE %.3f  MAE %.3f" % (a[0], a[1], a[2]))
for dt in sorted(dates.unique()):
    m = (dates == dt).values
    print("      %s  n=%2d  RMSE %.3f  mesurat %.2f  predit %.2f  biaix %+.2f"
          % (dt, m.sum(), np.sqrt(np.mean((p[m] - y[m]) ** 2)), y[m].mean(),
             p[m].mean(), np.mean(p[m] - y[m])))
camp = dates.replace({"2026-06-03": "A", "2026-06-29": "B", "2026-06-30": "B",
                      "2026-07-20": "C", "2026-07-23": "C", "2026-08-12": "D",
                      "2026-08-13": "D"})
p2 = cross_val_predict(M(), X, y, cv=GroupKFold(n_splits=4), groups=camp)
a = stats(p2, y)
print("   per campanya (4)     R2 %.2f  RMSE %.3f  MAE %.3f" % (a[0], a[1], a[2]))

# ------------------------------------------------- 6. mida dels arbres
print("\n6. MIDA DELS ARBRES")
for nom, Xf, yf in (("model de 303 ceps", Xtv, ytv), ("model final de 379", X, y)):
    rf = M().fit(Xf, yf)
    pr = [t.get_depth() for t in rf.estimators_]
    fu = [t.get_n_leaves() for t in rf.estimators_]
    print("   %-20s nivells de %d a %d  fulles de %d a %d (mitjana %.0f)"
          % (nom, min(pr), max(pr), min(fu), max(fu), np.mean(fu)))
