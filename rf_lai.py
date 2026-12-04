# -*- coding: utf-8 -*-
"""
Estimacio del LAI de cada cep i data amb un bosc aleatori (Random Forest).

Es la mateixa configuracio que RF_vpau_final.py, amb les rutes canviades i
amb algunes sortides mes per poder-les portar a la memoria: importancia de
les variables, error per data i error per tractament.

    entrades: fc, hc_med, hc, SAVI_mean, hc_wc
    sortida:  LAI (el que surt de la fIPAR diaria del model d'Oyarzun)
"""
import os

import joblib
import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import r2_score
from sklearn.model_selection import (GroupKFold, KFold, cross_val_predict,
                                     train_test_split)

BASE = os.path.dirname(os.path.abspath(__file__))
U = "/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
F_TRAIN = U + "0d73fedb-DATASET_RAIMAT_entrenament.xlsx"
F_PRED = U + "9dfa84fc-DATASET_RAIMAT_prediccio.xlsx"

var_model = ["fc", "hc_med", "hc", "SAVI_mean", "hc_wc"]
target_variable = "LAI"

N_ESTIMATORS = 100
TEST_SIZE = 0.20
RANDOM_STATE = 42
K_FOLDS = 5


def validation_stats(pred, value):
    pred, value = np.asarray(pred), np.asarray(value)
    diff = pred - value
    rmse = np.sqrt(np.mean(diff ** 2))
    return dict(r2=r2_score(value, pred), rmse=rmse, rrmse=rmse / np.mean(value),
                bias=np.mean(diff), n=len(value))


def new_model():
    return RandomForestRegressor(n_estimators=N_ESTIMATORS,
                                 random_state=RANDOM_STATE)


training = pd.read_excel(F_TRAIN)
data = training.dropna(subset=var_model + [target_variable]).reset_index(drop=True)
X, y = data[var_model], data[target_variable]
print("Ceps amb LAI mesurat: %d" % len(data))
print("LAI mesurat: mitjana %.3f, de %.3f a %.3f"
      % (y.mean(), y.min(), y.max()))
print("Dates:", ", ".join("%s (%d)" % (k, v) for k, v in
                          data["date"].astype(str).str[:10].value_counts()
                          .sort_index().items()))

X_tv, X_test, y_tv, y_test = train_test_split(X, y, test_size=TEST_SIZE,
                                              random_state=RANDOM_STATE)

r2s, rmses = [], []
for tr, va in KFold(n_splits=K_FOLDS, shuffle=True,
                    random_state=RANDOM_STATE).split(X_tv):
    m = new_model().fit(X_tv.iloc[tr], y_tv.iloc[tr])
    s = validation_stats(m.predict(X_tv.iloc[va]), y_tv.iloc[va])
    r2s.append(s["r2"])
    rmses.append(s["rmse"])
print("\n[2] VALIDACIO CREUADA (%d parts, %d ceps)" % (K_FOLDS, len(X_tv)))
print("    R2 per part:  ", " ".join("%.2f" % r for r in r2s))
print("    R2   = %.3f +- %.3f" % (np.mean(r2s), np.std(r2s)))
print("    RMSE = %.3f +- %.3f" % (np.mean(rmses), np.std(rmses)))

rf_tv = new_model().fit(X_tv, y_tv)
pred_test = rf_tv.predict(X_test)
st = validation_stats(pred_test, y_test)
print("\n[3] TEST (%d ceps no vistos)" % st["n"])
print("    R2 = %.3f | RMSE = %.3f | RRMSE = %.1f %% | biaix = %+.3f"
      % (st["r2"], st["rmse"], st["rrmse"] * 100, st["bias"]))

groups = data["date"].astype(str)
p = cross_val_predict(new_model(), X, y,
                      cv=GroupKFold(n_splits=groups.nunique()), groups=groups)
sl = validation_stats(p, y)
print("\n[4] VOL NOU (deixant fora 1 de %d dates cada vegada)" % groups.nunique())
print("    R2 = %.3f | RMSE = %.3f | RRMSE = %.1f %%"
      % (sl["r2"], sl["rmse"], sl["rrmse"] * 100))
for d in sorted(groups.unique()):
    m = groups == d
    print("      %s  n=%3d  RMSE %.3f  biaix %+.3f"
          % (d[:10], m.sum(), np.sqrt(np.mean((p[m] - y[m]) ** 2)),
             np.mean(p[m] - y[m])))

rf = new_model().fit(X, y)
joblib.dump(rf, os.path.join(BASE, "rf_LAI.pkl"))
print("\n[5] Model final: %d arbres, %d ceps" % (N_ESTIMATORS, len(X)))
imp = sorted(zip(var_model, rf.feature_importances_), key=lambda t: -t[1])
for k, v in imp:
    print("      %-10s %5.1f %%" % (k, 100 * v))
prof = [t.get_depth() for t in rf.estimators_]
fulles = [t.get_n_leaves() for t in rf.estimators_]
print("      profunditat dels arbres: de %d a %d (mitjana %.1f)"
      % (min(prof), max(prof), np.mean(prof)))
print("      fulles per arbre: de %d a %d (mitjana %.0f)"
      % (min(fulles), max(fulles), np.mean(fulles)))

grid = pd.read_excel(F_PRED)
ok = grid[var_model].notna().all(axis=1)
grid["LAI"] = np.nan
grid.loc[ok, "LAI"] = rf.predict(grid.loc[ok, var_model])
grid.to_excel(os.path.join(BASE, "DATASET_RAIMAT_prediccio_final.xlsx"),
              index=False)
print("\n[6] LAI predit en %d files (%d sense dades)" % (ok.sum(), (~ok).sum()))
for d, g in grid[ok].groupby(grid["date"].astype(str).str[:10]):
    print("      %s  n=%3d  LAI %.2f (de %.2f a %.2f)"
          % (d, len(g), g["LAI"].mean(), g["LAI"].min(), g["LAI"].max()))

out = data.loc[X_test.index].copy()
out["LAI_predit"] = pred_test
out.to_excel(os.path.join(BASE, "validacio_test_punts.xlsx"), index=False)
np.save(os.path.join(BASE, "rf_test.npy"),
        np.vstack([y_test.to_numpy(), pred_test]))
