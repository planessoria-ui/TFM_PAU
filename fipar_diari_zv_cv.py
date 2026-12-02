# -*- coding: utf-8 -*-
"""
fIPAR diària dels ceps de ZV i CV, amb el mateix procediment que es va fer
servir per a les vint parcel·les de l'assaig ADAPTEX.

Per a cada cep amb lectura de ceptòmetre es busca la porositat al migdia que
fa que la fIPAR horària del model d'Oyarzún a l'hora de mesura coincideixi
amb la mesurada, i se'n llegeix la fIPAR diària corresponent.
"""
import math
import os

import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

from oyarzun import Oyarzun

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = ("/root/.claude/uploads/446d5a3f-407d-5d51-8cea-50e8348ad898/"
       "63ae7362-dataset_ZV_CV_VOLS_4VOLS_LAI_ceptometre_2_2.xlsx")
OUT = os.path.join(BASE, "fIPAR_diari_ZV_CV_4vols.xlsx")

# full -> (data, DOY, Rs diària MJ m-2, columna del LAI del ceptòmetre)
VOLS = [("ZV+CV_03062026",      "03/06/2026", 154, 31.0, 11),
        ("ZV+CV_29062026",      "29/06/2026", 180, 30.0, 14),
        ("ZV+CV+VOLS_20072026", "20/07/2026", 201, 27.9, 14),
        ("ZV+CV+VOLS_13082026", "12/08/2026", 224, 25.4, 14)]
DESFASAMENT = 2.0        # hour_fipar és hora local (CEST = UTC+2)
PAS = 0.005              # mateix pas de porositat que el full original


def taula_model(doy, rs, pas=PAS):
    """Taula p -> (fIPAR horària a cada hora sencera, fIPAR diària)."""
    t = []
    for i in range(int(round(1 / pas)) + 1):
        p = i * pas
        r = Oyarzun(doy, rs, p).run()
        t.append((p, r["fipar_hourly"], r["fipar_daily"]))
    return t


def interpola(fh, hora):
    h0 = int(math.floor(hora))
    w = hora - h0
    a, b = fh.get(h0, 0.0), fh.get(h0 + 1, 0.0)
    return a + (b - a) * w


def inverteix(taula, fipar, hora):
    """Porositat i fIPAR diària que reprodueixen la fIPAR mesurada."""
    corba = [(p, interpola(fh, hora), fd) for p, fh, fd in taula]
    if fipar > corba[0][1]:
        return corba[0][0], corba[0][2], "Fora de rang: supera el màxim del model"
    if fipar < corba[-1][1]:
        return corba[-1][0], corba[-1][2], "Fora de rang: per sota del mínim"
    for i in range(1, len(corba)):
        p1, f1, d1 = corba[i - 1]
        p2, f2, d2 = corba[i]
        if (f1 - fipar) * (f2 - fipar) <= 0:
            if f1 == f2:
                return p1, d1, "OK"
            t = (f1 - fipar) / (f1 - f2)
            return p1 + t * (p2 - p1), d1 + t * (d2 - d1), "OK"
    return corba[-1][0], corba[-1][2], "Fora de rang"


wb = openpyxl.load_workbook(SRC, data_only=True)
out = openpyxl.Workbook()
out.remove(out.active)

NEG = Font(name="Calibri", bold=True)
GROC = PatternFill("solid", fgColor="FFF2CC")
VERM = Font(name="Calibri", color="C00000")
resum = []

for full, data, doy, rs, col_lai in VOLS:
    ws = wb[full]
    taula = taula_model(doy, rs)
    o = out.create_sheet(full.replace("+", "_")[:31])
    caps = ["tree", "Nom", "Treatment", "hour_fipar (local)", "hora UTC",
            "fIPAR instantani", "LAI ceptometre", "fIPAR DIARI",
            "porositat ajustada", "estat"]
    for j, c in enumerate(caps, 1):
        cl = o.cell(1, j, c)
        cl.font = NEG
        cl.alignment = Alignment(horizontal="center", wrap_text=True)
        if c in ("fIPAR DIARI",):
            cl.fill = GROC
    o.freeze_panes = "A2"
    for w, lt in zip([7, 9, 22, 13, 10, 14, 13, 12, 14, 34], "ABCDEFGHIJ"):
        o.column_dimensions[lt].width = w

    fila = 1
    n_ok = n_fora = n_buit = 0
    fora = []
    for r in range(2, ws.max_row + 1):
        tree = ws.cell(r, 1).value
        if tree is None or not isinstance(tree, (int, float)):
            continue
        fila += 1
        nom = ws.cell(r, 2).value
        trt = ws.cell(r, 3).value
        hf = ws.cell(r, 4).value
        fi = ws.cell(r, 9).value
        lai = ws.cell(r, col_lai).value
        o.cell(fila, 1, tree)
        o.cell(fila, 2, nom)
        o.cell(fila, 3, trt)
        o.cell(fila, 4, hf)
        o.cell(fila, 7, lai)
        if not isinstance(hf, (int, float)) or not isinstance(fi, (int, float)):
            n_buit += 1
            continue
        hora = hf - DESFASAMENT
        p, fd, est = inverteix(taula, float(fi), hora)
        o.cell(fila, 5, round(hora, 4))
        o.cell(fila, 6, round(float(fi), 6))
        c = o.cell(fila, 8, round(fd, 6))
        c.fill = GROC
        o.cell(fila, 9, round(p, 4))
        ce = o.cell(fila, 10, est)
        if est.startswith("OK"):
            n_ok += 1
        else:
            n_fora += 1
            fora.append("cep %s (%s, fIPAR %.3f a les %.2f h)"
                        % (tree, nom, float(fi), hf))
            ce.font = VERM
            c.font = VERM
    resum.append((data, doy, rs, fila - 1, n_ok, n_fora, n_buit))
    if fora:
        print("     fora de rang:", ", ".join(fora))
    print("%-22s DOY %3d  Rs %4.1f  files %3d  ajustats %3d  fora de rang %2d  "
          "sense dada %3d" % (full, doy, rs, fila - 1, n_ok, n_fora, n_buit))

# full de notes
nt = out.create_sheet("Notes", 0)
NOTES = [
    ("fIPAR diària dels ceps de ZV i CV, quatre vols de 2026", ""),
    ("", ""),
    ("Mètode", ""),
    ("1", "Model: macro 'Hedgerow_interception' de R. Oyarzún "
          "(Radiation_Interception_Model_para_VID.xlsm), portada a Python "
          "funció per funció."),
    ("2", "Comprovació del port: amb DOY 204, Rs 27,9 i porositat 0,36 dona "
          "fIPAR diària 0,54276, igual que la cel·la Z29 del full original."),
    ("3", "Segona comprovació: la parcel·la 1 de l'assaig ADAPTEX del 3 de "
          "juny (fIPAR 0,20 a les 14:20 locals) dona porositat 0,6437 i fIPAR "
          "diària 0,40690, contra 0,643706 i 0,406903 del full de referència."),
    ("4", "Procediment: per a cada cep es busca la porositat al migdia que fa "
          "que la fIPAR horària del model a l'hora de mesura sigui igual a la "
          "mesurada. Taula de porositats de 0 a 1 amb pas 0,005 i "
          "interpolació lineal entre hores senceres."),
    ("", ""),
    ("Paràmetres del model (iguals per a tots els ceps)", ""),
    ("Localització", "Lleida, 41,4° N, 0,26° E, 298 m, pendent 0°"),
    ("Alçada de la fila", "2,658 m"),
    ("Amplada perpendicular a la fila", "0,7 m"),
    ("Amplada al llarg de la fila", "1,7 m"),
    ("Separació entre files", "2,5 m"),
    ("Separació entre ceps", "1,7 m"),
    ("Orientació de la fila", "30°"),
    ("Alçada d'inserció de branques", "1,1 m"),
    ("Absorció PAR / Rs / relació PAR:Rs", "0,85 / 0,5 / 0,5"),
    ("", ""),
    ("Dades per vol", ""),
    ("Data", "DOY / Rs diària (MJ m-2) / files / ajustats / fora de rang / "
             "sense dada"),
]
for d, doy, rs, n, ok, fr, bu in resum:
    NOTES.append((d, "%d / %.1f / %d / %d / %d / %d" % (doy, rs, n, ok, fr, bu)))
NOTES += [
    ("", ""),
    ("Hipòtesis i limitacions", ""),
    ("5", "hour_fipar s'interpreta com a hora local (CEST, UTC+2). "
          "Comprovat contra el zenit registrat a cada fila: la diferència "
          "mediana és de 0,1 h amb UTC = hour_fipar − 2 i de 2,1 h si es "
          "prengués com a UTC."),
    ("6", "Rs diària: 31,0 / 30,0 / 27,9 / 25,4 MJ m-2, les mateixes que es "
          "van fer servir per a l'assaig ADAPTEX (estació Meteocat VK "
          "Raimat). Per al 3 de juny i el 12 d'agost la data coincideix; per "
          "al 29 de juny i el 20 de juliol s'usa el valor del vol més proper "
          "(30 de juny i 23 de juliol), 1 i 3 dies de diferència."),
    ("7", "Els ceps sense hora o sense fIPAR instantània es deixen en blanc, "
          "tal com estaven."),
    ("8", "Si la fIPAR mesurada supera el màxim del model a aquella hora "
          "(porositat 0), la fila es marca 'Fora de rang' i la fIPAR diària "
          "que s'hi mostra és la del límit p = 0, no un ajust real."),
]
for i, (a, b) in enumerate(NOTES, 1):
    nt.cell(i, 1, a)
    nt.cell(i, 2, b)
    nt.cell(i, 1).font = Font(bold=(b == "" and a != ""))
    nt.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
nt.column_dimensions["A"].width = 34
nt.column_dimensions["B"].width = 95

out.save(OUT)
print("\nDesat:", OUT)
