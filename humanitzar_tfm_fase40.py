# -*- coding: utf-8 -*-
"""
Fase 40: el sostre del coeficient de cultiu potencial.

El topall de l'ETp del 12 d'agost no és un error de full sinó una decisió:
s'evita que el coeficient de cultiu potencial superi la unitat. Es documenta
com a tal i es deixa oberta només la incidència del 23 de juliol.
"""
import docx
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
doc = docx.Document(PATH)
FONT = "Arial"
VERMELL = RGBColor(0xC0, 0x00, 0x00)


def _font(run, size=12, bold=False, color=None):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(a), FONT)


def P(sub):
    for p in doc.paragraphs:
        if sub in p.text:
            return p
    raise LookupError(sub[:70])


def set_text(p, t, size=12, color=None):
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)
    if p.runs:
        p.runs[0].text = t
        _font(p.runs[0], size, color=color)
    else:
        _font(p.add_run(t), size, color=color)


# 1. el sostre del Kc potencial: decisió documentada, no incidència
p = P("En comprovar els quatre fitxers contra les seves pròpies columnes horàries")
set_text(p, (
    "L'ETp diària porta un topall: no se li permet superar l'evapotranspiració "
    "de referència del dia, de manera que el coeficient de cultiu potencial no "
    "pot passar de la unitat. En els tres primers vols el topall no arriba a "
    "actuar, perquè cap cep hi arriba, però al vol del 12 d'agost sí que ho "
    "fa en 35 dels 118: la suma horària d'aquests ceps dona entre 5,99 i 6,19 "
    "mm i es retalla als 5,98 mm de l'ETo, amb la qual cosa el seu coeficient "
    "de cultiu potencial val exactament 1,000. Són tots del tractament sense "
    "esporga (19) i de l'esporga lleugera (16), és a dir els de capçada més "
    "gran, que és on té sentit que la demanda modelada s'acosti a la d'una "
    "coberta de referència. L'efecte sobre els índexs és petit: sense el "
    "topall, el CWSI del tractament sense esporga en aquella data passaria de "
    "0,244 a 0,256 i el de l'esporga lleugera, de 0,273 a 0,278."
))
print("1. sostre del Kc potencial documentat  OK")

# 2. la incidència del 23 de juliol, amb la prova d'una sola cel·la
p = P("La segona és més important. Al vol del 23 de juliol")
set_text(p, (
    "[A VERIFICAR] Queda una incidència al vol del 23 de juliol: les columnes "
    "de Ks i de CWSI d'aquell fitxer no es poden reproduir a partir de les "
    "seves pròpies columnes d'ETa i d'ETp. Es comprova en una sola fila. Al "
    "primer cep, l'ETa del TSEB-2T val 2,980864 mm i l'ETp sense hores de nit, "
    "5,047076 mm, de manera que el quocient és 0,590612; la cel·la de Ks, en "
    "canvi, diu 0,661046, que correspondria a una ETp de 4,509317 mm. El "
    "mateix passa als 118 ceps, amb un denominador implícit que és de mitjana "
    "un 11,7 % més baix que la columna d'ETp (la raó val 0,883 ± 0,004) i que "
    "no es correspon amb cap altra columna del fitxer, ni amb cap finestra "
    "horària, ni amb cap desplaçament de fila. Als altres tres vols la "
    "identitat Ks = ETa/ETp es compleix fins a l'últim decimal. La diferència "
    "no és anecdòtica: amb la columna d'ETp del mateix fitxer, el CWSI "
    "d'aquella data passaria de 0,043 a 0,153 al tractament sense esporga, de "
    "0,086 a 0,190 a l'esporga lleugera, de 0,182 a 0,279 a l'esporga mitjana "
    "i de 0,282 a 0,370 als dos tractaments severs, i el 23 de juliol deixaria "
    "de ser la data menys estressant de la campanya per situar-se entre el 30 "
    "de juny i el 12 d'agost, que és el que fa esperar el reg deficitari "
    "controlat aplicat just abans d'aquell vol. Cal decidir quina de les dues "
    "sèries es fa servir abans de tancar l'apartat 5.4."
), color=VERMELL)
print("2. incidència del 23 de juliol amb la prova d'una cel·la  OK")

doc.save(PATH)
print("\nDesat:", PATH)
