# -*- coding: utf-8 -*-
"""
Fase 50: els tres panells del LAI mesurat contra estimat.

  - la Figura 40 passa a ser els tres panells del full «Gràfics» de
    LAI_mesurat_vs_estimat.xlsx: ajust, validació creuada i test
  - el pes de les variables se'n separa i passa a ser la Figura 41
  - s'hi afegeix el paràgraf que els explica i la nota sobre quin R² és

Tots els números s'han tornat a calcular amb figures_rf_ajust.py i
coincideixen amb els del full.
"""
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
FIG = "/home/user/TFM_PAU/figures/"
doc = docx.Document(PATH)
_PARENT = doc.paragraphs[0]._parent


def _font(run, size=12, bold=False):
    run.font.name = "Arial"
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(a), "Arial")


def P(sub):
    for p in doc.paragraphs:
        if sub in p.text:
            return p
    raise LookupError(sub[:70])


def set_text(p, t):
    for r in p.runs:
        r._element.getparent().remove(r._element)
    _font(p.add_run(t))
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def after(el):
    new = OxmlElement('w:p')
    el.addnext(new)
    return Paragraph(new, _PARENT)


def body(el, text):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(6)
    _font(p.add_run(text), 12)
    return p._element


def caption(el, cap, text):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    _font(p.add_run(cap), 10, bold=True)
    _font(p.add_run(" " + text), 10)
    return p._element


def picture(el, nom, cm):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(FIG + nom, width=Cm(cm))
    return p._element


# ---------------------------------------------------------------- la imatge
cap40 = P("Figura 40. LAI mesurat contra LAI estimat pel bosc aleatori")
img = cap40._element.getprevious()
assert img.findall('.//' + qn('w:drawing')), "no trobo la imatge de la Figura 40"
pimg = Paragraph(img, _PARENT)
for r in pimg.runs:
    r._element.getparent().remove(r._element)
pimg.add_run().add_picture(FIG + "fig40_rf_ajust.png", width=Cm(16.5))
print("imatge de la Figura 40 substituïda  OK")

set_text(cap40, "")
cap40.alignment = WD_ALIGN_PARAGRAPH.LEFT
cap40.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
for r in cap40.runs:
    r._element.getparent().remove(r._element)
_font(cap40.add_run("Figura 40."), 10, True)
_font(cap40.add_run(
    " LAI mesurat contra LAI estimat pel bosc aleatori en tres situacions: "
    "aplicant el model als mateixos 379 ceps amb què s'ha entrenat (a), "
    "estimant cada cep amb un model que no l'ha vist, per validació creuada "
    "de cinc parts (b), i sobre els 76 ceps de test apartats des del principi "
    "(c). La línia discontínua és la 1:1 i la contínua, la recta d'ajust dels "
    "punts. El coeficient de determinació que s'hi indica és el de la línia "
    "1:1; el que els fulls de càlcul donen per defecte en afegir una línia de "
    "tendència és el de la recta d'ajust, que en aquests tres casos val 0,93, "
    "0,33 i 0,34. Font: elaboració pròpia."), 10)
print("llegenda de la Figura 40 refeta  OK")

# -------------------------------------------- paràgraf que els explica
body(img.getprevious(), (
    "La Figura 40 posa un al costat de l'altre tres maneres de mirar el "
    "mateix model. El primer panell l'aplica als 379 ceps amb què ha après i "
    "dona un coeficient de determinació de 0,904 i un error de 0,055 unitats "
    "de LAI, però no és una validació: cada cep ha intervingut en la "
    "construcció dels arbres que després l'avaluen, i amb fulles que arriben "
    "a tenir un sol cep el model pràcticament el recorda. El segon passa cada "
    "cep per un model que no l'ha vist, amb la validació creuada de cinc "
    "parts, i el coeficient cau a 0,323 i l'error puja a 0,148. El tercer és "
    "el test dels 76 ceps apartats, amb 0,308 i 0,173. La distància entre el "
    "primer panell i els altres dos és el que costa que el cep sigui "
    "desconegut, i és la raó per la qual la xifra que es reporta surt del "
    "test i no de l'ajust."
))
print("paràgraf dels tres panells inserit  OK")

# -------------------------------------------- el paràgraf del núvol
p = P("El núvol de punts de la Figura 40A ensenya")
set_text(p, (
    "El pendent de la recta d'ajust de cada panell resumeix el que els "
    "coeficients amaguen: 0,77 quan el model avalua ceps que ja coneix, 0,38 "
    "a la validació creuada i 0,32 al test. Com menys sap el model del cep, "
    "més l'acosta a la mitjana. Al test, la desviació estàndard dels valors "
    "estimats, 0,114, és un 45 % més petita que la dels mesurats, 0,207: els "
    "ceps amb el LAI més baix surten sobreestimats i els de dalt, "
    "subestimats, cosa habitual en models d'aquest tipus quan les variables "
    "d'entrada expliquen una part modesta de la variació. Tot i això, l'error "
    "absolut mitjà és de 0,137 unitats i el 70 % dels ceps de test queden a "
    "menys de 0,2 del valor mesurat."
))
print("paràgraf del pendent reescrit  OK")

# -------------------------------------------- el pes de les variables
pes = P("El pes de les cinc variables al model final confirma")
rang = P("Aquests coeficients de determinació s'han de llegir amb el rang")
rang._element.addnext(pes._element)          # el pes va després del rang
el = picture(pes._element, "fig41_rf_pesos.png", 13.0)
caption(el, "Figura 41.", (
    "Pes de cada variable d'entrada al model final, mesurat com la seva "
    "contribució a la reducció de l'error als cent arbres. Font: elaboració "
    "pròpia."
))
set_text(pes, pes.text.replace(
    "El pes de les cinc variables al model final confirma",
    "El pes de les cinc variables al model final (Figura 41) confirma"))
print("Figura 41 inserida i el pes mogut  OK")

doc.save(PATH)
print("\nDesat:", PATH)
