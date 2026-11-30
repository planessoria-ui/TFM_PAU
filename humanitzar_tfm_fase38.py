# -*- coding: utf-8 -*-
"""
Fase 38: les sortides del model TSEB-2T.

L'execució de l'script derivat de pyTSEB, les dues pestanyes del fitxer de
sortida, les quatre variants de model que hi conviuen, les banderes de
qualitat que diuen quina es pot fer servir, la partició entre transpiració i
evaporació i el canvi d'escala de l'hora del vol al dia sencer.
"""
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
doc = docx.Document(PATH)
FONT = "Arial"
VERMELL = RGBColor(0xC0, 0x00, 0x00)
_PARENT = doc.paragraphs[0]._parent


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


def after(el):
    new = OxmlElement('w:p')
    el.addnext(new)
    return docx.text.paragraph.Paragraph(new, _PARENT)


def body(el, text, color=None):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(6)
    _font(p.add_run(text), 12, color=color)
    return p._element


def caption(el, head, text):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    _font(p.add_run(head), 10, bold=True)
    _font(p.add_run(" " + text), 10)
    return p._element


def table(el, rows, widths, grups=()):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = doc.styles['Table Grid']
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    grid = t._tbl.find(qn('w:tblGrid'))
    for gc, w in zip(grid.findall(qn('w:gridCol')), widths):
        gc.set(qn('w:w'), str(int(w.twips)))
    for r, data in enumerate(rows):
        for c, val in enumerate(data):
            cl = t.cell(r, c)
            cl.width = widths[c]
            pp = cl.paragraphs[0]
            pp.alignment = (WD_ALIGN_PARAGRAPH.LEFT if c <= 1 and r
                            else WD_ALIGN_PARAGRAPH.CENTER)
            pp.paragraph_format.space_before = Pt(2)
            pp.paragraph_format.space_after = Pt(2)
            pp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            parts = val.split("\n")
            run = pp.add_run(parts[0]); _font(run, 8.5, bold=(r == 0 or r in grups))
            for extra in parts[1:]:
                run.add_break()
                run2 = pp.add_run(extra); _font(run2, 8.5, bold=(r == 0 or r in grups))
    el.addnext(t._element)
    return t._element


# punt d'inserció: just abans del paràgraf de l'ETp
ancora = P("El dia de l'any dels fitxers confirma la data en tres dels quatre vols")
el = ancora._element

# ===========================================================================
# 1. L'execució
# ===========================================================================
el = body(el, (
    "El model s'executa amb un script derivat de la llibreria pyTSEB "
    "(Nieto et al., 2019), distribuïda pel mateix equip que va desenvolupar "
    "la variant de dues temperatures, adaptada aquí a les condicions de "
    "l'assaig: les coordenades de la parcel·la (41,650165° N, 0,519218° E), "
    "la geometria de vinya conduïda en espatllera i la classificació "
    "automàtica dels píxels en dosser i entrefilera a partir de l'alçada i "
    "dels índexs de vegetació que descriu l'apartat 4.6.1. L'script recorre "
    "les 118 files del fitxer d'entrada de cada vol, resol el balanç "
    "d'energia de cada cep i en desa el resultat en un full de càlcul amb "
    "dues pestanyes."
))

el = body(el, (
    "La primera pestanya, TSEB_ENERGY_FLUXES, dona els fluxos de calor latent "
    "en watts per metre quadrat, que és l'energia que se'n va en evaporar "
    "aigua. Els separa en la component del dosser, que a efectes pràctics és "
    "la transpiració, i la del sòl, que és l'evaporació, i ho fa per a quatre "
    "formulacions diferents, cadascuna amb la seva bandera de qualitat. La "
    "segona, TSEB_TRANSPIRATION, és la que interessa com a resultat: tradueix "
    "aquells fluxos a mil·límetres d'aigua, tant per a l'hora del vol com per "
    "al dia sencer, i hi manté la separació entre transpiració, evaporació i "
    "evapotranspiració total. La conversió de watts a mil·límetres es fa amb "
    "una calor latent de vaporització de 2,4487 MJ kg⁻¹. La Taula 21 recull "
    "les columnes de totes dues pestanyes."
))

# ===========================================================================
# 2. Taula 21
# ===========================================================================
el = caption(el, "Taula 21.", (
    "Columnes del fitxer de sortida del model, amb una fila per cep i per "
    "data. El sufix indica la formulació: 2T per a la variant de dues "
    "temperatures, PT per a la de Priestley–Taylor, SW per a "
    "Shuttleworth–Wallace i PM per a Penman–Monteith. Font: elaboració "
    "pròpia."))
FILES = [
    ["Columna", "Què és", "Unitats"],
    ["TSEB_ENERGY_FLUXES", "", ""],
    ["LE_C_2T, LE_S_2T",
     "Calor latent del dosser i del sòl amb TSEB-2T, que fa servir per "
     "separat la temperatura de dosser i la de sòl", "W m⁻²"],
    ["LE_C_PT, LE_S_PT",
     "El mateix amb TSEB-PT, que parteix d'una temperatura radiomètrica "
     "conjunta i estima la transpiració inicial amb Priestley–Taylor",
     "W m⁻²"],
    ["LE_C_SW, LE_S_SW",
     "El mateix amb Shuttleworth–Wallace, un Penman–Monteith de dues fonts",
     "W m⁻²"],
    ["LE_PM",
     "Calor latent total amb Penman–Monteith d'una sola font, sense separar "
     "dosser i sòl", "W m⁻²"],
    ["flag_2T, flag_PT,\nflag_SW, flag_PM",
     "Bandera de qualitat de cada formulació, amb el codi de pyTSEB", "–"],
    ["TSEB_TRANSPIRATION", "", ""],
    ["T_HOURLY_*, E_HOURLY_*,\nET_HOURLY_*",
     "Transpiració, evaporació i evapotranspiració en el moment del vol, per "
     "a cada formulació", "mm h⁻¹"],
    ["T_DAILY_*, E_DAILY_*,\nET_DAILY_*",
     "Les mateixes tres variables esteses al dia sencer", "mm d⁻¹"],
]
W = [Cm(4.1), Cm(9.6), Cm(2.3)]
el = table(el, FILES, W, grups=(1, 7))
print("1-2. execució i Taula 21  OK")

# ===========================================================================
# 3. Les quatre formulacions i les banderes
# ===========================================================================
el = body(el, (
    "Que el fitxer porti quatre formulacions no vol dir que totes quatre "
    "siguin utilitzables aquí. La que correspon a un vol de dron és la "
    "TSEB-2T, perquè és l'única que aprofita el que la imatge tèrmica permet "
    "fer: resoldre per separat la temperatura del dosser i la del sòl dins "
    "del polígon de cada cep. La TSEB-PT parteix d'una única temperatura "
    "radiomètrica, que és la mitjana de tots els píxels del marc de "
    "plantació, i estima la transpiració de partida amb el coeficient de "
    "Priestley–Taylor; està pensada per a imatges de satèl·lit, on la "
    "resolució no permet distingir el dosser del sòl, i per construcció no "
    "utilitza la temperatura de sòl. Les altres dues, Shuttleworth–Wallace i "
    "Penman–Monteith, no tanquen el balanç d'energia a partir de la "
    "temperatura sinó que resolen una equació de combinació."
))

el = body(el, (
    "Les banderes de qualitat ho confirmen amb números. La de "
    "Shuttleworth–Wallace val 252 a les 472 files de la campanya, que al codi "
    "de pyTSEB vol dir fluxos fora dels límits esperats, i a més les seves "
    "columnes són una còpia exacta de les de Priestley–Taylor, fins a l'últim "
    "decimal: en aquest fitxer no hi ha, doncs, una estimació independent de "
    "Shuttleworth–Wallace. La de Priestley–Taylor val 5 en 95 de les 472 "
    "files, és a dir que en una de cada cinc no s'hi troba cap flux latent "
    "positiu, i són exactament les files on l'evapotranspiració d'aquesta "
    "variant surt zero. La de Penman–Monteith val 0 sempre, però els seus "
    "valors diaris van de 7,6 a 10,6 mm, entre 1,17 i 1,90 vegades "
    "l'evapotranspiració de referència del dia, perquè descriuen una "
    "superfície d'una sola font i coberta completa i no una vinya en filera. "
    "La del TSEB-2T, en canvi, val 3 en 463 files i 2 en les nou restants, "
    "cap de les quals és un codi d'error: la primera vol dir que "
    "l'evaporació del sòl sortia negativa i s'ha forçat a zero, i la segona, "
    "que el que sortia negatiu era la calor sensible del dosser. Per tot "
    "això, l'evapotranspiració real de l'assaig és la columna ET_DAILY_2T."
))
print("3. formulacions i banderes  OK")

# ===========================================================================
# 4. La partició entre transpiració i evaporació
# ===========================================================================
el = body(el, (
    "La partició que en resulta és gairebé pura transpiració. L'evaporació "
    "diària del sòl val de mitjana 0,0000 mm el 3 de juny, 0,0003 el 30 de "
    "juny, 0,0058 el 23 de juliol i 0,0019 el 12 d'agost, és a dir entre el "
    "0,00 i el 0,15 % de l'evapotranspiració total, i en 226 dels 472 "
    "registres el model la troba negativa abans de forçar-la a zero. És "
    "coherent amb les condicions de l'assaig: reg localitzat per degoter, "
    "entrefilera seca al migdia i sòl ombrejat sota la paret vegetal. La "
    "conseqüència per a la interpretació és directa, i es recupera a "
    "l'apartat 6: si l'evaporació és nul·la, l'ETa que dona el model és "
    "transpiració, i el coeficient de cultiu que se'n deriva és de fet un "
    "coeficient de cultiu basal."
))
print("4. partició T/E  OK")

# ===========================================================================
# 5. El canvi d'escala al dia sencer
# ===========================================================================
el = body(el, (
    "El pas del moment del vol al dia sencer es fa amb la raó entre la "
    "radiació solar acumulada del dia i la radiació incident en el moment del "
    "vol, de manera que el flux instantani s'estén a la jornada en proporció "
    "a l'energia que hi ha arribat. El factor és el mateix per a tots els "
    "ceps d'un vol i val 8,92 el 3 de juny, 9,41 el 30 de juny, 9,05 el 23 "
    "de juliol i 9,45 el 12 d'agost, i reprodueix les columnes diàries del "
    "fitxer fins al sisè decimal. Com que la integral de radiació només "
    "acumula mentre hi ha sol, les hores de nit no hi aporten res."
))
print("5. canvi d'escala  OK")

doc.save(PATH)
print("\nDesat:", PATH)
