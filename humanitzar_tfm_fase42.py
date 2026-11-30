# -*- coding: utf-8 -*-
"""
Fase 42: els resultats, separats per blocs.

5.1.1 alçada del dosser, 5.1.2 fracció de coberta, 5.1.3 àrea foliar i
radiació interceptada, 5.1.4 NDVI de dosser. Al 5.3 s'hi afegeix el bloc del
coeficient de cultiu contra la fracció de coberta.
"""
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
FIG = "/home/user/TFM_PAU/figures/"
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


def set_text(p, t, size=12, color=None):
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)
    if p.runs:
        p.runs[0].text = t
        _font(p.runs[0], size, color=color)
    else:
        _font(p.add_run(t), size, color=color)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def after(el, style=None):
    new = OxmlElement('w:p')
    el.addnext(new)
    p = docx.text.paragraph.Paragraph(new, _PARENT)
    if style:
        p.style = doc.styles[style]
    return p


def body(el, text, color=None):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(6)
    _font(p.add_run(text), 12, color=color)
    return p._element


def head(el, text):
    p = after(el, 'Heading 3')
    for r in p.runs:
        r._element.getparent().remove(r._element)
    _font(p.add_run(text), 13, bold=True)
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


def cell_set(cl, t, size, bold=False):
    pp = cl.paragraphs[0]
    for r in pp.runs:
        r._element.getparent().remove(r._element)
    _font(pp.add_run(t), size, bold=bold)


# ===========================================================================
# 0. Taula 14: la fracció de coberta ha de ser la combinada
# ===========================================================================
t14 = [t for t in doc.tables
       if t.cell(0, 0).text.strip() == "Variable i tractament"
       and "Volum per unitat" in t._tbl.xml][0]
FC = {"Sense esporga": ["0,309 ± 0,035", "0,359 ± 0,044", "0,408 ± 0,050", "0,396 ± 0,063"],
      "Esporga lleugera": ["0,242 ± 0,032", "0,326 ± 0,065", "0,375 ± 0,076", "0,364 ± 0,089"],
      "Esporga mitjana": ["0,222 ± 0,027", "0,256 ± 0,042", "0,275 ± 0,040", "0,274 ± 0,044"],
      "Esporga severa": ["0,188 ± 0,016", "0,187 ± 0,017", "0,191 ± 0,018", "0,203 ± 0,024"],
      "Esporga severa + desfullat": ["0,202 ± 0,017", "0,186 ± 0,022", "0,178 ± 0,035", "0,203 ± 0,041"]}
mida = 9
for rn in t14.rows[1].cells[0].paragraphs[0].runs:
    if rn.font.size is not None:
        mida = rn.font.size.pt
        break
vist = set()
for r in t14.rows:
    nom = r.cells[0].text.strip()
    if nom in FC and nom not in vist:
        vist.add(nom)
        for k, v in enumerate(FC[nom]):
            cell_set(r.cells[k + 1], v, mida)
print("0. Taula 14: fc combinada  OK  (%d files)" % len(vist))

# ===========================================================================
# 1. 5.1.1 Alçada del dosser
# ===========================================================================
p = P("Els quatre vols de la campanya de 2026 han donat, per a cadascun dels 118 ceps")
set_text(p, (
    "Els quatre vols de la campanya han donat, per a cadascun dels 118 ceps de "
    "l'assaig, el joc complet de paràmetres estructurals de l'apartat 4.6.2. "
    "La Taula 14 en recull la mitjana i la desviació estàndard per tractament "
    "i data, i els apartats següents els llegeixen un per un. Convé recordar "
    "que la fracció de coberta que hi consta és la combinada de l'apartat "
    "4.6.2, és a dir el màxim entre la capa de NDVI i la màscara d'alçades, "
    "que és la que entra al model."
))
el = head(p._element, "5.1.1. Alçada del dosser")

el = body(el, (
    "L'alçada del dosser separa els tractaments en dos grups i els manté "
    "separats a les quatre dates. Els tres menys severs es mouen entre 2,15 i "
    "2,37 m i els dos severs, entre 1,69 i 1,88 m. La diferència, d'uns 40 cm, "
    "no es tanca al llarg de l'estiu. Dins de cada grup les mitjanes queden a "
    "pocs centímetres i les desviacions estàndard se solapen, de manera que "
    "l'alçada distingeix la intensitat de l'esporga però no ordena els "
    "tractaments contigus."
))

el = body(el, (
    "L'evolució al llarg de la campanya, en canvi, no es pot llegir. El vol "
    "del 3 de juny dona l'alçada més alta de l'any en quatre dels cinc "
    "tractaments, cosa que a començament de juny no és possible: la capçada "
    "encara ha de créixer. L'explicació és de processament i consta a la "
    "Taula 15. Aquell vol té un ortomosaic d'1,33 cm per píxel davant dels "
    "2,65 a 2,90 cm dels altres tres, un núvol dens de 343,6 milions de punts "
    "davant dels 69,8 a 81,7 milions del bloc general, i és l'únic sense bloc "
    "d'assaig, de manera que el seu model d'elevacions surt del bloc general "
    "amb filtratge moderat i no d'un bloc específic amb filtratge agressiu. "
    "Com que l'alçada es pren com el valor màxim dins del polígon de cada "
    "cep, una graella més fina i un filtratge més tou empenyen tots dos en la "
    "mateixa direcció."
))

el = body(el, (
    "La comparació d'alçades entre tractaments dins d'una mateixa data "
    "continua sent vàlida, perquè tots els ceps d'un vol passen pel mateix "
    "processament. La comparació entre dates no ho és mentre el primer vol no "
    "es reprocessi amb els paràmetres dels altres tres, o mentre el màxim no "
    "se substitueixi per un percentil alt, per exemple el 95, que és molt "
    "menys sensible al filtratge i a la mida de píxel."
))
print("1. bloc de l'alçada  OK")

# ===========================================================================
# 2. 5.1.2 Fracció de coberta
# ===========================================================================
el = head(el, "5.1.2. Fracció de coberta")

el = body(el, (
    "La fracció de coberta separa els tractaments amb claredat i en manté "
    "l'ordre a les quatre dates. El tractament sense esporga és sempre el que "
    "en té més, entre 0,31 i 0,41 segons la data, seguit de l'esporga "
    "lleugera; l'esporga mitjana se situa al voltant de 0,27 i els dos "
    "tractaments severs es mouen entre 0,18 i 0,20. Al vol del 23 de juliol la "
    "distància entre els extrems supera el doble."
))

el = body(el, (
    "La mitjana dels 118 ceps creix a cada vol, de 0,233 el 3 de juny a 0,263, "
    "0,285 i 0,288, de manera que el 23 de juliol queda en segona posició i no "
    "per sota dels anteriors. Als tractaments d'esporga lleugera i sense "
    "esporga aquella data és el màxim de tota la campanya, amb 0,375 i 0,408. "
    "L'únic tractament que hi baixa és l'esporga severa amb desfullat, que "
    "passa de 0,186 a 0,179, i el vol es va fer tres dies després del "
    "desfullat del 20 de juliol."
))

el = body(el, (
    "La sensibilitat de la mesura a la mida de píxel tampoc no és igual per a "
    "totes les capçades. Amb un píxel de 2,89 cm, perdre una vora d'un píxel a "
    "cada costat representa el 6,2 % de l'amplada mitjana d'una capçada "
    "d'esporga severa amb desfullat, que és de 0,93 m, i el 4,0 % de la del "
    "tractament sense esporga, que és d'1,44 m. Les capçades estretes "
    "queden penalitzades una vegada i mitja més que les amples, i és "
    "precisament en aquesta direcció que la màscara d'alçades es quedava "
    "curta abans de combinar-la amb la capa de NDVI."
))

el = body(el, (
    "El volum de copa per unitat de superfície de sòl amplifica les "
    "diferències, perquè hi combina l'alçada: va de 0,22 m a l'esporga severa "
    "amb desfullat fins a 0,64 m al tractament sense esporga. La relació entre "
    "amplada i alçada es manté entre 0,48 i 0,66 a tots els tractaments i "
    "dates, de manera que les capçades canvien de mida sense canviar gaire de "
    "forma."
))

el = body(el, (
    "Val la pena contrastar aquestes fraccions de coberta amb els coeficients "
    "de reducció per capçada amb què es calcula la dosi de reg de cada "
    "tractament (Taula 16), que es van establir a partir de campanyes "
    "anteriors i no d'aquestes imatges. Prenent l'esporga mitjana com a "
    "referència, les fraccions de coberta mitjanes dels quatre vols donen 1,43 "
    "al tractament sense esporga, 1,27 a l'esporga lleugera i 0,75 als dos "
    "tractaments severs, mentre que els Kr "
    "aplicats són 1,4, 1,1, 0,7 i 0,7. Les dues sèries es corresponen gairebé "
    "punt per punt, amb un R² de 0,96, de manera que la mesura directa de la "
    "capçada amb dron confirma els coeficients que ja s'estaven aplicant a "
    "camp."
))
print("2. bloc de la fracció de coberta  OK")

doc.save(PATH)
print("\nDesat:", PATH)
