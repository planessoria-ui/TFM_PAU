# -*- coding: utf-8 -*-
"""
Fase 44: blocs de l'evapotranspiració, del coeficient de cultiu contra la
fracció de coberta i contra la radiació interceptada, i de l'estat hídric.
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


# ===========================================================================
# 5.3.1 Evapotranspiració real i coeficient de cultiu
# ===========================================================================
p = P("El model TSEB-2T dona, per a cada cep i cada vol, l'evapotranspiració real")
head(p._element, "5.3.1. Evapotranspiració real i coeficient de cultiu")

p = P("Tots cinc tractaments tenen el consum màxim el 30 de juny")
set_text(p, (
    "Tots cinc tractaments tenen el consum màxim el 30 de juny. El 23 de "
    "juliol el coeficient de cultiu baixa fins al mínim de l'any en quatre "
    "dels cinc, i ho fa amb la capçada més gran de la campanya. Entre les dues "
    "dates l'ETa mitjana baixa un 7,6 % i l'ETo del dia només un 2,3 %, de "
    "manera que la reducció del coeficient ve de la planta i no de la demanda "
    "atmosfèrica. El quocient entre l'ETa i l'ETp passa de 0,876 a 0,728, que "
    "és la davallada més gran de la campanya. L'estructura continua creixent "
    "mentre la funció es frena."
))

# ===========================================================================
# 5.3.2 El coeficient de cultiu i la fracció de coberta
# ===========================================================================
el = head(p._element, "5.3.2. El coeficient de cultiu i la fracció de coberta")

el = body(el, (
    "La fracció de coberta és la variable estructural que millor explica el "
    "coeficient de cultiu (Figura 35). Dins de cada vol la relació és gairebé "
    "lineal, amb coeficients de determinació d'entre 0,983 i 0,996 sobre els "
    "cinc tractaments. Ajustant alhora les vint mitjanes de tractament i data, "
    "la relació és Kc = 0,0097 · fc(%) + 0,376, amb un coeficient de "
    "determinació de 0,814, el més alt de totes les variables assajades."
))

el = picture(el, "fig35_kc_vs_fc.png", 11.5)
el = caption(el, "Figura 35.", (
    "Coeficient de cultiu contra fracció de coberta, per tractament i data de "
    "vol. Cada punt és la mitjana de les quatre parcel·les elementals d'un "
    "tractament, les rectes contínues són l'ajust de cada vol i la "
    "discontínua, l'ajust conjunt de les vint observacions. Font: elaboració "
    "pròpia."))

el = body(el, (
    "El pendent de la recta, en canvi, no es manté. Val 0,0168 el 3 de juny, "
    "0,0112 el 30 de juny, 0,0103 el 23 de juliol i 0,0090 el 12 d'agost, de "
    "manera que baixa a cada vol. Dit d'una altra manera, un punt percentual "
    "més de coberta val cada vegada menys consum. El pendent correlaciona amb "
    "el potencial hídric de tija mitjà del vol amb un coeficient de 0,96: a "
    "mesura que la campanya avança i el potencial es fa més negatiu, la "
    "capçada aporta menys consum per unitat de superfície coberta. La relació "
    "entre estructura i consum, doncs, no és fixa, sinó que la modula l'estat "
    "hídric."
))

# ===========================================================================
# 5.3.3 El coeficient de cultiu i la radiació interceptada
# ===========================================================================
el = head(el, "5.3.3. El coeficient de cultiu i la radiació interceptada")

p28 = P("El coeficient de cultiu segueix la fracció de radiació interceptada")
set_text(p28, (
    "El coeficient de cultiu també segueix la fracció de radiació "
    "interceptada, però amb més dispersió (Figura 28). Convé distingir les "
    "dues formes de la variable. La lectura directa del ceptòmetre al migdia "
    "solar va del 22,7 % al 54,6 % segons el tractament i la data, i dona "
    "Kc = 0,0071 · fIPAR(%) + 0,370 amb un coeficient de determinació de "
    "0,688. La fIPAR integrada al dia amb el model d'Oyarzún, que és la que "
    "alimenta l'estimació del LAI, va del 41,3 % al 70,9 % i dona "
    "Kc = 0,0075 · fIPAR(%) + 0,220 amb un coeficient de determinació de "
    "0,629. Dins de cada vol totes dues ajusten bé, amb determinacions "
    "d'entre 0,95 i 0,996, i la dispersió del conjunt ve del desplaçament de "
    "la recta d'una data a l'altra, igual que passa amb la fracció de coberta."
))
el = p28._element

el = body(el, (
    "Que la fracció de coberta expliqui més variació que la radiació "
    "interceptada té sentit en aquest assaig. Les dues variables mesuren la "
    "mateixa cosa des de llocs diferents, i la fracció de coberta es pren amb "
    "la mateixa imatge i el mateix criteri per als 118 ceps, mentre que la "
    "fIPAR prové d'una sola lectura de ceptòmetre per parcel·la elemental que "
    "s'assigna després als sis ceps que la componen. La resolució de la "
    "mesura, doncs, no és la mateixa."
))

# el flag de la fracció de coberta, ja resolt
p = P("L'ETa d'aquest apartat prové d'executar el model amb el fitxer d'entrada")
set_text(p, (
    "L'ETa d'aquest apartat prové d'executar el model amb el fitxer d'entrada "
    "de l'apartat 4.8, de manera que la fracció de coberta que hi intervé és "
    "la combinada, que és també la que recull la Taula 14. La fracció "
    "geomètrica, que surt només del recompte de píxels de la màscara "
    "d'alçades, és més baixa en 32, 44 i 78 ceps dels tres últims vols, "
    "sobretot als tractaments severs, i no és la que s'ha fet servir."
))

p = P("Valors d'ETa i ETp estimats amb TSEB i S–W per tractament i data")
set_text(p, (
    "La partició entre transpiració i evaporació que dona el model deixa "
    "l'evaporació del sòl pràcticament a zero, entre el 0,00 i el 0,15 % de "
    "l'evapotranspiració segons la data, amb el detall de l'apartat 4.8. "
    "L'ETa d'aquest apartat és, per tant, transpiració, i el coeficient de "
    "cultiu que se'n deriva es comporta com un coeficient de cultiu basal. "
    "La comparació amb la transpiració mesurada amb sensors de flux de saba i "
    "amb l'aigua de reg registrada pels cabalímetres queda pendent de "
    "disposar d'aquelles sèries."
), color=VERMELL)
print("5.3 reorganitzat  OK")

# ===========================================================================
# 5.4 Estat hídric
# ===========================================================================
p = P("L'índex d'estrès hídric segueix la mateixa evolució estacional")
set_text(p, (
    "L'índex d'estrès hídric segueix la mateixa evolució estacional i la "
    "separa en dos règims. Als dos primers vols es manté baix i estable, amb "
    "mitjanes de 0,14 i 0,12, i als dos últims puja fins a 0,27 i 0,32. El "
    "salt es produeix entre el 30 de juny i el 23 de juliol, just després del "
    "reg deficitari controlat del 20 de juliol, i és d'entre 0,11 i 0,19 punts "
    "segons el tractament, el més gran de la campanya en tots cinc. El "
    "coeficient d'estrès Ks, que n'és el complement, fa el camí invers i passa "
    "de 0,88 a 0,73 i després a 0,68."
))
el = p._element

p = P("Les diferències de CWSI entre tractaments no es poden interpretar")
set_text(p, (
    "Entre tractaments, l'índex reprodueix l'ordre de la mida de la capçada a "
    "totes les dates, amb correlacions amb la fIPAR d'entre −0,92 i −0,99: "
    "com més petita és la capçada, més alt és l'índex. Això convida a llegir "
    "els tractaments severs com els més estressats, i el potencial de tija no "
    "ho confirma, perquè manté tots cinc dins d'una forquilla d'entre 0,06 i "
    "0,16 MPa a cada data. L'explicació és que el numerador i el denominador "
    "de l'índex no responen igual a la mida de la capçada. Prenent el "
    "tractament sense esporga com a referència i la mitjana dels quatre vols, "
    "l'esporga severa amb desfullat té el 52 % de la seva fracció de coberta, "
    "consumeix el 73 % de la seva ETa i, en canvi, la seva ETp només baixa "
    "fins al 89 %. L'ETp es calcula amb la resistència estomàtica fixa i la "
    "geometria del dosser, i és molt menys sensible a la mida de la capçada "
    "que no pas el consum observat, de manera que el quocient penalitza les "
    "capçades petites."
))
el = p._element

el = body(el, (
    "Això no vol dir que els tractaments severs no estiguin més limitats. La "
    "dosi de reg es fixa amb el coeficient de reducció per capçada, i els "
    "coeficients aplicats baixen més de pressa que no pas la demanda real "
    "d'aquelles capçades: l'esporga severa rep el 70 % de la dosi de "
    "l'esporga mitjana i el 50 % de la del tractament sense esporga, mentre "
    "que la seva demanda potencial per unitat de superfície de sòl és el 91 % "
    "de la del control. La part de la seva pròpia demanda que arriba a cobrir "
    "és, per tant, més petita, i és això el que recull el Ks. La lectura "
    "correcta de l'índex en aquest assaig és com a mesura de cobertura de la "
    "demanda i no com a mesura directa de l'estat hídric, que és el que mesura "
    "el potencial de tija."
))

p = P("Evolució del potencial hídric de tija per tractament i comprovació que els valors")
set_text(p, (
    "Als dos últims vols l'índex i el potencial deixen de correlacionar dins "
    "de la data, amb coeficients de −0,20 i −0,14, mentre que als dos "
    "primers la correlació era positiva, de 0,67 i 0,84. Dit d'una altra "
    "manera, un cop el reg deficitari ha portat tots els tractaments a "
    "potencials d'entre −0,83 i −1,10 MPa, l'índex ja no distingeix entre "
    "ells, i el que continua separant-los és la mida de la capçada."
))
print("5.4 reescrit  OK")

doc.save(PATH)
print("Desat:", PATH)
