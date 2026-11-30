# -*- coding: utf-8 -*-
"""
Fase 39: l'evapotranspiració potencial i els índexs que se'n deriven.

L'ETp no surt de les columnes SW i PM del fitxer del TSEB, que les banderes
descarten, sinó d'un script horari per cep amb resistència estomàtica fixa de
400 s m⁻¹. Com que amb una resistència constant el model dona transpiració
de nit, l'ETp diària només acumula les hores de llum. D'aquí surten el
coeficient de cultiu potencial, el Ks i el CWSI.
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


def picture(el, nom, cm):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(FIG + nom, width=Cm(cm))
    return p._element


# ===========================================================================
# 1. L'ETp: d'on surt i per què amb un altre script
# ===========================================================================
p = P("L'evapotranspiració potencial (ETp) s'estima amb el model de Shuttleworth")
set_text(p, (
    "L'evapotranspiració potencial de cada cep no es pren de les columnes de "
    "Shuttleworth–Wallace i de Penman–Monteith del fitxer anterior, perquè "
    "les banderes de qualitat les descarten. Es calcula amb un segon script, "
    "més precís, que treballa amb les variables meteorològiques hora a hora i "
    "resol el balanç per a cada cep amb la seva pròpia geometria de capçada. "
    "La parcel·la hi entra amb la seva posició i la seva altitud (41,650165° "
    "N, 0,519218° E, 328 m), i la resistència estomàtica del dosser s'hi fixa "
    "en 400 s m⁻¹, que és el valor que correspon a una vinya amb els estomes "
    "oberts i sense limitació hídrica. El resultat és l'evapotranspiració que "
    "tindria aquell cep, amb aquella capçada i aquell dia, si no hagués de "
    "tancar estomes."
))
el = p._element

el = body(el, (
    "Mantenir la resistència constant les vint-i-quatre hores té una "
    "conseqüència que cal corregir. De nit els estomes són tancats i el cep "
    "no transpira, però el model, que no ho sap, continua donant valors "
    "positius: entre 0,02 i 0,17 mm cada hora, segons la data (Figura 32). "
    "Acumulats, aquests valors no són menors: les hores de foscor aporten "
    "0,39 mm al vol del 3 de juny, 1,03 al del 30 de juny, 1,21 al del 23 de "
    "juliol i 0,83 al del 12 d'agost, és a dir entre el 8,5 i el 18,3 % del "
    "total de les vint-i-quatre hores. Per això l'ETp diària es compon només "
    "amb les hores de llum, de les 5:00 a les 20:00, i és aquesta suma la que "
    "el fitxer anomena Etp_sense_hores_nit."
))

el = picture(el, "fig32_etp_horaria.png", 13.5)
el = caption(el, "Figura 32.", (
    "Marxa horària de l'evapotranspiració potencial calculada amb "
    "Penman–Monteith i resistència estomàtica fixa de 400 s m⁻¹. Amb la "
    "resistència constant el model dona transpiració també de nit, quan els "
    "estomes són tancats, de manera que l'ETp diària només acumula la "
    "finestra de llum, de les 5:00 a les 20:00. Font: elaboració pròpia."))
print("1. l'ETp i la finestra de llum  OK")

# ===========================================================================
# 2. Els índexs que se'n deriven
# ===========================================================================
el = body(el, (
    "D'aquesta ETp en surten tres variables. La primera és el coeficient de "
    "cultiu potencial, KC_PM_SENSE_HORES_NIT, que és el quocient entre l'ETp "
    "de les hores de llum i l'evapotranspiració de referència del dia, i "
    "descriu quanta aigua demanaria la capçada si no tingués cap limitació. "
    "La segona és el coeficient d'estrès, Ks, que és el quocient entre l'ETa "
    "que dona el TSEB-2T i aquesta mateixa ETp, i mesura quina part d'aquella "
    "demanda el cep arriba a cobrir. I la tercera és l'índex d'estrès hídric "
    "del cultiu, que n'és el complement:"
))
el = body(el, "CWSI = 1 − ETa / ETp = 1 − Ks")
el = body(el, (
    "Totes tres es calculen cep a cep i a escala diària, de manera que cada "
    "vol en dona 118 valors. El criteri segueix la definició d'índex basat en "
    "el balanç d'energia (Idso et al., 1981; Jackson et al., 1981), però amb "
    "una diferència que convé tenir present en llegir els resultats: ETa i "
    "ETp no surten del mateix model. L'ETa ve del TSEB-2T, que pren la "
    "temperatura del dosser i la del sòl de la imatge, i l'ETp ve del "
    "Penman–Monteith horari amb resistència fixa, que no fa servir cap "
    "temperatura mesurada. El CWSI que en resulta, doncs, no és una mesura "
    "tèrmica directa de l'estrès sinó la distància entre el consum observat i "
    "una demanda modelada."
))
print("2. Kc potencial, Ks i CWSI  OK")

# ===========================================================================
# 3. Dues incidències detectades als fitxers
# ===========================================================================
el = body(el, (
    "[A VERIFICAR] En comprovar els quatre fitxers contra les seves pròpies "
    "columnes horàries apareixen dues incidències. Al vol del 12 d'agost, 35 "
    "dels 118 ceps tenen l'ETp sense hores de nit fixada exactament en 5,98 "
    "mm, que és l'ETo d'aquell dia, i són precisament els 35 ceps la suma "
    "horària dels quals la supera; tots són del tractament sense esporga (19) "
    "o d'esporga lleugera (16), i el seu coeficient de cultiu potencial surt "
    "exactament 1,000. Sembla un sostre aplicat a la fulla de càlcul. "
    "L'efecte sobre el CWSI és petit: el del tractament sense esporga passaria "
    "de 0,244 a 0,256 i el de l'esporga lleugera, de 0,273 a 0,278."
), color=VERMELL)

el = body(el, (
    "[A VERIFICAR] La segona és més important. Al vol del 23 de juliol, les "
    "columnes de Ks i de CWSI no es corresponen amb la columna d'ETp del "
    "mateix fitxer: el denominador que s'hi ha fet servir és, de mitjana, un "
    "11,7 % més baix (la raó val 0,883 ± 0,004 en els 118 ceps), cosa que "
    "apunta a una versió anterior del càlcul de l'ETp que no es va refrescar "
    "en recompondre el fitxer. La diferència no és anecdòtica: amb la columna "
    "d'ETp que ara hi consta, el CWSI d'aquella data passaria de 0,043 a "
    "0,153 al tractament sense esporga, de 0,086 a 0,190 a l'esporga "
    "lleugera, de 0,182 a 0,279 a l'esporga mitjana i de 0,282 a 0,370 als "
    "dos tractaments severs. Amb els valors recalculats, a més, el 23 de "
    "juliol deixa de semblar la data menys estressant de la campanya i se "
    "situa entre el 30 de juny i el 12 d'agost, que és el que fa esperar el "
    "reg deficitari controlat aplicat just abans d'aquell vol. Cal decidir "
    "quina de les dues sèries es fa servir abans de tancar l'apartat 5.4."
), color=VERMELL)
print("3. incidències del 12 d'agost i del 23 de juliol  OK")

doc.save(PATH)
print("\nDesat:", PATH)
