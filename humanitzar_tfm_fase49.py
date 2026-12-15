# -*- coding: utf-8 -*-
"""
Fase 49: justificació de l'esquema de partició del bosc aleatori.

  - 4.7.4 guanya la comparació de quatre estratègies (Taula 23 i Figura 39),
    el criteri del nombre d'arbres i la cerca en graella
  - la Taula 22 guanya la columna del MAE
  - 5.1.5 guanya les cinc parts, la Taula 24 per data i l'advertiment sobre
    la llavor 42
  - 6.5 recull que el model no extrapola i que els mateixos ceps es repeteixen
    en diverses dates
  - la figura de la dispersió i els pesos passa a ser la Figura 40

Els números surten de rf_lai_comprovacions.py i de rf_lai_particions.py.
"""
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
FIG = "/home/user/TFM_PAU/figures/"
doc = docx.Document(PATH)
_PARENT = doc.paragraphs[0]._parent
FONT = "Arial"


def _font(run, size=12, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(a), FONT)


def P(sub):
    for p in doc.paragraphs:
        if sub in p.text:
            return p
    raise LookupError(sub[:70])


def set_text(p, t):
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)
    if p.runs:
        p.runs[0].text = t
        _font(p.runs[0])
    else:
        _font(p.add_run(t))
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def after(el, style=None):
    new = OxmlElement('w:p')
    el.addnext(new)
    p = Paragraph(new, _PARENT)
    if style:
        p.style = doc.styles[style]
    return p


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


def table(el, rows, widths):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = doc.styles['Table Grid']
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    lay = OxmlElement('w:tblLayout')
    lay.set(qn('w:type'), 'fixed')
    t._tbl.tblPr.append(lay)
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
            _font(pp.add_run(val), 8.5, bold=(r == 0))
    el.addnext(t._element)
    return t._element


def taula_de(cap_sub):
    """La taula que ve just després de la llegenda que conté cap_sub."""
    cos = list(doc.element.body)
    for i, el in enumerate(cos):
        if el.tag == qn('w:p') and cap_sub in Paragraph(el, _PARENT).text:
            for j in range(i + 1, len(cos)):
                if cos[j].tag == qn('w:tbl'):
                    return cos[j]
                if cos[j].tag == qn('w:p') and Paragraph(cos[j], _PARENT).text.strip():
                    break
    raise LookupError(cap_sub)


# ===========================================================================
# 4.7.4: per què aquest repartiment i no un altre
# ===========================================================================
el = P("Hi ha una tercera prova que respon a una pregunta diferent")._element

el = body(el, (
    "El repartiment no es va triar d'entrada. Amb 379 registres, el resultat "
    "d'una sola partició depèn molt de quins ceps toquen a cada banda, i per "
    "comprovar-ho es van comparar quatre maneres de repartir-los: 70/30, "
    "80/20, tres blocs fixos de 70/20/10 i el 80/20 amb validació creuada de "
    "cinc parts dins del 80 %. Cada una es va executar trenta vegades "
    "canviant només la llavor, de 0 a 29, de manera que cada execució avalua "
    "uns altres ceps amb el mateix model i les mateixes dades."
))

el = body(el, (
    "El resultat és el de la Taula 23 i la Figura 39. De mitjana les quatre "
    "van a parar al mateix lloc, amb errors d'entre 0,146 i 0,149 unitats de "
    "LAI, i el que les separa és com varia el resultat d'una partició a "
    "l'altra. Amb els tres blocs fixos el test es queda en 38 ceps i el seu "
    "coeficient de determinació va de 0,04 a 0,53 sense que canviï res del "
    "model; amb el 70/30 i el 80/20 el marge encara és de 0,18 a 0,46 i de "
    "0,16 a 0,49. La validació creuada el redueix a 0,22 a 0,36, amb una "
    "desviació de 0,03 davant de 0,08 i 0,13 de les particions simples, "
    "perquè el seu valor és la mitjana de cinc avaluacions i no el d'una de "
    "sola. Aquest és el motiu de l'elecció: amb aquesta mida de mostra, un "
    "tercer bloc fix deixa grups massa petits per decidir-hi res, mentre que "
    "la validació creuada fa servir tots els ceps del 80 % per validar i "
    "deixa el 20 % apartat per a la comprovació final."
))

el = table(el, [
    ["Estratègia", "Conjunt avaluat", "n", "R² mitjà ± desv.", "R² mín. a màx.",
     "RMSE mitjà ± desv.", "RMSE mín. a màx."],
    ["70/30", "test", "114", "0,33 ± 0,08", "0,18 a 0,46", "0,148 ± 0,010",
     "0,127 a 0,166"],
    ["80/20", "test", "76", "0,34 ± 0,08", "0,16 a 0,49", "0,146 ± 0,011",
     "0,134 a 0,170"],
    ["70/20/10", "test", "38", "0,31 ± 0,13", "0,04 a 0,53", "0,149 ± 0,016",
     "0,123 a 0,181"],
    ["80/20 amb validació creuada de 5 parts", "validació creuada", "303",
     "0,29 ± 0,03", "0,22 a 0,36", "0,148 ± 0,003", "0,140 a 0,155"],
], [Cm(4.0), Cm(2.6), Cm(1.0), Cm(2.4), Cm(2.3), Cm(2.5), Cm(2.4)])

el = caption(el, "Taula 23.", (
    "Comparació de quatre maneres de repartir els 379 registres, cada una "
    "executada trenta vegades amb llavors de 0 a 29. La desviació és la dels "
    "trenta resultats. A la darrera fila, cada valor és la mitjana de les "
    "cinc parts de la validació creuada d'aquella execució. Font: elaboració "
    "pròpia."
))

el = picture(el, "fig39_rf_particions.png", 16.0)
el = caption(el, "Figura 39.", (
    "Coeficient de determinació (A) i error quadràtic mitjà (B) de cada "
    "estratègia de partició en trenta execucions amb llavors diferents. Cada "
    "punt és una execució, la línia és la mediana dels trenta i el rombe és "
    "la llavor 42, que és la dels scripts. Font: elaboració pròpia."
))

el = body(el, (
    "La validació creuada també va servir per fixar el nombre d'arbres. "
    "Repetint-la cinc vegades amb particions diferents per a cada mida de "
    "bosc, l'error baixa de 0,208 amb un sol arbre a 0,150 amb vint-i-cinc, "
    "que és el valor de l'script de partida, i a 0,147 amb cent. Amb dos-"
    "cents i amb cinc-cents arbres el resultat és el mateix, de manera que "
    "cent és el punt on l'error s'estabilitza. La variació entre repeticions "
    "també baixa, de 0,03 amb vint-i-cinc arbres a 0,02 amb cent. Afegir "
    "arbres a un bosc aleatori no provoca sobreajust, així que el criteri és "
    "agafar la mida a partir de la qual deixa de millorar."
))

el = body(el, (
    "La resta de paràmetres es van deixar com venen per defecte després de "
    "comprovar que ajustar-los no aportava res. Amb una cerca en graella "
    "sobre el nombre d'arbres, la profunditat màxima, el mínim de ceps per "
    "fulla i el nombre de variables per pregunta surten 108 combinacions, i "
    "cada una es va avaluar amb validació creuada de cinc parts sobre els 303 "
    "ceps d'entrenament, 540 models en total. La millor combinació dona un "
    "error de validació de 0,134 ± 0,010 davant dels 0,138 ± 0,010 dels "
    "valors per defecte, i les vuit millors queden totes entre 0,134 i 0,135, "
    "una diferència més petita que la variació entre parts. Aplicada als 76 "
    "ceps de test, aquesta combinació dona un coeficient de 0,28 i un error "
    "de 0,175, pitjor que el 0,31 i el 0,173 dels valors per defecte. El "
    "límit del model el posa la poca variació del LAI, no els paràmetres."
))
print("4.7.4 ampliat  OK")

# ===========================================================================
# Taula 22: hi entra el MAE
# ===========================================================================
vella = taula_de("Taula 22.")
nova = table(vella, [
    ["Prova", "Què mesura", "n", "R²", "RMSE", "MAE", "RRMSE", "Biaix"],
    ["Validació creuada de 5 parts",
     "error esperat mentre encara es tria el nombre d'arbres i les variables",
     "303", "0,352 ± 0,089", "0,135 ± 0,012", "0,103 ± 0,011", "6,4 %", "—"],
    ["Test",
     "error en ceps reservats des del principi, mirat un sol cop",
     "76", "0,308", "0,173", "0,137", "8,3 %", "+0,034"],
    ["Deixant fora una data sencera",
     "error que caldria esperar en un vol nou de la mateixa parcel·la",
     "379", "0,199", "0,161", "0,123", "7,6 %", "—"],
], [Cm(3.7), Cm(4.3), Cm(1.0), Cm(2.2), Cm(2.2), Cm(2.2), Cm(1.3), Cm(1.3)])
vella.getparent().remove(vella)
print("Taula 22 refeta amb el MAE  OK")

# ===========================================================================
# 5.1.5: les cinc parts, la taula per data i la llavor
# ===========================================================================
p = P("La validació creuada dona un coeficient de determinació mitjà de 0,352")
set_text(p, (
    "La validació creuada dona un coeficient de determinació mitjà de 0,352 "
    "amb una desviació de 0,089 entre les cinc parts, i un error quadràtic "
    "mitjà de 0,135 ± 0,012 unitats de LAI. Les cinc parts van de 0,25 a "
    "0,46 i els seus errors, de 0,119 a 0,154, un marge que és el que es pot "
    "esperar amb seixanta ceps per part i que és la raó de donar-ne la "
    "mitjana i no el valor d'una. Sobre els 76 ceps reservats, que el model "
    "no ha vist en cap moment, el coeficient baixa a 0,308 i l'error puja a "
    "0,173, un 8,3 % del LAI mitjà, amb un biaix de +0,034. Deixant fora una "
    "data sencera cada vegada el coeficient queda en 0,199 i l'error en "
    "0,161, un 7,6 %. L'error absolut mitjà es mou entre 0,103 i 0,137 "
    "unitats en les tres proves."
))

# la taula per data va després del paràgraf de l'error per data
el = P("L'error per data del tercer exercici reparteix la qualitat")._element
el = caption(el, "Taula 24.", (
    "Error del model quan es deixa fora cada data de vol i s'entrena amb les "
    "altres sis. El LAI mesurat és el que dona la fIPAR diària i el predit, "
    "el del model entrenat sense aquella data. Font: elaboració pròpia."
))
el = table(el, [
    ["Data deixada fora", "Ceps", "LAI mesurat", "LAI predit", "RMSE", "Biaix"],
    ["3 de juny", "84", "2,01", "2,12", "0,215", "+0,11"],
    ["29 de juny", "78", "2,10", "2,10", "0,169", "0,00"],
    ["30 de juny", "20", "2,15", "2,06", "0,160", "−0,10"],
    ["20 de juliol", "79", "2,14", "2,17", "0,102", "+0,03"],
    ["23 de juliol", "20", "2,10", "2,11", "0,099", "+0,02"],
    ["12 d'agost", "20", "2,25", "2,11", "0,172", "−0,13"],
    ["13 d'agost", "78", "2,19", "2,16", "0,141", "−0,02"],
], [Cm(3.4), Cm(1.6), Cm(2.6), Cm(2.4), Cm(2.0), Cm(2.0)])

el = body(el, (
    "Les dates d'ADAPTEX i les de la resta d'assajos van de dos en dos: el 29 "
    "i el 30 de juny, el 20 i el 23 de juliol, el 12 i el 13 d'agost. Quan es "
    "deixa fora el 30 de juny, el model encara té el 29 a l'entrenament, que "
    "és pràcticament el mateix moment. Agrupant les set dates en quatre "
    "campanyes i repetint la prova el resultat no canvia: coeficient de 0,199 "
    "i error de 0,161."
))
print("5.1.5 ampliat  OK")

# l'advertiment sobre la llavor, al final de l'apartat
el = P("Aplicat als 925 ceps sense mesura, el model dona valors")._element
el = body(el, (
    "Hi ha un detall de la partició que convé dir. La llavor 42, que és la "
    "dels scripts, resulta ser favorable per a la validació creuada: el seu "
    "coeficient de 0,352 queda a la part alta del que donen trenta "
    "particions diferents, que va de 0,22 a 0,36 amb una mitjana de 0,29, i "
    "el seu error de 0,135 és més baix que el de qualsevol de les altres "
    "trenta, que van de 0,140 a 0,155. Els valors de la Taula 22 són els que "
    "dona l'script i són els que es reporten, però la xifra general del "
    "model és un coeficient de l'ordre de 0,30 i un error de l'ordre de 0,15 "
    "unitats de LAI. El resultat del test, en canvi, cau al mig del núvol de "
    "les trenta particions, de manera que el 0,308 sí que és un valor típic."
))
print("advertiment de la llavor afegit  OK")

# ===========================================================================
# la figura de la dispersió passa a ser la 40
# ===========================================================================
p = P("Figura 39. LAI mesurat contra LAI estimat pel bosc aleatori")
set_text(p, p.text.replace("Figura 39.", "Figura 40.", 1))
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
for r in p.runs:
    _font(r, 10)
_font(p.runs[0], 10, bold=True)
p.runs[0].text = "Figura 40."
p = P("El núvol de punts de la Figura 39A")
set_text(p, p.text.replace("Figura 39A", "Figura 40A"))
print("la figura de la dispersió passa a ser la 40  OK")

# ===========================================================================
# 6.5: el model no extrapola i els ceps es repeteixen
# ===========================================================================
el = P("El LAI dels ceps que no es van mesurar arrossega dues incerteses")._element
el = body(el, (
    "A aquestes dues incerteses s'hi afegeixen dos límits del model mateix. "
    "El primer és que no extrapola: com que cada predicció és una mitjana de "
    "LAI que ha vist a l'entrenament, cap valor pot sortir del rang d'1,61 a "
    "2,53, i un cep amb variables anòmales, per exemple una fracció de "
    "coberta gairebé nul·la per un polígon mal delimitat, rep el LAI del grup "
    "més proper encara que no tingui sentit. El segon és que els mateixos "
    "ceps es van mesurar en diverses dates, de manera que una partició a "
    "l'atzar pot deixar un cep a l'entrenament en una data i al test en una "
    "altra, i això fa que el resultat del test sigui una mica optimista. La "
    "prova de deixar fora una data sencera és la que corregeix aquest efecte, "
    "i el seu error, 0,161 unitats amb biaixos de l'ordre de 0,1 a l'inici i "
    "al final de la campanya, és el que cal tenir present si el model "
    "s'aplica a vols nous."
))
print("6.5 ampliat  OK")

doc.save(PATH)
print("\nDesat:", PATH)
