# -*- coding: utf-8 -*-
"""
Fase 48: el model de bosc aleatori per al LAI.

  - nou apartat 4.7.4 als materials i mètodes, amb les figures 37 i 38
  - nou apartat 5.1.5 als resultats, amb la taula 22 i la figura 39
  - paràgraf de limitacions a l'apartat 6.5
  - es corregeixen les dues referències creuades que apuntaven a l'apartat 4.8

Els números surten de l'execució de rf_lai.py sobre
DATASET_RAIMAT_entrenament.xlsx (379 registres) i
DATASET_RAIMAT_prediccio.xlsx (925 registres).
"""
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
FIG = "/home/user/TFM_PAU/figures/"
doc = docx.Document(PATH)
_PARENT = doc.paragraphs[0]._parent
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


def head(el, text, nivell=3):
    p = after(el, 'Heading %d' % nivell)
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


# ===========================================================================
# 4.7.4  Materials i mètodes
# ===========================================================================
el = P("Figura 24. Relació entre el LAI mesurat destructivament")._element
el = head(el, "4.7.4. Estimació del LAI dels ceps sense mesura de ceptòmetre")

el = body(el, (
    "La relació de l'apartat anterior només arriba on hi ha lectura de "
    "ceptòmetre. De les 1.304 parelles de cep i data que cobreixen els quatre "
    "blocs de la parcel·la, 379 en tenen i 925 no, i el balanç d'energia "
    "demana un valor de LAI per a cada cep i cada vol. Per cobrir aquesta "
    "diferència s'ha entrenat un model de bosc aleatori, o Random Forest, que "
    "aprèn la relació entre el que la imatge del dron veu de cada cep i el "
    "LAI allà on s'ha pogut mesurar, i després l'aplica a la resta."
))

el = body(el, (
    "Les cinc variables d'entrada surten totes del mateix processament "
    "d'imatges de l'apartat 4.6: la fracció de coberta (fc), l'alçada màxima "
    "del dosser (hc), l'alçada mitjana (hc_med), la relació entre l'amplada i "
    "l'alçada de la capçada (hc_wc) i el SAVI mitjà dels píxels de dosser "
    "(SAVI_mean). La variable que s'estima és el LAI derivat de la fIPAR "
    "diària amb l'equació de l'apartat 4.7.3. Els 379 registres "
    "d'entrenament cobreixen set dates de la campanya de 2026 i els quatre "
    "blocs: 192 dels ceps dels vols de dron, 72 de l'assaig ADAPTEX, 67 de "
    "visió per computador i 48 de les zones de vigor. El LAI d'aquests "
    "registres va d'1,61 a 2,53, amb una mitjana de 2,117 i una desviació "
    "estàndard de 0,180."
))

el = body(el, (
    "Un bosc aleatori és un conjunt d'arbres de regressió que es combinen. "
    "Cada arbre s'entrena sobre una mostra dels registres presa a l'atzar i "
    "amb reemplaçament, i va partint els ceps en dos grups segons una de les "
    "cinc variables, triant cada cop la partició que més redueix la "
    "dispersió del LAI dins de cada grup. Com que cada arbre parteix d'una "
    "mostra diferent, cada arbre acaba amb un joc de regles diferent, i la "
    "predicció del conjunt és la mitjana dels cent arbres. Aquesta mitjana "
    "esmorteeix el soroll que un arbre sol arrossegaria dels ceps concrets "
    "que li han tocat. La Figura 38 ho mostra amb els arbres d'aquest model: "
    "el primer separa els ceps per una fracció de coberta de 0,247 i acaba "
    "amb 216 fulles repartides en setze nivells, i el centè comença per una "
    "alçada de 2,30 m. Un cep de les zones de vigor del 13 d'agost, amb una "
    "fracció de coberta de 0,329 i 1,89 m d'alçada, rep valors d'entre 1,76 "
    "i 2,31 segons l'arbre, i la mitjana dels cent dona 2,06 contra el 2,03 "
    "que en va sortir del ceptòmetre."
))

el = picture(el, "fig38_rf_mecanica.png", 15.5)
el = caption(el, "Figura 38.", (
    "Mecànica del bosc aleatori. A dalt, l'entrenament: de les 379 parelles "
    "de cep i data amb LAI mesurat se'n prenen cent mostres a l'atzar i amb "
    "reemplaçament, i de cadascuna en surt un arbre de regressió. Les "
    "preguntes de l'arrel, el nombre de nivells i el de fulles són els del "
    "model entrenat. A baix, la predicció d'un cep nou: passa per tots els "
    "arbres i el LAI estimat és la mitjana dels cent valors. Font: "
    "elaboració pròpia."
))

el = body(el, (
    "El repartiment de les dades segueix l'esquema de la Figura 37. Dels 379 "
    "registres se'n reserva un 20 %, 76 ceps, que no entren en cap decisió i "
    "que només es miren al final. Amb els 303 restants es fa una validació "
    "creuada de cinc parts: es parteixen en cinc grups, se n'entrena amb "
    "quatre i es mesura l'error sobre el cinquè, i es repeteix cinc vegades "
    "canviant el grup que es deixa fora. Aquesta validació és la que serveix "
    "per decidir quines variables entren i quants arbres fan falta, i a "
    "partir de cent arbres l'error ja no baixa. Després s'entrena un model "
    "amb els 303 i es mesura una sola vegada sobre els 76 reservats."
))

el = body(el, (
    "Hi ha una tercera prova que respon a una pregunta diferent de les dues "
    "anteriors. Com que els ceps d'una mateixa data comparteixen estat "
    "fenològic i condicions de vol, repartir-los a l'atzar fa que el model "
    "entreni i es provi amb ceps del mateix dia, cosa que no passaria amb un "
    "vol nou. Per avaluar aquest cas es deixa fora una data sencera cada "
    "vegada, s'entrena amb les altres sis i es prediu la que falta, fins a "
    "cobrir les set."
))

el = body(el, (
    "El model definitiu es torna a entrenar amb els 379 registres i "
    "s'aplica als 925 que no tenen mesura. Els arbres creixen sense límit de "
    "profunditat i es parteixen fins a fulles d'un sol cep, i a cada "
    "partició es consideren totes cinc variables, de manera que l'única font "
    "d'aleatorietat és el mostreig. La llavor del generador de nombres "
    "aleatoris es fixa en 42 perquè l'execució sigui repetible: amb les "
    "mateixes dades el resultat surt idèntic cada vegada."
))

el = picture(el, "fig37_rf_esquema.png", 15.5)
el = caption(el, "Figura 37.", (
    "Repartiment de les dades i proves de validació del model de LAI. Els "
    "valors de R², RMSE i RRMSE són els que dona l'execució sobre els 379 "
    "registres amb LAI mesurat. El pas 4 no fa servir la partició dels "
    "passos 1 a 3: hi entren els 379 ceps i el que es deixa fora és una data "
    "sencera. Font: elaboració pròpia."
))
print("4.7.4 inserit  OK")

# ===========================================================================
# 5.1.5  Resultats
# ===========================================================================
el = P("La caiguda tampoc no és igual a tots els tractaments")._element
el = head(el, "5.1.5. Estimació del LAI dels ceps sense mesura")

el = body(el, (
    "La validació creuada dona un coeficient de determinació mitjà de 0,352 "
    "amb una desviació de 0,089 entre les cinc parts, i un error quadràtic "
    "mitjà de 0,135 ± 0,012 unitats de LAI. Les cinc parts van de 0,25 a "
    "0,46, un marge que és el que es pot esperar amb seixanta ceps per part. "
    "Sobre els 76 ceps reservats, que el model no ha vist en cap moment, el "
    "coeficient baixa a 0,308 i l'error puja a 0,173, un 8,3 % del LAI mitjà, "
    "amb un biaix de +0,034. Deixant fora una data sencera cada vegada el "
    "coeficient queda en 0,199 i l'error en 0,161, un 7,6 %."
))

el = table(el, [
    ["Prova", "Què mesura", "n", "R²", "RMSE", "RRMSE", "Biaix"],
    ["Validació creuada de 5 parts",
     "error esperat mentre encara es tria el nombre d'arbres i les variables",
     "303", "0,352 ± 0,089", "0,135 ± 0,012", "6,4 %", "—"],
    ["Test",
     "error en ceps reservats des del principi, mirat un sol cop",
     "76", "0,308", "0,173", "8,3 %", "+0,034"],
    ["Deixant fora una data sencera",
     "error que caldria esperar en un vol nou de la mateixa parcel·la",
     "379", "0,199", "0,161", "7,6 %", "—"],
], [Cm(4.3), Cm(5.4), Cm(1.1), Cm(2.3), Cm(2.3), Cm(1.5), Cm(1.5)])

el = caption(el, "Taula 22.", (
    "Ajust del model de bosc aleatori per al LAI en les tres proves de "
    "validació. El RMSE va en unitats de LAI i el RRMSE és el mateix error "
    "expressat com a percentatge del LAI mitjà dels ceps de la prova. El "
    "biaix és la mitjana de la diferència entre el valor estimat i el "
    "mesurat. Font: elaboració pròpia a partir dels 379 registres amb LAI "
    "derivat de la fIPAR diària."
))

el = body(el, (
    "L'error per data del tercer exercici reparteix la qualitat de manera "
    "desigual. Els dos vols de juliol són els que surten millor, amb errors "
    "de 0,099 el 23 i de 0,102 el 20, i el pitjor és el del 3 de juny, amb "
    "0,215 i un biaix de +0,113, que és el vol amb el processament diferent "
    "de la resta. Els dos vols d'agost tenen el biaix de signe contrari, "
    "−0,135 el 12 i −0,025 el 13, de manera que el model tendeix a "
    "subestimar el LAI quan la capçada és la més gran de la campanya."
))

el = body(el, (
    "El pes de les cinc variables al model final confirma que l'estimació "
    "s'aguanta sobre la geometria de la capçada. La fracció de coberta "
    "aporta el 30,6 % de la reducció de l'error, l'alçada màxima el 27,4 % i "
    "l'alçada mitjana el 16,2 %, de manera que entre les tres sumen gairebé "
    "tres quartes parts. El SAVI, que és l'única variable espectral del joc, "
    "en recull el 14,9 %, i la relació entre amplada i alçada el 10,9 % "
    "restant."
))

el = picture(el, "fig39_rf_test.png", 16.0)
el = caption(el, "Figura 39.", (
    "LAI mesurat contra LAI estimat pel bosc aleatori als 76 ceps de test "
    "(A) i pes de cada variable d'entrada al model final (B). La línia "
    "discontínua és la 1:1. El pes és la contribució de cada variable a la "
    "reducció de l'error als cent arbres. Font: elaboració pròpia."
))

el = body(el, (
    "El núvol de punts de la Figura 39A ensenya el que els coeficients de "
    "determinació amaguen. El model acosta tots els ceps a la mitjana: la "
    "recta d'ajust sobre els ceps de test té un pendent de 0,32, i la "
    "desviació estàndard dels valors estimats, 0,114, és un 45 % més petita "
    "que la dels mesurats, 0,207. Els ceps amb el LAI més baix surten "
    "sobreestimats i els de dalt, subestimats, cosa habitual en models "
    "d'aquest tipus quan les variables d'entrada expliquen una part modesta "
    "de la variació. Tot i això, l'error absolut mitjà és de 0,137 unitats i "
    "el 70 % dels ceps de test queden a menys de 0,2 del valor mesurat."
))

el = body(el, (
    "Aquests coeficients de determinació s'han de llegir amb el rang de la "
    "variable al davant. El LAI dels ceps mesurats es mou entre 1,61 i 2,53, "
    "amb una desviació estàndard de 0,180, que és un coeficient de variació "
    "del 8,5 %. Amb una variable tan poc dispersa, un error de 0,17 ja "
    "consumeix bona part de la variació disponible, i el coeficient de "
    "determinació en surt castigat encara que l'error en termes absoluts "
    "sigui petit. Per a l'ús que se'n fa aquí, que és donar un LAI de "
    "partida al balanç d'energia, el que importa és aquest error absolut."
))

el = body(el, (
    "Aplicat als 925 ceps sense mesura, el model dona valors d'entre 1,78 i "
    "2,36, amb una mitjana de 2,11, i reprodueix la progressió estacional "
    "que ja mostraven els ceps mesurats. Als ceps de l'assaig ADAPTEX la "
    "mitjana puja de 2,05 el 3 de juny a 2,05 el 30 de juny, 2,10 el 23 de "
    "juliol i 2,14 el 12 d'agost; als blocs de visió per computador i zones "
    "de vigor, de 2,02 el 3 de juny a 2,10 el 29 de juny, 2,18 el 20 de "
    "juliol i 2,20 el 13 d'agost. Cap dels 925 registres queda sense "
    "estimació, perquè tots tenen les cinc variables d'entrada."
))
print("5.1.5 inserit  OK")

# ===========================================================================
# 6.5  Limitacions
# ===========================================================================
el = P("Tots els resultats corresponen a una sola campanya i a una sola "
       "parcel·la")._element
el = body(el, (
    "El LAI dels ceps que no es van mesurar arrossega dues incerteses "
    "encadenades. La primera és la de la relació logarítmica entre el LAI i "
    "la fIPAR diària de l'apartat 4.7.3, que és la que fixa el valor que el "
    "bosc aleatori aprèn a reproduir: el model no estima el LAI real sinó el "
    "que aquella equació donaria. La segona és la del model mateix, de 0,16 "
    "a 0,17 unitats de LAI segons la prova. Les dues juntes aconsellen "
    "prendre el LAI dels 925 ceps com una estimació de la mida de la "
    "capçada, útil per alimentar el balanç d'energia i per comparar "
    "tractaments, i no com una mesura. Els ceps de l'assaig ADAPTEX que "
    "entren al fitxer del TSEB-2T no depenen d'aquesta cadena, perquè el seu "
    "LAI surt directament de la fIPAR mesurada amb ceptòmetre."
))
print("6.5 ampliat  OK")

# ===========================================================================
# referències creuades
# ===========================================================================
for sub, antic, nou in [
    ("El LAI no surt directament de cap índex espectral",
     "del model de Random Forest de l'apartat 4.8",
     "del model de bosc aleatori de l'apartat 4.7.4"),
    ("Els fitxers de tots els blocs, junts, formen el conjunt de dades",
     "el model de Random Forest descrit a l'apartat 4.8",
     "el model de bosc aleatori descrit a l'apartat 4.7.4"),
]:
    p = P(sub)
    set_text(p, p.text.replace(antic, nou))
print("referències creuades corregides  OK")

doc.save(PATH)
print("\nDesat:", PATH)
