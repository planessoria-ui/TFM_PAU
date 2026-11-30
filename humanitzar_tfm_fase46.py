# -*- coding: utf-8 -*-
"""
Fase 46: la discussió contra la bibliografia.

El coeficient de cultiu es compara amb tres treballs que el relacionen amb la
mida de la capçada, i el model i els índexs d'estrès, amb els dos treballs que
han avaluat la variant de dues temperatures en vinya.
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


def head(el, text, nivell=3):
    p = after(el, 'Heading %d' % nivell)
    for r in p.runs:
        r._element.getparent().remove(r._element)
    _font(p.add_run(text), 14 if nivell == 2 else 13, bold=True)
    return p._element


def ref(el, text):
    p = after(el)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(6)
    _font(p.add_run(text), 12)
    return p._element


# ===========================================================================
# 6.1 reorganitzat
# ===========================================================================
h = P("6.1. El coeficient de cultiu en relació amb la bibliografia")
set_text(h, "6.1. El coeficient de cultiu en relació amb la bibliografia", size=14)
el = head(h._element, "6.1.1. La relació amb la fracció de coberta")

el = body(el, (
    "Tres treballs han relacionat el coeficient de cultiu de la vinya amb la "
    "superfície de sòl que ocupa la capçada, i tots tres el troben lineal. "
    "López-Urrea et al. (2012) ho van fer amb un lisímetre de pesada en una "
    "vinya de Tempranillo a Albacete, amb un marc de 4,5 m² per cep i reg "
    "sense limitació, i van obtenir Kcb = 0,017 · CC(%) − 0,088 el 2007, "
    "Kcb = 0,013 · CC(%) + 0,013 el 2008 i Kcb = 0,017 · CC(%) − 0,024 el "
    "2009, amb coeficients de determinació de 0,95 a 0,99. Picón-Toro et al. "
    "(2012), amb un lisímetre a Badajoz i un marc de 3,0 m² per cep, van "
    "obtenir Kcb = 0,02 · GC(%) + 0,07 amb un coeficient de determinació de "
    "0,88. Williams i Ayars (2005), amb lisímetre a la vall de San Joaquín, "
    "van trobar que l'ombra projectada a terra al migdia explica el "
    "coeficient de cultiu millor que l'àrea foliar o que el LAI, amb un "
    "coeficient de determinació de 0,95 davant de 0,87."
))

el = body(el, (
    "L'ajust d'aquest assaig és Kc = 0,0097 · fc(%) + 0,376, amb un "
    "coeficient de determinació de 0,814 sobre les vint mitjanes de "
    "tractament i data. El pendent conjunt queda per sota del rang dels tres "
    "treballs, però el de cada vol per separat no ho fa: val 0,0168 el 3 de "
    "juny, que és pràcticament el 0,017 de López-Urrea et al. (2012), i "
    "després baixa a 0,0112, 0,0103 i 0,0090. El pendent conjunt, doncs, és "
    "una mitjana de quatre rectes que es van aplanant, i aquest aplanament "
    "segueix el potencial hídric de tija del vol amb una correlació de 0,96. "
    "Els tres treballs de referència van mesurar sense limitació hídrica, de "
    "manera que el seu pendent és comparable al del primer vol d'aquest "
    "assaig i no al dels posteriors."
))

el = body(el, (
    "L'ordenada a l'origen va en sentit contrari. Als lisímetres val entre "
    "−0,088 i +0,07, és a dir que amb la capçada reduïda a zero el "
    "coeficient tendeix a zero, i aquí val 0,376. Posat en valors absoluts, "
    "amb una fracció de coberta del 30 % aquest assaig dona 0,667, "
    "Picón-Toro et al. (2012) 0,670 i López-Urrea et al. (2012) entre 0,403 "
    "i 0,486. La coincidència amb el primer treball i la discrepància amb el "
    "segon tenen el mateix origen: Badajoz treballa amb un marc de 3,0 m² per "
    "cep i Albacete amb un de 4,5 m², mentre que aquest assaig en té 4,25 m², "
    "de manera que una mateixa fracció de coberta correspon a capçades de "
    "mida molt diferent. A això s'hi suma que l'ETa d'aquest treball surt del "
    "balanç d'energia amb una temperatura de dosser única per vol, que "
    "comprimeix les diferències entre tractaments i hi deixa un terra."
))

# ---------------------------------------------------------------- 6.1.2
el = head(el, "6.1.2. La relació amb la radiació interceptada i amb l'àrea foliar")

p = P("Picón-Toro et al. (2012) van determinar el coeficient de cultiu basal d'una vinya")
set_text(p, (
    "Picón-Toro et al. (2012) van determinar el coeficient de cultiu basal "
    "d'una vinya de Tempranillo amb un lisímetre de pesada durant cinc anys a "
    "Badajoz i el van relacionar amb tres descriptors de la capçada. Per a "
    "condicions de sòl sec i sense estrès van obtenir Kcb = 0,01 · fIPAR(%) + "
    "0,23 amb un coeficient de determinació de 0,68 sobre 54 observacions, i "
    "Kcb = 0,22 · LAI + 0,13 amb 0,81 sobre 36. El Kcb s'estabilitza al "
    "voltant de la unitat per damunt d'un LAI de 3."
))
el = p._element
p2 = P("Aplicant la primera equació a la fIPAR dels 472 registres d'aquest assaig")
el2 = p2._element

el = body(el, (
    "L'ajust d'aquest assaig amb la fIPAR del migdia solar és "
    "Kc = 0,0071 · fIPAR(%) + 0,370, amb un coeficient de determinació de "
    "0,688, pràcticament el mateix que el 0,68 de l'article. Les dues rectes "
    "es creuen a l'entorn del 45 % d'intercepció i divergeixen poc dins del "
    "rang mesurat: amb una fIPAR del 25 % aquest assaig dona 0,547 i "
    "Picón-Toro et al. (2012) 0,480; amb un 40 %, 0,653 i 0,630; i amb un "
    "55 %, 0,760 i 0,780. Amb l'àrea foliar la coincidència és semblant, "
    "0,537 davant de 0,526 amb un LAI d'1,8 i 0,732 davant de 0,658 amb un "
    "LAI de 2,4."
))

el = body(el, (
    "Cal situar l'assaig dins del rang de l'article. La vinya de Badajoz "
    "arriba a un LAI de 4,3 i a una fIPAR del 71 %, i aquest assaig es mou "
    "entre un LAI d'1,75 i 2,43 i una fIPAR d'entre el 22,7 i el 54,6 %. "
    "Ocupa, doncs, el tram ascendent de la corba de l'article i no arriba al "
    "replà, cosa que explica que la relació lineal hi funcioni bé."
))

# ---------------------------------------------------------------- 6.1.3
el = head(el2, "6.1.3. El coeficient d'aquest treball és un coeficient basal")

p = P("La coincidència, però, no s'ha de llegir com una equivalència directa")
set_text(p, (
    "Comparar aquests coeficients exigeix saber què hi ha a cada un. El de "
    "l'article és basal, és a dir que descriu la transpiració d'un cultiu "
    "sense estrès i amb el sòl sec, mentre que el d'aquest treball és el "
    "quocient entre l'ETa que dona el model i l'ETo del dia. En la "
    "descomposició de la FAO-56, Kc = Ks · Kcb + Ke, el terme d'evaporació "
    "del sòl és aquí pràcticament nul: la partició del TSEB-2T deixa "
    "l'evaporació entre el 0,00 i el 0,15 % de l'evapotranspiració segons la "
    "data (apartat 4.8), cosa coherent amb el reg per degoter i l'entrefilera "
    "seca. El coeficient d'aquest treball és, per tant, un coeficient basal "
    "afectat pel coeficient d'estrès, i la comparació amb els Kcb de "
    "lisímetre és directa un cop s'hi aplica el Ks de l'apartat 5.4."
))
print("6.1 reorganitzat  OK")

# ===========================================================================
# 6.4 nou: el model i els índexs d'estrès
# ===========================================================================
h = P("6.4. Limitacions i fonts d'incertesa")
el = h._element
set_text(h, "6.5. Limitacions i fonts d'incertesa", size=14)

p = P("Val la pena comprovar si l'aigua addicional del tractament sense esporga")
el = head(p._element, "6.4. El model de balanç energètic i els índexs d'estrès", nivell=2)

el = body(el, (
    "La tria del TSEB en la variant de dues temperatures es recolza en dos "
    "treballs. Nieto et al. (2019) van comparar quatre maneres de recuperar "
    "la temperatura del sòl i la del dosser a partir d'imatges tèrmiques i "
    "multiespectrals de dron en una vinya de Pinot noir, i van mostrar que "
    "les variants contextuals, que separen les dues temperatures a la imatge, "
    "permeten resoldre el balanç sense suposar prèviament quanta transpiració "
    "hi ha. Burchard-Levine et al. (2025) van portar la comparació al terreny "
    "dels índexs d'estrès en una vinya amb tres règims de reg, des del dèficit "
    "extrem fins a la sobredosi, i van trobar que els índexs derivats de la "
    "partició de fluxos funcionen molt millor amb la variant de dues "
    "temperatures que amb la de Priestley i Taylor: amb el potencial de tija, "
    "la correlació de rangs passa de 0,49 a 0,62."
))

el = body(el, (
    "Aquest assaig reprodueix aquelles dues observacions. La variant de "
    "Priestley i Taylor no troba cap flux latent positiu en 95 dels 472 "
    "registres i la de Shuttleworth i Wallace queda marcada com a fora de "
    "límits en tots (apartat 4.8), de manera que la de dues temperatures és "
    "l'única utilitzable amb aquestes imatges. I la correlació entre l'índex "
    "d'estrès i el potencial de tija sobre les vint mitjanes de tractament i "
    "data val −0,66, del mateix ordre que el 0,62 de Burchard-Levine et al. "
    "(2025) per a la mateixa variant i la mateixa variable de referència."
))

el = body(el, (
    "La coincidència té un límit que convé dir. En aquell treball els tres "
    "règims de reg generen estats hídrics molt diferents, i l'índex els ha de "
    "separar. Aquí el disseny busca precisament el contrari, mantenir tots "
    "els tractaments al mateix potencial, de manera que la variació "
    "disponible dins d'una data és petita i la correlació de 0,66 es "
    "construeix sobretot amb l'evolució estacional. L'índex d'aquest treball "
    "segueix bé el pas del temps i la resposta al reg deficitari, i dins "
    "d'una data mesura més aviat quina part de la seva pròpia demanda cobreix "
    "cada capçada, com explica l'apartat 5.4."
))
print("6.4 nou  OK")

# ===========================================================================
# 6.5 limitacions: treure el que ja està resolt
# ===========================================================================
p = P("El vol del 3 de juny no és comparable amb els altres tres quant als paràmetres")
set_text(p, (
    "El vol del 3 de juny no és comparable amb els altres tres quant als "
    "paràmetres estructurals, pels motius de l'apartat 5.1.1, i això afecta "
    "sobretot l'alçada del dosser. La fracció de coberta que entra al model "
    "és la combinada de l'apartat 4.6.2, és a dir el màxim entre la capa de "
    "NDVI i la màscara d'alçades, i el criteri només té efecte on la "
    "fotogrametria es queda curta, que són les capçades estretes dels "
    "tractaments severs."
))

p = P("La discussió es pot ampliar amb Bellvert et al.")
set_text(p, (
    "[A COMPLETAR] La discussió es pot ampliar amb Bellvert et al. (2014, "
    "2021), Belaid et al. (2025) i Choné et al. (2001), i amb la resta de "
    "resultats de l'assaig ADAPTEX (Blanco et al., 2025). També amb Netzer "
    "et al. (2009) i Ohana-Levi et al. (2022) per a l'evolució estacional del "
    "coeficient de cultiu en vinya, i amb Poblete-Echeverría i Ortega-Farias "
    "(2009) per a la partició entre transpiració i evaporació amb models de "
    "fonts múltiples."
), color=VERMELL)
print("6.5 actualitzat  OK")

# ===========================================================================
# Referències noves
# ===========================================================================
NOVES = [
    ("Blanco, V., Gutiérrez",
     "Burchard-Levine, V., Borra-Serrano, I., Peña, J. M., Kustas, W. P., "
     "Guerra, J. G., Dorado, J., Mesías-Ruiz, G., Herrezuelo, M., Mary, B., "
     "McKee, L. M., de Castro, A. I., Sánchez-Élez, S., & Nieto, H. (2025). "
     "Evaluating the precise grapevine water stress detection using unmanned "
     "aerial vehicles and evapotranspiration-based metrics. Irrigation "
     "Science, 43(1), 65–85. https://doi.org/10.1007/s00271-024-00931-9"),
    ("Kustas, W. P., & Norman, J. M. (1999)",
     "López-Urrea, R., Montoro, A., Mañas, F., López-Fuster, P., & Fereres, "
     "E. (2012). Evapotranspiration and crop coefficients from lysimeter "
     "measurements of mature 'Tempranillo' wine grapes. Agricultural Water "
     "Management, 112, 13–20. https://doi.org/10.1016/j.agwat.2012.05.009"),
    ("Monteith, J. L. (1977)",
     "Netzer, Y., Yao, C., Shenker, M., Bravdo, B.-A., & Schwartz, A. (2009). "
     "Water use and the development of seasonal crop coefficients for Superior "
     "Seedless grapevines trained to an open-gable trellis system. Irrigation "
     "Science, 27(2), 109–120. https://doi.org/10.1007/s00271-008-0124-1"),
    ("Oyarzún, R. A., Stöckle",
     "Ohana-Levi, N., Ben-Gal, A., Munitz, S., & Netzer, Y. (2022). Grapevine "
     "crop evapotranspiration and crop coefficient forecasting using linear "
     "and non-linear multiple regression models. Agricultural Water "
     "Management, 262, 107317. "
     "https://doi.org/10.1016/j.agwat.2021.107317"),
    ("Picón-Toro, J., González-Dugo",
     "Poblete-Echeverría, C., & Ortega-Farias, S. (2009). Estimation of actual "
     "evapotranspiration for a drip-irrigated Merlot vineyard using a "
     "three-source model. Irrigation Science, 28(1), 65–78. "
     "https://doi.org/10.1007/s00271-009-0183-y"),
    ("Tucker, C. J. (1979)",
     "Williams, L. E., & Ayars, J. E. (2005). Grapevine water use and the crop "
     "coefficient are linear functions of the shaded area measured beneath the "
     "canopy. Agricultural and Forest Meteorology, 132(3–4), 201–211. "
     "https://doi.org/10.1016/j.agrformet.2005.07.010"),
]
for anc, txt in NOVES:
    ref(P(anc)._element, txt)
    print("   referència afegida:", txt[:42])

doc.save(PATH)
print("\nDesat:", PATH)
