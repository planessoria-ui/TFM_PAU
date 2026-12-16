# -*- coding: utf-8 -*-
"""
Fase 51: les dues execucions del TSEB-2T, complementàries.

  - 4.7.4 diu per a què serveix el bosc aleatori i que el balanç d'energia
    s'executa dues vegades, una amb cada origen del LAI
  - 4.8 recull quina columna canvia entre les dues execucions
  - nou apartat 5.3.4 amb la Taula 25 i la Figura 42
  - 6.4 recull què aporta tenir-ne dues

Els números surten de base_tseb_rf_2026.csv i de figures_tseb_rf.py.
"""
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
FIG = "/home/user/TFM_PAU/figures/"
doc = docx.Document(PATH)
_PARENT = doc.paragraphs[0]._parent
VERMELL = RGBColor(0xC0, 0x00, 0x00)


def _font(run, size=12, bold=False, color=None):
    run.font.name = "Arial"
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


def after(el, style=None):
    new = OxmlElement('w:p')
    el.addnext(new)
    p = Paragraph(new, _PARENT)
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
# 4.7.4: per a què serveix el model i les dues execucions
# ===========================================================================
p = P("La relació de l'apartat anterior només arriba on hi ha lectura")
set_text(p, (
    "La relació de l'apartat anterior només arriba on hi ha lectura de "
    "ceptòmetre. De les 1.304 parelles de cep i data que cobreixen els quatre "
    "blocs de la parcel·la, 379 en tenen i 925 no, i el balanç d'energia "
    "demana un valor de LAI per a cada cep i cada vol. Per cobrir aquesta "
    "diferència s'ha entrenat un model de bosc aleatori, o Random Forest, que "
    "aprèn la relació entre el que la imatge del dron veu de cada cep i el "
    "LAI allà on s'ha pogut mesurar, i després l'aplica a la resta. "
    "L'objectiu no és substituir la mesura sinó estendre-la: donar un LAI "
    "propi a cada cep allà on només n'hi ha un per parcel·la elemental, i "
    "poder cobrir amb el mateix procediment els ceps de fora de l'assaig, on "
    "no s'ha passat mai el ceptòmetre."
))

el = P("La resta de paràmetres es van deixar com venen per defecte")._element
el = body(el, (
    "Amb els dos orígens de LAI disponibles, el balanç d'energia s'ha "
    "executat dues vegades. La primera manté el LAI com a mesura: el valor "
    "de la parcel·la elemental, derivat de la fIPAR del ceptòmetre, s'aplica "
    "als sis ceps de la parcel·la, i és la que dona els resultats dels "
    "apartats 5.3.1 a 5.3.3. La segona fa servir el LAI que el bosc aleatori "
    "estima per a cada cep, i és la de l'apartat 5.3.4. Les dues són "
    "complementàries i responen preguntes diferents. La primera no barreja "
    "cap valor estimat amb les mesures de camp i deixa la parcel·la "
    "elemental com a unitat, que és la del disseny experimental. La segona "
    "comprova fins a quin punt els resultats depenen de mantenir el LAI "
    "constant dins de la parcel·la, i és l'única que es pot estendre als "
    "ceps de la resta de la finca."
))
print("4.7.4 ampliat  OK")

# ===========================================================================
# 4.8: quina columna canvia
# ===========================================================================
el = P("Les columnes vénen de tres llocs")._element
el = body(el, (
    "De tot el fitxer, la columna del LAI és l'única que canvia entre les "
    "dues execucions de l'apartat 4.7.4. La geometria de la capçada, les "
    "temperatures i la meteorologia són les mateixes, de manera que "
    "qualsevol diferència entre les dues sèries de resultats surt d'aquesta "
    "columna i no de cap altra."
))
print("4.8 ampliat  OK")

# ===========================================================================
# 5.3.4
# ===========================================================================
el = P("La partició entre transpiració i evaporació que dona el model deixa")._element
el = head(el, "5.3.4. L'evapotranspiració amb el LAI de cada cep")

el = body(el, (
    "Les xifres dels tres apartats anteriors surten de l'execució amb el LAI "
    "mesurat, el que comparteixen els sis ceps de cada parcel·la elemental. "
    "Repetint l'execució amb el LAI que el bosc aleatori dona a cada cep, i "
    "recalculant l'ETp amb aquests mateixos valors, s'obté una segona sèrie "
    "d'evapotranspiració, de coeficient de cultiu i d'índexs. La Taula 25 "
    "les posa una al costat de l'altra."
))

el = caption(el, "Taula 25.", (
    "Evapotranspiració real diària per tractament de maneig de capçada i "
    "data de vol en les dues execucions del model: amb el LAI mesurat, que "
    "és el mateix per als sis ceps de la parcel·la elemental, i amb el LAI "
    "que el bosc aleatori estima per a cada cep. La darrera columna és el "
    "coeficient de cultiu mitjà de la campanya, calculat vol a vol amb l'ETo "
    "del dia. Font: elaboració pròpia."
))
el = table(el, [
    ["Tractament", "Origen del LAI", "03/06", "30/06", "23/07", "12/08",
     "Mitjana", "Kc de campanya"],
    ["Sense esporga (C)", "mesurat per parcel·la", "4,266", "4,947", "4,726",
     "4,516", "4,614", "0,747"],
    ["", "bosc aleatori per cep", "4,283", "4,788", "4,481", "4,404", "4,489",
     "0,727"],
    ["Esporga lleugera (ELL)", "mesurat per parcel·la", "3,660", "4,714",
     "4,512", "4,339", "4,306", "0,695"],
    ["", "bosc aleatori per cep", "3,750", "4,620", "4,282", "4,232", "4,221",
     "0,682"],
    ["Esporga mitjana (EM)", "mesurat per parcel·la", "3,567", "4,269",
     "3,947", "3,960", "3,936", "0,637"],
    ["", "bosc aleatori per cep", "3,664", "4,225", "3,740", "3,941", "3,892",
     "0,631"],
    ["Esporga severa (ES)", "mesurat per parcel·la", "3,139", "3,665",
     "3,295", "3,479", "3,394", "0,550"],
    ["", "bosc aleatori per cep", "3,215", "3,682", "3,101", "3,445", "3,361",
     "0,545"],
    ["Esporga severa i desfullat (ES+DV)", "mesurat per parcel·la", "3,216",
     "3,659", "3,170", "3,450", "3,374", "0,547"],
    ["", "bosc aleatori per cep", "3,288", "3,660", "3,022", "3,446", "3,354",
     "0,545"],
], [Cm(4.0), Cm(3.4), Cm(1.5), Cm(1.5), Cm(1.5), Cm(1.5), Cm(1.5), Cm(1.9)])

el = body(el, (
    "Les dues sèries diuen el mateix. L'ordre dels tractaments es manté a "
    "les quatre dates, les mitjanes de campanya es mouen entre un 0,6 i un "
    "2,7 % i el conjunt dels 472 registres baixa un 1,6 %. Sobre les vint "
    "mitjanes de tractament i data, els coeficients de cultiu de les dues "
    "execucions correlacionen amb un coeficient de 0,978, un pendent de 0,96 "
    "i un biaix de −0,009, i els índexs d'estrès hídric, amb 0,985 i +0,013 "
    "(Figura 42A). Amb el LAI per cep la transpiració de la parcel·la "
    "elemental deixa de ser uniforme: la desviació de l'ETa entre els sis "
    "ceps d'una mateixa parcel·la puja de 0,180 a 0,195 mm/d."
))

el = body(el, (
    "La diferència entre les dues execucions es llegeix bé cep a cep. A tres "
    "dels quatre vols la variació de l'ETa és exactament la que explica la "
    "variació del LAI, amb pendents d'entre 0,55 i 0,68 mm/d per unitat de "
    "LAI, ordenades a l'origen nul·les i coeficients de determinació d'entre "
    "0,961 i 0,991. Allà on el bosc aleatori puja el LAI, l'ETa puja; allà on "
    "el baixa, baixa. És el comportament que s'ha d'esperar quan l'única "
    "columna que canvia al fitxer d'entrada és el LAI."
))

el = body(el, (
    "El vol del 23 de juliol se'n surt. El LAI mitjà hi és pràcticament el "
    "mateix en les dues execucions, 2,095 contra 2,097, i en canvi l'ETa "
    "baixa 0,205 mm/d, un 5 %, a tots cinc tractaments. La regressió "
    "cep a cep manté el pendent dels altres vols, 0,569, però hi apareix una "
    "ordenada de −0,206 mm/d, és a dir, un desplaçament comú a tots els ceps "
    "que no té res a veure amb el LAI."
), color=VERMELL)

el = body(el, (
    "[A VERIFICAR] Comproveu quina temperatura de dosser porta el fitxer "
    "d'entrada del 23 de juliol en aquesta segona execució. Si hi ha entrat "
    "el mínim dels ceps de control en lloc del cep 74, que és el d'esporga "
    "lleugera 0,93 °C més fred que es fa servir a la primera execució i que "
    "ja queda marcat a l'apartat 4.6.4, el desplaçament quedaria explicat i "
    "seria la segona sèrie la que seguiria el criteri de l'apartat."
), color=VERMELL)

el = body(el, (
    "Aquest desplaçament és també el que afebleix la relació agrupada entre "
    "el coeficient de cultiu i la fracció de coberta. Amb el LAI mesurat, "
    "les vint mitjanes donen Kc = 0,0097 · fc(%) + 0,376 amb un coeficient "
    "de determinació de 0,814; amb el LAI per cep, Kc = 0,0084 · fc(%) + "
    "0,401 amb 0,644, perquè el núvol del 23 de juliol baixa 0,031 en "
    "coeficient sense que la fracció de coberta es mogui. Amb la radiació "
    "interceptada passa el mateix, de 0,688 a 0,522."
))

el = body(el, (
    "El que no canvia és l'estructura dins de cada vol, que és on es recolza "
    "l'argument dels apartats anteriors. La relació entre el coeficient i la "
    "fracció de coberta continua essent gairebé exacta en totes dues "
    "execucions, amb determinacions d'entre 0,969 i 0,995, i el pendent "
    "s'aplana al llarg de la campanya de la mateixa manera: de 0,0168 a "
    "0,0112, 0,0103 i 0,0090 amb el LAI mesurat, i de 0,0159 a 0,0098, 0,0098 "
    "i 0,0081 amb el del bosc aleatori (Figura 42B). Per això els resultats "
    "que es reporten als apartats 5.3.1 a 5.3.3 i a les conclusions són els "
    "de la primera execució, la que no barreja estimacions amb les mesures "
    "de camp, i aquesta segona serveix per mostrar que no depenen de com hi "
    "ha entrat el LAI."
))

el = picture(el, "fig42_tseb_rf.png", 16.5)
el = caption(el, "Figura 42.", (
    "Les dues execucions del model comparades. A: coeficient de cultiu de "
    "les vint mitjanes de tractament i data, amb el LAI mesurat per "
    "parcel·la a l'eix horitzontal i el del bosc aleatori per cep al "
    "vertical; la línia discontínua és la 1:1 i els triangles del 23 de "
    "juliol són els que se'n separen. B: pendent de la relació entre el "
    "coeficient de cultiu i la fracció de coberta dins de cada vol, amb les "
    "dues execucions. Font: elaboració pròpia."
))
print("5.3.4 inserit  OK")

# ===========================================================================
# 6.4: què aporta tenir-ne dues
# ===========================================================================
el = P("La coincidència té un límit que convé dir")._element
el = body(el, (
    "Tenir el balanç resolt amb dos orígens de LAI dona una mesura de fins a "
    "quin punt la lectura de l'assaig depèn d'aquesta entrada. L'ordre dels "
    "tractaments, la magnitud del consum i l'aplanament del pendent del "
    "coeficient de cultiu al llarg de la campanya surten iguals tant si el "
    "LAI entra com una mesura per parcel·la com si entra estimat cep a cep, "
    "amb coeficients de cultiu que correlacionen a 0,978 sobre les vint "
    "mitjanes. El que sí que depèn de l'entrada és la relació agrupada entre "
    "el coeficient i la fracció de coberta, que passa de 0,814 a 0,644 per "
    "un desplaçament d'un sol vol. Una relació ajustada sobre quatre dates "
    "amb cinc punts cadascuna és sensible al que passi en una d'elles, i "
    "això val tant per a aquest treball com per a les relacions publicades "
    "amb què es compara a l'apartat 6.1."
))
print("6.4 ampliat  OK")

doc.save(PATH)
print("\nDesat:", PATH)
