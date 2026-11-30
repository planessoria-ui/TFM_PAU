# -*- coding: utf-8 -*-
"""
Fase 43: blocs de l'àrea foliar, la radiació interceptada i el NDVI, i el
bloc del coeficient de cultiu contra la fracció de coberta.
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
# 5.1.3 Àrea foliar i radiació interceptada
# ===========================================================================
anc = P("Les temperatures de dosser i de sòl que surten d'aquest mateix processament")
set_text(anc, (
    "Les temperatures de dosser i de sòl que surten d'aquest mateix "
    "processament no es presenten per tractament, perquè la de dosser entra al "
    "model com un sol valor per vol, pel criteri explicat a l'apartat 4.8, i "
    "perquè la comparació amb el termòmetre d'infraroig encara té el biaix "
    "pendent de l'apartat 4.6. El que en depèn es troba als apartats 5.3 i 5.4."
))
el = anc._element

el = head(el, "5.1.3. Índex d'àrea foliar i radiació interceptada")

el = body(el, (
    "L'índex d'àrea foliar i la fIPAR ordenen els tractaments igual que la "
    "fracció de coberta i mantenen l'ordre a les quatre dates (Figura 33). El "
    "LAI va d'1,75 a l'esporga severa amb desfullat el 3 de juny fins a 2,43 "
    "al tractament sense esporga el 12 d'agost, i la fIPAR diària, del 41 % al "
    "71 % entre els mateixos extrems. Les dues variables surten de la mateixa "
    "lectura de ceptòmetre, de manera que la seva coincidència no és una "
    "comprovació independent: el LAI és la fIPAR diària passada per l'equació "
    "logarítmica de l'apartat 4.7.3."
))

el = picture(el, "fig33_lai_fipar.png", 16.0)
el = caption(el, "Figura 33.", (
    "Índex d'àrea foliar (A) i fracció de radiació fotosintèticament activa "
    "interceptada al llarg del dia (B), per tractament de maneig de capçada i "
    "data de vol. Cada punt és la mitjana de les quatre parcel·les elementals "
    "del tractament i les barres del panell A, la seva desviació estàndard. "
    "Font: elaboració pròpia."))

el = body(el, (
    "El 23 de juliol totes dues variables retrocedeixen en quatre dels cinc "
    "tractaments. La fIPAR diària mitjana baixa un 5,1 % respecte del 30 de "
    "juny i el LAI, un 2,7 %, mentre la fracció de coberta puja un 8,6 %. Les "
    "dues mesures descriuen parts diferents de la planta. La fracció de "
    "coberta surt de les imatges del dron, que miren el dosser des del nadir i "
    "recullen sobretot la part alta de la paret vegetal. La fIPAR es mesura "
    "amb el ceptòmetre a terra, sota el dosser, i integra tota l'alçada de la "
    "paret, de manera que respon a la porositat interior i no només a la "
    "superfície ocupada. Aquell mateix dia el potencial de tija mitjà és de "
    "−0,93 MPa, 0,21 MPa més negatiu que al vol anterior, i la paret deixa "
    "passar més radiació sense que la superfície vista des de dalt es "
    "redueixi. L'enrotllament i la reorientació de les fulles sota dèficit "
    "hídric expliquen aquesta combinació."
))

el = body(el, (
    "L'estimació del LAI va passar per tres vies abans d'arribar a la que "
    "s'utilitza (Figura 36). La inversió de la formulació de Campbell i Norman "
    "dona una mitjana de 0,89 m² m⁻² sobre els 472 registres, que és el 41 % "
    "del valor final i queda molt per sota del LAI mesurat fulla a fulla als "
    "ceps defoliats. La inversió que incorpora el mateix ceptòmetre puja fins "
    "a 1,69, el 80 % del valor final, i continua subestimant. Totes dues "
    "arrosseguen un índex d'agrupament massa baix per a una paret vegetal "
    "discontínua com la de l'assaig, on la fulla no es reparteix "
    "uniformement sobre el terreny sinó que es concentra a la filera. La "
    "relació empírica directa amb la fIPAR diària, ajustada sobre els quinze "
    "ceps defoliats, dona 2,10 de mitjana i és la que s'ha utilitzat. La "
    "correcció de la inversió del ceptòmetre amb la recta empírica del full de "
    "càlcul hi arriba molt a prop, amb 2,08, cosa que dona confiança a "
    "l'ordre de magnitud."
))

el = picture(el, "fig36_lai_metodes.png", 16.0)
el = caption(el, "Figura 36.", (
    "Comparació dels mètodes d'estimació del LAI sobre els 118 ceps de "
    "l'assaig i els quatre vols. (A) mitjana i desviació estàndard de cada "
    "mètode; (B) cada estimació contra la que s'obté de la relació empírica "
    "amb la fIPAR diària, amb la recta 1:1 de referència. Font: elaboració "
    "pròpia."))

# ===========================================================================
# 5.1.4 NDVI de dosser
# ===========================================================================
el = head(el, "5.1.4. NDVI de dosser")

el = body(el, (
    "El NDVI de dosser baixa de manera continuada als quatre vols i a tots "
    "cinc tractaments (Figura 34). Al tractament sense esporga passa de 0,837 "
    "a 0,710 i a l'esporga severa amb desfullat, de 0,775 a 0,644. La caiguda "
    "no indica pèrdua de capçada, perquè aquest índex es calcula només sobre "
    "els píxels classificats com a dosser i per tant no mesura quina proporció "
    "de sòl queda coberta."
))

el = picture(el, "fig34_ndvi.png", 16.0)
el = caption(el, "Figura 34.", (
    "NDVI de dosser per tractament i data de vol (A) i la seva relació amb el "
    "potencial hídric de tija al migdia sobre les vint combinacions de "
    "tractament i data (B). El NDVI es calcula només sobre els píxels "
    "classificats com a dosser. Font: elaboració pròpia."))

el = body(el, (
    "Amb valors d'entre 0,77 i 0,84 al primer vol, l'índex es troba per damunt "
    "del llindar on satura respecte de l'àrea foliar: deixa de respondre a la "
    "quantitat de fulla i passa a respondre al seu contingut en clorofil·la. "
    "Aquest contingut disminueix al llarg de la campanya per l'envelliment de "
    "la fulla a partir del verolat, per la remobilització de nitrogen cap al "
    "raïm i pel dèficit hídric, que degrada la clorofil·la i canvia "
    "l'orientació de la fulla."
))

el = body(el, (
    "Les correlacions ho confirmen des de dos costats. Dins de cada vol el "
    "NDVI correlaciona amb la fracció de coberta, l'àrea foliar i el "
    "coeficient de cultiu amb coeficients d'entre 0,73 i 0,996, de manera que "
    "ordena els tractaments igual que la resta de variables estructurals. "
    "Entre vols la correlació canvia de signe i val −0,991 amb la fracció de "
    "coberta, −0,898 amb l'àrea foliar i −0,905 amb la fIPAR del migdia. "
    "Posant les vint combinacions de tractament i data alhora, les dues "
    "tendències es cancel·len i la correlació amb la fracció de coberta cau a "
    "0,146. Amb el potencial hídric de tija, en canvi, val 0,998 sobre les "
    "mitjanes dels quatre vols i 0,855 sobre les vint observacions. De totes "
    "les variables d'aquest treball, el NDVI de dosser és l'única que segueix "
    "l'estat hídric i no la mida de la capçada."
))

el = body(el, (
    "La caiguda tampoc no és igual a tots els tractaments. Els dos "
    "d'esporga severa perden entre el 17,0 i el 18,7 % del seu NDVI inicial, "
    "l'esporga mitjana el 17,4 %, el tractament sense esporga el 15,2 % i "
    "l'esporga lleugera el 12,3 %. La magnitud de la caiguda correlaciona amb "
    "la densitat de la paret vegetal, mesurada com el quocient entre l'àrea "
    "foliar i la fracció de coberta, amb un coeficient de 0,78: com més "
    "atapeïda és la paret, més autoombrejament hi ha i abans senescen les "
    "fulles interiors. Són també els tractaments que, segons l'apartat 5.4, "
    "reben menys aigua de la que consumirien."
))
print("5.1.3 i 5.1.4 inserits  OK")

doc.save(PATH)
print("Desat:", PATH)
