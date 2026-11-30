# -*- coding: utf-8 -*-
"""Fase 47: treu la comparació basada en el Shuttleworth-Wallace i ajusta les conclusions."""
import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
doc = docx.Document(PATH)
FONT = "Arial"


def _font(run, size=12):
    run.font.name = FONT; run.font.size = Pt(size)
    rpr = run._element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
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
        p.runs[0].text = t; _font(p.runs[0])
    else:
        _font(p.add_run(t))
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


# la comparació amb la transpiració potencial de Shuttleworth i Wallace no se
# sosté, perquè aquella variant queda marcada com a fora de límits
set_text(P("La comparació que sí que és directa és amb la component de transpiració"), (
    "La prova més útil és aplicar la relació de l'article a les dades "
    "d'aquest assaig. Substituint-hi la fIPAR del migdia dels 472 registres "
    "s'obté un Kcb mitjà de 0,604, davant del 0,635 que dona la mesura, amb "
    "un biaix de +0,031 i un error quadràtic mitjà de 0,075. El biaix per vol "
    "val +0,010 el 30 de juny, −0,002 el 23 de juliol i −0,004 el 12 d'agost, "
    "i només se'n surt el 3 de juny, amb +0,119, que és també el vol amb el "
    "processament diferent i amb la meteorologia de l'altra estació. Que una "
    "relació ajustada amb lisímetre a Badajoz reprodueixi amb aquest marge el "
    "consum estimat amb balanç d'energia a Raimat dona suport a transferir "
    "coeficients de cultiu entre vinyes de Tempranillo quan es fa sobre un "
    "descriptor de la capçada i no sobre el calendari."
))
print("comparació amb el S-W substituïda  OK")

# el paràgraf que ja feia aquest càlcul deixa de duplicar-lo
set_text(P("Aplicant la primera equació a la fIPAR dels 472 registres d'aquest assaig"), (
    "Aquesta coincidència s'ha de llegir amb el Ks al davant. El Kcb de "
    "l'article és basal i sense estrès, i el coeficient d'aquest treball "
    "incorpora la reducció per dèficit hídric, amb un Ks mitjà de campanya de "
    "0,785. Que el coeficient mesurat quedi per damunt del Kcb estimat, i no "
    "per sota com faria esperar aquell Ks, indica que la relació de l'article "
    "infravalora la capçada d'aquest assaig en el tram baix de fIPAR, cosa "
    "coherent amb el que mostra l'apartat següent sobre la densitat de la "
    "paret vegetal."
))
print("paràgraf del biaix reescrit  OK")

# conclusions
set_text(P("El coeficient de cultiu es pot estimar a partir de la fracció de radiació interceptada"), (
    "El coeficient de cultiu es pot estimar a partir de la mida de la "
    "capçada mesurada amb dron. La fracció de coberta és el millor "
    "descriptor, amb Kc = 0,0097 · fc(%) + 0,376 i un coeficient de "
    "determinació de 0,814 sobre les vint mitjanes de tractament i data, i "
    "amb determinacions d'entre 0,983 i 0,996 dins de cada vol. La fracció de "
    "radiació interceptada al migdia dona Kc = 0,0071 · fIPAR(%) + 0,370 amb "
    "0,688."
))
set_text(P("L'estimació del coeficient de cultiu basal a partir de la relació de Picón-Toro"), (
    "La relació de Picón-Toro et al. (2012) entre el coeficient de cultiu "
    "basal i la radiació interceptada reprodueix el consum estimat en tres "
    "dels quatre vols, amb un biaix inferior a 0,011. El pendent de la "
    "relació amb la fracció de coberta del primer vol, 0,0168, coincideix amb "
    "el que donen els lisímetres de López-Urrea et al. (2012) i de Williams i "
    "Ayars (2005), al voltant de 0,017, i en els vols posteriors s'aplana a "
    "mesura que el potencial de tija baixa."
))
print("conclusions 4 i 5 actualitzades  OK")

doc.save(PATH)
print("Desat:", PATH)
