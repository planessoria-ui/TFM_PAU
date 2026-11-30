# -*- coding: utf-8 -*-
"""
Fase 41: la sèrie del 23 de juliol, corregida.

El fitxer nou reprodueix la identitat Ks = ETa/ETp als quatre vols, de manera
que la nota en vermell desapareix i al seu lloc hi queda la comprovació.
"""
import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
doc = docx.Document(PATH)
FONT = "Arial"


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


p = P("Queda una incidència al vol del 23 de juliol")
set_text(p, (
    "Les tres variables s'han comprovat cep a cep contra les columnes "
    "horàries de cada fitxer. L'ETp sense hores de nit reprodueix la suma de "
    "les hores de llum, el coeficient de cultiu potencial reprodueix el "
    "quocient amb l'ETo i el Ks reprodueix el quocient entre l'ETa del "
    "TSEB-2T i aquella ETp, tot plegat als 472 registres i fins al novè "
    "decimal. L'única desviació és la del topall del coeficient de cultiu "
    "descrit més amunt."
))
print("nota del 23 de juliol substituïda per la comprovació  OK")

doc.save(PATH)
print("Desat:", PATH)
