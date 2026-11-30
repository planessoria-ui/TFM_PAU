# -*- coding: utf-8 -*-
"""Fase 45: refresca les imatges de les figures 27, 28 i 29 i els seus peus."""
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PATH = "/home/user/TFM_PAU/TFM_Pau_Planes_IRTA_v8.docx"
FIG = "/home/user/TFM_PAU/figures/"
doc = docx.Document(PATH)
FONT = "Arial"


def _font(run, size=12, bold=False):
    run.font.name = FONT; run.font.size = Pt(size); run.font.bold = bold
    rpr = run._element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(a), FONT)


def idx(sub):
    for i, p in enumerate(doc.paragraphs):
        if sub in p.text:
            return i
    raise LookupError(sub[:60])


def refresca(cap_sub, nom, cm):
    """Substitueix la imatge que hi ha just abans del peu."""
    i = idx(cap_sub)
    for j in range(i - 1, i - 4, -1):
        p = doc.paragraphs[j]
        if p._p.findall('.//' + qn('w:drawing')):
            for r in p.runs:
                r._element.getparent().remove(r._element)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(FIG + nom, width=Cm(cm))
            print("   imatge refrescada:", nom)
            return
    raise LookupError("cap imatge abans de " + cap_sub[:40])


def set_cap(cap_sub, cap, text):
    p = doc.paragraphs[idx(cap_sub)]
    for r in p.runs:
        r._element.getparent().remove(r._element)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    _font(p.add_run(cap), 10, bold=True)
    _font(p.add_run(" " + text), 10)


refresca("Figura 27. Evolució de l'evapotranspiració real", "fig27_eta_kc.png", 16.0)
refresca("Figura 28. Coeficient de cultiu contra fracció de radiació", "fig28_kc_vs_fipar.png", 16.0)
refresca("Figura 29. Potencial hídric de tija al migdia i índex d'estrès", "fig29_psi_cwsi.png", 16.0)

set_cap("Figura 28. Coeficient de cultiu contra fracció de radiació", "Figura 28.",
        "Coeficient de cultiu contra fracció de radiació interceptada, amb la "
        "lectura directa del ceptòmetre al migdia solar (A) i amb la fIPAR "
        "integrada al dia pel model d'Oyarzún (B). Cada punt és la mitjana "
        "d'un tractament en un vol, les rectes contínues són l'ajust de cada "
        "vol i la discontínua, l'ajust conjunt de les vint observacions. "
        "Font: elaboració pròpia.")
set_cap("Figura 29. Potencial hídric de tija al migdia i índex d'estrès", "Figura 29.",
        "Potencial hídric de tija al migdia (A) i índex d'estrès hídric del "
        "cultiu (B) per tractament al llarg de la campanya. La banda vertical "
        "marca l'inici del reg deficitari controlat, el 20 de juliol. "
        "Font: elaboració pròpia.")

# Taula 19: precisar que la fIPAR de la taula és la del migdia solar
t19 = [t for t in doc.tables
       if t.cell(0, 0).text.strip() == "Variable i tractament"
       and "Coeficient de cultiu" in t._tbl.xml][0]
for r in t19.rows:
    if r.cells[0].text.strip().startswith("Fracció de radiació interceptada"):
        c = r.cells[0]; pp = c.paragraphs[0]
        mida = 9
        for rn in pp.runs:
            if rn.font.size is not None:
                mida = rn.font.size.pt; break
        for rn in pp.runs:
            rn._element.getparent().remove(rn._element)
        _font(pp.add_run("Radiació interceptada al migdia solar, fIPAR (%)"), mida, bold=True)
        print("   fila de la fIPAR precisada")

doc.save(PATH)
print("Desat:", PATH)
