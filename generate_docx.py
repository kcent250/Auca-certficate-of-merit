"""
Generates CertificateOfGoodConduct.docx — mirrors the C# Program.cs design.
Run:  python3 generate_docx.py
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy, re

# ── Palette ────────────────────────────────────────────────────────────────
NAVY  = RGBColor(0x1A, 0x2B, 0x5E)
GOLD  = RGBColor(0xC9, 0xA8, 0x4C)
LIGHT = RGBColor(0xEA, 0xF0, 0xFB)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GRAY  = RGBColor(0x5A, 0x6A, 0x8A)

def hex_color(rgb: RGBColor) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"

# ── Low-level XML helpers ──────────────────────────────────────────────────
def set_cell_shading(cell, fill_hex: str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)

def set_cell_border(cell, *, top=None, bottom=None, left=None, right=None):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side, val in [('top',top),('bottom',bottom),('left',left),('right',right)]:
        el = OxmlElement(f'w:{side}')
        if val is None:
            el.set(qn('w:val'), 'none')
        else:
            el.set(qn('w:val'), val.get('val','single'))
            el.set(qn('w:sz'),  str(val.get('sz',4)))
            el.set(qn('w:color'), val.get('color','auto'))
        tcBorders.append(el)
    tcPr.append(tcBorders)

def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    m = OxmlElement('w:tcMar')
    for side, val in [('top',top),('bottom',bottom),('left',left),('right',right)]:
        e = OxmlElement(f'w:{side}')
        e.set(qn('w:w'), str(val))
        e.set(qn('w:type'), 'dxa')
        m.append(e)
    tcPr.append(m)

def set_cell_width(cell, width_dxa: int):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    w = OxmlElement('w:tcW')
    w.set(qn('w:w'), str(width_dxa))
    w.set(qn('w:type'), 'dxa')
    tcPr.append(w)

def set_para_border_bottom(para, color_hex: str, size: int = 18):
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    b = OxmlElement('w:bottom')
    b.set(qn('w:val'), 'single')
    b.set(qn('w:sz'), str(size))
    b.set(qn('w:space'), '1')
    b.set(qn('w:color'), color_hex)
    pBdr.append(b)
    pPr.append(pBdr)

def set_para_border_top(para, color_hex: str, size: int = 8):
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    t = OxmlElement('w:top')
    t.set(qn('w:val'), 'single')
    t.set(qn('w:sz'), str(size))
    t.set(qn('w:space'), '1')
    t.set(qn('w:color'), color_hex)
    pBdr.append(t)
    pPr.append(pBdr)

def set_table_no_borders(table):
    tbl = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement('w:tblBorders')
    for side in ['top','bottom','left','right','insideH','insideV']:
        e = OxmlElement(f'w:{side}')
        e.set(qn('w:val'), 'none')
        tblBorders.append(e)
    tblPr.append(tblBorders)

def set_table_width(table, dxa: int):
    tbl = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))
    w = OxmlElement('w:tblW')
    w.set(qn('w:w'), str(dxa))
    w.set(qn('w:type'), 'dxa')
    tblPr.append(w)

def add_run(para, text: str, font_size_pt: float, color: RGBColor,
            bold=False, italic=False, font_name='Arial') -> None:
    run = para.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(font_size_pt)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic

def set_spacing(para, before=0, after=0):
    para.paragraph_format.space_before = Pt(before / 20)
    para.paragraph_format.space_after  = Pt(after  / 20)

# ── Build document ─────────────────────────────────────────────────────────
doc = Document()

# Page size A4, narrow margins
section = doc.sections[0]
section.page_width  = Twips(11906)
section.page_height = Twips(16838)
section.top_margin    = Twips(720)
section.bottom_margin = Twips(720)
section.left_margin   = Twips(1080)
section.right_margin  = Twips(1080)

# Remove default paragraph spacing
style = doc.styles['Normal']
style.font.name = 'Arial'
style.font.size = Pt(11)

def add_para(doc_or_cell, align=WD_ALIGN_PARAGRAPH.LEFT,
             before=0, after=0) -> object:
    if hasattr(doc_or_cell, 'add_paragraph'):
        p = doc_or_cell.add_paragraph()
    else:
        p = doc_or_cell.paragraphs[0] if doc_or_cell.paragraphs else doc_or_cell.add_paragraph()
    p.alignment = align
    set_spacing(p, before, after)
    return p

# ── 1. Top navy banner ─────────────────────────────────────────────────────
t = doc.add_table(rows=1, cols=1)
set_table_no_borders(t)
set_table_width(t, 9360)
cell = t.cell(0,0)
set_cell_shading(cell, hex_color(NAVY))
set_cell_border(cell)
set_cell_margins(cell, top=200, bottom=200, left=300, right=300)
set_cell_width(cell, 9360)

p1 = cell.paragraphs[0]
p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p1, "REPUBLIC OF EXAMPLE", 14, GOLD, bold=True)

p2 = cell.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_spacing(p2, before=0, after=0)
add_run(p2, "MINISTRY OF JUSTICE & PUBLIC ORDER", 10, WHITE)

# ── 2. Gold rule ───────────────────────────────────────────────────────────
gr = doc.add_paragraph()
gr.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_spacing(gr, 0, 0)
gr.add_run(" ").font.size = Pt(2)
set_para_border_bottom(gr, hex_color(GOLD), size=18)

# ── 3. Title ───────────────────────────────────────────────────────────────
pt = doc.add_paragraph()
pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_spacing(pt, before=340, after=60)
add_run(pt, "CERTIFICATE OF GOOD CONDUCT", 24, NAVY, bold=True)

ps = doc.add_paragraph()
ps.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_spacing(ps, before=0, after=160)
add_run(ps, "Certificat de bonne conduite  ·  شهادة حسن السيرة والسلوك", 11, GRAY, italic=True)

pseal = doc.add_paragraph()
pseal.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_spacing(pseal, before=0, after=200)
add_run(pseal, "[ OFFICIAL SEAL ]", 10, GOLD, bold=True)

# ── 4. Preamble ────────────────────────────────────────────────────────────
for txt in [
    "This is to certify that the person described hereunder has been found, upon thorough investigation,",
    "to be a person of good character and conduct during the period under review."
]:
    pp = doc.add_paragraph()
    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_spacing(pp, before=80, after=80)
    add_run(pp, txt, 11, GRAY)

# ── 5. Gold rule ───────────────────────────────────────────────────────────
gr2 = doc.add_paragraph()
set_spacing(gr2, 0, 0)
gr2.add_run(" ").font.size = Pt(2)
set_para_border_bottom(gr2, hex_color(GOLD), size=18)

# ── 6. Section heading ─────────────────────────────────────────────────────
sh = doc.add_paragraph()
set_spacing(sh, before=240, after=160)
add_run(sh, "PERSONAL DETAILS", 11, NAVY, bold=True)

# ── 7. Details table ───────────────────────────────────────────────────────
fields = [
    ("Full Name",           "John Michael Doe"),
    ("Date of Birth",       "15 March 1990"),
    ("Place of Birth",      "Springfield, State of Example"),
    ("National ID No.",     "EX-1990-00123456"),
    ("Passport No.",        "P987654321"),
    ("Residential Address", "45 Maple Avenue, Springfield 10001"),
    ("Period Covered",      "01 January 2020 – 31 December 2024"),
    ("Certificate No.",     "CGC/2025/04/78921"),
    ("Date of Issue",       "28 April 2025"),
    ("Valid Until",         "27 April 2026"),
]

dt = doc.add_table(rows=len(fields), cols=2)
set_table_no_borders(dt)
set_table_width(dt, 9360)

for i, (label, value) in enumerate(fields):
    row = dt.rows[i]
    lc = row.cells[0]
    vc = row.cells[1]

    set_cell_shading(lc, hex_color(LIGHT))
    set_cell_border(lc, bottom={'val':'single','sz':4,'color':'D0D8EE'})
    set_cell_border(vc, bottom={'val':'single','sz':4,'color':'D0D8EE'})
    set_cell_margins(lc, top=100, bottom=100, left=160, right=120)
    set_cell_margins(vc, top=100, bottom=100, left=160, right=0)
    set_cell_width(lc, 2880)
    set_cell_width(vc, 6480)

    lp = lc.paragraphs[0]
    add_run(lp, label, 10, NAVY, bold=True)
    vp = vc.paragraphs[0]
    add_run(vp, value, 10, NAVY)

# ── 8. Findings ────────────────────────────────────────────────────────────
f1 = doc.add_paragraph()
f1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_spacing(f1, before=340, after=100)
add_run(f1, "Findings:  ", 11, NAVY, bold=True)
add_run(f1,
    "Based on records held by law enforcement agencies, courts, and relevant governmental databases, "
    "no criminal convictions, pending charges, or adverse conduct findings have been recorded against "
    "the above-named individual during the period specified. This certificate is issued solely for "
    "civil and administrative purposes.", 11, NAVY)

f2 = doc.add_paragraph()
f2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
set_spacing(f2, before=0, after=300)
add_run(f2, "Important notice:  ", 10, GOLD, bold=True)
add_run(f2,
    "This document is valid only when bearing an original signature and the official embossed seal "
    "of the issuing authority. Alterations render this certificate null and void.", 10, GRAY, italic=True)

# ── 9. Gold rule ───────────────────────────────────────────────────────────
gr3 = doc.add_paragraph()
set_spacing(gr3, 0, 0)
gr3.add_run(" ").font.size = Pt(2)
set_para_border_bottom(gr3, hex_color(GOLD), size=18)

# Spacer
sp = doc.add_paragraph()
set_spacing(sp, before=280, after=0)

# ── 10. Signature block ────────────────────────────────────────────────────
st = doc.add_table(rows=1, cols=3)
set_table_no_borders(st)
set_table_width(st, 9360)

for col_idx, (l1, l2, l3, w) in enumerate([
    ("Signature of Issuing Officer",
     "Col. A. Richardson, Director-General",
     "Criminal Records & Certification Bureau", 4500),
    ("", "", "", 360),
    ("Signature of Applicant",
     "John Michael Doe",
     "NID: EX-1990-00123456", 4500),
]):
    cell = st.cell(0, col_idx)
    set_cell_width(cell, w)
    set_cell_margins(cell, top=0, bottom=0, left=0, right=0)
    if col_idx != 1:
        sp_p = cell.paragraphs[0]
        sp_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_spacing(sp_p, before=1200, after=0)
        set_para_border_top(sp_p, hex_color(NAVY), size=8)
        add_run(sp_p, l1, 9, GRAY)

        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_spacing(p2, before=40, after=0)
        add_run(p2, l2, 10, NAVY, bold=True)

        p3 = cell.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_spacing(p3, before=0, after=0)
        add_run(p3, l3, 9, GRAY)

# Spacer
sp2 = doc.add_paragraph()
set_spacing(sp2, before=360, after=0)

# ── 11. Gold rule ──────────────────────────────────────────────────────────
gr4 = doc.add_paragraph()
set_spacing(gr4, before=40, after=40)
gr4.add_run(" ").font.size = Pt(2)
set_para_border_bottom(gr4, hex_color(GOLD), size=18)

# ── 12. Bottom navy banner ─────────────────────────────────────────────────
bt = doc.add_table(rows=1, cols=1)
set_table_no_borders(bt)
set_table_width(bt, 9360)
bc = bt.cell(0,0)
set_cell_shading(bc, hex_color(NAVY))
set_cell_border(bc)
set_cell_margins(bc, top=140, bottom=140, left=300, right=300)
set_cell_width(bc, 9360)

bp1 = bc.paragraphs[0]
bp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(bp1,
    "Issued under the authority of the Ministry of Justice & Public Order  ·  Certificate No. CGC/2025/04/78921",
    8, GOLD)

bp2 = bc.add_paragraph()
bp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_spacing(bp2, before=0, after=0)
add_run(bp2,
    "Verify authenticity at: verify.justice.example.gov  |  Hotline: +00 (0) 800 123 4567",
    8, WHITE)

# ── Save ───────────────────────────────────────────────────────────────────
doc.save("CertificateOfGoodConduct.docx")
print("Done: CertificateOfGoodConduct.docx")
