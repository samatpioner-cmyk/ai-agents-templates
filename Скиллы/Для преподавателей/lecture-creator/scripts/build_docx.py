# Сборка лекции в .docx без Word: разметка lecture-creator -> python-docx.
# Нужен, когда Word через COM не запускается (см. references/pitfalls.md).
# Оформление то же, что у build_docx.ps1: A4, поля 2/2/3/1,5 см, Times New Roman 14,
# одинарный интервал, отступ 1,25 см, по ширине; таблицы-сетка 12 pt с залитой шапкой;
# рисунки по центру; номер страницы внизу по центру.
#
# Запуск: python -I -X utf8 scripts/build_docx.py "<lecture.txt>" "<L.docx>"
import sys
import re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import OxmlElement, parse_xml

SRC, OUT = sys.argv[1], sys.argv[2]

doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
sec.top_margin = Cm(2); sec.bottom_margin = Cm(2)
sec.left_margin = Cm(3); sec.right_margin = Cm(1.5)


def set_font(obj, name='Times New Roman', size=14, bold=None, italic=None, color=None):
    f = obj.font
    f.name = name
    f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if color is not None:
        f.color.rgb = color
    rpr = obj.element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts'); rpr.append(rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rf.set(qn(a), name)


normal = doc.styles['Normal']
set_font(normal, color=RGBColor(0, 0, 0))
pf = normal.paragraph_format
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
pf.first_line_indent = Cm(1.25)
pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
pf.space_before = Pt(0); pf.space_after = Pt(0)

h1 = doc.styles['Heading 1']
set_font(h1, bold=True, italic=False, color=RGBColor(0, 0, 0))
h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
h1.paragraph_format.first_line_indent = Cm(0)
h1.paragraph_format.space_before = Pt(12)
h1.paragraph_format.space_after = Pt(6)
h1.paragraph_format.keep_with_next = True

h2 = doc.styles['Heading 2']
set_font(h2, bold=True, italic=False, color=RGBColor(0, 0, 0))
h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
h2.paragraph_format.first_line_indent = Cm(0)
h2.paragraph_format.space_before = Pt(6)
h2.paragraph_format.space_after = Pt(0)
h2.paragraph_format.keep_with_next = True

lb = doc.styles['List Bullet']
set_font(lb, color=RGBColor(0, 0, 0))
lb.paragraph_format.space_before = Pt(0)
lb.paragraph_format.space_after = Pt(0)


def add_rich(par, text, size=14, bold_all=False, italic_all=False):
    """Текст с **жирными** фрагментами."""
    for i, part in enumerate(text.split('**')):
        if not part:
            continue
        r = par.add_run(part)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(size)
        r.bold = bold_all or (i % 2 == 1)
        r.italic = italic_all


def para(text='', align=None, indent=Cm(1.25), bold_all=False, italic=False, size=14, space_before=0):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = indent
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(0)
    if align is not None:
        p.alignment = align
    if text:
        add_rich(p, text, size=size, bold_all=bold_all, italic_all=italic)
    return p


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)


def add_table(rows):
    ncol = len(rows[0])
    t = doc.add_table(rows=len(rows), cols=ncol)
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True
    for ri, row in enumerate(rows):
        for ci in range(ncol):
            val = row[ci].strip() if ci < len(row) else ''
            p = t.cell(ri, ci).paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(val.replace('**', ''))
            r.font.name = 'Times New Roman'
            r.font.size = Pt(12)
            r.bold = (ri == 0) or val.startswith('**')
        if ri == 0:
            for ci in range(ncol):
                shade(t.cell(ri, ci), 'D3EAD9')
    trPr = t.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(r'<w:tblHeader %s/>' % nsdecls('w')))
    para('', indent=Cm(0), size=6)
    return t


def add_page_number(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run()
    for el in ('begin', 'instr', 'separate', 'text', 'end'):
        if el == 'instr':
            e = OxmlElement('w:instrText'); e.set(qn('xml:space'), 'preserve'); e.text = ' PAGE '
        elif el == 'text':
            e = OxmlElement('w:t'); e.text = '1'
        else:
            e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), el)
        run._r.append(e)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)


add_page_number(sec)

buf = []


def flush():
    global buf
    if buf:
        add_table(buf)
        buf = []


for raw in open(SRC, encoding='utf-8'):
    line = raw.strip().lstrip('\ufeff')
    if not line:
        continue
    if line.startswith('|'):
        buf.append(line.strip('|').split('|'))
        continue
    flush()

    if line == '[PB]':
        doc.add_page_break()
    elif line == '#sp':
        para('')
    elif line.startswith('#c '):
        para(line[3:], align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0), size=12)
    elif line.startswith('#C '):
        para(line[3:], align=WD_ALIGN_PARAGRAPH.CENTER, indent=Cm(0), bold_all=True)
    elif line.startswith('#l '):
        para(line[3:], align=WD_ALIGN_PARAGRAPH.LEFT, indent=Cm(0))
    elif line.startswith('## '):
        p = doc.add_paragraph(style='Heading 2')
        p.paragraph_format.first_line_indent = Cm(1.25)
        p.paragraph_format.space_before = Pt(6)
        p.add_run(line[3:])
    elif line.startswith('# '):
        doc.add_paragraph(style='Heading 1').add_run(line[2:].upper())
    elif line.startswith('='):
        body = line[1:]
        p = para('', align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        if ' — ' in body:
            term, rest = body.split(' — ', 1)
            r = p.add_run(term + ' —'); r.bold = True; r.font.name = 'Times New Roman'; r.font.size = Pt(14)
            add_rich(p, ' ' + rest)
        else:
            add_rich(p, body)
    elif line.startswith('**'):
        add_rich(para('', align=WD_ALIGN_PARAGRAPH.JUSTIFY), line)
    elif line.startswith('- '):
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.first_line_indent = Cm(-0.5)
        p.paragraph_format.left_indent = Cm(1.25)
        add_rich(p, line[2:])
    elif line.startswith('!'):
        p = para('', align=WD_ALIGN_PARAGRAPH.LEFT, indent=Cm(0), size=12)
        r = p.add_run(line[1:]); r.italic = True
        r.font.name = 'Times New Roman'; r.font.size = Pt(12)
    elif line.startswith('[IMG'):
        m = re.match(r'\[IMG (.+?)\|([\d,\.]+)\]', line)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.add_run().add_picture(m.group(1), width=Cm(float(m.group(2).replace(',', '.'))))
    else:
        para(line)

flush()
doc.save(OUT)
print('OK', OUT)
