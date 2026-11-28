# -*- coding: utf-8 -*-
# Сборка учебного пособия в .docx без сторонних библиотек: book.md + content.py (+ fixes.py) -> docx
#   python -I -X utf8 build.py <папка проекта> <выходной.docx>
# Оглавление вставляет Word: scripts\word_toc.ps1 (метка [[TOC]]).
import sys, re, json, zipfile, os
from xml.sax.saxutils import escape
PROJ = os.path.abspath(sys.argv[1])
OUT = sys.argv[2]
sys.path.insert(0, PROJ)
from content import *
BOOK = open(os.path.join(PROJ, "book.md"), encoding="utf-8").read().splitlines()
try:
    from fixes import STAT_OFFICIAL          # источники статистики после сверки (ключ -> запись)
except ImportError:
    STAT_OFFICIAL = globals().get("STAT", {})
STAT = list(STAT_OFFICIAL.values())
TEXTW = 9354  # ширина текста, dxa (A4 минус поля)

# ---------- Библиографический список и ключи ссылок ----------
BOOKS_S = sorted(BOOKS, key=lambda s: s.lower())
BIB = [("Нормативные правовые акты", LAWS), ("Учебная литература", BOOKS_S),
       ("Научные публикации автора", OWN), ("Источники статистических данных", STAT),
       ("Интернет-ресурсы", WEB)]
BIB = [(n, it) for n, it in BIB if it]
NUM = {}
k = 0
for _, items in BIB:
    for it in items:
        k += 1; NUM[it] = k
KEYS = CITE_KEYS   # из content.py: ключ ссылки -> уникальный фрагмент записи списка
def keynum(key):
    if key in STAT_OFFICIAL: return NUM[STAT_OFFICIAL[key]]
    sub = KEYS[key]
    hits = [n for it, n in NUM.items() if sub in it]
    assert len(hits) == 1, (key, hits)
    return hits[0]
def resolve(text):
    def rep(m):
        nums = sorted(keynum(x.strip().lstrip("@")) for x in m.group(1).split(";"))
        return "[" + "; ".join(map(str, nums)) + "]"
    return re.sub(r"\[(@[^\]]+)\]", rep, text)
# ---------- XML-примитивы ----------
def run(text, b=False, i=False, sz=None, color=None):
    text = text.replace(" – ", " – ").replace(" — ", " — ").replace(" : ", " : ").replace(" / ", " / ")
    pr = ""
    if b: pr += "<w:b/><w:bCs/>"
    if i: pr += "<w:i/><w:iCs/>"
    if color: pr += f'<w:color w:val="{color}"/>'
    if sz: pr += f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
    return f'<w:r><w:rPr>{pr}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'

def rich(text, sz=None, b=False, i=False):
    """Текст с **жирными** фрагментами -> набор run"""
    out = []
    for j, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if part: out.append(run(part, b=b or j % 2 == 1, i=i, sz=sz))
    return "".join(out)

def p(runs, style=None, jc=None, ind=None, left=None, hanging=None, before=None, after=None,
      pagebreak=False, keep=False):
    pr = ""
    if style: pr += f'<w:pStyle w:val="{style}"/>'
    if keep: pr += "<w:keepNext/>"
    if pagebreak: pr += "<w:pageBreakBefore/>"
    if before is not None or after is not None:
        pr += f'<w:spacing w:before="{before or 0}" w:after="{after or 0}"/>'
    if ind is not None or left is not None or hanging is not None:
        a = ""
        if left is not None: a += f' w:left="{left}"'
        if hanging is not None: a += f' w:hanging="{hanging}"'
        elif ind is not None: a += f' w:firstLine="{ind}"'
        pr += f"<w:ind{a}/>"
    if jc: pr += f'<w:jc w:val="{jc}"/>'
    if not runs.startswith("<w:"): runs = rich(runs)
    return f"<w:p><w:pPr>{pr}</w:pPr>{runs}</w:p>"

def empty(n=1): return p("", ind=0) * n
def center(text, **kw): return p(run(text, **kw), jc="center", ind=0)

def table(rows, small=False):
    """rows: список списков ячеек (первая строка — шапка)"""
    sz = 16 if small else 20
    ncol = max(len(r) for r in rows)
    rows = [r + [""] * (ncol - len(r)) for r in rows]
    if small:
        first = 2300 if ncol > 6 else TEXTW // ncol
        rest = (TEXTW - first) // max(ncol - 1, 1)
        widths = [first] + [rest] * (ncol - 1)
    else:
        wts = [max(6, min(40, max(len(re.sub(r"\*", "", r[c])) for r in rows))) for c in range(ncol)]
        tot = sum(wts)
        widths = [int(TEXTW * w / tot) for w in wts]
    widths[-1] = TEXTW - sum(widths[:-1])
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    border = "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    xml = [f'<w:tbl><w:tblPr><w:tblW w:w="{TEXTW}" w:type="dxa"/><w:tblBorders>{border}</w:tblBorders>'
           f'<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar></w:tblPr>'
           f'<w:tblGrid>{grid}</w:tblGrid>']
    for ri, r in enumerate(rows):
        trpr = "<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" if ri == 0 else "<w:trPr><w:cantSplit/></w:trPr>"
        cells = []
        for ci, c in enumerate(r):
            head = ri == 0
            c = c.replace("**", "") if head else c
            jc = "center" if head or (small and ci > 0) else "left"
            paras = "".join(
                f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="{jc}"/></w:pPr>{rich(x.strip(), sz=sz, b=head)}</w:p>'
                for x in c.split(" ¶ "))
            cells.append(f'<w:tc><w:tcPr><w:tcW w:w="{widths[ci]}" w:type="dxa"/></w:tcPr>{paras}</w:tc>')
        xml.append(f"<w:tr>{trpr}{''.join(cells)}</w:tr>")
    xml.append("</w:tbl>")
    return "".join(xml) + p("", ind=0, after=0)

# ---------- Документ ----------
body = []
B = body.append

# Титульный лист
# Титульные данные — из content.py (MINISTRY, UNIVERSITY, UNIVERSITY_FULL, UNIVERSITY_GEN, UNIVERSITY_SHORT, CITY)
MINISTRY = globals().get("MINISTRY", "Министерство науки и высшего образования Российской Федерации")
UNIVERSITY = globals().get("UNIVERSITY", "ФГБОУ ВО «Название вуза»")
UNIVERSITY_FULL = globals().get("UNIVERSITY_FULL", "федеральное государственное бюджетное образовательное учреждение высшего образования «Название вуза»")
UNIVERSITY_GEN = globals().get("UNIVERSITY_GEN", "вуза")
UNIVERSITY_SHORT = globals().get("UNIVERSITY_SHORT", "ФГБОУ ВО «Вуз»")
CITY = globals().get("CITY", "Город")
B(center(MINISTRY))
B(center(UNIVERSITY))
B(empty(6)); B(center(AUTHOR, b=True)); B(empty(4))
B(center(TITLE.upper(), b=True, sz=36)); B(empty(1))
B(center("Учебное пособие", sz=28)); B(empty(16)); B(center(f"{CITY}, 20__"))

# Оборот титула
B(p(run("УДК ________"), ind=0, pagebreak=True)); B(p(run("ББК ________"), ind=0)); B(empty(1))
B(p(run("Рецензенты:", b=True), ind=0))
B(p(run("_" * 62), ind=0, jc="left")); B(p(run("_" * 62), ind=0, jc="left")); B(empty(1))
B(p(run(f"{AUTHOR_INV} {TITLE} : учебное пособие / {AUTHOR} ; "
        f"{MINISTRY}, {UNIVERSITY_FULL}. – "
        f"{CITY} : ____________, 20__. – ___ с. – ISBN _______________.")))
B(empty(1)); B(p(ANNOTATION)); B(p(PURPOSE)); B(empty(1))
B(p(run("УДК ________"), ind=0)); B(p(run("ББК ________"), ind=0)); B(empty(1))
B(p(run(f"Утверждено в качестве учебного пособия методическим советом {UNIVERSITY_GEN} "
        "(протокол № __ от ____________)."), ind=0))
B(empty(2)); B(p(run("ISBN _______________"), ind=0))
B(p(run(f"© {AUTHOR_COPY}, 20__"), jc="right", ind=0)); B(p(run(f"© {UNIVERSITY_SHORT}, 20__"), jc="right", ind=0))

# Содержание (Word вставит автоматическое оглавление на место метки)
B(p(run("СОДЕРЖАНИЕ", b=True), jc="center", ind=0, pagebreak=True, after=240))
B(p("[[TOC]]", ind=0))

# Введение
B(p(run("ВВЕДЕНИЕ"), style="Heading1", pagebreak=True))
for t in INTRO: B(p(resolve(t)))
for t in INTRO_TASKS: B(p("– " + t))
for t in INTRO_2: B(p(t))
for t in COMPETENCES: B(p("– " + t))
for t in INTRO_3: B(p(resolve(t)))

# Основной текст из book.md
i = 0
while i < len(BOOK):
    l = BOOK[i]
    if not l.strip(): i += 1; continue
    if l in ("{table}", "{tablex}"):
        small = l == "{tablex}"
        rows = []
        i += 1
        while BOOK[i] != "{/table}":
            rows.append([c.strip() for c in BOOK[i].strip()[1:-1].split(" | ")])
            i += 1
        B(table(rows, small)); i += 1; continue
    if l.startswith("# "):
        B(p(run(l[2:]), style="Heading1", pagebreak=True))
    elif l.startswith("## "):
        B(p(run(l[3:]), style="Heading2"))
    elif l.startswith("### "):
        B(p(rich(l[4:]), style="Heading3"))
    elif l.startswith("{cap} "):
        B(p(rich(l[6:].replace("**", "")), ind=0, before=120, after=60, keep=True))
    elif l.startswith("{src} "):
        B(p(rich(resolve(l[6:]), sz=22, i=True), ind=0, before=40, after=120))
    elif l.startswith("{q} "):
        B(p(rich(l[4:]), keep=True, before=80))
    elif l.startswith("{opt} "):
        B(p(rich(l[6:]), left=851, hanging=0, keep=not BOOK[i + 1].startswith("{q}") if i + 1 < len(BOOK) else False))
    elif l.startswith("{f} "):
        B(p(rich(l[4:]), jc="center", ind=0, before=60, after=60))
    elif l.startswith("- "):
        B(p(rich("– " + resolve(l[2:]))))
    elif re.match(r"^\{[a-z]+\} ", l):
        B(p(rich(re.sub(r"^\{[a-z]+\} ", "", l))))
    else:
        B(p(rich(resolve(l))))
    i += 1

# Глоссарий
B(p(run("ГЛОССАРИЙ"), style="Heading1", pagebreak=True))
for term, d in sorted(GLOSSARY, key=lambda x: x[0].lower().replace("ё", "е")):
    B(p(run(term, b=True) + run(" – " + d)))

# Библиографический список
B(p(run("БИБЛИОГРАФИЧЕСКИЙ СПИСОК"), style="Heading1", pagebreak=True))
for name, items in BIB:
    B(p(run(name, b=True), jc="center", ind=0, before=120, after=120, keep=True))
    for it in items: B(p(f"{NUM[it]}. {it.replace(' — ', ' – ')}"))

sect = ('<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1418" w:right="1418" w:bottom="1418" w:left="1134" w:header="709" w:footer="709" w:gutter="0"/>'
        '<w:titlePg/></w:sectPr>')
NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
document = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{"".join(body)}{sect}</w:body></w:document>'

styles = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {NS}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="ru-RU" w:eastAsia="ru-RU"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:widowControl/><w:ind w:firstLine="567"/><w:jc w:val="both"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="0" w:after="240"/><w:ind w:firstLine="0"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:jc w:val="left"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:jc w:val="left"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:bCs/><w:i/><w:iCs/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9344"/></w:tabs><w:spacing w:before="60"/><w:ind w:firstLine="0"/><w:jc w:val="left"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9344"/></w:tabs><w:ind w:left="284" w:firstLine="0"/><w:jc w:val="left"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr></w:style>
</w:styles>'''
footer = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {NS}><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>'
          '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
          '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')
settings = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {NS}><w:defaultTabStop w:val="708"/><w:characterSpacingControl w:val="doNotCompress"/></w:settings>'
content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>'''
rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>'''
doc_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
<Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>'''
core = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>''' + escape(TITLE) + '''. Учебное пособие</dc:title><dc:creator>''' + escape(AUTHOR_COPY) + '''</dc:creator><dc:language>ru-RU</dc:language>
</cp:coreProperties>'''
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for name, data in [("[Content_Types].xml", content_types), ("_rels/.rels", rels), ("docProps/core.xml", core),
                       ("word/document.xml", document), ("word/styles.xml", styles), ("word/settings.xml", settings),
                       ("word/footer1.xml", footer), ("word/_rels/document.xml.rels", doc_rels)]:
        z.writestr(name, data)
print("ok; источников:", k)
