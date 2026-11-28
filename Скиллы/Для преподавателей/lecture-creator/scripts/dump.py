import sys, zipfile, re
from xml.dom import minidom

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

def docx(path):
    z = zipfile.ZipFile(path)
    d = minidom.parseString(z.read('word/document.xml'))
    body = d.getElementsByTagNameNS(W, 'body')[0]
    def walk(node, in_tbl=False):
        for ch in node.childNodes:
            if ch.nodeType != 1: continue
            ln = ch.localName
            if ln == 'p':
                st = ch.getElementsByTagNameNS(W, 'pStyle')
                s = st[0].getAttributeNS(W, 'val') if st else ''
                num = 'LI ' if ch.getElementsByTagNameNS(W, 'numPr') else ''
                bold = ' [B]' if ch.getElementsByTagNameNS(W, 'b') else ''
                t = ''.join(x.firstChild.data for x in ch.getElementsByTagNameNS(W, 't') if x.firstChild)
                if t.strip():
                    print(('  TBL ' if in_tbl else '') + f'[{s}]{bold} {num}{t}')
            elif ln == 'tbl':
                print('--- TABLE ---')
                for tr in ch.getElementsByTagNameNS(W, 'tr'):
                    cells = []
                    for tc in tr.getElementsByTagNameNS(W, 'tc'):
                        cells.append(''.join(x.firstChild.data for x in tc.getElementsByTagNameNS(W, 't') if x.firstChild))
                    print('  | ' + ' | '.join(cells))
                print('--- END TABLE ---')
            else:
                walk(ch, in_tbl)
    walk(body)
    # Параметры страницы и шрифты
    sect = d.getElementsByTagNameNS(W, 'pgMar')
    if sect: print('PGMAR', {k: v for k, v in sect[0].attributes.items()})
    try:
        s = z.read('word/styles.xml').decode('utf8')
        print('FONTS', set(re.findall(r'w:ascii="([^"]+)"', s)), 'SIZES', set(re.findall(r'<w:sz w:val="(\d+)"', s)))
    except KeyError: pass

def pptx(path):
    z = zipfile.ZipFile(path)
    names = sorted([n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)], key=lambda n: int(re.findall(r'\d+', n)[0]))
    for n in names:
        print(f'=== {n} ===')
        d = minidom.parseString(z.read(n))
        for p in d.getElementsByTagNameNS(A, 'p'):
            t = ''.join(x.firstChild.data for x in p.getElementsByTagNameNS(A, 't') if x.firstChild)
            if t.strip(): print('  ' + t)
        pics = len(d.getElementsByTagName('p:pic'))
        if pics: print(f'  [картинок: {pics}]')
        nn = n.replace('slides/slide', 'notesSlides/notesSlide')
        if nn in z.namelist():
            nd = minidom.parseString(z.read(nn))
            t = ' '.join(x.firstChild.data for x in nd.getElementsByTagNameNS(A, 't') if x.firstChild)
            if t.strip(): print('  NOTES: ' + t[:300])

p = sys.argv[1]
docx(p) if p.lower().endswith('.docx') else pptx(p)
