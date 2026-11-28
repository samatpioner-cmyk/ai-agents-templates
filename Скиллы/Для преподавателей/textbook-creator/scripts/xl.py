import zipfile, sys, xml.etree.ElementTree as ET
N="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R="{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
z=zipfile.ZipFile(sys.argv[1])
ss=[]
if 'xl/sharedStrings.xml' in z.namelist():
    ss=["".join(t.text or "" for t in si.iter(N+"t")) for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(N+'si')]
wb=ET.fromstring(z.read('xl/workbook.xml'))
rmap={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
for sh in wb.iter(N+'sheet'):
    print('#### sheet', sh.get('name'))
    t=rmap[sh.get(R+'id')]; p=('xl/'+t) if not t.startswith('/') else t[1:]
    ws=ET.fromstring(z.read(p))
    for row in ws.iter(N+'row'):
        vals=[]
        for c in row.iter(N+'c'):
            v=c.find(N+'v'); is_=c.find(N+'is')
            if v is not None: vals.append(ss[int(v.text)] if c.get('t')=='s' else v.text)
            elif is_ is not None: vals.append("".join(x.text or "" for x in is_.iter(N+'t')))
        vals=[x for x in vals if x not in (None,'')]
        if vals: print(' | '.join(vals))
