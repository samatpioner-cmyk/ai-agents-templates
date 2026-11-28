# -*- coding: utf-8 -*-
# Разбор docx (лекции, ПЗ, ЛР) в простую разметку для дальнейшей переработки
# Разметка: "# " заголовок 1, "## " заголовок 2, "- " маркер, "1) " нумерация,
# "|...|" строки таблиц, "{cap} " подпись, "{src} " источник, "{c} " по центру; **жирный**
import sys, zipfile, re, os, glob
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

def runs_text(p):
    out = []
    for r in p.iter(W + "r"):
        t = "".join((x.text or "") for x in r if x.tag in (W + "t",))
        t += "".join("\t" for x in r if x.tag == W + "tab")
        if not t: continue
        rpr = r.find(W + "rPr")
        b = rpr is not None and rpr.find(W + "b") is not None and rpr.find(W + "b").get(W + "val") not in ("0", "false")
        out.append(("**" + t + "**") if b and t.strip() else t)
    s = "".join(out)
    return s.replace("****", "")

def parse(path):
    z = zipfile.ZipFile(path)
    doc = ET.fromstring(z.read("word/document.xml"))
    styles = {}
    if "word/styles.xml" in z.namelist():
        st = ET.fromstring(z.read("word/styles.xml"))
        for s in st.iter(W + "style"):
            n = s.find(W + "name")
            styles[s.get(W + "styleId")] = n.get(W + "val") if n is not None else ""
    numfmt = {}
    if "word/numbering.xml" in z.namelist():
        nx = ET.fromstring(z.read("word/numbering.xml"))
        absfmt = {}
        for a in nx.iter(W + "abstractNum"):
            lvl = a.find(W + "lvl")
            f = lvl.find(W + "numFmt") if lvl is not None else None
            absfmt[a.get(W + "abstractNumId")] = f.get(W + "val") if f is not None else "bullet"
        for n in nx.iter(W + "num"):
            numfmt[n.get(W + "numId")] = absfmt.get(n.find(W + "abstractNumId").get(W + "val"), "bullet")
    lines = []
    counters = {}
    body = doc.find(W + "body")
    for el in body:
        if el.tag == W + "p":
            ppr = el.find(W + "pPr")
            sid = ""
            num = None
            if ppr is not None:
                ps = ppr.find(W + "pStyle")
                if ps is not None: sid = ps.get(W + "val")
                np_ = ppr.find(W + "numPr")
                if np_ is not None and np_.find(W + "numId") is not None:
                    num = np_.find(W + "numId").get(W + "val")
            name = styles.get(sid, sid).lower()
            t = runs_text(el).strip()
            if not t: continue
            if name == "heading 1": lines.append("# " + t.replace("**", ""))
            elif name == "heading 2": lines.append("## " + t.replace("**", ""))
            elif num is not None:
                if numfmt.get(num) == "decimal":
                    counters[num] = counters.get(num, 0) + 1
                    lines.append(f"{counters[num]}) " + t)
                else:
                    lines.append("- " + t)
            elif sid in ("cap", "src", "c", "l", "f"):
                lines.append("{" + sid + "} " + t)
            else:
                lines.append(t)
        elif el.tag == W + "tbl":
            lines.append("{table}")
            for tr in el.iter(W + "tr"):
                cells = []
                for tc in tr.findall(W + "tc"):
                    cells.append(" ¶ ".join(runs_text(p).strip() for p in tc.iter(W + "p") if runs_text(p).strip()))
                lines.append("| " + " | ".join(cells) + " |")
            lines.append("{/table}")
    return "\n".join(lines)

if __name__ == "__main__":
    outdir = sys.argv[1]
    os.makedirs(outdir, exist_ok=True)
    for path in sys.argv[2:]:
        name = os.path.splitext(os.path.basename(path))[0]
        open(os.path.join(outdir, name + ".md"), "w", encoding="utf-8").write(parse(path))
        print(name)
