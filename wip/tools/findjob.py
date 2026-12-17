import sys, zipfile, re
from lxml import etree
src, pat = sys.argv[1], sys.argv[2]
N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
z = zipfile.ZipFile(src)
ss = []
for si in etree.fromstring(z.read("xl/sharedStrings.xml")).findall(N+"si"):
    ss.append("".join(t.text or "" for t in si.iter(N+"t")))
rels = {e.get("Id"): e.get("Target") for e in etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
wb = etree.fromstring(z.read("xl/workbook.xml"))
rx = re.compile(pat, re.I)
def val(c):
    if c.get("t") == "inlineStr":
        t = c.find(N+"is/"+N+"t"); return t.text if t is not None else None
    v = c.find(N+"v")
    if v is None or v.text is None: return None
    return ss[int(v.text)] if c.get("t") == "s" else v.text
hits = 0
for sh in wb.find(N+"sheets"):
    tgt = "xl/" + rels[sh.get(R+"id")].lstrip("/").replace("xl/", "")
    try: root = etree.fromstring(z.read(tgt))
    except KeyError: continue
    for row in root.find(N+"sheetData"):
        for c in row:
            v = val(c)
            if v and isinstance(v, str) and rx.search(v):
                print("%-28s %-6s %s" % (sh.get("name"), c.get("r"), v[:110])); hits += 1
                if hits > 25: sys.exit()
print("hits:", hits)
