import sys, zipfile, re
from lxml import etree
src = sys.argv[1]
want = [int(x) for x in sys.argv[2].split(",")]
N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
z = zipfile.ZipFile(src)
ss = []
for si in etree.fromstring(z.read("xl/sharedStrings.xml")).findall(N+"si"):
    ss.append("".join(t.text or "" for t in si.iter(N+"t")))
sh = etree.fromstring(z.read("xl/worksheets/sheet3.xml"))
def val(c):
    if c.get("t") == "inlineStr":
        t = c.find(N+"is/"+N+"t"); return t.text if t is not None else None
    v = c.find(N+"v")
    if v is None or v.text is None: return None
    return ss[int(v.text)] if c.get("t") == "s" else v.text
def colof(r): return re.match(r"[A-Z]+", r).group()
for row in sh.find(N+"sheetData"):
    rn = int(row.get("r"))
    if rn not in want: continue
    for c in row:
        col = colof(c.get("r"))
        v = val(c); f = c.find(N+"f")
        if v in (None, "") and f is None: continue
        print("  %-4s %s%s" % (col, (v or "")[:150], ("  {=%s}" % f.text) if f is not None and f.text else ""))
    print("---")
