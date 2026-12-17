import sys, zipfile, re
from lxml import etree
from datetime import date, timedelta
src, tab = sys.argv[1], sys.argv[2]
want = [int(x) for x in sys.argv[3].split(",")]
N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
z = zipfile.ZipFile(src)
ss = []
for si in etree.fromstring(z.read("xl/sharedStrings.xml")).findall(N+"si"):
    ss.append("".join(t.text or "" for t in si.iter(N+"t")))
rels = {e.get("Id"): e.get("Target") for e in etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
wb = etree.fromstring(z.read("xl/workbook.xml"))
st = etree.fromstring(z.read("xl/styles.xml"))
custom = {int(n.get("numFmtId")): n.get("formatCode") for n in st.iter(N+"numFmt")}
nf = {}
for i, xf in enumerate(st.find(N+"cellXfs")):
    fid = int(xf.get("numFmtId") or 0)
    nf[i] = (fid, custom.get(fid, ""))
def isdate(s):
    if s is None: return False
    fid, code = nf.get(int(s), (0, ""))
    if fid in (14,15,16,17,22): return True
    return bool(code) and re.search(r"(?<!\\)[dmy]{1,4}", code) and "0.00" not in code
def val(c):
    if c.get("t") == "inlineStr":
        t = c.find(N+"is/"+N+"t"); return t.text if t is not None else None
    v = c.find(N+"v")
    if v is None or v.text is None: return None
    if c.get("t") == "s": return ss[int(v.text)]
    if isdate(c.get("s")):
        try: return (date(1899,12,30)+timedelta(days=int(float(v.text)))).strftime("%d/%m/%Y")
        except: pass
    return v.text
hdr = {}
for sh in wb.find(N+"sheets"):
    if sh.get("name") != tab: continue
    root = etree.fromstring(z.read("xl/" + rels[sh.get(RR+"id")].lstrip("/").replace("xl/","")))
    rows = {int(r.get("r")): r for r in root.find(N+"sheetData")}
    for hr in range(1, 12):
        if hr in rows:
            for c in rows[hr]:
                v = val(c)
                if v: hdr.setdefault(re.match(r"[A-Z]+", c.get("r")).group(), str(v)[:34])
    for rn in want:
        if rn not in rows: print("row", rn, "empty"); continue
        print("=== %s row %d ===" % (tab, rn))
        for c in rows[rn]:
            col = re.match(r"[A-Z]+", c.get("r")).group()
            v = val(c)
            if v in (None, ""): continue
            print("  %-4s %-36s %s" % (col, hdr.get(col, ""), str(v)[:90]))
