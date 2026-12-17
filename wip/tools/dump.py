import sys, zipfile, re
from lxml import etree
from datetime import date, timedelta
src = sys.argv[1]
N  = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
z = zipfile.ZipFile(src)
ss = []
if "xl/sharedStrings.xml" in z.namelist():
    for si in etree.fromstring(z.read("xl/sharedStrings.xml")).findall(N+"si"):
        ss.append("".join(t.text or "" for t in si.iter(N+"t")))
rels = {e.get("Id"): e.get("Target") for e in etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
wb = etree.fromstring(z.read("xl/workbook.xml"))
# date-formatted styles
numfmt = {}
if "xl/styles.xml" in z.namelist():
    st = etree.fromstring(z.read("xl/styles.xml"))
    custom = {int(n.get("numFmtId")): n.get("formatCode") for n in st.iter(N+"numFmt")}
    xfs = st.find(N+"cellXfs")
    for i, xf in enumerate(xfs):
        fid = int(xf.get("numFmtId") or 0)
        code = custom.get(fid, "")
        numfmt[i] = (fid, code)
def isdate(sidx):
    if sidx is None: return False
    fid, code = numfmt.get(int(sidx), (0, ""))
    if fid in (14,15,16,17,22,27,30,36,45,46,47,50,57): return True
    return bool(code) and re.search(r"(?<!\\)[dmy]{1,4}", code) and "0.00" not in code
def val(c):
    if c.get("t") == "inlineStr":
        t = c.find(N+"is/"+N+"t"); return t.text if t is not None else None
    v = c.find(N+"v")
    if v is None or v.text is None: return None
    if c.get("t") == "s": return ss[int(v.text)]
    if c.get("t") in ("str","e","b"): return v.text
    if isdate(c.get("s")):
        try: return (date(1899,12,30)+timedelta(days=int(float(v.text)))).strftime("%d/%m/%Y")
        except: pass
    return v.text
def colof(r): return re.match(r"[A-Z]+", r).group()
want = sys.argv[2] if len(sys.argv) > 2 else None
lim  = int(sys.argv[3]) if len(sys.argv) > 3 else 200
for sh in wb.find(N+"sheets"):
    name = sh.get("name")
    if want and want.lower() not in name.lower():
        if want != "?": continue
    if want == "?":
        print("TAB:", repr(name)); continue
    tgt = rels[sh.get(RR+"id")].lstrip("/").replace("xl/","")
    root = etree.fromstring(z.read("xl/"+tgt))
    print("\n===== TAB %r =====" % name)
    n = 0
    for row in root.find(N+"sheetData"):
        cells = [(colof(c.get("r")), val(c), (c.find(N+"f").text if c.find(N+"f") is not None else None)) for c in row]
        cells = [(k,v,f) for k,v,f in cells if v not in (None,"") or f]
        if not cells: continue
        print("r%-4s %s" % (row.get("r"), "  ".join("%s=%s%s" % (k, v, ("  {=%s}" % f) if f else "") for k,v,f in cells)))
        n += 1
        if n >= lim: print("   ... truncated"); break
