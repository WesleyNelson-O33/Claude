import sys, zipfile, re
from lxml import etree
src = sys.argv[1]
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
rows = {int(r.get("r")): r for r in sh.find(N+"sheetData")}
cols = {"BX":"Aug-26 bal","BY":"Sep move","BZ":"Sep bal","CA":"Oct move","CB":"Oct bal","CC":"Nov move","CD":"Nov bal"}
for rn in (3,4):
    cells = {colof(c.get("r")): c for c in rows[rn]}
    print("ROW %d" % rn)
    for k,lab in cols.items():
        if k in cells:
            v = val(cells[k])
            try: v = "%15s" % ("{:,.2f}".format(float(v)))
            except: pass
            print("   %-3s %-11s %s" % (k, lab, v))
print("--- CSIRO rows")
for rn in (505,506,507):
    cells = {colof(c.get("r")): c for c in rows[rn]}
    bits = []
    for k in ("E","BY","BZ","CA","CB","CC","CD","CE","CF"):
        if k in cells:
            bits.append("%s=%s" % (k, (val(cells[k]) or "")[:70]))
    print(rn, " | ".join(bits))
