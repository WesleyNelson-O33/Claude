import zipfile, sys, re
from lxml import etree
NS="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
src, sheet = sys.argv[1], sys.argv[2]
rows_wanted = set(int(x) for x in sys.argv[3].split(","))
colfrom = sys.argv[4] if len(sys.argv)>4 else "A"
z=zipfile.ZipFile(src)
sst=[]
if "xl/sharedStrings.xml" in z.namelist():
    r=etree.fromstring(z.read("xl/sharedStrings.xml"))
    for si in r.findall(NS+"si"):
        sst.append("".join(t.text or "" for t in si.iter(NS+"t")))
def cidx(c):
    n=0
    for ch in c:
        if ch.isalpha(): n=n*26+ord(ch.upper())-64
    return n
lo=cidx(colfrom)
root=etree.fromstring(z.read("xl/worksheets/"+sheet))
for row in root.iter(NS+"row"):
    rn=int(row.get("r"))
    if rn not in rows_wanted: continue
    out=[]
    for c in row.findall(NS+"c"):
        ref=c.get("r"); col=re.match(r"[A-Z]+",ref).group()
        if cidx(col)<lo: continue
        t=c.get("t"); f=c.find(NS+"f"); v=c.find(NS+"v")
        val = sst[int(v.text)] if (t=="s" and v is not None) else (v.text if v is not None else None)
        isf = c.find(NS+"is")
        if isf is not None: val="".join(x.text or "" for x in isf.iter(NS+"t"))
        s=c.get("s")
        out.append("%s[s=%s]%s%s"%(ref,s,("f="+(f.text or f.get("ref","") or "SHARED:"+str(f.get("si")))+" | ") if f is not None else "", val))
    print("ROW %d (%d cells):"%(rn,len(out)))
    for o in out: print("   ",o)
