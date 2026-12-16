import zipfile, sys, re, json
from lxml import etree
NS="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
src, sheet = sys.argv[1], sys.argv[2]
z=zipfile.ZipFile(src)
sst=[]
r=etree.fromstring(z.read("xl/sharedStrings.xml"))
for si in r.findall(NS+"si"):
    sst.append("".join(t.text or "" for t in si.iter(NS+"t")))
def cidx(c):
    n=0
    for ch in c: n=n*26+ord(ch.upper())-64
    return n
root=etree.fromstring(z.read("xl/worksheets/"+sheet))
shared={}   # si -> (text, host ref)
data={}
maxrow=0
for row in root.iter(NS+"row"):
    rn=int(row.get("r")); maxrow=max(maxrow,rn)
    d={}
    for c in row.findall(NS+"c"):
        ref=c.get("r"); col=re.match(r"[A-Z]+",ref).group()
        t=c.get("t"); f=c.find(NS+"f"); v=c.find(NS+"v")
        val = sst[int(v.text)] if (t=="s" and v is not None) else (v.text if v is not None else None)
        fo=None
        if f is not None:
            si=f.get("si")
            if f.get("t")=="shared":
                if f.text: shared[si]=(f.text, ref)
                fo=("SI",si)
            else: fo=("F",f.text)
        d[col]=(val,fo,c.get("s"))
    data[rn]=d
json.dump({"shared":shared,"maxrow":maxrow,
           "rows":{str(k):{c:[v[0],v[1],v[2]] for c,v in d.items()} for k,d in data.items()}},
          open(sys.argv[3],"w"))
print("maxrow",maxrow,"shared formulas",len(shared))
