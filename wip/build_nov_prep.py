"""Roll 202610_Prepayments.xlsx to 202611_Prepayments.xlsx.

What changes, and nothing else:
  C1   the period cell, to 1 November 2026
  BZ2  the typed Xero 11510 balance, to the 30 November figure off her own export
  BX   each row's "released to date" now runs to the November column BI
  rows the four new November bills, plus LiveU, which was never on the schedule
        and is the whole 8,100.00 variance against Xero
"""
import sys, re, zipfile, shutil
from datetime import date, timedelta
from lxml import etree

N  = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SRC, OUT = sys.argv[1], sys.argv[2]

SHEET   = "xl/worksheets/sheet3.xml"
NOV_C1  = 46327          # 1 November 2026, the sheet holds the first of the month
XERO_NOV = 104463.20     # closing balance, 11510 account transactions 1 Jul to 30 Nov
CUR     = "BI"           # the November month column

def cidx(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
def cname(n):
    s = ""
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s
def ser(d): return (d - date(1899, 12, 30)).days

CURI = cidx(CUR)

#  Four November bills off the 11510 export, plus LiveU off INV-19666.
#  Account, job and cost centre are copied from the closest row already on the
#  schedule. LiveU's job is the one on the Xero bill itself, 9100 PRODUCTION,
#  and 51400 is where LiveU's other data packs are coded.
NEW = [
    dict(row=228, A="61400", B="Dues & Subscriptions",    C="9000", D="OFFICE / ADMIN [CTS]",
         G="INV138087", H=ser(date(2026, 11, 1)), I="The CEO Institute (CEOi)",
         J="Membership Fee Executive #123, November 2026 - January 2027",
         K=2100.00, L=3, start="BI"),
    dict(row=229, A="61400", B="Dues & Subscriptions",    C="9000", D="OFFICE / ADMIN [CTS]",
         G="INV003590410", H=ser(date(2026, 11, 8)), I="AVIXA (Formerly InfoComm International)",
         J="Silver Membership AUD", K=2850.00, L=12, start="BI"),
    dict(row=230, A="62300", B="Other Insurance",         C="9000", D="OFFICE / ADMIN [CTS]",
         G="DL Asteron Key Man Insurance - Dec 26-Feb 27", H=ser(date(2026, 11, 13)),
         I="Asteron Life Insurance", J="Key Man Insurance December 2026 to February 2027",
         K=3634.11, L=3, start="BJ"),
    dict(row=231, A="51500", B="Subscriptions & Licenses", C="9105", D="ONSITE (including PROD backup)",
         G="LHLA Annual licence fee - Tier 2 Subscription", H=ser(date(2026, 11, 19)),
         I="Labour Hire Licensing Authority", J="Tier 2 Subscription annual licence fee",
         K=3454.00, L=12, start="BI"),
    dict(row=232, A="51400", B="Service - hires",          C="9100", D="PRODUCTION [PRD]",
         G="INV-19666", H=ser(date(2026, 10, 8)), I="LIVEU INC - US & INTERNATIONAL",
         J="LU-DATA-50 SOLO Standard Data Pack, 4 Solos / 2 Sims Each / 9 Months, 1/10/2026 to 30/06/2027",
         K=8100.00, L=9, start="BH"),
]

zin = zipfile.ZipFile(SRC)
parts = {n: zin.read(n) for n in zin.namelist()}

# ---- shared strings: append the new text and bump the counts -----------------
sroot = etree.fromstring(parts["xl/sharedStrings.xml"])
sst = [''.join(t.text or '' for t in si.iter(N + 't')) for si in sroot.findall(N + 'si')]
pos = {s: i for i, s in enumerate(sst)}
def sidx(text):
    if text in pos: return pos[text]
    si = etree.SubElement(sroot, N + 'si'); t = etree.SubElement(si, N + 't')
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    pos[text] = len(sst); sst.append(text)
    return pos[text]
for d in NEW:
    for k in ("B", "D", "G", "I", "J"): sidx(d[k])
sroot.set("count", str(int(sroot.get("count") or 0) + 5 * len(NEW)))
sroot.set("uniqueCount", str(len(sst)))
parts["xl/sharedStrings.xml"] = etree.tostring(sroot, xml_declaration=True, encoding="UTF-8", standalone=True)

# ---- the Prepayment sheet ---------------------------------------------------
root = etree.fromstring(parts[SHEET])
sd = root.find(N + "sheetData")
rows = {int(r.get("r")): r for r in sd.findall(N + "row")}

def cell(r, col):
    for c in r:
        if c.get("r") == col + r.get("r"): return c
    return None

def put(rowel, col, typ, val, style=None, formula=None, farr=None):
    rn = rowel.get("r"); ref = col + rn
    c = cell(rowel, col)
    if c is None:
        c = etree.Element(N + "c"); c.set("r", ref)
        after = None
        for x in rowel:
            if cidx(re.match(r"[A-Z]+", x.get("r")).group()) < cidx(col): after = x
            else: break
        rowel.insert(list(rowel).index(after) + 1 if after is not None else 0, c)
    for ch in list(c): c.remove(ch)
    if style is not None: c.set("s", str(style))
    if typ: c.set("t", typ)
    elif c.get("t"): del c.attrib["t"]
    if formula is not None:
        f = etree.SubElement(c, N + "f"); f.text = formula
        if farr: f.set("t", "array"); f.set("ref", farr)
    if val is not None:
        v = etree.SubElement(c, N + "v"); v.text = str(val)
    return c

# 1. the period cell and the typed Xero balance
put(rows[1], "C", None, NOV_C1, style_keep := None) if False else None
c = cell(rows[1], "C");  c.find(N + "v").text = str(NOV_C1)
c = cell(rows[2], "BZ"); c.find(N + "v").text = "%.2f" % XERO_NOV

# 2. BX runs to the November column, but ONLY on rows that were still live at
#    October. A row whose BX already stops at an earlier column is a prepayment
#    that has finished releasing, and her formula is left exactly as it was.
#    Shared formulas in BX are written out per row first, so changing one row
#    can never disturb another that shares its host.
hosts = {}
for rn, r in rows.items():
    if rn < 8: continue
    bx = cell(r, "BX")
    if bx is None: continue
    f = bx.find(N + "f")
    if f is not None and f.get("t") == "shared" and f.get("ref") and f.text:
        hosts[f.get("si")] = (rn, f.text.strip())

def shift(text, frm, to):
    return re.sub(r"\b([A-Z]{1,3})%d\b" % frm, lambda m: "%s%d" % (m.group(1), to), text)

for rn, r in rows.items():
    if rn < 8: continue
    bx = cell(r, "BX")
    if bx is None: continue
    f = bx.find(N + "f")
    if f is None: continue
    if f.get("t") == "shared":                      # write it out for this row
        si = f.get("si")
        if si not in hosts: continue
        hrn, htext = hosts[si]
        f.text = shift(htext, hrn, rn)
        for a in ("t", "si", "ref"):
            if f.get(a) is not None: del f.attrib[a]
    if not f.text: continue

changed = 0
for rn, r in rows.items():
    if rn < 8: continue
    bx = cell(r, "BX")
    if bx is None: continue
    f = bx.find(N + "f")
    if f is None or not f.text: continue
    m = re.fullmatch(r"SUM\(([A-Z]+)%d:([A-Z]+)%d\)" % (rn, rn), f.text.strip())
    if not m or m.group(2) != "BH":                 # already finished releasing
        continue
    first = m.group(1)
    for c2 in r:                                    # where its SEQUENCE starts
        fa = c2.find(N + "f")
        if fa is not None and fa.get("t") == "array" and fa.get("ref"):
            first = re.match(r"[A-Z]+", fa.get("ref")).group(); break
    f.text = ("SUM(%s%d:%s%d)" % (first, rn, CUR, rn)) if cidx(first) <= CURI \
             else ("SUM(%s%d:%s%d)" % (CUR, rn, CUR, rn))
    v = bx.find(N + "v")
    if v is not None: bx.remove(v)
    changed += 1

# 3. the new rows
STY = dict(A=28, B=5, D=58, G=37, H=24, I=67, L=2, M=43, BX=2, BY=2, BZ=2, CA=2)
for d in NEW:
    rn = d["row"]
    r = etree.SubElement(sd, N + "row"); r.set("r", str(rn)); r.set("spans", "1:80")
    put(r, "A", None, d["A"],            STY["A"])
    put(r, "B", "s",  sidx(d["B"]),      STY["B"])
    put(r, "C", None, d["C"])
    put(r, "D", "s",  sidx(d["D"]),      STY["D"])
    put(r, "E", "str", None, None, formula='C%d&" - "&D%d' % (rn, rn))
    put(r, "F", "str", None, None, formula=(
        'IF(ISNUMBER(SEARCH("PRD",D{r})),"Production",IF(ISNUMBER(SEARCH("CONS",D{r})),"Consulting",'
        'IF(ISNUMBER(SEARCH("ONS",D{r})),"Onsite",IF(ISNUMBER(SEARCH("INT",D{r})),"Integration",'
        'IF(ISNUMBER(SEARCH("VID",D{r})),"Video",IF(ISNUMBER(SEARCH("CTS",D{r})),"CTS",""))))))'
    ).format(r=rn))
    put(r, "G", "s",  sidx(d["G"]),      STY["G"])
    put(r, "H", None, d["H"],            STY["H"])
    put(r, "I", "s",  sidx(d["I"]),      STY["I"])
    put(r, "J", "s",  sidx(d["J"]))
    put(r, "K", None, "%.2f" % d["K"])
    put(r, "L", None, d["L"],            STY["L"])
    put(r, "M", None, None, STY["M"], formula="ROUND(K%d/L%d,2)" % (rn, rn))
    s0 = cidx(d["start"]); s1 = s0 + d["L"] - 1
    put(r, d["start"], None, None, None,
        formula="_xlfn.SEQUENCE(1,L%d,M%d,0)" % (rn, rn),
        farr="%s%d:%s%d" % (d["start"], rn, cname(s1), rn))
    bxf = ("SUM(%s%d:%s%d)" % (d["start"], rn, CUR, rn)) if s0 <= CURI \
          else ("SUM(%s%d:%s%d)" % (CUR, rn, CUR, rn))
    put(r, "BX", None, None, STY["BX"], formula=bxf)
    put(r, "BY", None, None, STY["BY"], formula="K%d" % rn)
    put(r, "BZ", None, None, STY["BZ"], formula="BY%d-BX%d" % (rn, rn))
    put(r, "CA", None, None, STY["CA"], formula="BY%d-K%d" % (rn, rn))
    put(r, "CB", "str", None, None,
        formula='"Inv"&G{r}&"|"&TEXT(H{r},"dd/mm")&"|"&I{r}&"|"&J{r}'.format(r=rn))

sd[:] = sorted(sd, key=lambda r: int(r.get("r")))
root.find(N + "dimension").set("ref", "A1:CD%d" % NEW[-1]["row"])

# 4. the hard-coded 5 cent plug comes out of the remainder total. Danica asked for
#    it gone. It was hiding a real 5 cent excess that comes from the monthly charge
#    being rounded, so the variance will read 0.05 rather than nil once it is out.
bz6 = cell(rows[6], "BZ")
f6 = bz6.find(N + "f")
if f6 is not None and f6.text and "-0.05" in f6.text:
    f6.text = f6.text.replace("-0.05", "")

# 5. drop cached values from the header block so the totals recompute
for ref in ("BZ1", "BZ6", "BX6", "BY6", "CA6") + tuple("%s6" % cname(i) for i in range(cidx("N"), cidx("BW") + 1)):
    rn = int(re.search(r"\d+", ref).group()); col = re.match(r"[A-Z]+", ref).group()
    if rn in rows:
        c = cell(rows[rn], col)
        if c is not None and c.find(N + "f") is not None:
            v = c.find(N + "v")
            if v is not None: c.remove(v)
parts[SHEET] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

# ---- force a recalculation, keeping calcPr in its schema position -----------
wbroot = etree.fromstring(parts["xl/workbook.xml"])
calc = wbroot.find(N + "calcPr")
if calc is None:
    calc = etree.Element(N + "calcPr"); calc.set("calcId", "191029")
    ext = wbroot.find(N + "extLst")
    (ext.addprevious(calc) if ext is not None else wbroot.append(calc))
calc.set("fullCalcOnLoad", "1")
parts["xl/workbook.xml"] = etree.tostring(wbroot, xml_declaration=True, encoding="UTF-8", standalone=True)

# calcChain goes, and so do the two references to it
parts.pop("xl/calcChain.xml", None)
p = "xl/_rels/workbook.xml.rels"
parts[p] = re.sub(r"<Relationship\b[^>]*calcChain\.xml[^>]*/>", "", parts[p].decode("utf8")).encode("utf8")
p = "[Content_Types].xml"
parts[p] = re.sub(r'<Override\s+PartName="/xl/calcChain\.xml"[^>]*/>', "", parts[p].decode("utf8")).encode("utf8")

with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zo:
    for n in zin.namelist():
        if n in parts: zo.writestr(n, parts[n])
print("BX formulas rolled to November: %d" % changed)
print("rows added: %s" % ", ".join(str(d["row"]) for d in NEW))
print("wrote", OUT)
