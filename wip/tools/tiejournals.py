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
def cc(rn):
    cells = {colof(c.get("r")): c for c in rows[rn]}
    v = val(cells["CC"]) if "CC" in cells else None
    return float(v) if v not in (None, "") else 0.0
groups = {
  "#72978 WIP Journal November 2026": list(range(425,433)) + [488,489],
  "#72974 Aware Super Appspace":      [471,472],
  "#72975 NSW Property 6PSQ":         [509,510],
  "#72977 Pre-production accrual":    [511,512,513,514,515],
}
xero = {"#72978 WIP Journal November 2026": 13720.60,
        "#72974 Aware Super Appspace": 176.64,
        "#72975 NSW Property 6PSQ": 181.79,
        "#72977 Pre-production accrual": 3683.75}
for g, rs in groups.items():
    tot = sum(cc(r) for r in rs)
    print("%-34s sheet %12s   xero %12s   diff %8s" % (
        g, "{:,.2f}".format(tot), "{:,.2f}".format(xero[g]), "{:,.2f}".format(round(tot-xero[g],2))))
