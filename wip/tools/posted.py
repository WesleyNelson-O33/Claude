import sys, zipfile, re, collections
from lxml import etree
src, mcol, pcol, ccol = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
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
tally = collections.Counter()
for rn, r in sorted(rows.items()):
    if rn < 6: continue
    cells = {colof(c.get("r")): c for c in r}
    m = cells.get(mcol); p = cells.get(pcol); c = cells.get(ccol)
    mv = val(m) if m is not None else None
    has_move = m is not None and (m.find(N+"f") is not None or mv not in (None,""))
    pv = (val(p) or "").strip() if p is not None else ""
    if not has_move: continue
    tally[pv] += 1
print("Posted values on rows with a %s movement:" % mcol, dict(tally))
print()
n = 0
for rn, r in sorted(rows.items()):
    if rn < 6: continue
    cells = {colof(c.get("r")): c for c in r}
    m = cells.get(mcol)
    if m is None: continue
    if m.find(N+"f") is None and val(m) in (None,""): continue
    pv = (val(cells[pcol]) or "").strip() if pcol in cells else ""
    cv = (val(cells[ccol]) or "").strip() if ccol in cells else ""
    jb = (val(cells["B"]) or "").strip() if "B" in cells else ""
    print("%4d %-16s %-10s | %s | %s" % (rn, jb[:16], pv[:10], (val(m) or m.find(N+"f").text)[:14], cv[:100]))
    n += 1
    if n > 70: print("..."); break
