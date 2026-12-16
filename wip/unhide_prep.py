"""Show October and November on the Prepayment tab.

Columns BH and BI were hidden, which is why the months on screen jumped from
Sep-26 straight to Oct-27. Nothing else is touched: no figure, no formula, no
row. Built from the copy Danica sent back, so Excel's own calculated values
are kept exactly as they came out.
"""
import sys, re, zipfile
from lxml import etree

N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
SRC, OUT = sys.argv[1], sys.argv[2]
SHOW = ("BH", "BI")

def ci(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
want = {ci(c) for c in SHOW}

zin = zipfile.ZipFile(SRC)
parts = {n: zin.read(n) for n in zin.namelist()}
root = etree.fromstring(parts["xl/worksheets/sheet3.xml"])
colsel = root.find(N + "cols")

out, shown = [], []
for col in list(colsel):
    lo, hi = int(col.get("min")), int(col.get("max"))
    hit = sorted(want & set(range(lo, hi + 1)))
    if col.get("hidden") != "1" or not hit:
        out.append(col); continue
    #  split the hidden run so only the wanted columns come back into view
    for a, b, vis in [(lo, hit[0] - 1, False)] + \
                     [(i, i, True) for i in hit] + \
                     [(hit[-1] + 1, hi, False)]:
        if a > b: continue
        c2 = etree.fromstring(etree.tostring(col))
        c2.set("min", str(a)); c2.set("max", str(b))
        if vis:
            if c2.get("hidden") is not None: del c2.attrib["hidden"]
            shown.extend(range(a, b + 1))
        out.append(c2)
colsel[:] = sorted(out, key=lambda c: int(c.get("min")))

parts["xl/worksheets/sheet3.xml"] = etree.tostring(
    root, xml_declaration=True, encoding="UTF-8", standalone=True)
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zo:
    for n in zin.namelist(): zo.writestr(n, parts[n])
print("columns unhidden:", ", ".join(
    ''.join(reversed([chr(65 + (i - 1) % 26) for i in iter(lambda c=[i]: 0, 1)])) if False else
    (lambda n: (lambda s: s)(''.join(reversed([chr(65 + ((n - 1) // (26 ** k)) % 26) for k in range(2) if (n - 1) // (26 ** k)]))))(i)
    for i in shown) or "none")
print("wrote", OUT)
