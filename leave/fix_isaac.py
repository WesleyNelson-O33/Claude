"""Two data corrections Danica asked for on the November workbook.

Work Anniversaries F10: Isaac Butterworth's state was NSW. He works in Perth, so it
is WA. That matters because the WA long service leave threshold is 7 years, not the
5 years the tab's own note assumes.
Employee Lookup G18: his employment type was Part Time. Danica confirmed he is Full Time.

Nothing on either tab feeds a figure, so no journal changes. Edited as raw XML so the
pivot tables, the array formulas and the stored values survive.
"""
import re, shutil, sys, zipfile
from lxml import etree

SRC, DST = sys.argv[1], sys.argv[2]
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
def q(t): return "{%s}%s" % (NS, t)

EDITS = {"Work Anniversaries": [("F10", "WA")],
         "Employee Lookup":    [("G18", "Full Time")]}

z = zipfile.ZipFile(SRC)
parts = {n: z.read(n) for n in z.namelist()}
z.close()

wbx = etree.fromstring(parts["xl/workbook.xml"])
relx = etree.fromstring(parts["xl/_rels/workbook.xml.rels"])
rel = {r.get("Id"): r.get("Target") for r in relx}
path = {}
for s in wbx.find(q("sheets")):
    t = rel[s.get("{%s}id" % R)]
    path[s.get("name")] = "xl/" + t.lstrip("/").replace("xl/", "", 1)

# shared string table: look up, or append
sst = etree.fromstring(parts["xl/sharedStrings.xml"])
texts = []
for si in sst:
    texts.append("".join(t.text or "" for t in si.iter(q("t"))))
def sid(value):
    if value in texts:
        return texts.index(value)
    si = etree.SubElement(sst, q("si")); t = etree.SubElement(si, q("t")); t.text = value
    texts.append(value)
    sst.set("uniqueCount", str(len(texts)))
    sst.set("count", str(int(sst.get("count", len(texts))) + 1))
    return len(texts) - 1

done = []
for sheet, edits in EDITS.items():
    p = path[sheet]
    sx = etree.fromstring(parts[p])
    for ref, value in edits:
        row = int(re.match(r"[A-Z]+(\d+)", ref).group(1))
        cell = None
        for r in sx.iter(q("row")):
            if r.get("r") == str(row):
                for c in r.findall(q("c")):
                    if c.get("r") == ref:
                        cell = c
                break
        assert cell is not None, (sheet, ref)
        old = None
        if cell.get("t") == "s":
            old = texts[int(cell.find(q("v")).text)]
        for child in list(cell):
            cell.remove(child)
        cell.set("t", "s")
        v = etree.SubElement(cell, q("v")); v.text = str(sid(value))
        done.append((sheet, ref, old, value))
    parts[p] = etree.tostring(sx, xml_declaration=True, encoding="UTF-8", standalone=True)
parts["xl/sharedStrings.xml"] = etree.tostring(sst, xml_declaration=True, encoding="UTF-8",
                                               standalone=True)

shutil.copy(SRC, DST + ".tmp")
with zipfile.ZipFile(DST, "w", zipfile.ZIP_DEFLATED) as out:
    for n, data in parts.items():
        out.writestr(n, data)
for d in done:
    print("%-20s %-5s %r -> %r" % d)
print("ok:", zipfile.ZipFile(DST).testzip() is None)
