"""Refresh the stored cell values on the Journals and Balance Sheet tabs so the
November workbook reads correctly before Excel recalculates it. Formulas are not
touched; only the cached result each formula carries."""
import json, os, re, sys, zipfile
from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
def q(t): return "{%s}%s" % (NS, t)

OUTD = sys.argv[1]
WB = os.path.join(OUTD, "202611_AL-LSL_Provision.xlsx")
rep = json.load(open(os.path.join(OUTD, "november-build.json")))
al = rep["AL"]["lines"]; ls = rep["LSL"]["lines"]; tl = rep["TIL"]
mov_al = rep["AL"]["movement"]; mov_lsl = rep["LSL"]["movement"]; til_tot = tl["total"]
oct_til = rep["BS"]["oct_til_reversed"]

z = zipfile.ZipFile(WB); parts = {n: z.read(n) for n in z.namelist()}; z.close()
sst = etree.fromstring(parts["xl/sharedStrings.xml"])
items = sst.findall(q("si"))
sidx = {}
for i, si in enumerate(items):
    sidx.setdefault("".join(x.text or "" for x in si.iter(q("t"))), i)
def sget(s):
    if s in sidx: return sidx[s]
    si = etree.SubElement(sst, q("si")); t = etree.SubElement(si, q("t")); t.text = s
    if s != s.strip(): t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    sidx[s] = len(items); items.append(si); return sidx[s]

class S:
    def __init__(self, data):
        self.t = etree.fromstring(data)
        self.c = {c.get("r"): c for c in self.t.iter(q("c"))}
    def put(self, ref, val):
        c = self.c.get(ref)
        if c is None or c.find(q("f")) is None: return False
        for v in c.findall(q("v")): c.remove(v)
        for a in ("t",):
            if a in c.attrib: del c.attrib[a]
        if isinstance(val, bool):
            c.set("t", "b"); etree.SubElement(c, q("v")).text = "1" if val else "0"
        elif isinstance(val, str):
            c.set("t", "str"); etree.SubElement(c, q("v")).text = val
        else:
            etree.SubElement(c, q("v")).text = repr(round(float(val), 10))
        return True
    def f(self, ref):
        c = self.c.get(ref)
        if c is None: return None
        x = c.find(q("f")); return None if x is None else (x.text or "")
    def dump(self): return etree.tostring(self.t, xml_declaration=True, encoding="UTF-8", standalone=True)

miss = []
def put(sh, ref, val):
    if not sh.put(ref, val): miss.append(ref)

# ---------------------------------------------------------------- Journals
j = S(parts["xl/worksheets/sheet11.xml"])
NAR = {"B3": "AL Provision - Nov 2026 ", "B14": "LSL Provision - Nov 2026 ",
       "B25": "Time in Lieu - Nov 2026"}
for ref, v in NAR.items(): put(j, ref, v)
for n in range(5, 12): put(j, "F%d" % n, NAR["B3"])
for n in range(16, 23): put(j, "F%d" % n, NAR["B14"])

AL6 = [al["BS103"], al["BS104"], al["BS105"], al["BS106"], al["BS107"], al["BS108"]]
for i, v in enumerate(AL6):
    put(j, "C%d" % (5 + i), round(v, 2) if v > 0 else 0)
    put(j, "D%d" % (5 + i), round(-v, 2) if v < 0 else 0)
put(j, "D11", round(sum(v for v in AL6 if v > 0) - sum(-v for v in AL6 if v < 0), 2))
put(j, "N11", 0)

LS6 = [ls["OFFICE / ADMIN"], ls["PRODUCTION (excl VIDEO)"], ls["ONSITE (including PRD backup)"],
       ls["VIDEO DEPT"], ls["INTEGRATION"], ls["Consulting"]]
for i, v in enumerate(LS6):
    put(j, "C%d" % (16 + i), round(v, 2) if v > 0 else 0)
    put(j, "D%d" % (16 + i), round(-v, 2) if v < 0 else 0)
put(j, "D22", round(sum(v for v in LS6 if v > 0) - sum(-v for v in LS6 if v < 0), 2))
put(j, "N22", 0)

csum = 0.0
for row, job, loc, d in rep["journal_til_rows"]:
    d = round(d, 2)
    sal = round(d / 1.12, 2); sup = round(sal * 0.12, 2)
    if round(sal + sup, 2) != d: sup = round(d - sal, 2)
    put(j, "C%d" % (row - 2), sal); put(j, "C%d" % (row - 1), sup)
    csum += sal + sup
# the memo on the first four blocks is built from the team code in column J
for first, code in ((27, "PRD"), (30, "VID"), (33, "ONS"), (36, "CONS")):
    for r in range(first, first + 3):
        put(j, "F%d" % r, "Time in Lieu - %s team as at 30/11/26" % code)
put(j, "C88", round(csum, 2)); put(j, "D88", til_tot)
put(j, "F88", 0); put(j, "D90", True)
put(j, "N30", 0)

# ---------------------------------------------------------------- Balance Sheet
b = S(parts["xl/worksheets/sheet12.xml"])
al_open = 169497.24          # = E2 + E3 as the sheet chains it
al_close = round(al_open + mov_al, 2)
lsl_open = 107686.32; lsl_close = round(lsl_open + mov_lsl, 2)
til_open = 7288.96
put(b, "F2", al_open); put(b, "F3", mov_al); put(b, "F4", al_close)
put(b, "F8", lsl_open); put(b, "F9", mov_lsl); put(b, "F10", lsl_close)
put(b, "F14", til_open)
for ref, code in (("F15", "PRD"), ("F16", "VID"), ("F17", "ONS"), ("F20", "OFF")):
    put(b, ref, round(tl["by_dept"].get(code, 0.0) - oct_til.get(code, 0.0), 2))
put(b, "F21", til_tot)
for col in "GHIJKLM":
    put(b, "%s2" % col, al_close); put(b, "%s4" % col, al_close)
    put(b, "%s8" % col, lsl_close); put(b, "%s10" % col, lsl_close)
put(b, "G14", til_tot); put(b, "G21", til_tot)
put(b, "A26", "Leave Balance at 30/11/26")

parts["xl/worksheets/sheet11.xml"] = j.dump()
parts["xl/worksheets/sheet12.xml"] = b.dump()
sst.set("count", str(len(items))); sst.set("uniqueCount", str(len(items)))
parts["xl/sharedStrings.xml"] = etree.tostring(sst, xml_declaration=True, encoding="UTF-8", standalone=True)
zo = zipfile.ZipFile(WB, "w", zipfile.ZIP_DEFLATED)
for n, data in parts.items(): zo.writestr(n, data)
zo.close()
print("cells with no formula (skipped):", sorted(set(miss)))
print("AL journal lines :", [round(v, 2) for v in AL6], "-> provision", round(sum(AL6), 2))
print("LSL journal lines:", [round(v, 2) for v in LS6], "-> provision", round(sum(LS6), 2))
print("TIL total        :", til_tot)
print("BS closings      : AL %.2f  LSL %.2f  TIL %.2f" % (al_close, lsl_close, til_tot))
