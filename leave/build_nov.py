"""Roll the AL-LSL Provision workbook forward from October 2026 to November 2026,
the same way October was rolled from September. Edited straight in the XML so the
pivot tables, array formulas, comments and named views all survive.

Inputs : last month's workbook (202610_AL-LSL_Provision.xlsx)
         Employment Hero Leave balances report as at 30/11/2026
Outputs: 202611_AL-LSL_Provision.xlsx plus the three Xero manual journal CSVs.
"""
import collections, copy, csv, datetime, json, os, re, sys, zipfile
from lxml import etree
import openpyxl

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
def q(t): return "{%s}%s" % (NS, t)

def colnum(s):
    n = 0
    for ch in s: n = n * 26 + ord(ch) - 64
    return n
def colname(i):
    s = ""
    while i:
        i, r = divmod(i - 1, 26); s = chr(65 + r) + s
    return s
def split(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref); return m.group(1), int(m.group(2))
def serial(d): return (d - datetime.date(1899, 12, 30)).days

REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d{1,7})")
def bump_rows(text, frm, by):
    """Add `by` to every row number >= frm in cell references outside string literals."""
    out, i = [], 0
    for m in re.finditer(r'"[^"]*"', text):
        out.append(REF.sub(lambda c: c.group(1) + c.group(2) + c.group(3) +
                           (str(int(c.group(4)) + by) if int(c.group(4)) >= frm else c.group(4)),
                           text[i:m.start()]))
        out.append(m.group(0)); i = m.end()
    out.append(REF.sub(lambda c: c.group(1) + c.group(2) + c.group(3) +
                       (str(int(c.group(4)) + by) if int(c.group(4)) >= frm else c.group(4)),
                       text[i:]))
    return "".join(out)


class SST:
    def __init__(self, data):
        self.t = etree.fromstring(data); self.items = self.t.findall(q("si"))
        self.idx = {}
        for i, si in enumerate(self.items):
            self.idx.setdefault("".join(x.text or "" for x in si.iter(q("t"))), i)
    def get(self, s):
        if s in self.idx: return self.idx[s]
        si = etree.SubElement(self.t, q("si")); t = etree.SubElement(si, q("t")); t.text = s
        if s != s.strip(): t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        self.idx[s] = len(self.items); self.items.append(si); return self.idx[s]
    def text(self, i): return "".join(x.text or "" for x in self.items[i].iter(q("t")))
    def dump(self):
        self.t.set("count", str(len(self.items))); self.t.set("uniqueCount", str(len(self.items)))
        return etree.tostring(self.t, xml_declaration=True, encoding="UTF-8", standalone=True)


class Sheet:
    def __init__(self, data, sst):
        self.t = etree.fromstring(data); self.sd = self.t.find(q("sheetData")); self.sst = sst
        self.reindex()
    def reindex(self):
        self.rows = {int(r.get("r")): r for r in self.sd.findall(q("row"))}
    def row(self, n):
        if n in self.rows: return self.rows[n]
        new = etree.Element(q("row")); new.set("r", str(n))
        later = [k for k in self.rows if k > n]
        if later: self.rows[min(later)].addprevious(new)
        else: self.sd.append(new)
        self.rows[n] = new; return new
    def cell(self, ref, create=True):
        col, n = split(ref); row = self.row(n) if create else self.rows.get(n)
        if row is None: return None
        for c in row.findall(q("c")):
            if c.get("r") == ref: return c
        if not create: return None
        c = etree.Element(q("c")); c.set("r", ref)
        after = None
        for x in row.findall(q("c")):
            if colnum(split(x.get("r"))[0]) < colnum(col): after = x
        if after is None: row.insert(0, c)
        else: after.addnext(c)
        if row.get("spans"): row.attrib.pop("spans")
        return c
    def value(self, ref):
        c = self.cell(ref, create=False)
        if c is None: return None
        v = c.find(q("v"))
        if v is None: return None
        if c.get("t") == "s": return self.sst.text(int(v.text))
        if c.get("t") in ("str", "inlineStr", "e"): return v.text
        return float(v.text)
    def formula(self, ref):
        c = self.cell(ref, create=False)
        if c is None: return None
        f = c.find(q("f")); return None if f is None else (f.text or "")
    def style(self, ref):
        c = self.cell(ref, create=False)
        return None if c is None else c.get("s")
    def _clear(self, c):
        for ch in list(c): c.remove(ch)
        for a in ("t", "cm", "vm"):
            if a in c.attrib: del c.attrib[a]
    def set(self, ref, kind, val=None, style_from=None, cached=None, array=False):
        c = self.cell(ref)
        if style_from and not c.get("s"):
            s = self.cell(style_from, create=False)
            if s is not None and s.get("s"): c.set("s", s.get("s"))
        self._clear(c)
        if kind == "n":
            etree.SubElement(c, q("v")).text = repr(float(val)) if float(val) != int(float(val)) else str(int(float(val)))
        elif kind == "s":
            c.set("t", "s"); etree.SubElement(c, q("v")).text = str(self.sst.get(val))
        elif kind == "f":
            f = etree.SubElement(c, q("f")); f.text = val
            if array: f.set("t", "array"); f.set("ref", ref)
            if cached is not None:
                if isinstance(cached, bool):
                    c.set("t", "b"); etree.SubElement(c, q("v")).text = "1" if cached else "0"
                elif isinstance(cached, str):
                    c.set("t", "str"); etree.SubElement(c, q("v")).text = cached
                else:
                    etree.SubElement(c, q("v")).text = repr(round(float(cached), 10))
        elif kind == "blank":
            pass
    def hardcode(self, ref):
        c = self.cell(ref, create=False)
        if c is None: return
        f = c.find(q("f"))
        if f is None: return
        v = c.find(q("v")); t = c.get("t")
        self._clear(c)
        if v is not None:
            if t == "str":
                c.set("t", "s"); etree.SubElement(c, q("v")).text = str(self.sst.get(v.text or ""))
            elif t == "b":
                c.set("t", "b"); etree.SubElement(c, q("v")).text = v.text
            else:
                etree.SubElement(c, q("v")).text = v.text
    def move(self, src, dst):
        a = self.cell(src, create=False)
        if a is None: return
        b = self.cell(dst)
        for ch in list(b): b.remove(ch)
        for k in list(b.attrib):
            if k != "r": del b.attrib[k]
        for k, v in a.attrib.items():
            if k != "r": b.set(k, v)
        for ch in a: b.append(copy.deepcopy(ch))
        f = b.find(q("f"))
        if f is not None and f.get("ref"):
            sc, sr = split(src); dc, dr = split(dst)
            f.set("ref", f.get("ref").replace(src, dst) if ":" not in f.get("ref")
                  else ":".join(colname(colnum(split(p)[0]) + colnum(dc) - colnum(sc)) + str(split(p)[1] + dr - sr)
                                for p in f.get("ref").split(":")))
        a.getparent().remove(a)
    def insert_row(self, at):
        """Shift every row >= `at` down by one, exactly as an Excel row insert does."""
        for n in sorted([k for k in self.rows if k >= at], reverse=True):
            r = self.rows[n]; r.set("r", str(n + 1))
            for c in r.findall(q("c")):
                col, rn = split(c.get("r")); c.set("r", "%s%d" % (col, rn + 1))
                f = c.find(q("f"))
                if f is None: continue
                if f.get("ref"):
                    f.set("ref", ":".join("%s%d" % (split(p)[0], split(p)[1] + 1) for p in f.get("ref").split(":")))
                if f.text: f.text = bump_rows(f.text, at, 1)
        self.reindex()
    def fix_dimension(self, ref):
        d = self.t.find(q("dimension"))
        if d is not None: d.set("ref", ref)
    def dump(self): return etree.tostring(self.t, xml_declaration=True, encoding="UTF-8", standalone=True)


# ----------------------------------------------------------------- inputs
OCT = sys.argv[1]
RPT = sys.argv[2]
OUTD = sys.argv[3]
TYPES = ("Annual Leave", "Long Service Leave", "Time In Lieu Taken")
EOM = datetime.date(2026, 11, 30)
MSTART = datetime.date(2026, 11, 1)

rep = openpyxl.load_workbook(RPT, data_only=True)["Export"]
rows = [list(r) for r in rep.iter_rows(min_row=2, max_col=12, values_only=True) if r[5] in TYPES]
def full(r): return ("%s %s" % (r[2], r[3])).strip()

by = {t: collections.defaultdict(float) for t in TYPES}
for r in rows: by[r[5]][full(r).lower()] += r[9] or 0
nov_tot = {t: round(sum(v.values()), 2) for t, v in by.items()}

ov = openpyxl.load_workbook(OCT, data_only=True)
lookup = {}
for r in ov["Employee Lookup"].iter_rows(min_row=2, values_only=True):
    if r[4] is not None: lookup[int(r[4])] = r[7]

z = zipfile.ZipFile(OCT); parts = {n: z.read(n) for n in z.namelist()}; z.close()
sst = SST(parts["xl/sharedStrings.xml"])
SH = {k: Sheet(parts["xl/worksheets/sheet%d.xml" % i], sst) for k, i in
      [("data", 3), ("al", 5), ("lsl", 6), ("til", 10), ("jnl", 11), ("bs", 12), ("exp", 13)]}
out = {"report_rows": len(rows), "report_totals": nov_tot}

# ----------------------------------------------------------------- 1  Data tab
d = SH["data"]
old_last = max([n for n in d.rows if d.value("F%d" % n)] or [1])
for i, r in enumerate(rows):
    n = 2 + i
    for j, v in enumerate(r):
        ref = "%s%d" % (colname(1 + j), n)
        sf = "%s2" % colname(1 + j)
        if v is None: d.set(ref, "blank", style_from=sf)
        elif isinstance(v, (int, float)): d.set(ref, "n", v, style_from=sf)
        else: d.set(ref, "s", str(v), style_from=sf)
new_last = 1 + len(rows)
for n in range(new_last + 1, old_last + 1):
    for j in range(12): d.set("%s%d" % (colname(1 + j), n), "blank")
d.fix_dimension("A1:P%d" % max(new_last, 128))
out["data_rows"] = len(rows)

# ----------------------------------------------------------------- 2  Export tab (SORT spill cache)
e = SH["exp"]
srt = sorted(rows, key=lambda r: TYPES.index(r[5]))      # SORT(...,6,1): leave type ascending
a2 = e.cell("A2"); fa = a2.find(q("f"))
for i, r in enumerate(srt):
    n = 2 + i
    for j, v in enumerate(r):
        ref = "%s%d" % (colname(1 + j), n)
        if ref == "A2":
            for ch in a2.findall(q("v")): a2.remove(ch)
            etree.SubElement(a2, q("v")).text = str(int(v)); continue
        if v is None: e.set(ref, "n", 0)
        elif isinstance(v, (int, float)): e.set(ref, "n", v)
        else: e.set(ref, "s", str(v))
    mc = e.cell("M%d" % n, create=False)
    if mc is not None and mc.find(q("f")) is not None:
        for ch in mc.findall(q("v")): mc.remove(ch)
        mc.set("t", "str"); etree.SubElement(mc, q("v")).text = full(r)
for n in range(2 + len(srt), 384):
    for j in range(12): e.set("%s%d" % (colname(1 + j), n), "n", 0)
for ref, t in (("P4", "Annual Leave"), ("P5", "Time In Lieu Taken")):
    c = e.cell(ref, create=False)
    if c is not None and c.find(q("v")) is not None:
        c.find(q("v")).text = repr(nov_tot[t])

# ----------------------------------------------------------------- 3  Annual Leave tab
al = SH["al"]
oct_v = {n: (al.value("BJ%d" % n) or 0) for n in range(3, 100)}
sumifs = al.formula("BJ3")
for n in range(3, 100): al.hardcode("BJ%d" % n)
al.hardcode("BJ100"); al.hardcode("BL100")               # October total row + its tie-out check

NEW = ("Natalia Jankovic", "Office/Admin")               # on the November report, not yet on the tab
al.insert_row(100)                                        # data becomes rows 3..100, totals move to 101
al.set("A100", "s", NEW[0], style_from="A99")
al.set("B100", "s", NEW[1], style_from="B99")
al.set("BJ100", "n", 0, style_from="BJ99")
oct_v[100] = 0.0

al.set("BK1", "f", "BJ1+31", style_from="BJ1", cached=serial(datetime.date(2026, 11, 24)))
al.set("BK2", "s", "Sum of Annual Leave Total Value", style_from="BJ2")
al.set("BL2", "s", "Difference", style_from="BK2")
novv, diff = {}, {}
for n in range(3, 101):
    name = (al.value("A%d" % n) or "").strip().lower()
    novv[n] = round(by["Annual Leave"].get(name, 0.0), 2) if name else 0.0
    diff[n] = round(novv[n] - oct_v[n], 2)
    al.set("BK%d" % n, "f", sumifs.replace("$A3", "$A%d" % n), style_from="BJ%d" % n, cached=novv[n])
    al.set("BL%d" % n, "f", "+BK%d-BJ%d" % (n, n), style_from="BK%d" % n, cached=diff[n])
nov_al = round(sum(novv.values()), 2); oct_al = round(sum(oct_v.values()), 2)
mov_al = round(nov_al - oct_al, 2)
al.set("BJ101", "f", "SUM(BJ3:BJ100)", cached=oct_al)
al.set("BK101", "f", "SUM(BK3:BK100)", style_from="BJ101", cached=nov_al)
al.set("BL101", "f", "SUM(BL3:BL100)", style_from="BK101", cached=mov_al)
al.set("BM101", "f", "BK101=Export!P4", style_from="BL101", cached=True)
al.set("BK104", "f", "BK101-BJ101", style_from="BJ104", cached=mov_al)
al.set("BL104", "f", "SUM(BL3:BL100)", style_from="BK104", cached=mov_al)
al.set("BM104", "f", 'BL104=GETPIVOTDATA("Difference",$BP$101)', style_from="BL104", cached=True)
GRP = {"BS103": ("Office/Admin", "Finance", "HR", "Management", "Marketing"),
       "BS104": ("Production",), "BS105": ("Onsite",), "BS106": ("Video",),
       "BS107": ("Integration",), "BS108": ("Consulting",)}
al_lines = {}
for ref, ds in GRP.items():
    f = al.formula(ref).replace("BK:BK", "BL:BL")
    v = round(sum(diff[n] for n in diff if al.value("B%d" % n) in ds), 2)
    al_lines[ref] = v
    al.set(ref, "f", f, cached=v, array=True)
al.set("BS110", "f", "SUM(BS103:BS109)", cached=round(sum(al_lines.values()), 2))
al.set("BQ114", "f", "SUM(BL17:BL20)", cached=round(sum(diff[n] for n in range(17, 21)), 2))
al.set("BS114", "f", 'GETPIVOTDATA("Difference",$BP$101)=BS110', cached=True)
al.fix_dimension("A1:BU114")
out["AL"] = {"oct_total": oct_al, "nov_total": nov_al, "movement": mov_al,
             "lines": al_lines, "lines_total": round(sum(al_lines.values()), 2),
             "report_total": nov_tot["Annual Leave"], "new_row": NEW}

# ----------------------------------------------------------------- 4  Long Service Leave tab
ls = SH["lsl"]
# Danica confirmed Isaac Butterworth is full time and past the 5 year rule on the
# Work Anniversaries tab, so he comes on to the accrual this month. Patrick Lee stays
# at nil: that tab records him as "Not continuous service".
SWITCH_ON = {"Isaac BUTTERWORTH"}
SUMIFS_LSL = ('SUMIFS(Export!$J$2:$J$300,Export!$F$2:$F$300,'
              '"Long Service Leave",Export!$M$2:$M$300,JS2)')
ju_f = {n: ls.formula("JU%d" % n) for n in range(2, 18)}
ju_v = {n: (ls.value("JU%d" % n) or 0) for n in range(2, 18)}
for n in range(2, 18): ls.hardcode("JU%d" % n)
ls.hardcode("JU19")
# the department summary travels with the new block, as it did last month (+5 columns)
for n in range(29, 42):
    for a, b in (("JU", "JZ"), ("JV", "KA"), ("JW", "KB")):
        ls.move("%s%d" % (a, n), "%s%d" % (b, n))
ls.set("JY1", "s", "Department", style_from="JT1")
ls.set("JZ1", "n", serial(MSTART), style_from="JU1")
ls.set("KA1", "s", "Difference", style_from="JV1")
lnov, ldiff, ldept = {}, {}, {}
for n in range(2, 18):
    name = ls.value("JS%d" % n); dept = ls.value("JT%d" % n); ldept[n] = dept
    if name is not None: ls.set("JX%d" % n, "s", name, style_from="JS%d" % n)
    if dept is not None: ls.set("JY%d" % n, "s", dept, style_from="JT%d" % n)
    if ju_f[n] or (name or "").strip() in SWITCH_ON:
        src = ju_f[n] or SUMIFS_LSL
        v = round(by["Long Service Leave"].get((name or "").strip().lower(), 0.0), 2)
        ls.set("JZ%d" % n, "f", src.replace("JS%d" % n, "JX%d" % n).replace("JS2", "JX%d" % n),
               style_from="JU%d" % n, cached=v)
    else:                                   # held at nil by hand last month; keep it that way
        v = ju_v[n]; ls.set("JZ%d" % n, "n", v, style_from="JU%d" % n)
    lnov[n] = v; ldiff[n] = round(v - ju_v[n], 2)
    ls.set("KA%d" % n, "f", "+JZ%d-JU%d" % (n, n), style_from="JV%d" % n, cached=ldiff[n])
ls.set("JX19", "s", "Total", style_from="JS19")
ls.set("JZ19", "f", "SUM(JZ2:JZ18)", style_from="JU19", cached=round(sum(lnov.values()), 2))
mov_lsl = round(sum(ldiff.values()), 2)
ls.set("KA19", "f", "SUM(KA2:KA17)", style_from="JV19", cached=mov_lsl)
NAMES = {30: "OFFICE / ADMIN", 31: "PRODUCTION (excl VIDEO)", 32: "ONSITE (including PRD backup)",
         33: "VIDEO DEPT", 34: "INTEGRATION", 35: "Consulting"}
lsl_lines = {}
for n in range(30, 36):
    f = ls.formula("JZ%d" % n).replace("JT:JT", "JY:JY").replace("JV:JV", "KA:KA")
    v = round(sum(ldiff[k] for k in ldiff if ldept[k] == NAMES[n]), 2)
    lsl_lines[n] = v
    ls.set("JZ%d" % n, "f", f, cached=v)
ls.set("JZ36", "f", "SUM(JZ30:JZ35)", cached=round(sum(lsl_lines.values()), 2))
ls.set("JZ37", "f", "JZ36=KA19", cached=True)
ls.fix_dimension("A1:KB41")
out["LSL"] = {"oct_block": round(sum(ju_v.values()), 2), "nov_block": round(sum(lnov.values()), 2),
              "movement": mov_lsl, "lines": {NAMES[k]: v for k, v in lsl_lines.items()},
              "held_at_nil": [ls.value("JS%d" % n) for n in range(2, 18) if not ju_f[n]]}

# ----------------------------------------------------------------- 5  Time in Lieu tab
til = SH["til"]
trows = [r for r in rows if r[5] == "Time In Lieu Taken"]
a2 = til.cell("A2"); fa = a2.find(q("f")); old_end = split(fa.get("ref").split(":")[1])[1]
fa.set("ref", "A2:L%d" % (1 + len(trows)))
for i, r in enumerate(trows):
    n = 2 + i
    for j, v in enumerate(r):
        ref = "%s%d" % (colname(1 + j), n)
        if ref == "A2":
            for ch in a2.findall(q("v")): a2.remove(ch)
            etree.SubElement(a2, q("v")).text = str(int(v)); continue
        if v is None: til.set(ref, "blank")
        elif isinstance(v, (int, float)): til.set(ref, "n", v)
        else: til.set(ref, "s", str(v))
    mc = til.cell("M%d" % n, create=False)
    if mc is not None and mc.find(q("f")) is not None:
        for ch in mc.findall(q("v")): mc.remove(ch)
        mc.set("t", "str"); etree.SubElement(mc, q("v")).text = lookup[int(r[0])]
for n in range(2 + len(trows), max(old_end, 27) + 1):
    for j in range(12): til.set("%s%d" % (colname(1 + j), n), "blank")
    mc = til.cell("M%d" % n, create=False)
    if mc is not None and mc.find(q("f")) is not None:
        for ch in mc.findall(q("v")): mc.remove(ch)
        mc.set("t", "b"); etree.SubElement(mc, q("v")).text = "0"
tdept = collections.defaultdict(float); tloc = collections.defaultdict(float)
for r in trows:
    tdept[lookup[int(r[0])]] += r[9] or 0; tloc[r[4]] += r[9] or 0
tdept = {k: round(v, 2) for k, v in tdept.items()}; tloc = {k: round(v, 2) for k, v in tloc.items()}
til_total = round(sum(tloc.values()), 2)
for n, code in ((2, "CONS"), (3, "HR"), (4, "INT"), (5, "OFF"), (6, "ONS"), (7, "PRD"), (8, "VID")):
    c = til.cell("Q%d" % n, create=False)
    if c is not None and c.find(q("v")) is not None: c.find(q("v")).text = repr(tdept.get(code, 0.0))
for ref, v in (("Q11", til_total), ("Q13", 0.0)):
    c = til.cell(ref, create=False)
    if c is not None and c.find(q("v")) is not None: c.find(q("v")).text = repr(v)
out["TIL"] = {"total": til_total, "by_dept": tdept, "by_location": tloc, "rows": len(trows)}

# ----------------------------------------------------------------- 6  Journals tab
j = SH["jnl"]
j.set("C1", "n", serial(EOM), style_from="C1")
def bump1(f, pre):
    return re.sub(r"(\$?%s)(\d+)" % pre, lambda m: "%s%d" % (m.group(1), int(m.group(2)) + 1), f)
for n in range(5, 11):
    for col, pre in (("C", "BS"), ("D", "BS"), ("E", "BT"), ("J", "BU")):
        f = j.formula("%s%d" % (col, n))
        if f: j.set("%s%d" % (col, n), "f", bump1(f, pre))
j.set("N11", "f", bump1(j.formula("N11"), "BS"))
for n in range(16, 22):
    for col, pre in (("C", "JU"), ("D", "JU"), ("E", "JV"), ("J", "JW")):
        f = j.formula("%s%d" % (col, n))
        if f: j.set("%s%d" % (col, n), "f",
                    f.replace("JU", "JZ").replace("JV", "KA").replace("JW", "KB"))
j.set("N22", "f", j.formula("N22").replace("JU36", "JZ36"))
# Time in Lieu: the payable credit on each block is typed in, matched by the job number in column E
JOBLOC = {"9100": "PRODUCTION [PRD]", "9125": "VIDEO DEPT [VID]", "9200": "INTEGRATION [INT]",
          "9400": "CONSULTING [CONS]", "2880": None, "1350": "CBA Brisbane ONS [ONS]",
          "1401": "DTTL SYD FT Tech 2 [ONS]", "1400": "DTTL Mel Tech FT 2 [ONS]",
          "2402": "DTTL SYD FT Tech 1 [ONS]", "724": "DTTL SYD NTSL [ONS]",
          "732": "Bank West Contract [ONS]", "9000": "OFFICE / ADMIN [CTS]",
          "725": "DTTL Mel Tech FT 1 [ONS]", "2598": None, "1530": "DTTL BNE Onsite [ONS]",
          "1862": "DTTL ADL Onsite [ONS]", "2846": None, "585": "CBA Team Leader [ONS]",
          "587": "CBA Tech TN [ONS]", "2849": "DTTL SYD Internal [ONS]"}
til_rows, posted = [], 0.0
for n in range(29, 87, 3):
    job = j.value("E%d" % n)
    if job is None: continue
    job = str(int(job)) if isinstance(job, float) else str(job)
    loc = JOBLOC.get(job, "?")
    if loc == "?": raise SystemExit("job %s on Journals row %d not mapped" % (job, n))
    v = tloc.get(loc, 0.0) if loc else 0.0
    j.set("D%d" % n, "n", v)
    til_rows.append((n, job, loc, v)); posted += v
assert round(posted, 2) == til_total, (posted, til_total)
for ref in ("P11", "P22", "P30"): j.set(ref, "s", "No")
out["journal_til_rows"] = til_rows
out["journal_til_total"] = round(posted, 2)
unmapped = {k: v for k, v in tloc.items() if k not in set(JOBLOC.values())}
out["til_locations_without_a_journal_line"] = unmapped

# ----------------------------------------------------------------- 7  Balance Sheet tab
b = SH["bs"]
for ref in ("E3", "E9", "E15", "E16", "E17", "E20"):
    v = b.value(ref)
    b.set(ref, "n", round(v, 2) if v is not None else 0)
oct_til = {k: ov["Time in Lieu"]["Q%d" % n].value or 0
           for k, n in (("CONS", 2), ("HR", 3), ("INT", 4), ("OFF", 5), ("ONS", 6), ("PRD", 7), ("VID", 8))}
b.set("F3", "f", "'Annual Leave'!BK104", style_from="E3", cached=mov_al)
b.set("F9", "f", "'Long Service Leave'!KA19", style_from="E9", cached=mov_lsl)
for ref, code, qn in (("F15", "PRD", 7), ("F16", "VID", 8), ("F17", "ONS", 6), ("F20", "OFF", 5)):
    rev = round(oct_til[code], 2)
    b.set(ref, "f", "-%.2f+'Time in Lieu'!Q%d" % (rev, qn), style_from="E%s" % ref[1:],
          cached=round(tdept.get(code, 0.0) - rev, 2))
out["BS"] = {"oct_til_reversed": {k: round(v, 2) for k, v in oct_til.items() if v},
             "nov_al_movement": mov_al, "nov_lsl_movement": mov_lsl, "nov_til_closing": til_total}

# ----------------------------------------------------------------- 8  package
for k, i in [("data", 3), ("al", 5), ("lsl", 6), ("til", 10), ("jnl", 11), ("bs", 12), ("exp", 13)]:
    parts["xl/worksheets/sheet%d.xml" % i] = SH[k].dump()
parts["xl/sharedStrings.xml"] = sst.dump()
p = "xl/pivotCache/pivotCacheDefinition1.xml"
s = parts[p].decode("utf8")
assert '<worksheetSource ref="B2:BK99" sheet="Annual Leave"/>' in s
s = s.replace('<worksheetSource ref="B2:BK99" sheet="Annual Leave"/>',
              '<worksheetSource ref="B2:BL100" sheet="Annual Leave"/>')
parts[p] = s.encode("utf8")
for i in (1, 2):
    p = "xl/pivotCache/pivotCacheDefinition%d.xml" % i
    s = parts[p].decode("utf8")
    if "refreshOnLoad=" not in s:
        s = s.replace("<pivotCacheDefinition ", '<pivotCacheDefinition refreshOnLoad="1" ', 1)
    parts[p] = s.encode("utf8")
p = "xl/pivotTables/pivotTable1.xml"
s = parts[p].decode("utf8")
assert '<location ref="BP100:BQ111"' in s
s = s.replace('<location ref="BP100:BQ111"', '<location ref="BP101:BQ112"')
parts[p] = s.encode("utf8")
w = parts["xl/workbook.xml"].decode("utf8")
w = re.sub(r"<calcPr([^>]*?)/>", lambda m: '<calcPr%s fullCalcOnLoad="1"/>'
           % m.group(1).replace(' fullCalcOnLoad="1"', ""), w)
parts["xl/workbook.xml"] = w.encode("utf8")
if "xl/calcChain.xml" in parts:
    del parts["xl/calcChain.xml"]
    r = parts["xl/_rels/workbook.xml.rels"].decode("utf8")
    parts["xl/_rels/workbook.xml.rels"] = re.sub(
        r'<Relationship [^>]*Target="calcChain.xml"/>', "", r).encode("utf8")
    ct = parts["[Content_Types].xml"].decode("utf8")
    parts["[Content_Types].xml"] = re.sub(
        r'<Override PartName="/xl/calcChain.xml"[^>]*/>', "", ct).encode("utf8")

os.makedirs(OUTD, exist_ok=True)
OUT = os.path.join(OUTD, "202611_AL-LSL_Provision.xlsx")
zo = zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED)
for n, data in parts.items(): zo.writestr(n, data)
zo.close()
json.dump(out, open(os.path.join(OUTD, "november-build.json"), "w"), indent=1, default=str)
print(json.dumps(out, indent=1, default=str))
