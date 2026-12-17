"""Roll the WIP schedule from October 2026 to November 2026.

Inserts the November column pair into 'Schedule Updated', fills it, and
puts the CSIRO accrual in October, the month Xero journal #72109 is dated,
so the schedule agrees with the 11300 account without re-dating anything.

  /usr/bin/python3 build_nov_wip.py <202610_WIP.xlsx> <out.xlsx>
"""
import re, shutil, sys, zipfile
from lxml import etree

SRC, OUT = sys.argv[1], sys.argv[2]
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
N = "{%s}" % NS
SHEET = "xl/worksheets/sheet3.xml"
INS_AT, NCOLS = 81, 2              # insert 2 columns at CC (index 81)
NOV_SERIAL = 46327                 # 1 November 2026
XERO_NOV = -139088.84              # 11300 closing balance once everything is posted


def cidx(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def cname(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def shift_ref(ref, at=INS_AT, by=NCOLS):
    """Shift one A1 reference right if it sits at or past the insert point."""
    m = re.fullmatch(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", ref)
    if not m:
        return ref
    d1, col, d2, row = m.groups()
    i = cidx(col)
    return "%s%s%s%s" % (d1, cname(i + by if i >= at else i), d2, row)


REF_RE = re.compile(r"(?<![A-Z0-9_$!:.])(\$?[A-Z]{1,3}\$?\d+)(?![\(\w])")


def shift_formula(f):
    if not f:
        return f
    # leave quoted text alone
    parts = re.split(r'("[^"]*")', f)
    for i in range(0, len(parts), 2):
        parts[i] = REF_RE.sub(lambda m: shift_ref(m.group(1)), parts[i])
    return "".join(parts)


# ---------------------------------------------------------------- the movements
#   positive = debit to WIP,  negative = credit to WIP
SAME_AS_OCTOBER = [          # straight line monthly releases: November repeats October
    271, 272, 279, 280, 295, 296,
    328, 329, 330, 331, 332, 333, 334, 335, 336, 337, 338, 339,
    340, 341, 342, 343, 344, 345, 346, 347, 348, 349, 350, 351,
    391, 392, 393, 394, 395, 396, 397, 398,
    451, 452, 469, 470,      # AusPayNet, APA BNE & NT
    471, 472,                # Aware Super Appspace
    509, 510,                # NSW Property 6PSQ Year 5
]
REVERSE_BALANCE = [          # journals that clear the standing balance in full
    425, 426, 427, 428, 429, 430, 431, 432,   # APA Qtrly All Hands November package
    488, 489,                                 # ART and Automic pre-production accruals
    466, 467, 468,                            # UBank Dignity, auto-reversed by #71766
    490, 491, 494, 495, 496, 497,             # travel and deposit reclass, reversed by #72076
]
#  NOTE[row] = (comment, posted). Posted is "Y" only where the journal has been
#  found on the Xero 11300 transactions export for 1 July to 30 November. Where
#  the journal is still to import it is "N" and the comment says so, so that the
#  sheet never reads as though something has happened when it has not.
#
#  All four November journals were found on the 11300 export pulled on 16 December,
#  and each one ties to the rows below to the cent, so these are Posted Y:
#      #72978  WIP Journal November 2026        13,720.60   rows 425-432, 488, 489
#      #72977  Pre-production accrual            3,683.75   rows 511-515
#      #72975  NSW Property 6PSQ Year 5            181.79   rows 509, 510
#      #72974  Aware Super Appspace                176.64   rows 471, 472
NOTE = {}
for r in (425, 426, 427, 428, 429, 430, 431, 432):
    NOTE[r] = ("Released in November 2026, the event ran 4.11.26. Posted on WIP Journal "
               "November 2026, Xero journal #72978", "Y")
for r in (488, 489):
    NOTE[r] = ("Pre-production accrual reversed in November. Posted on WIP Journal "
               "November 2026, Xero journal #72978", "Y")
for r in (471, 472):
    NOTE[r] = ("One twelfth released in November. Posted on Aware Super Appspace "
               "November Release, Xero journal #72974", "Y")
for r in (509, 510):
    NOTE[r] = ("One twelfth released in November. Posted on NSW Property 6PSQ Year 5 "
               "November Release, Xero journal #72975", "Y")
for r in (466, 467, 468):
    NOTE[r] = ("Auto-reversed 30 November 2026, Xero journal #71766", "Y")
for r in (490, 491, 494, 495, 496, 497):
    NOTE[r] = ("Auto-reversed 1 November 2026, Xero journal #72076", "Y")

#  New rows: pre-production labour accrued in November for December events.
#  Hours from the November utilisation report, 130.00 production and 95.00 video.
PREPROD = [
    (511, "26011408V", "ASX ",    "VID ", "ASX CEO Connect 1.12.26 [VID] pre-prod labour revenue, 24.75 hours at 95.00",            2351.25, "42150"),
    (512, "26011408",  "ASX ",    "PRD ", "ASX CEO Connect 1.12.26 [PRD] pre-prod labour revenue, 4.00 hours at 130.00",              520.00, "42100"),
    (513, "2512806",   "RSNSW ",  "PRD ", "RSNSW Ordinary General Meeting 2.12.26 [PRD] pre-prod labour revenue, 4.00 hours at 130.00", 520.00, "42100"),
    (514, "2611902",   "VAST ",   "PRD ", "VAST - SOBI Events 2.12.26 [PRD] pre-prod labour revenue, 2.00 hours at 130.00",           260.00, "42100"),
    (515, "26071404",  "Elkiem ", "PRD ", "Elkiem - Studio Support - 9.12.26 [PRD] pre-prod labour revenue, 0.25 hours at 130.00",      32.50, "42100"),
]
#  Danica confirmed on 16 December that the Pre-production Accrual journal has been
#  imported. It is on the 11300 export as journal #72977 at 3,683.75, which ties to
#  these five rows to the cent, so they are Posted Y.
PREPROD_NOTE = ("Pre-production labour performed in November for a December event. "
                "Posted on the Pre-production Accrual journal, Xero journal #72977, "
                "auto-reverses 1 December 2026")

#  CSIRO HP Poly phone accrual, Xero journal #72109, dated 31 October.
#  Danica decided on 16 December to leave the journal where Xero has it and put the
#  schedule in October to match, rather than re-date a journal into a closed month.
#  The amount therefore goes in CA, the October column, the same way row 507 carries
#  the Datacom half of the same Dicker Data accrual.
CSIRO = {505: -1056.87, 506: -312.96}
CSIRO_NOTE = ("Accrued against INV-10648 of 25.9.26 on Xero journal #72109, which is dated "
              "31 October, so the accrual sits in October here to match the 11300 account")


# ------------------------------------------------------------------- load sheet
z = zipfile.ZipFile(SRC)
parts = {n: z.read(n) for n in z.namelist()}
z.close()
root = etree.fromstring(parts[SHEET])
sd = root.find(N + "sheetData")
rows = {int(r.get("r")): r for r in sd.findall(N + "row")}


def cells(row):
    return {re.match(r"[A-Z]+", c.get("r")).group(): c for c in row.findall(N + "c")}


def getc(r, col):
    return cells(rows[r]).get(col) if r in rows else None


def style_of(r, col):
    c = getc(r, col)
    return c.get("s") if c is not None else None


def setcell(r, col, kind, value, style=None):
    """kind: 'f' formula, 'n' number, 's' inline string, 'blank'."""
    if r not in rows:
        nr = etree.SubElement(sd, N + "row"); nr.set("r", str(r)); rows[r] = nr
    row = rows[r]
    cs = cells(row)
    c = cs.get(col)
    if c is None:
        c = etree.Element(N + "c"); c.set("r", "%s%d" % (col, r))
        placed = False
        for ex in row.findall(N + "c"):
            if cidx(re.match(r"[A-Z]+", ex.get("r")).group()) > cidx(col):
                ex.addprevious(c); placed = True; break
        if not placed:
            row.append(c)
    for ch in list(c):
        c.remove(ch)
    c.attrib.pop("t", None)
    if style is not None:
        c.set("s", str(style))
    if kind == "f":
        f = etree.SubElement(c, N + "f"); f.text = value
    elif kind == "n":
        v = etree.SubElement(c, N + "v"); v.text = repr(round(float(value), 6))
    elif kind == "s":
        c.set("t", "inlineStr")
        isn = etree.SubElement(c, N + "is")
        t = etree.SubElement(isn, N + "t"); t.text = value
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return c


# -------------------------------------------- 1.  October: the CSIRO correction
#  Rows 505 and 506 already exist with the amount typed positive in E. Row 507,
#  the same Dicker Data accrual for Datacom, carries it negative with CA = E.
#  Follow row 507 exactly.
for r, amt in CSIRO.items():
    setcell(r, "E", "n", amt, style_of(r, "E"))
    setcell(r, "CA", "f", "E%d" % r, style_of(507, "CA") or style_of(507, "BY"))
    setcell(r, "BZ", "f", "+BX%d+BY%d" % (r, r), style_of(507, "BZ") or style_of(507, "CB"))
    setcell(r, "CB", "f", "+BZ%d+CA%d" % (r, r), style_of(507, "CB"))
    setcell(r, "CC", "s", "Y", style_of(r, "CC"))
    setcell(r, "CD", "s", CSIRO_NOTE, style_of(507, "CD"))

# ------------------------------------------------ 2.  shift columns CC and right
for r, row in rows.items():
    for c in row.findall(N + "c"):
        ref = c.get("r")
        col = re.match(r"[A-Z]+", ref).group()
        i = cidx(col)
        if i < INS_AT:
            continue
        c.set("r", "%s%s" % (cname(i + NCOLS), ref[len(col):]))
        f = c.find(N + "f")
        if f is not None and f.text:
            f.text = shift_formula(f.text)
    row.attrib.pop("spans", None)

# ------------------------------------------------- 3.  build the November column
#  CC = November movement, CD = November balance.
#  Posted, Comments and GL Code have moved to CE, CF, CG.
s_mov, s_bal = style_of(5, "CA"), style_of(5, "CB")
setcell(5, "CC", "n", NOV_SERIAL, s_mov)
setcell(5, "CD", "s", "balance", s_bal)

setcell(2, "CD", "f", "CD3-CD4", style_of(2, "CB"))
setcell(3, "CD", "f", "SUM(CD11:CD577)", style_of(3, "CB"))
setcell(4, "CD", "f", "+CB4+SUM(CC6:CC577)", style_of(4, "CB"))

# the Xero check block, which moved from CC to CE, now reads November
setcell(3, "CE", "n", XERO_NOV, style_of(3, "CE"))
setcell(4, "CE", "f", "CE3-CD3", style_of(4, "CE"))

#  every data row gets a November movement cell and a November balance cell
DATA_LAST = 515
for r in range(6, DATA_LAST + 1):
    if r not in rows:
        continue
    cs = cells(rows[r])
    if "CA" not in cs and "CB" not in cs and r > 510:
        continue
    sm = style_of(r, "CA") or style_of(r, "CB")
    sb = style_of(r, "CB") or style_of(r, "CA")
    if r in SAME_AS_OCTOBER:
        setcell(r, "CC", "f", "CA%d" % r, sm)
    elif r in REVERSE_BALANCE:
        setcell(r, "CC", "f", "-CB%d" % r, sm)
    elif r <= 510:
        setcell(r, "CC", "blank", None, sm)
    if r <= 510:
        setcell(r, "CD", "f", "+CB%d+CC%d" % (r, r), sb)
    if r in NOTE:
        note, posted = NOTE[r]
        setcell(r, "CF", "s", note, style_of(r, "CF"))
        setcell(r, "CE", "s", posted, style_of(r, "CE"))

# ------------------------------------------- 4.  the new pre-production rows
tmpl = 510
for r, job, client, dept, desc, amt, gl in PREPROD:
    for col, kind, val in (("A", "s", job), ("B", "s", client), ("C", "s", dept),
                           ("D", "s", desc), ("E", "n", amt)):
        setcell(r, col, kind, val, style_of(tmpl, col))
    setcell(r, "CC", "f", "E%d" % r, style_of(tmpl, "CA"))
    setcell(r, "CD", "f", "+CB%d+CC%d" % (r, r), style_of(tmpl, "CB"))
    setcell(r, "CE", "s", "Y", style_of(tmpl, "CE"))
    setcell(r, "CF", "s", PREPROD_NOTE, style_of(tmpl, "CF"))
    setcell(r, "CG", "s", gl, style_of(tmpl, "CG"))

# ------------------------------------------------------- 5.  sheet level fixups
for row in sd.findall(N + "row"):
    row[:] = sorted(row, key=lambda c: cidx(re.match(r"[A-Z]+", c.get("r")).group()))
sd[:] = sorted(sd, key=lambda r: int(r.get("r")))

dim = root.find(N + "dimension")
if dim is not None:
    dim.set("ref", "A1:FE%d" % max(rows))
af = root.find(N + "autoFilter")
if af is not None:
    af.set("ref", "A5:FE5")
MAXCOL = 16384
colsel = root.find(N + "cols")
if colsel is not None:
    left = None
    for colel in list(colsel):
        lo, hi = int(colel.get("min")), int(colel.get("max"))
        if hi < INS_AT:
            left = colel
            continue
        if lo < INS_AT <= hi:                      # range straddles the insert point
            tail = etree.fromstring(etree.tostring(colel))
            colel.set("max", str(INS_AT - 1))
            tail.set("min", str(INS_AT + NCOLS)); tail.set("max", str(min(hi + NCOLS, MAXCOL)))
            colel.addnext(tail)
            left = colel
            continue
        colel.set("min", str(min(lo + NCOLS, MAXCOL)))
        colel.set("max", str(min(hi + NCOLS, MAXCOL)))
    # the two new columns take the widths of the month pair they follow
    for n, src in ((INS_AT, INS_AT - 2), (INS_AT + 1, INS_AT - 1)):
        tpl = None
        for colel in colsel:
            if int(colel.get("min")) <= src <= int(colel.get("max")):
                tpl = colel; break
        nc = etree.fromstring(etree.tostring(tpl)) if tpl is not None else etree.Element(N + "col")
        nc.set("min", str(n)); nc.set("max", str(n))
        colsel.append(nc)
    colsel[:] = sorted(colsel, key=lambda c: int(c.get("min")))

#  the Posted dropdown and its colour rule moved across with the column
def shift_sqref(sq):
    out = []
    for part in sq.split():
        out.append(":".join(shift_ref(x) if re.fullmatch(r"\$?[A-Z]{1,3}\$?\d+", x)
                            else x for x in part.split(":")))
    return " ".join(out)

for el in root.iter():
    sq = el.get("sqref")
    if sq:
        el.set("sqref", shift_sqref(sq))
    if el.tag == N + "formula" and el.text:
        el.text = shift_formula(el.text)

#  drop the cached result on the totals whose inputs moved, so Excel recomputes
#  them on open instead of showing last month's figure
for ref in ("BZ2", "BZ3", "BZ4", "CB2", "CB3", "CB4", "CD2", "CD3", "CD4", "CE4"):
    rn = int(re.search(r"\d+", ref).group())
    cl = re.match(r"[A-Z]+", ref).group()
    c = getc(rn, cl)
    if c is not None and c.find(N + "f") is not None:
        for vtag in c.findall(N + "v"):
            c.remove(vtag)

parts[SHEET] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
#  Dropping calcChain.xml means also dropping the relationship and the content
#  type that point at it. A reference to a part that is not in the package makes
#  Excel offer to repair the file.
parts.pop("xl/calcChain.xml", None)

rels_part = "xl/_rels/workbook.xml.rels"
rels_xml = parts[rels_part].decode("utf8")
rels_xml = re.sub(r"<Relationship\b[^>]*calcChain\.xml[^>]*/>", "", rels_xml)
parts[rels_part] = rels_xml.encode("utf8")

ct_part = "[Content_Types].xml"
ct_xml = parts[ct_part].decode("utf8")
ct_xml = re.sub(r'<Override\s+PartName="/xl/calcChain\.xml"[^>]*/>', "", ct_xml)
parts[ct_part] = ct_xml.encode("utf8")

#  force Excel and LibreOffice to recalculate the whole book on open, so the
#  October totals pick up the CSIRO correction instead of showing a cached figure
wbx = parts["xl/workbook.xml"].decode("utf8")
wbx = wbx.replace("'Schedule Updated'!$A$5:$FC$5", "'Schedule Updated'!$A$5:$FE$5")
wbroot = etree.fromstring(wbx.encode("utf8"))

#  The children of <workbook> are a fixed sequence, and calcPr belongs after
#  definedNames and before extLst. Set the flag on the calcPr that is already
#  there rather than removing it and appending a new one at the end: an element
#  out of sequence order makes Excel refuse the file outright.
calc = wbroot.find(N + "calcPr")
if calc is None:
    calc = etree.Element(N + "calcPr")
    calc.set("calcId", "191029")
    ext = wbroot.find(N + "extLst")
    if ext is not None:
        ext.addprevious(calc)
    else:
        wbroot.append(calc)
calc.set("fullCalcOnLoad", "1")
parts["xl/workbook.xml"] = etree.tostring(
    wbroot, xml_declaration=True, encoding="UTF-8", standalone=True)

zo = zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED)
for n, b in parts.items():
    zo.writestr(n, b)
zo.close()
print("wrote", OUT)
