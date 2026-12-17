"""Roll the 2-1210 Accrual Expenses reconciliation from October to November 2026.

Adds the November accrual row and balance row to MAIN, and moves the Xero check
block down two rows so it reads against November.

  /usr/bin/python3 -I build_nov_accrual.py <2026-10 reconciliation.xlsx> <out.xlsx>

The November journal Danica entered in Xero on 17 December:
    61050 Accounting Fees           Dr 3,417.00
    61901 Business Advisory         Cr 2,300.00
    64450 Electricity               Cr   100.75
    61730 Instant Asset Write Off   Dr 5,000.00
    21210 the other side of each
Net to 21210 is 6,016.25 credit, so 21210 goes from 35,292.96 to 41,309.21.
"""
import re, sys, zipfile
from lxml import etree

SRC, OUT = sys.argv[1], sys.argv[2]
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
N = "{%s}" % NS
SHEET = "xl/worksheets/sheet2.xml"   # MAIN

OCT_ACC, OCT_BAL = 129, 130          # October's accrual row and balance row
NOV_ACC, NOV_BAL = 131, 132          # November's, written over the old Xero block
XERO_HDR, XERO_BEF, XERO_AFT = 133, 134, 135

#  35,292.96 is the closing balance on the 21210 account transactions export for
#  1 June to 30 November, pulled 17 December. Nothing posted to 21210 in November,
#  so it is also the 31 October balance. It is a reading off Xero, so it is typed.
XERO_AT_30_NOV = 35292.96

#  The November movements. A single figure she was given is typed. Anything that
#  nets a bill against the monthly accrual is the subtraction, not the answer.
#    Accounting Fees   nothing billed in November, so the plain monthly 3,417.00
#    Business Advisory monthly 1,200.00 less the 3,500.00 bill that landed
#    Electricity       monthly 150.00 less the 250.75 Energy Australia bill
#                      INV 2606211617 of 25.11.26, covering 23.10.26 to 21.11.26
#    Instant Asset     5,000.00, the figure used in the quieter months
ACCRUAL = {
    "C": ("n", 3417.00),
    "E": ("f", "1200-3500"),
    "F": ("f", "150-250.75"),
    "I": ("n", 5000.00),
}
BAL_COLS = "BCDEFGHIJ"


def colof(ref):
    return re.match(r"[A-Z]+", ref).group()


# ------------------------------------------------------------------ load sheet
z = zipfile.ZipFile(SRC)
parts = {n: z.read(n) for n in z.namelist()}
z.close()
root = etree.fromstring(parts[SHEET])
sd = root.find(N + "sheetData")
rows = {int(r.get("r")): r for r in sd.findall(N + "row")}


def cells(r):
    return {colof(c.get("r")): c for c in rows[r].findall(N + "c")}


def style_of(r, col):
    c = cells(r).get(col)
    return None if c is None else c.get("s")


#  Capture the Xero block's styles before they are written over.
OLD = {}
for src_row, dst_row in ((NOV_ACC, XERO_HDR), (NOV_BAL, XERO_BEF), (XERO_HDR, XERO_AFT)):
    OLD[dst_row] = {col: c.get("s") for col, c in cells(src_row).items()}


def setcell(r, col, kind, value, style=None):
    """kind: 'f' formula, 'n' number, 's' inline string, 'blank'."""
    if r not in rows:
        nr = etree.SubElement(sd, N + "row")
        nr.set("r", str(r))
        rows[r] = nr
        #  keep sheetData in row order
        for ex in sd.findall(N + "row"):
            if int(ex.get("r")) > r:
                ex.addprevious(nr)
                break
    row = rows[r]
    c = cells(r).get(col)
    if c is None:
        c = etree.Element(N + "c")
        c.set("r", "%s%d" % (col, r))
        placed = False
        for ex in row.findall(N + "c"):
            if colof(ex.get("r")) > col if len(colof(ex.get("r"))) == len(col) \
                    else len(colof(ex.get("r"))) > len(col):
                ex.addprevious(c)
                placed = True
                break
        if not placed:
            row.append(c)
    for ch in list(c):
        c.remove(ch)
    c.attrib.pop("t", None)
    if style is not None:
        c.set("s", str(style))
    if kind == "f":
        etree.SubElement(c, N + "f").text = value
    elif kind == "n":
        etree.SubElement(c, N + "v").text = repr(round(float(value), 6))
    elif kind == "s":
        c.set("t", "inlineStr")
        t = etree.SubElement(etree.SubElement(c, N + "is"), N + "t")
        t.text = value
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return c


def clear(r, col):
    c = cells(r).get(col)
    if c is not None:
        rows[r].remove(c)


# ----------------------------------------------- 1. the old Xero block comes out
for r in (NOV_ACC, NOV_BAL, XERO_HDR):
    for col in list(cells(r)):
        clear(r, col)

# ------------------------------------------------------ 2. November accrual row
setcell(NOV_ACC, "A", "s", "Accruals (November)", style_of(OCT_ACC, "A"))
for col, (kind, value) in ACCRUAL.items():
    setcell(NOV_ACC, col, kind, value, style_of(OCT_ACC, col) or style_of(OCT_ACC, "C"))

# ------------------------------------------------------ 3. November balance row
setcell(NOV_BAL, "A", "s", "30 November 2026 Balance", style_of(OCT_BAL, "A"))
for col in BAL_COLS:
    setcell(NOV_BAL, col, "f", "+%s%d+%s%d" % (col, NOV_ACC, col, OCT_BAL),
            style_of(OCT_BAL, col))
setcell(NOV_BAL, "K", "f", "SUM(B%d:J%d)" % (NOV_BAL, NOV_BAL), style_of(OCT_BAL, "K"))

# --------------------------------------------------- 4. the Xero check, two down
setcell(XERO_HDR, "E", "s", "XERO BALANCE", OLD[XERO_HDR].get("E"))
setcell(XERO_BEF, "E", "s",
        "Xero 2-1210 at 30 November before the November journal", OLD[XERO_BEF].get("E"))
setcell(XERO_BEF, "F", "n", XERO_AT_30_NOV, OLD[XERO_BEF].get("F"))
setcell(XERO_AFT, "E", "s",
        "After the November journal, should equal K%d" % NOV_BAL, OLD[XERO_AFT].get("E"))
#  Her own check adds the accrual row's C, E, F, I and J to the Xero balance. Kept
#  as she wrote it. It does not look at B, D, G or H, so a Legal Fees line in D
#  would not show up here.
setcell(XERO_AFT, "F", "f",
        "F%d+C%d+E%d+F%d+I%d+J%d" % (XERO_BEF, NOV_ACC, NOV_ACC, NOV_ACC, NOV_ACC, NOV_ACC),
        OLD[XERO_AFT].get("F"))

# ------------------------------- 5. the merged XERO BALANCE header moves with it
mc = root.find(N + "mergeCells")
for m in mc.findall(N + "mergeCell"):
    if m.get("ref") == "E%d:G%d" % (NOV_ACC, NOV_ACC):
        m.set("ref", "E%d:G%d" % (XERO_HDR, XERO_HDR))

#  rows must be in order for Excel to accept the sheet
sd[:] = sorted(sd, key=lambda r: int(r.get("r")))
parts[SHEET] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

# ------------------------------------- 6. drop calcChain, force a recalculation
for n in list(parts):
    if n == "xl/calcChain.xml":
        del parts[n]
ct = parts["[Content_Types].xml"].decode("utf8")
parts["[Content_Types].xml"] = re.sub(
    r'<Override\s+PartName="/xl/calcChain\.xml"[^>]*/>', "", ct).encode("utf8")
rel = parts["xl/_rels/workbook.xml.rels"].decode("utf8")
parts["xl/_rels/workbook.xml.rels"] = re.sub(
    r'<Relationship[^>]*calcChain\.xml"[^>]*/>', "", rel).encode("utf8")

wbroot = etree.fromstring(parts["xl/workbook.xml"])
calc = wbroot.find(N + "calcPr")
calc.set("fullCalcOnLoad", "1")
parts["xl/workbook.xml"] = etree.tostring(wbroot, xml_declaration=True,
                                          encoding="UTF-8", standalone=True)

with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as out:
    for n, data in parts.items():
        out.writestr(n, data)
print("wrote", OUT)
