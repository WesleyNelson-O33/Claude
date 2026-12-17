import sys, zipfile, re
from lxml import etree
from datetime import date, timedelta
src = sys.argv[1]
N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
z = zipfile.ZipFile(src)
ss = []
for si in etree.fromstring(z.read("xl/sharedStrings.xml")).findall(N+"si"):
    ss.append("".join(t.text or "" for t in si.iter(N+"t")))
rels = {e.get("Id"): e.get("Target") for e in etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
wb = etree.fromstring(z.read("xl/workbook.xml"))
def val(c):
    if c.get("t") == "inlineStr":
        t = c.find(N+"is/"+N+"t"); return t.text if t is not None else None
    v = c.find(N+"v")
    if v is None or v.text is None: return None
    return ss[int(v.text)] if c.get("t") == "s" else v.text
for sh in wb.find(N+"sheets"):
    if sh.get("name") != "Production": continue
    root = etree.fromstring(z.read("xl/" + rels[sh.get(RR+"id")].lstrip("/").replace("xl/","")))
    noinv = 0; shown = 0
    for row in root.find(N+"sheetData"):
        cells = {re.match(r"[A-Z]+", c.get("r")).group(): val(c) for c in row}
        a = cells.get("A")
        try: n = int(float(a))
        except (TypeError, ValueError): continue
        if not (46327 <= n <= 46356):          # 1 to 30 November 2026
            continue
        inv = (cells.get("B") or "").strip()
        if inv: continue
        noinv += 1
        if shown < 8:
            print("  row %-5s job %-12s %-22s toInv=%-10s exp=%-10s %s"
                  % (row.get("r"), (cells.get("C") or "")[:12], (cells.get("F") or "")[:22],
                     cells.get("N"), cells.get("O"), (cells.get("P") or "")[:24]))
            shown += 1
    print("November rows with no invoice number:", noinv)
