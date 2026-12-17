import sys, zipfile, re, collections
from lxml import etree
from datetime import date, timedelta
src, tab, col = sys.argv[1], sys.argv[2], sys.argv[3]
N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
z = zipfile.ZipFile(src)
rels = {e.get("Id"): e.get("Target") for e in etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
wb = etree.fromstring(z.read("xl/workbook.xml"))
for sh in wb.find(N+"sheets"):
    if sh.get("name") != tab: continue
    root = etree.fromstring(z.read("xl/" + rels[sh.get(RR+"id")].lstrip("/").replace("xl/","")))
    months = collections.Counter(); last = 0
    for row in root.find(N+"sheetData"):
        rn = int(row.get("r")); last = max(last, rn)
        for c in row:
            if re.match(r"[A-Z]+", c.get("r")).group() != col: continue
            v = c.find(N+"v")
            if v is None or v.text is None: continue
            try: n = int(float(v.text))
            except ValueError: continue
            if 45000 < n < 47000:
                months[(date(1899,12,30)+timedelta(days=n)).strftime("%Y-%m")] += 1
    print("tab %r, last row %d, dates in column %s:" % (tab, last, col))
    for m in sorted(months): print("   %s  %d rows" % (m, months[m]))
