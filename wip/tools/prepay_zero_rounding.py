import re, shutil, sys, zipfile
from lxml import etree

SRC, DST = sys.argv[1], sys.argv[2]
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
N = {"m": NS}

# column BI = Nov-26.  value to leave in BI for each row.
TARGET = {170: "0.01", 171: "-0.04", 173: "-0.02",
          174: "-0.03", 175: "-0.03", 176: "29.86"}

def colnum(ref):
    s = re.match(r"([A-Z]+)", ref).group(1)
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n

shutil.copyfile(SRC, DST)
zin = zipfile.ZipFile(SRC)

# locate the Prepayment sheet part
wb = etree.fromstring(zin.read("xl/workbook.xml"))
rels = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
rid = {r.get("Id"): r.get("Target") for r in rels}
part = None
for sh in wb.findall(".//m:sheets/m:sheet", N):
    if sh.get("name") == "Prepayment":
        k = [v for a, v in sh.items() if a.endswith("}id")][0]
        part = "xl/" + rid[k].lstrip("/")
print("sheet part:", part)

root = etree.fromstring(zin.read(part))
sd = root.find("m:sheetData", N)
done = []
for row in sd.findall("m:row", N):
    r = int(row.get("r"))
    if r not in TARGET:
        continue
    ref = "BI%d" % r
    cell = row.find('m:c[@r="%s"]' % ref, N)
    if cell is None:
        cell = etree.SubElement(row, "{%s}c" % NS)
        cell.set("r", ref)
        # re-sort the row's cells by column so the part stays valid
        cells = sorted(row.findall("m:c", N), key=lambda c: colnum(c.get("r")))
        for c in cells:
            row.append(c)
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    v = etree.SubElement(cell, "{%s}v" % NS)
    v.text = TARGET[r]
    done.append(ref + "=" + TARGET[r])
print("written:", ", ".join(done))
assert len(done) == len(TARGET), "a target row was not found"
sheet_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

# force Excel to recalculate the whole book on open
wbx = zin.read("xl/workbook.xml").decode("utf-8")
if "<calcPr" in wbx:
    wbx = re.sub(r"<calcPr[^>]*/>", '<calcPr calcId="191029" fullCalcOnLoad="1"/>', wbx)
else:
    wbx = wbx.replace("</workbook>", '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')

zout = zipfile.ZipFile(DST, "w", zipfile.ZIP_DEFLATED)
for item in zin.infolist():
    if item.filename == part:
        zout.writestr(item, sheet_xml)
    elif item.filename == "xl/workbook.xml":
        zout.writestr(item, wbx.encode("utf-8"))
    else:
        zout.writestr(item, zin.read(item.filename))
zout.close()
zin.close()
print("saved:", DST)
