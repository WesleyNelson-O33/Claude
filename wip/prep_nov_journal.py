"""November 2026 prepayments journal, built the same way the October one was.

Reads the November month column (BI) of the Prepayment tab of 202610_Prepayments.xlsx
and writes the Xero manual journal CSV: one credit to 11510 and one matching expense
debit per releasing row. Adds the three new November bills that start releasing in
November. Asteron is on the schedule but starts in December, so it has no line here.
"""
import sys, zipfile, re, csv
from datetime import date, timedelta
from lxml import etree

N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
SRC, OUT = sys.argv[1], sys.argv[2]

#  New November bills. Account and job copied from the closest precedent already on
#  her schedule: CEO Institute from row 223, AVIXA from row 223, LHLA from row 199.
#  Asteron (3,634.11, Dec to Feb) is deliberately not here, it starts in December.
NEW = [
    ("61400", "9000 - OFFICE / ADMIN [CTS]",           "CTS",
     "InvINV138087 - 01/11 - The CEO Institute - Executive membership #123 1/11/26 to 31/1/27", 700.00),
    ("61400", "9000 - OFFICE / ADMIN [CTS]",           "CTS",
     "InvINV003590410 - 08/11 - AVIXA - Silver membership 8/11/26 to 7/11/27", 237.50),
    ("51500", "9105 - ONSITE (including PROD backup)", "Onsite",
     "InvLHLA - 19/11 - Labour Hire Licensing Authority - Tier 2 annual licence 19/11/26 to 18/11/27", 287.83),
    #  Two months. The 8,100.00 pack on INV-19666 runs from 1/10/26 and was never on
    #  the schedule, so October was never released. Its October 900.00 is caught up
    #  here, the same way LinkedIn was caught up in the October journal.
    ("51400", "9100 - PRODUCTION [PRD]",            "Production",
     "InvINV-19666 - 08/10 - LIVEU INC - US & INTERNATIONAL - LU-DATA-50 data pack, October and November", 1800.00),
]

#  Danica wants the journal description read as a sentence, not as a formula result:
#  "InvINV02434590 - 23/10 - Avetta - Advantage membership 23/10/26 to 22/10/27".
#  The schedule's own CB column joins the same four fields with pipes, so this
#  rebuilds the description from the fields instead of reusing CB. Where the
#  schedule has no detail in column J there is nothing to add, so the description
#  stops after the supplier. Nothing is invented.
def dmy(serial):
    try:
        n = int(float(serial))
    except (TypeError, ValueError):
        return ''
    return (date(1899, 12, 30) + timedelta(days=n)).strftime('%d/%m')

def describe(g):
    parts = ['Inv' + (g.get('G') or '').strip(),
             dmy(g.get('H')),
             (g.get('I') or '').strip(),
             (g.get('J') or '').strip()]
    return ' - '.join(p for p in parts if p and p != 'Inv')

z = zipfile.ZipFile(SRC)
sst = [''.join(x.text or '' for x in si.iter(N + 't'))
       for si in etree.fromstring(z.read('xl/sharedStrings.xml')).findall(N + 'si')]
d = etree.fromstring(z.read('xl/worksheets/sheet3.xml'))

rows = []
for row in d.iter(N + 'row'):
    rn = int(row.get('r'))
    if rn < 8:
        continue
    g = {}
    for cl in row:
        col = re.match(r'[A-Z]+', cl.get('r')).group()
        v = cl.find(N + 'v')
        val = v.text if v is not None else None
        if cl.get('t') == 's' and val is not None:
            val = sst[int(val)]
        g[col] = val
    try:
        amt = round(float(g.get('BI') or 0), 2)
    except (TypeError, ValueError):
        amt = 0.0
    if amt == 0:
        continue
    job = '%s - %s' % (g.get('C'), g.get('D')) if g.get('C') else ''
    rows.append((g.get('A'), job, g.get('F'), describe(g), amt, rn))

existing = sum(r[4] for r in rows)
lines = [(a, j, cc, desc, amt) for a, j, cc, desc, amt, rn in rows] + NEW
total = round(sum(l[4] for l in lines), 2)

with open(OUT, 'w', newline='', encoding='cp1252') as fh:
    w = csv.writer(fh)
    w.writerow(['*Narration', '*Date', 'Description', '*AccountCode', '*TaxRate', '*Amount',
                'TrackingName1', 'TrackingOption1', 'TrackingName2', 'TrackingOption2'])
    for acct, job, cc, desc, amt in lines:
        w.writerow(['Prepayments November 2026', '30/11/2026', desc, '11510', 'BAS Excluded',
                    '%.2f' % -amt, 'Cost Centres', cc, 'Job Numbers', job])
        w.writerow(['Prepayments November 2026', '30/11/2026', desc, acct, 'BAS Excluded',
                    '%.2f' % amt, 'Cost Centres', cc, 'Job Numbers', job])

print('rows already on the schedule releasing in November: %d  %.2f' % (len(rows), existing))
print('new November bills releasing from November:         %d  %.2f' % (len(NEW), sum(n[4] for n in NEW)))
print('journal total (debits = credits):                   %.2f' % total)
print('csv lines written:                                  %d' % (len(lines) * 2))
by = {}
for acct, job, cc, desc, amt in lines:
    by[acct] = round(by.get(acct, 0) + amt, 2)
for k in sorted(by):
    print('   %s  %10.2f' % (k, by[k]))
print('   check %.2f' % round(sum(by.values()), 2))
