"""Prepayments rounding journal, November 2026.

Clears the six rows whose remainder is under a dollar. Each stub goes back to
that row's own GL account, cost centre and job, the same way the release journal
does it, so nothing lands in an account the row was never coded to.

A positive remainder is prepayment still sitting on 11510, so 11510 is credited.
A negative remainder means the schedule has released more than the cost, so 11510
is debited and the expense is credited back.
"""
import sys, zipfile, re, csv
from lxml import etree

N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
SRC, OUT = sys.argv[1], sys.argv[2]

z = zipfile.ZipFile(SRC)
sst = [''.join(x.text or '' for x in si.iter(N + 't'))
       for si in etree.fromstring(z.read('xl/sharedStrings.xml')).findall(N + 'si')]
d = etree.fromstring(z.read('xl/worksheets/sheet3.xml'))

lines = []
for row in d.iter(N + 'row'):
    rn = int(row.get('r'))
    if rn < 8: continue
    g = {}
    for cl in row:
        col = re.match(r'[A-Z]+', cl.get('r')).group(); v = cl.find(N + 'v')
        val = v.text if v is not None else None
        if cl.get('t') == 's' and val is not None: val = sst[int(val)]
        g[col] = val
    try: bz = round(float(g.get('BZ')), 2)
    except (TypeError, ValueError): continue
    if bz == 0 or abs(bz) >= 1.0: continue
    job = '%s - %s' % (g.get('C'), g.get('D')) if g.get('C') else ''
    desc = ' - '.join(p for p in ['Inv' + (g.get('G') or '').strip(),
                                  (g.get('I') or '').strip(),
                                  'final rounding'] if p and p != 'Inv')
    lines.append((rn, g.get('A'), job, g.get('F'), desc, bz))

with open(OUT, 'w', newline='', encoding='cp1252') as fh:
    w = csv.writer(fh)
    w.writerow(['*Narration', '*Date', 'Description', '*AccountCode', '*TaxRate', '*Amount',
                'TrackingName1', 'TrackingOption1', 'TrackingName2', 'TrackingOption2'])
    for rn, acct, job, cc, desc, bz in lines:
        w.writerow(['Prepayments Rounding November 2026', '30/11/2026', desc, '11510',
                    'BAS Excluded', '%.2f' % -bz, 'Cost Centres', cc, 'Job Numbers', job])
        w.writerow(['Prepayments Rounding November 2026', '30/11/2026', desc, acct,
                    'BAS Excluded', '%.2f' % bz, 'Cost Centres', cc, 'Job Numbers', job])

print('%-5s %-7s %-9s %-11s %8s' % ('row', 'account', 'job', 'centre', 'amount'))
for rn, acct, job, cc, desc, bz in lines:
    print('%-5d %-7s %-9s %-11s %+8.2f' % (rn, acct, str(job).split(' - ')[0], cc, bz))
print('-' * 44)
print('%-34s %+8.2f' % ('net effect on 11510', round(sum(l[5] for l in lines), 2) * -1))
print('%d journal lines' % (len(lines) * 2))
