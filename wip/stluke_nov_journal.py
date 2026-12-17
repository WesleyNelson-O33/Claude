"""Build the St Luke WIP cost deferral for November 2026.

  /usr/bin/python3 -I stluke_nov_journal.py <out.csv>

St Luke bought equipment in November with nothing invoiced against it. Danica
decided on 17 December to defer the cost rather than accrue revenue, so November
carries no St Luke revenue and no St Luke cost, and the spend sits in WIP until
the job is invoiced.

Why a deferral and not an accrual. The Zoho deal for 26092901 is at Verbal
Approval, not Closed Won, and its closing date has moved twice, from 2 October
to 27 November to 31 December. Job 2591012C has no Zoho deal at all. Nothing has
been sold, so no revenue is recognised. A deferral also does not need a selling
price, and the two on the table disagree badly: Zoho says 16,605 while the BOQ
for the same job is priced at 34,380 against 34,383 of cost.

The cost sits on two jobs in Xero, so the journal does too. Tracking on each
line matches the bill it covers, otherwise the job reports do not net off.

  2591012C [PRD] / PRODUCTION    Madison AV INV100127016183     4,260.64
  26092901 [INT] / INTEGRATION   Sennheiser INV26056225         4,878.21
  26092901 [INT] / INTEGRATION   Amazon, two bills of 574.47    1,148.94
                                                               ----------
                                                                10,287.79

All three bills are coded 51100 Equipment - Purchase, so that is the credit side.

The Jands lighting upgrade, PO-00016970 of 7,585.38, is ordered and still has no
bill, so there is nothing to defer for it.

AUTO-REVERSE. Xero's CSV import carries no reverse date, so set it on the manual
journal when posting: reverse date 1 December 2026, the same way the
pre-production accrual is posted.

Same shape as the other November WIP journals: 11300 positive is a debit, the
other account negative is a credit, Job Numbers first then Cost Centres,
cp1252 with CRLF.
"""
import sys

OUT = sys.argv[1]
NARRATION = "St Luke WIP Cost Deferral November 2026"
DATE = "30/11/2026"
WIP = "11300"
COST = "51100"                 # Equipment - Purchase, where all three bills sit

PRD = ("2591012C - St. Luke's Church [PRD]", "PRODUCTION")
INT = ("26092901 - St Luke's Anglican Church [INT]", "INTEGRATION")

LINES = [
    ("St Luke Equipment Sale - Camera system (Cost deferred) "
     "Madison AV INV100127016183", 4260.64, PRD),
    ("St Luke Equipment Sale - Wireless microphone system (Cost deferred) "
     "Sennheiser INV26056225", 4878.21, INT),
    ("St Luke Equipment Sale - Production equipment (Cost deferred) "
     "Amazon PRD Purchases, two bills of 574.47 dated 11.11.26", 1148.94, INT),
]

rows = ["*Narration,*Date,Description,*AccountCode,*TaxRate,*Amount,"
        "TrackingName1,TrackingOption1,TrackingName2,TrackingOption2"]
for desc, value, (job, centre) in LINES:
    for acct, v in ((WIP, value), (COST, -value)):
        rows.append('%s,%s,"%s",%s,BAS Excluded,%.2f,Job Numbers,"%s",Cost Centres,%s'
                    % (NARRATION, DATE, desc, acct, v, job, centre))

net = sum(v for _, v, _ in LINES) + sum(-v for _, v, _ in LINES)
assert round(net, 2) == 0, net
total = sum(v for _, v, _ in LINES)

with open(OUT, "w", encoding="cp1252", newline="\r\n") as f:
    f.write("\n".join(rows) + "\n")
print("wrote %s: %d journal lines, %s to WIP, net %.2f"
      % (OUT, len(rows) - 1, "{:,.2f}".format(total), net))
for job, centre in (PRD, INT):
    sub = sum(v for _, v, (j, _c) in LINES if j == job)
    print("   %-45s %10s  %s" % (job, "{:,.2f}".format(sub), centre))
print("   Dr 11300 WIP, Cr 51100 Equipment - Purchase, reverse 1 December 2026")
