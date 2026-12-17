"""Build the St Luke's Church WIP accrual for November 2026.

  /usr/bin/python3 -I stluke_nov_journal.py <out.csv>

Job 2591012C picked up cost in November with nothing invoiced against it. Danica
decided on 17 December to accrue revenue, which is what row 465 of the WIP
schedule already does for this job, and to cover only the cost actually received.

  Madison AV    INV100127016183  18.11.26  4,260.64  PTZOptics cameras and mounts
  Sennheiser    INV26056225      17.11.26  4,878.21  wireless microphone system
                                           ---------
                                           9,138.85

The Jands lighting upgrade, PO-00016970 of 7,585.38, is ordered and still has no
bill, so it is not covered here.

ASSUMPTION, stated to Danica: the revenue accrued equals the cost received, so no
margin is recognised in November. The selling price has to come from DL, and when
it does this journal is replaced with one at that figure.

Same shape as the other November WIP journals: 11300 positive is a debit, the
revenue account negative is a credit, Job Numbers first then Cost Centres,
cp1252 with CRLF.
"""
import sys

OUT = sys.argv[1]
NARRATION = "St Luke's Church WIP Accrual November 2026"
DATE = "30/11/2026"
WIP = "11300"
REVENUE = "42600"                                  # Equipment Sales, per row 465
JOB = "2591012C - St. Luke's Church [PRD]"         # exact Xero tracking option
CENTRE = "PRODUCTION"

LINES = [
    ("St Luke's Church Equipment Sale - Camera system (Revenue) "
     "Madison AV INV100127016183", 4260.64),
    ("St Luke's Church Equipment Sale - Wireless microphone system (Revenue) "
     "Sennheiser INV26056225", 4878.21),
]

rows = ["*Narration,*Date,Description,*AccountCode,*TaxRate,*Amount,"
        "TrackingName1,TrackingOption1,TrackingName2,TrackingOption2"]
for desc, value in LINES:
    for acct, v in ((WIP, value), (REVENUE, -value)):
        rows.append('%s,%s,"%s",%s,BAS Excluded,%.2f,Job Numbers,"%s",Cost Centres,%s'
                    % (NARRATION, DATE, desc, acct, v, JOB, CENTRE))

net = sum(v for _, v in LINES) + sum(-v for _, v in LINES)
assert round(net, 2) == 0, net
total = sum(v for _, v in LINES)

with open(OUT, "w", encoding="cp1252", newline="\r\n") as f:
    f.write("\n".join(rows) + "\n")
print("wrote %s: %d journal lines, %s to WIP, net %.2f"
      % (OUT, len(rows) - 1, "{:,.2f}".format(total), net))
