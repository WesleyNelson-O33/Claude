"""Build the St Luke WIP accrual for November 2026.

  /usr/bin/python3 -I stluke_nov_journal.py <out.csv>

St Luke picked up cost in November with nothing invoiced against it. Danica
decided on 17 December to accrue revenue, which is what row 465 of the WIP
schedule already does for this job, and to cover only the cost actually received.

  Madison AV    INV100127016183  18.11.26  4,260.64  PTZOptics cameras and mounts
  Sennheiser    INV26056225      17.11.26  4,878.21  wireless microphone system
  Amazon        two bills        11.11.26  1,148.94  574.47 each
                                           ---------
                                          10,287.79

The two Amazon bills were on the internal production job 9100 until 17 December.
DL confirmed they are St Luke, and Danica recoded them to 26092901 / INTEGRATION
on account 51100, so they are November St Luke cost and belong in this accrual.

The cost sits on two different jobs in Xero, so the journal does too. Tracking on
each accrual line matches the tracking on the bill it covers, otherwise the job
reports do not net off.

  2591012C [PRD] / PRODUCTION    Madison AV
  26092901 [INT] / INTEGRATION   Sennheiser, Amazon

The Jands lighting upgrade, PO-00016970 of 7,585.38, is ordered and still has no
bill, so it is not covered here.

ASSUMPTION, stated to Danica: the revenue accrued equals the cost received, so no
margin is recognised in November. The BOQ for 26092901 is priced at zero margin
(Equipment Margin on its Parameters tab is 0), so for the Sennheiser and Amazon
lines cost is also the quoted sell. Madison AV is not in that BOQ at all and has
no quote I can see, so its revenue is at cost for want of anything better. When
DL gives a selling price this journal is replaced with one at that figure.

Same shape as the other November WIP journals: 11300 positive is a debit, the
revenue account negative is a credit, Job Numbers first then Cost Centres,
cp1252 with CRLF.
"""
import sys

OUT = sys.argv[1]
NARRATION = "St Luke WIP Accrual November 2026"
DATE = "30/11/2026"
WIP = "11300"
REVENUE = "42600"              # Equipment Sales, per row 465; the only equipment
                               # sales account, cost centre does the dept split

PRD = ("2591012C - St. Luke's Church [PRD]", "PRODUCTION")
INT = ("26092901 - St Luke's Anglican Church [INT]", "INTEGRATION")

LINES = [
    ("St Luke Equipment Sale - Camera system (Revenue) "
     "Madison AV INV100127016183", 4260.64, PRD),
    ("St Luke Equipment Sale - Wireless microphone system (Revenue) "
     "Sennheiser INV26056225", 4878.21, INT),
    ("St Luke Equipment Sale - Production equipment (Revenue) "
     "Amazon PRD Purchases, two bills of 574.47 dated 11.11.26", 1148.94, INT),
]

rows = ["*Narration,*Date,Description,*AccountCode,*TaxRate,*Amount,"
        "TrackingName1,TrackingOption1,TrackingName2,TrackingOption2"]
for desc, value, (job, centre) in LINES:
    for acct, v in ((WIP, value), (REVENUE, -value)):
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
