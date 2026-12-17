"""Build the St Luke WIP accrual for November 2026.

  /usr/bin/python3 -I stluke_nov_journal.py <out.csv>

St Luke picked up cost in November with nothing invoiced against it, so revenue
is accrued to put the two in the same month. Same method as the pre-production
accrual: debit 11300, credit the revenue account.

Danica decided on 17 December to accrue at the Zoho deal value rather than at
cost. Zoho stage history read that day:

  Verbal Approval            16,605   90%   closing 31/12/2026
  Negotiation/Review         16,605   50%   closing 27/11/2026
  Building Value Proposition      0    0%   closing 02/10/2026

So the deal is 16,605.00 ex GST on job 26092901, now at Verbal Approval.
The revenue tracker's Work Won row 276 still shows the older 75% figure.

Job 2591012C is a separate job with no Zoho deal at all. Its only November cost
is the Madison AV cameras, which are in no quote I can find, so that line stays
at cost for want of anything better.

  26092901 [INT] / INTEGRATION   Zoho deal value        16,605.00
  2591012C [PRD] / PRODUCTION    Madison AV at cost      4,260.64
                                                        ----------
                                                        20,865.64

November cost received across both jobs is 10,287.79, so this books 10,577.85 of
profit in November. Three things were put to Danica about that, in writing:

  1. Zoho's own closing date is 31/12/2026, so the deal is expected to close in
     December, not November.
  2. Roughly 24,000 of the BOQ scope has not been ordered yet, so most of the
     16,605 is revenue for equipment not bought.
  3. The BOQ for this job is priced at 34,380 against 34,383 of cost. Zoho says
     16,605. If Zoho is the real selling price the job runs at a large loss, and
     this journal books a profit on it.

Same shape as the other November WIP journals: 11300 positive is a debit, the
revenue account negative is a credit, Job Numbers first then Cost Centres,
cp1252 with CRLF.
"""
import sys

OUT = sys.argv[1]
NARRATION = "St Luke WIP Accrual November 2026"
DATE = "30/11/2026"
WIP = "11300"
REVENUE = "42600"              # Equipment Sales, per row 465 of the WIP schedule

PRD = ("2591012C - St. Luke's Church [PRD]", "PRODUCTION")
INT = ("26092901 - St Luke's Anglican Church [INT]", "INTEGRATION")

LINES = [
    ("St Luke Equipment Sale - Audio system supply (Revenue) "
     "Zoho deal 26092901, Verbal Approval", 16605.00, INT),
    ("St Luke Equipment Sale - Camera system (Revenue) "
     "Madison AV INV100127016183, at cost, no quote", 4260.64, PRD),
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
COST = 10287.79

with open(OUT, "w", encoding="cp1252", newline="\r\n") as f:
    f.write("\n".join(rows) + "\n")
print("wrote %s: %d journal lines, %s to WIP, net %.2f"
      % (OUT, len(rows) - 1, "{:,.2f}".format(total), net))
for job, centre in (INT, PRD):
    sub = sum(v for _, v, (j, _c) in LINES if j == job)
    print("   %-45s %10s  %s" % (job, "{:,.2f}".format(sub), centre))
print("   cost received in November %s, profit booked %s"
      % ("{:,.2f}".format(COST), "{:,.2f}".format(total - COST)))
