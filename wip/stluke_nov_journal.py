"""Build the St Luke WIP accrual for November 2026.

  /usr/bin/python3 -I stluke_nov_journal.py <out.csv>

St Luke picked up cost in November with nothing invoiced against it, so revenue
is accrued to put the two in the same month. Same method as the pre-production
accrual: debit 11300, credit the revenue account.

Danica decided on 17 December to accrue the November stage of the Zoho deal.
Zoho stage history read that day:

  Verbal Approval            16,605   90%   expected 14,945   closing 31/12/2026
  Negotiation/Review         16,605   50%   expected  8,303   closing 27/11/2026
  Building Value Proposition      0    0%                     closing 02/10/2026

November sat in Negotiation/Review, whose closing date is 27/11/2026 and whose
expected revenue is 8,303. That is the figure accrued here, on job 26092901.

  26092901 [INT] / INTEGRATION   Zoho expected revenue   8,303.00

Note on the figure: Zoho displays the deal as 16,605 but the revenue tracker
carries it as 16,605.32, so exactly half is 8,302.66. The 8,303 on the Zoho
screen is a rounded display. Danica chose 8,303.00 and that is what is written.

NOT COVERED BY THIS JOURNAL. Job 2591012C has no Zoho deal. Its November cost is
the Madison AV cameras, 4,260.64, which are in no quote found. That job is left
with cost and no revenue in November, and Danica was told so in writing.

November cost received across both jobs is 10,287.79. This accrues 8,303.00, so
November carries roughly 1,985 of unmatched St Luke cost.

Raised with her once, in writing, and not pursued further: a probability
weighted expected revenue is a pipeline forecasting figure, not a revenue
recognition figure. The deal is at Verbal Approval, not Closed Won, and the
BOQ for this job is priced at 34,380 against Zoho's 16,605.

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

INT = ("26092901 - St Luke's Anglican Church [INT]", "INTEGRATION")

LINES = [
    ("St Luke Equipment Sale - Audio system supply (Revenue) "
     "Zoho deal 26092901, expected revenue at Negotiation/Review", 8303.00, INT),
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
COST_ALL, COST_INT = 10287.79, 6027.15

with open(OUT, "w", encoding="cp1252", newline="\r\n") as f:
    f.write("\n".join(rows) + "\n")
print("wrote %s: %d journal lines, %s to WIP, net %.2f"
      % (OUT, len(rows) - 1, "{:,.2f}".format(total), net))
print("   %-45s %10s  %s" % (INT[0], "{:,.2f}".format(total), INT[1]))
print("   cost on 26092901 %s, so that job carries %s of margin"
      % ("{:,.2f}".format(COST_INT), "{:,.2f}".format(total - COST_INT)))
print("   cost on 2591012C 4,260.64 is NOT covered, no Zoho deal on that job")
print("   November St Luke cost %s, accrued %s, unmatched %s"
      % ("{:,.2f}".format(COST_ALL), "{:,.2f}".format(total),
         "{:,.2f}".format(COST_ALL - total)))
