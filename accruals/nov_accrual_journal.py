"""Build the November 2026 expense accrual journal for Xero import.

  /usr/bin/python3 -I nov_accrual_journal.py <out.csv>

Same shape as 2026-10_Accrual_Expenses_Journal_Xero.csv: expense line first,
then the 21210 side, positive is a debit and negative is a credit, written
cp1252 with CRLF line endings the way Xero's import expects.

The four movements, settled with Danica on 17 December:
  Accounting Fees         3,417.00 accrued, nothing billed in November
  Business Advisory       1,200.00 accrued less the 3,500.00 bill that landed
  Electricity               150.00 accrued less the 250.75 Energy Australia
                                   bill INV 2606211617 of 25.11.26
  Instant Asset Write Off 5,000.00 accrued, the figure used in quieter months
"""
import sys

OUT = sys.argv[1]
NARRATION = "Expense Accrual November 2026"
DATE = "30/11/2026"
ACCRUAL = "21210"
TRACKING = "Cost Centres,CTS,Job Numbers,9000 - OFFICE / ADMIN [CTS]"

#  (label, expense account code, amount on the expense account)
#  A positive amount debits the expense, a negative one credits it back.
LINES = [
    ("Accounting Fees",         "61050",  3417.00),
    ("Business Advisory",       "61901", -2300.00),
    ("Electricity",             "64450",  -100.75),
    ("Instant Asset Write Off", "61730",  5000.00),
]


def amt(x):
    #  October wrote 3417 and 6425.91, so trailing zeros come off
    return ("%.2f" % x).rstrip("0").rstrip(".")


rows = ["*Narration,*Date,Description,*AccountCode,*TaxRate,*Amount,"
        "TrackingName1,TrackingOption1,TrackingName2,TrackingOption2"]
for label, code, value in LINES:
    desc = "%s - %s" % (NARRATION, label)
    for acct, v in ((code, value), (ACCRUAL, -value)):
        rows.append("%s,%s,%s,%s,BAS Excluded,%s,%s"
                    % (NARRATION, DATE, desc, acct, amt(v), TRACKING))

total = sum(abs(v) for _, _, v in LINES)
net = sum(v for _, _, v in LINES) + sum(-v for _, _, v in LINES)
assert round(net, 2) == 0, net

with open(OUT, "w", encoding="cp1252", newline="\r\n") as f:
    f.write("\n".join(rows) + "\n")
print("wrote %s: %d lines, %d journal lines, debits %s, net %s"
      % (OUT, len(rows), len(rows) - 1, "{:,.2f}".format(total), "{:,.2f}".format(net)))
