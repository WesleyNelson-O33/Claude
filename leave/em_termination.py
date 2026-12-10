"""Termination accrual for E Waiya at 30 November 2026.

She finished on 20/11/2026 and her final pay went out on 1/12/2026, so the money was
owed at month end but had not been paid. The November annual leave journal releases her
4,467.30 provision, which is right, but it leaves nothing in its place. This journal puts
the liability back on the balance sheet for November and is reversed in December when the
actual pay posts.

Same mechanism as the Time in Lieu journal already in the workbook: accrue on
21410 Payroll Accruals Payable, reverse the following month.

Every figure in the journal is a formula pointing at the input cells, so when Danica types
the real payslip figures the journal and the Xero tab both move with them.
"""
import csv, os, sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = sys.argv[1]
os.makedirs(OUT, exist_ok=True)

MEMO = "Termination Accrual - E Waiya - Nov 2026"
NAR, DATE, TAX = MEMO, "30/11/2026", "BAS Excluded"
JOB, CCN = "9000 - OFFICE / ADMIN [CTS]", "CTS"

B = Font(bold=True)
TITLE = Font(bold=True, size=14)
HDR = PatternFill("solid", fgColor="D9D9D9")
INP = PatternFill("solid", fgColor="FFF2CC")       # typed inputs
MONEY = "#,##0.00"
GREY = Font(italic=True, color="595959")
box = Border(*[Side(style="thin", color="BFBFBF")] * 4)

wb = Workbook()
ws = wb.active
ws.title = "Termination Accrual"

def put(ref, value, font=None, fmt=None, fill=None, wrap=False):
    c = ws[ref]; c.value = value
    if font: c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c

put("A1", "E Waiya termination accrual as at 30 November 2026", TITLE)
put("A2", "She finished on 20 November 2026. Her final pay went out on 1 December 2026. "
          "So the money was owed at 30 November but had not been paid.", GREY, wrap=True)
ws.merge_cells("A2:F2"); ws.row_dimensions[2].height = 30

put("A4", "The facts", B)
facts = [("Employee", "Emelda Waiya"), ("Employee number", "8971845"),
         ("Cost centre", CCN), ("Job number", JOB),
         ("Termination date", "20/11/2026"), ("Final pay date", "1/12/2026"),
         ("Journal date", "30/11/2026"), ("Reverse on", "1/12/2026")]
for i, (k, v) in enumerate(facts, start=5):
    put("A%d" % i, k); put("B%d" % i, v)

r = 5 + len(facts) + 1                                    # 14
put("A%d" % r, "Inputs: type these from her final payslip", B)
put("C%d" % r, "Where it comes from", B)
ir = r + 1                                                # 15 annual leave
rows = [("Unused annual leave gross", 4704.59,
         "Final payslip, pay period 14/11/2026 to 27/11/2026, paid 1/12/2026. "
         "Unused leave payment (normal termination), 134.20176 hours at 35.06."),
        ("Unpaid ordinary wages 1 to 20 November 2026", 841.35,
         "Same payslip. Permanent ordinary hours, 24.00 hours at 35.06."),
        ("Payment in lieu of notice", 0, "None on the payslip."),
        ("Superannuation rate", 0.12, "12 per cent for the 2026-27 year.")]
for i, (k, v, note) in enumerate(rows):
    put("A%d" % (ir + i), k)
    put("B%d" % (ir + i), v, fmt="0.00%" if k.startswith("Super") else MONEY, fill=INP)
    put("C%d" % (ir + i), note, GREY, wrap=True)
    ws["B%d" % (ir + i)].border = box

sup = ir + len(rows)                                      # 19
put("A%d" % sup, "Superannuation on wages and notice", B)
put("B%d" % sup, "=ROUND((B%d+B%d)*B%d,2)" % (ir + 1, ir + 2, ir + 3), B, MONEY)
put("C%d" % sup, "No super on the annual leave payout. Unused annual leave paid on "
                 "termination is not ordinary time earnings. Source: ATO, list of payments "
                 "that are ordinary time earnings.", GREY, wrap=True)
tot = sup + 1                                             # 20
put("A%d" % tot, "Total to accrue", B)
put("B%d" % tot, "=ROUND(B%d+B%d+B%d+B%d,2)" % (ir, ir + 1, ir + 2, sup), B, MONEY)

jr = tot + 2                                              # 22
put("A%d" % jr, "Journal", B)
put("A%d" % (jr + 1), "Journal Memo:", B); put("B%d" % (jr + 1), MEMO)
h = jr + 2                                                # 24
for col, name in zip("ABCDEFG", ["Acct No.", "Acct. Name", "DR", "CR", "Job", "Memo", "Tax"]):
    put("%s%d" % (col, h), name, B, fill=HDR)
lines = [("6-5102", "Leave expense (Annual)", "=B%d" % ir, None),
         ("65131", "Indirect Salaries - Admin", "=B%d+B%d" % (ir + 1, ir + 2), None),
         ("65120", "Direct Superannuation - ONS", "=B%d" % sup, None),
         ("21410", "Payroll Accruals Payable", None, "=B%d" % tot)]
for i, (acct, name, dr, cr) in enumerate(lines):
    n = h + 1 + i
    put("A%d" % n, acct); put("B%d" % n, name)
    put("C%d" % n, dr if dr else 0, fmt=MONEY)
    put("D%d" % n, cr if cr else 0, fmt=MONEY)
    put("E%d" % n, "9000"); put("F%d" % n, "=$B$%d" % (jr + 1)); put("G%d" % n, "N-T")
f, l = h + 1, h + len(lines)
t = l + 1
put("B%d" % t, "Total", B)
put("C%d" % t, "=SUM(C%d:C%d)" % (f, l), B, MONEY)
put("D%d" % t, "=SUM(D%d:D%d)" % (f, l), B, MONEY)
put("B%d" % (t + 1), "Check, debits less credits", B)
put("C%d" % (t + 1), "=ROUND(C%d-D%d,2)" % (t, t), B, MONEY)

n = t + 3
put("A%d" % n, "Notes", B)
notes = ["Reverse this journal on 1 December 2026. Her actual final pay posts in December, "
         "so leaving the accrual in would charge the cost twice.",
         "No long service leave. She started 3 July 2024, so 2.36 years, in NSW. There is no "
         "entitlement under 5 years and nothing was ever provisioned for her.",
         "No time in lieu. She has no balance on the time in lieu schedule.",
         "No super on the annual leave payout, per the ATO. Super does apply to any payment "
         "in lieu of notice and to unpaid ordinary wages.",
         "The annual leave provision release of 4,467.30 in the November annual leave journal "
         "stays as it is. Her entitlement did not disappear, it became a payable. The payout "
         "was 4,704.59, which is 237.29 more than the provision. That difference is the leave "
         "she earned in November, and this journal carries it."]
for i, x in enumerate(notes):
    c = put("A%d" % (n + 1 + i), x, GREY, wrap=True)
    ws.merge_cells("A%d:G%d" % (n + 1 + i, n + 1 + i))
    ws.row_dimensions[n + 1 + i].height = 30

for col, w in zip("ABCDEFG", [42, 30, 14, 14, 10, 34, 8]):
    ws.column_dimensions[col].width = w

# ---- the Xero import tab, pointing back at the journal
xs = wb.create_sheet("Xero import")
HEAD = ["*Narration", "*Date", "Description", "*AccountCode", "*TaxRate", "*Amount",
        "TrackingName1", "TrackingOption1", "TrackingName2", "TrackingOption2"]
for i, name in enumerate(HEAD, start=1):
    c = xs.cell(row=1, column=i, value=name); c.font = B; c.fill = HDR
for i in range(len(lines)):
    src, row = h + 1 + i, 2 + i
    vals = [NAR, DATE, NAR, lines[i][0].replace("-", ""), TAX,
            "='Termination Accrual'!C%d-'Termination Accrual'!D%d" % (src, src),
            "Cost Centres", CCN, "Job Numbers", JOB]
    for j, v in enumerate(vals, start=1):
        c = xs.cell(row=row, column=j, value=v)
        if j == 6: c.number_format = MONEY
xs.cell(row=2 + len(lines) + 1, column=5, value="Check, must be nil").font = B
xs.cell(row=2 + len(lines) + 1, column=6,
        value="=ROUND(SUM(F2:F%d),2)" % (1 + len(lines))).font = B
xs.cell(row=2 + len(lines) + 3, column=1,
        value="Drop any line that is nil before importing. Xero will not take a nil line."
        ).font = GREY
for col, w in zip("ABCDEFGHIJ", [34, 12, 34, 14, 14, 12, 16, 16, 16, 36]):
    xs.column_dimensions[col].width = w

name = "2026-11 Em Waiya Termination Accrual.xlsx"
wb.save(os.path.join(OUT, name))

# ---- the CSV, from the same figures
al_gross, wages, piln, rate = 4704.59, 841.35, 0.0, 0.12
super_ = round((wages + piln) * rate, 2)
csv_lines = [("65102", al_gross), ("65131", round(wages + piln, 2)), ("65120", super_)]
total = round(sum(a for _, a in csv_lines), 2)
csv_lines.append(("21410", -total))
csv_lines = [(a, v) for a, v in csv_lines if v != 0]
assert round(sum(v for _, v in csv_lines), 2) == 0
cname = "2026-11 Em Waiya Termination Accrual Xero Journal.csv"
with open(os.path.join(OUT, cname), "w", newline="") as fh:
    w = csv.writer(fh); w.writerow(HEAD)
    for acct, amt in csv_lines:
        w.writerow([NAR, DATE, NAR, acct, TAX, "%.2f" % amt,
                    "Cost Centres", CCN, "Job Numbers", JOB])
print(name)
print(cname, "->", len(csv_lines), "lines, total accrual %.2f" % total)
