"""November 2026 pre-production labour accrual.
Hours from the November 2026 Utilisation Report (Raw data tab, November 2026 only).
Rates confirmed by Danica: 130.00 production, 95.00 video.
Every journal figure is a formula pointing at the yellow input cells."""
import sys, csv, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as gl

OUT_X, OUT_C = sys.argv[1], sys.argv[2]

# job, cost centre, revenue account, hours  (hours read off the utilisation report)
ITEMS = [
    ("26011408V - ASX CEO Connect 1.12.26 [VID]",                  "VIDEO",      "42150", 24.75, "VID"),
    ("26011408 - ASX CEO Connect 1.12.26 [PRD]",                   "PRODUCTION", "42100",  4.00, "PRD"),
    ("2512806 - RSNSW Ordinary General Meeting 2.12.26 [PRD]",     "PRODUCTION", "42100",  4.00, "PRD"),
    ("2611902 - VAST - SOBI Events 2.12.26 [PRD]",                 "PRODUCTION", "42100",  2.00, "PRD"),
    ("26071404 - Elkiem - Studio Support - 9.12.26 [PRD]",         "PRODUCTION", "42100",  0.25, "PRD"),
]
NARRATION = "Pre-PROD & ONS Travel Reclass for December 2026"
JDATE = "30/11/2026"

YEL  = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="DDEBF7")
B    = Font(bold=True)
thin = Border(*[Side(style="thin", color="BFBFBF")] * 4)

wb = Workbook()
ws = wb.active
ws.title = "Pre-production Accrual"

ws["B2"] = "November 2026 Pre-production Labour Accrual"; ws["B2"].font = Font(bold=True, size=14)
ws["B3"] = "Journal dated 30 November 2026, auto-reversing 1 December 2026."
ws["B4"] = "Hours are from the November 2026 Utilisation Report, Raw data tab, November 2026 only."
ws["B5"] = "Rates confirmed by Danica on 16 December 2026: production 130.00, video 95.00."
ws["B6"] = "Yellow cells are inputs. Everything else is a formula."
ws["B7"] = "Not yet posted in Xero."; ws["B7"].font = Font(bold=True, color="C00000")

# rates
ws["B9"] = "Rate per hour, production"; ws["C9"] = 130.00; ws["C9"].fill = YEL
ws["B10"] = "Rate per hour, video";     ws["C10"] = 95.00;  ws["C10"].fill = YEL
for c in ("C9", "C10"):
    ws[c].number_format = "#,##0.00"; ws[c].border = thin

hdr = ["Job", "Type", "Hours", "Rate", "Amount", "Revenue account", "Cost centre"]
r0 = 13
for i, h in enumerate(hdr):
    cell = ws.cell(row=r0, column=2 + i, value=h)
    cell.font = B; cell.fill = HEAD; cell.border = thin

r = r0 + 1
for job, cc, acct, hours, typ in ITEMS:
    ws.cell(row=r, column=2, value=job).border = thin
    ws.cell(row=r, column=3, value=typ).border = thin
    h = ws.cell(row=r, column=4, value=hours); h.fill = YEL; h.border = thin; h.number_format = "#,##0.00"
    rate = ws.cell(row=r, column=5, value="=IF($C$%d=\"VID\",$C$10,$C$9)" % r); rate.border = thin
    rate.value = "=IF(C%d=\"VID\",$C$10,$C$9)" % r
    rate.number_format = "#,##0.00"
    amt = ws.cell(row=r, column=6, value="=ROUND(D%d*E%d,2)" % (r, r)); amt.border = thin
    amt.number_format = "#,##0.00"
    ws.cell(row=r, column=7, value=acct).border = thin
    ws.cell(row=r, column=8, value=cc).border = thin
    r += 1
tot = r
ws.cell(row=tot, column=2, value="Total accrual").font = B
t = ws.cell(row=tot, column=6, value="=SUM(F%d:F%d)" % (r0 + 1, r - 1))
t.font = B; t.number_format = "#,##0.00"; t.border = thin
ws.cell(row=tot, column=4, value="=SUM(D%d:D%d)" % (r0 + 1, r - 1)).number_format = "#,##0.00"

# journal
jr = tot + 3
ws.cell(row=jr - 1, column=2, value="XERO JOURNAL, 30 November 2026, auto-reversing 1 December 2026").font = B
ws.cell(row=jr, column=2, value='Narration: "%s"' % NARRATION)
jh = jr + 1
for i, h in enumerate(["Account", "Description", "Debit", "Credit", "Job", "Cost centre"]):
    cell = ws.cell(row=jh, column=2 + i, value=h); cell.font = B; cell.fill = HEAD; cell.border = thin

jl = jh + 1
src = r0 + 1
for job, cc, acct, hours, typ in ITEMS:
    desc = job.split(" - ", 1)[1] + (" pre-video labour revenue" if typ == "VID" else " pre-prod labour revenue")
    for acc, side in ((11300, "D"), (acct, "C")):
        ws.cell(row=jl, column=2, value=str(acc)).border = thin
        ws.cell(row=jl, column=3, value=desc).border = thin
        d = ws.cell(row=jl, column=4, value=("=F%d" % src) if side == "D" else None)
        cr = ws.cell(row=jl, column=5, value=("=F%d" % src) if side == "C" else None)
        for x in (d, cr):
            x.number_format = "#,##0.00"; x.border = thin
        ws.cell(row=jl, column=6, value=job).border = thin
        ws.cell(row=jl, column=7, value=cc).border = thin
        jl += 1
    src += 1
ws.cell(row=jl, column=2, value="Total").font = B
for col in (4, 5):
    x = ws.cell(row=jl, column=col, value="=SUM(%s%d:%s%d)" % (gl(col), jh + 1, gl(col), jl - 1))
    x.font = B; x.number_format = "#,##0.00"; x.border = thin
ws.cell(row=jl + 1, column=2, value="Check, debits less credits, must be nil").font = B
chk = ws.cell(row=jl + 1, column=4, value="=D%d-E%d" % (jl, jl))
chk.font = B; chk.number_format = "#,##0.00"; chk.border = thin

ws.column_dimensions["B"].width = 56
for c in "CDEFGH":
    ws.column_dimensions[c].width = 17
for row in range(1, jl + 4):
    ws.row_dimensions[row].height = None
for cell in ("B2", "B3", "B4", "B5", "B6", "B7"):
    ws[cell].alignment = Alignment(vertical="center")

# ---- Xero import tab ----
ws2 = wb.create_sheet("Xero import")
COLS = ["*Narration", "*Date", "Description", "*AccountCode", "*TaxRate", "*Amount",
        "TrackingName1", "TrackingOption1", "TrackingName2", "TrackingOption2"]
for i, h in enumerate(COLS):
    cell = ws2.cell(row=1, column=1 + i, value=h); cell.font = B; cell.fill = HEAD

csv_rows = []
rr = 2
src = r0 + 1
for job, cc, acct, hours, typ in ITEMS:
    desc = job.split(" - ", 1)[1] + (" pre-video labour revenue" if typ == "VID" else " pre-prod labour revenue")
    amount = round(hours * (95.00 if typ == "VID" else 130.00), 2)
    for acc, sign in ((11300, 1), (acct, -1)):
        vals = [NARRATION, JDATE, desc, str(acc), "BAS Excluded",
                ("='Pre-production Accrual'!F%d" % src) if sign > 0 else ("=-'Pre-production Accrual'!F%d" % src),
                "Job Numbers", job, "Cost Centres", cc]
        for i, v in enumerate(vals):
            c = ws2.cell(row=rr, column=1 + i, value=v)
            if i == 5: c.number_format = "#,##0.00"
        csv_rows.append([NARRATION, JDATE, desc, str(acc), "BAS Excluded",
                         "%.2f" % (amount * sign), "Job Numbers", job, "Cost Centres", cc])
        rr += 1
    src += 1
ws2.cell(row=rr, column=5, value="Check, must be nil").font = B
ws2.cell(row=rr, column=6, value="=SUM(F2:F%d)" % (rr - 1)).number_format = "#,##0.00"
ws2.column_dimensions["A"].width = 44
ws2.column_dimensions["C"].width = 58
ws2.column_dimensions["H"].width = 50
for c in ("B", "D", "E", "F", "G", "I", "J"):
    ws2.column_dimensions[c].width = 16

wb.save(OUT_X)
with open(OUT_C, "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f); w.writerow(COLS); w.writerows(csv_rows)
print("wrote", OUT_X)
print("wrote", OUT_C, len(csv_rows), "lines")
print("total %.2f" % sum(round(h * (95.0 if t == "VID" else 130.0), 2) for _, _, _, h, t in ITEMS))
