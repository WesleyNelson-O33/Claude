"""The three November 2026 WIP journals that are not in Xero as drafts.
Every amount is copied from the 31 October WIP schedule (WIP Corrections tab).
Job numbers and cost centres checked against the live Xero tracking lists.
Amounts in the workbook are formulas pointing at the yellow input cells."""
import sys, csv, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as gl

OUTDIR = sys.argv[1]
DATE = "30/11/2026"
APA_P = "26061607 - APA - Qtly All Hands (BNE) - 4.11.26 [PRD]"
APA_V = "26061607V - APA - Qtly All Hands (BNE) - 4.11.26 [VID]"
AWARE = "26091401 - Aware Super | Appspace Licencing Subscription | 12 Months [INT]"
PSQ   = "2519 - NSW Prop-6PSQ Visitor MG [INT]"
ART   = "2608101 - ART - AMM Captioning - 25.11.26 [PRD]"
AUTO  = "2609803 - Automic - Noumi LTD AGM - 5.11.26 [PRD]"

# (narration, [ (schedule row, description, account, amount, dr_on_wip, job, cost centre) ])
# dr_on_wip True  -> Dr 11300 / Cr account      (releases a deferral, or recognises revenue)
# dr_on_wip False -> Cr 11300 / Dr account      (reverses an accrual, or releases a deferred cost)
JOURNALS = [
 ("WIP Journal November 2026", "2026-11 WIP Journal November 2026", [
   (425, "APA Qtrly All Hands Nov 2026 Package - Prd Equipment Hire (Revenue) INV-10521", "42500", 5269.60, True,  APA_P, "PRODUCTION"),
   (426, "APA Qtrly All Hands Nov 2026 Package - Vid Equipment Hire (Revenue) INV-10521", "42500",  592.00, True,  APA_V, "VIDEO"),
   (427, "APA Qtrly All Hands Nov 2026 Package - Prd Labour (Revenue) INV-10521",         "42100", 4869.00, True,  APA_P, "PRODUCTION"),
   (428, "APA Qtrly All Hands Nov 2026 Package - Vid Labour (Revenue) INV-10521",         "42150",  485.00, True,  APA_V, "VIDEO"),
   (429, "APA Qtrly All Hands Nov 2026 Package - Conf Call (Revenue) INV-10521",          "42700",  750.00, True,  APA_P, "PRODUCTION"),
   (430, "APA Qtrly All Hands Nov 2026 Package - Transport (Revenue) INV-10521",          "45015",  300.00, True,  APA_P, "PRODUCTION"),
   (431, "APA Qtrly All Hands Nov 2026 Package - Tech  Event Mgmt (Revenue) INV-10521",   "42900",  690.00, True,  APA_P, "PRODUCTION"),
   (432, "APA Qtrly All Hands Nov 2026 Package - Travel (Revenue) INV-10521",             "47015", 1025.00, True,  APA_P, "PRODUCTION"),
   (488, "Reversal: ART - AMM Captioning - 25.11.26 [PRD] pre-prod labour revenue",       "42100",   97.50, False, ART,   "PRODUCTION"),
   (489, "Reversal: Automic - Noumi LTD AGM - 5.11.26 [PRD] pre-prod labour revenue",     "42100",  162.50, False, AUTO,  "PRODUCTION"),
 ]),
 ("Aware Super | Appspace Licencing Subscription | 12months",
  "2026-11 Aware Super Appspace November Release", [
   (471, "Aware Super | Appspace Licencing Subscription | 12 Months (Revenue) INV-10635",  "41175", 1766.45, True,  AWARE, "INTEGRATION"),
   (472, "Aware Super | Appspace Licencing Subscription | 12 Months (Expense) INV00133660","51500", 1589.81, False, AWARE, "INTEGRATION"),
 ]),
 ("NSW Property 6PSQ Multi-Tennant",
  "2026-11 NSW Property 6PSQ Year 5 November Release", [
   (512, "NSW Property 6PSQ Multi-Tennant Oct 2026- Oct 2027 - Year 5 (PO-20816499) | INV-10735 | Revenue | November release", "41175", 727.33, True,  PSQ, "INTEGRATION"),
   (513, "NSW Property 6PSQ Multi-Tennant Oct 2026- Oct 2027 Eptura | PO-00016964 | November release",                        "51500", 545.54, False, PSQ, "INTEGRATION"),
 ]),
]

YEL = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="DDEBF7")
B = Font(bold=True)
thin = Border(*[Side(style="thin", color="BFBFBF")] * 4)
COLS = ["*Narration", "*Date", "Description", "*AccountCode", "*TaxRate", "*Amount",
        "TrackingName1", "TrackingOption1", "TrackingName2", "TrackingOption2"]

for narration, stem, lines in JOURNALS:
    wb = Workbook(); ws = wb.active; ws.title = "Journal"
    ws["B2"] = narration; ws["B2"].font = Font(bold=True, size=14)
    ws["B3"] = "Xero manual journal, dated 30 November 2026. Does not auto-reverse."
    ws["B4"] = "Every amount is copied from the 31 October 2026 WIP schedule, WIP Corrections tab, at the row shown."
    ws["B5"] = "Yellow cells are the inputs. The journal below is formulas pointing at them."
    ws["B6"] = "Not yet posted in Xero."; ws["B6"].font = Font(bold=True, color="C00000")

    r0 = 8
    for i, h in enumerate(["Schedule row", "Item", "Amount", "Account", "Side on WIP", "Job", "Cost centre"]):
        c = ws.cell(row=r0, column=2 + i, value=h); c.font = B; c.fill = HEAD; c.border = thin
    r = r0 + 1
    for row, desc, acct, amt, drw, job, cc in lines:
        ws.cell(row=r, column=2, value=row).border = thin
        ws.cell(row=r, column=3, value=desc).border = thin
        a = ws.cell(row=r, column=4, value=amt); a.fill = YEL; a.border = thin; a.number_format = "#,##0.00"
        ws.cell(row=r, column=5, value=acct).border = thin
        ws.cell(row=r, column=6, value="Debit" if drw else "Credit").border = thin
        ws.cell(row=r, column=7, value=job).border = thin
        ws.cell(row=r, column=8, value=cc).border = thin
        r += 1
    first, last = r0 + 1, r - 1
    ws.cell(row=r, column=3, value="Debits to 11300").font = B
    ws.cell(row=r, column=4, value='=SUMIF($F$%d:$F$%d,"Debit",$D$%d:$D$%d)' % (first, last, first, last)).number_format = "#,##0.00"
    ws.cell(row=r + 1, column=3, value="Credits to 11300").font = B
    ws.cell(row=r + 1, column=4, value='=SUMIF($F$%d:$F$%d,"Credit",$D$%d:$D$%d)' % (first, last, first, last)).number_format = "#,##0.00"
    ws.cell(row=r + 2, column=3, value="Net movement on 11300").font = B
    n = ws.cell(row=r + 2, column=4, value="=D%d-D%d" % (r, r + 1)); n.font = B; n.number_format = "#,##0.00"

    jh = r + 4
    ws.cell(row=jh - 1, column=2, value="XERO JOURNAL LINES").font = B
    for i, h in enumerate(["Account", "Description", "Debit", "Credit", "Job", "Cost centre"]):
        c = ws.cell(row=jh, column=2 + i, value=h); c.font = B; c.fill = HEAD; c.border = thin
    jl = jh + 1
    src = first
    for row, desc, acct, amt, drw, job, cc in lines:
        pairs = [("11300", True), (acct, False)] if drw else [(acct, True), ("11300", False)]
        for acc, is_dr in pairs:
            ws.cell(row=jl, column=2, value=acc).border = thin
            ws.cell(row=jl, column=3, value=desc).border = thin
            d = ws.cell(row=jl, column=4, value=("=D%d" % src) if is_dr else None)
            cr = ws.cell(row=jl, column=5, value=("=D%d" % src) if not is_dr else None)
            for x in (d, cr): x.number_format = "#,##0.00"; x.border = thin
            ws.cell(row=jl, column=6, value=job).border = thin
            ws.cell(row=jl, column=7, value=cc).border = thin
            jl += 1
        src += 1
    ws.cell(row=jl, column=2, value="Total").font = B
    for col in (4, 5):
        x = ws.cell(row=jl, column=col, value="=SUM(%s%d:%s%d)" % (gl(col), jh + 1, gl(col), jl - 1))
        x.font = B; x.number_format = "#,##0.00"; x.border = thin
    ws.cell(row=jl + 1, column=2, value="Check, debits less credits, must be nil").font = B
    ch = ws.cell(row=jl + 1, column=4, value="=D%d-E%d" % (jl, jl)); ch.font = B; ch.number_format = "#,##0.00"

    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 72
    for c in "DEFGH": ws.column_dimensions[c].width = 20

    ws2 = wb.create_sheet("Xero import")
    for i, h in enumerate(COLS):
        c = ws2.cell(row=1, column=1 + i, value=h); c.font = B; c.fill = HEAD
    rr = 2; src = first; csv_rows = []
    for row, desc, acct, amt, drw, job, cc in lines:
        pairs = [("11300", 1), (acct, -1)] if drw else [(acct, 1), ("11300", -1)]
        for acc, sign in pairs:
            f = ("=Journal!D%d" % src) if sign > 0 else ("=-Journal!D%d" % src)
            for i, v in enumerate([narration, DATE, desc, acc, "BAS Excluded", f,
                                   "Job Numbers", job, "Cost Centres", cc]):
                c = ws2.cell(row=rr, column=1 + i, value=v)
                if i == 5: c.number_format = "#,##0.00"
            csv_rows.append([narration, DATE, desc, acc, "BAS Excluded", "%.2f" % (amt * sign),
                             "Job Numbers", job, "Cost Centres", cc])
            rr += 1
        src += 1
    ws2.cell(row=rr, column=5, value="Check, must be nil").font = B
    ws2.cell(row=rr, column=6, value="=SUM(F2:F%d)" % (rr - 1)).number_format = "#,##0.00"
    ws2.column_dimensions["A"].width = 48; ws2.column_dimensions["C"].width = 72
    ws2.column_dimensions["H"].width = 62
    for c in ("B", "D", "E", "F", "G", "I", "J"): ws2.column_dimensions[c].width = 16

    wb.save(os.path.join(OUTDIR, stem + ".xlsx"))
    with open(os.path.join(OUTDIR, stem + " Xero Journal.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(COLS); w.writerows(csv_rows)
    dr = sum(a for _, _, _, a, d, _, _ in lines if d)
    cr = sum(a for _, _, _, a, d, _, _ in lines if not d)
    print("%-52s lines %2d  Dr11300 %10.2f  Cr11300 %9.2f  net %9.2f" % (narration[:52], len(csv_rows), dr, cr, dr - cr))
