"""November 2026 WIP Adjustment Schedule.
Same layout as the 31 October 2026 schedule Danica approved.
Raw tabs are raw: the Xero export exactly as downloaded, and last month's
schedule as the whole sheet. The only mark on a raw tab is highlighting."""
import sys
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as gl

OCT_ADJ, XERO_EXP, OUT = sys.argv[1], sys.argv[2], sys.argv[3]

RED   = PatternFill("solid", fgColor="FFC7CE")
AMBER = PatternFill("solid", fgColor="FFEB9C")
BLUE  = PatternFill("solid", fgColor="BDD7EE")
HEAD  = PatternFill("solid", fgColor="DDEBF7")
B     = Font(bold=True)
WRAP  = Alignment(wrap_text=True, vertical="top")
thin  = Border(*[Side(style="thin", color="D0D0D0")] * 4)

SCH_OPEN, XERO_OPEN  = -166317.47, -167687.30     # 31 October, off the two raw tabs
SCH_CLOSE, XERO_CLOSE = -166317.47, -161782.61    # 30 November, before any of today's work
VAR_CLOSE = SCH_CLOSE - XERO_CLOSE                # -4,534.86
SCH_END = XERO_END = -139088.84

# group, item, journal, line to change, xero now, schedule says, narration, schedule row, xero row, colour
G1 = "JOURNAL #72109 , CSIRO HP Poly phone modification, job 26082401 (posted in Xero 31 October, missing from the schedule)"
G2 = "JOURNAL #72076 , Reversal: Pre-PROD & ONS Travel Reclass for November 2026 (posted in Xero 1 November)"
G3 = "JOURNAL #71766 , Reversal of WIP Journal September 2026, UBank INV-10631 (posted in Xero 30 November)"
G4 = "THE 21 NOVEMBER LICENCE RELEASE JOURNALS (posted 16 December, dated 30 November, journals total 46,618.31, net debit to WIP 4,930.99)"
G5 = "TO POST, WIP Journal November 2026 (journal total 14,240.60, net debit to WIP 13,720.60)"
G6 = "TO POST, Aware Super | Appspace Licencing Subscription | 12months (journal total 3,356.26, net debit to WIP 176.64)"
G7 = "TO POST, NSW Property 6PSQ Multi-Tennant (journal total 1,272.87, net debit to WIP 181.79)"
G8 = "TO POST, Pre-PROD & ONS Travel Reclass for December 2026, auto-reversing 1 December 2026 (journal total 3,683.75, net debit to WIP 3,683.75)"

N_CSIRO = ("I put this one back on the schedule. I took it out of the October journal and re-posted it on its own "
           "as #72109, because CSIRO was invoiced on INV-10648 on 25 September. The revenue is already in September, "
           "so the Dicker Data cost has to be accrued against it. The cost account sits on the debit side and 11300 "
           "on the credit side. Xero has the line and the schedule does not, and that is the whole variance. "
           "Wip schedule new row 514.")
N_7607 = ("This one is already posted and it is right. It reverses the October travel reclass on the first of the "
          "month, which is what the auto-reversing date does. The schedule has not picked the movement up yet, so "
          "the November column needs it. It takes the row back to nil. Wip schedule row %d.")
N_7166 = ("This one is already posted and it is right. The UBank Dignity Volunteer Packing Day ran on 11 November, "
          "so the revenue that was deferred out of September is earned now. 11300 goes on the debit side and the "
          "revenue account on the credit side. The schedule needs the November movement so the row goes to nil. "
          "Wip schedule row %d.")
N_REL = ("This one is posted and it is right. It was a draft and I posted it on 16 December. It releases the November month of the licence, revenue on the "
         "debit side of WIP and cost on the credit side, same split as October. The schedule needs the November "
         "column filled in. Wip schedule rows %s.")
N_APA = ("This one is not in Xero yet. The APA Quarterly All Hands November package ran on 4 November, so the revenue "
         "invoiced in advance on INV-10521 is earned now. It is sitting on the credit side of WIP deferring it out. "
         "I am moving it to the debit side of WIP with the revenue account on credit. Wip schedule row %d.")
N_ART = ("This one is not in Xero yet. The event has now happened, so the pre-production labour I accrued no longer "
         "belongs in WIP. It is on the debit side of WIP. I am putting 11300 on credit and 42100 on debit to take it "
         "out. Wip schedule row %d.")
N_AWARE = ("This one is not in Xero yet. It is the November month of the Appspace subscription, same split as "
           "October. Revenue on the debit side of WIP and cost on the credit side. Wip schedule row %d.")
N_PSQ = ("This one is not in Xero yet. It is the second month of the Year 5 licence, one twelfth, same split as the "
         "October release in #72085. Wip schedule row %d.")
N_PRE = ("This one is not in Xero yet. The work was done in November but the event is in December, so the revenue is "
         "not earned until then. 11300 goes on the debit side and the revenue account on the credit side. It carries "
         "an auto-reversing date of 1 December 2026 so it comes straight back out. Wip schedule new row.")

ITEMS = [
 (G1,"CSIRO HP Poly phones equipment","#72109","51100 Equipment - Purchase / 11300 WIP",-1056.87,0.0,N_CSIRO,"new 514","348",BLUE),
 (G1,"CSIRO HP Poly phones service","#72109","51400 Service - hires / 11300 WIP",-312.96,0.0,
     "Same reasoning as the CSIRO equipment line. Wip schedule new row 515.","new 515","349",BLUE),

 (G2,"Ubank Volunteer Day 11.11.26 pre-prod labour","#72076","42100 Production Labour / 11300 WIP",-195.00,0.0,N_7607%490,"490","350",AMBER),
 (G2,"APA Qtly All Hands BNE 4.11.26 pre-prod labour","#72076","42100 Production Labour / 11300 WIP",-195.00,0.0,"Same reasoning as the Ubank line. Wip schedule row 491.","491","351",AMBER),
 (G2,"HELM Hotel Christmas party deposit","#72076","65115 Staff Entertainment / 11300 WIP",-1125.00,0.0,"Same reasoning as the Ubank line. Wip schedule row 494.","494","352",AMBER),
 (G2,"Accommodation Dani Hurley, DTTL 26101202","#72076","58110 Direct Travel - ONS / 11300 WIP",-1365.66,0.0,"Same reasoning as the Ubank line. Wip schedule row 495.","495","353",AMBER),
 (G2,"Return flight Dani Hurley, DTTL 26101202","#72076","58110 Direct Travel - ONS / 11300 WIP",-849.10,0.0,"Same reasoning as the Ubank line. Wip schedule row 496.","496","354",AMBER),
 (G2,"Accommodation Milo Rankin, APA 26061607","#72076","58115 Direct Travel - PRD / 11300 WIP",-244.55,0.0,"Same reasoning as the Ubank line. Wip schedule row 497.","497","355",AMBER),

 (G3,"UBank Dignity Volunteer Packing Day, equipment","#71766","42500 Equipment Hires / 11300 WIP",6824.00,0.0,N_7166%466,"466","356",AMBER),
 (G3,"UBank Dignity Volunteer Packing Day, labour","#71766","42100 Production Labour / 11300 WIP",2755.00,0.0,"Same reasoning as the UBank equipment line. Wip schedule row 467.","467","356",AMBER),
 (G3,"UBank Dignity Volunteer Packing Day, freight","#71766","42015 Freight & Travel - PRD / 11300 WIP",300.00,0.0,"Same reasoning as the UBank equipment line. Wip schedule row 468.","468","356",AMBER),
]

RELEASES = [
 ("APA BNE & NT Proxyclick Licence Year 2 Sep2026-Aug 2027",604.51,329.73,274.78,"469 and 470"),
 ("NSW Property Sydney 1 Prince Albert Workplace Hub",3360.75,1868.70,1492.05,"350 and 351"),
 ("NSW Property 5 O'Keefe Ave Nowra",4036.56,2242.44,1794.12,"344 and 345"),
 ("NSW Property 231 Eliz Workplace L1",1581.18,876.35,704.83,"330 and 331"),
 ("NSW Property 231 Eliz L13 Touchdown",1289.23,721.70,567.53,"328 and 329"),
 ("APA Sydney Proxyclick Jul26-Jun27",2443.16,1357.33,1085.83,"395 and 396"),
 ("APA Melbourne Proxyclick Jul26-Jun27",2443.16,1357.33,1085.83,"393 and 394"),
 ("AusPayNet Logitech Room Essentials [INT]",144.80,82.75,62.05,"451 and 452"),
 ("NSW Property 252 Pitt St Parkline",7371.51,4085.36,3286.15,"348 and 349"),
 ("NSW Property Maitland 510-516 High St",5476.34,3041.47,2434.87,"346 and 347"),
 ("NSW Property RA Newcastle Bellvue",490.33,270.64,219.69,"342 and 343"),
 ("NSW Property RA Molesworth St",1417.74,786.14,631.60,"340 and 341"),
 ("NSW Property Penrith BDA",2694.09,1494.96,1199.13,"338 and 339"),
 ("NSW Property Penrith 50 Belmore St",282.80,154.65,128.15,"336 and 337"),
 ("NSW Property 6PSQ L11 Touchdown",1439.79,799.03,640.76,"334 and 335"),
 ("NSW Property 6PSQ Workplace L12 Hub",5344.09,2964.14,2379.95,"332 and 333"),
 ("APA Young Year 4, Mar 2026 to Feb 2027",563.22,312.90,250.32,"295 and 296"),
 ("NSW Property GSP Proxyclick, Dec 2025 to Nov 2026",727.65,381.15,346.50,"279 and 280"),
 ("APA Thomastown Year 3 Licence, Jan to Dec 2026",1931.37,1033.06,898.31,"271 and 272"),
 ("APA Adelaide Proxyclick Renewal Jul26-Jun27",1112.56,618.08,494.48,"397 and 398"),
 ("APA Kidman Proxyclick Term 3 Jun26-Dec26",1863.47,996.74,866.73,"391 and 392"),
]
for i, (nm, gross, rev, cost, rows) in enumerate(RELEASES):
    narr = (N_REL % rows) if i == 0 else ("Same reasoning as APA BNE & NT. Wip schedule rows %s." % rows)
    ITEMS.append((G4, nm, "posted 30 Nov",
                  "41175 or 4-1175 and 51500 or 5-1500 / 11300 WIP, journal %s, net debit to WIP %s"
                  % (f"{gross:,.2f}", f"{rev - cost:,.2f}"),
                  0.0, 0.0, narr, rows, "-", AMBER))

APA_LINES = [("Prd Equipment Hire","42500",5269.60,425),("Vid Equipment Hire","42500",592.00,426),
             ("Prd Labour","42100",4869.00,427),("Vid Labour","42150",485.00,428),
             ("Conf Call","42700",750.00,429),("Transport","45015",300.00,430),
             ("Tech Event Mgmt","42900",690.00,431),("Travel","47015",1025.00,432)]
for i, (nm, acct, amt, row) in enumerate(APA_LINES):
    narr = (N_APA % row) if i == 0 else ("Same reasoning as the APA equipment hire line. Wip schedule row %d." % row)
    ITEMS.append((G5, "APA Qtrly All Hands Nov 2026 Package, %s" % nm, "to create",
                  "%s / 11300 WIP, debit WIP %s" % (acct, f"{amt:,.2f}"), 0.0, 0.0, narr, str(row), "-", RED))
ITEMS.append((G5,"ART AMM Captioning 25.11.26, pre-prod labour reversal","to create","42100 Production Labour / 11300 WIP, credit WIP 97.50",0.0,0.0,N_ART%488,"488","-",RED))
ITEMS.append((G5,"Automic Noumi LTD AGM 5.11.26, pre-prod labour reversal","to create","42100 Production Labour / 11300 WIP, credit WIP 162.50",0.0,0.0,"Same reasoning as the ART line. Wip schedule row 489.","489","-",RED))
ITEMS.append((G6,"Aware Super Appspace, revenue","to create","41175 Subscriptions & Licences - Income / 11300 WIP, debit WIP 1,766.45",0.0,0.0,N_AWARE%471,"471","-",RED))
ITEMS.append((G6,"Aware Super Appspace, cost","to create","51500 Subscriptions & Licences - Expense / 11300 WIP, credit WIP 1,589.81",0.0,0.0,"Same reasoning as the Aware Super revenue line. Wip schedule row 472.","472","-",RED))
ITEMS.append((G7,"NSW Property 6PSQ Year 5, revenue","to create","41175 Subscriptions & Licences - Income / 11300 WIP, debit WIP 727.33",0.0,0.0,N_PSQ%512,"512","-",RED))
ITEMS.append((G7,"NSW Property 6PSQ Year 5, cost","to create","51500 Subscriptions & Licences - Expense / 11300 WIP, credit WIP 545.54",0.0,0.0,"Same reasoning as the 6PSQ revenue line. Wip schedule row 513.","513","-",RED))
PRE = [("ASX CEO Connect 1.12.26 [VID], 24.75 hours at 95.00","42150",2351.25),
       ("ASX CEO Connect 1.12.26 [PRD], 4.00 hours at 130.00","42100",520.00),
       ("RSNSW Ordinary General Meeting 2.12.26 [PRD], 4.00 hours at 130.00","42100",520.00),
       ("VAST SOBI Events 2.12.26 [PRD], 2.00 hours at 130.00","42100",260.00),
       ("Elkiem Studio Support 9.12.26 [PRD], 0.25 hours at 130.00","42100",32.50)]
for i,(nm,acct,amt) in enumerate(PRE):
    narr = N_PRE if i==0 else "Same reasoning as the ASX CEO Connect video line. Wip schedule new row."
    ITEMS.append((G8,nm,"to create","%s / 11300 WIP, debit WIP %s"%(acct,f"{amt:,.2f}"),0.0,0.0,narr,"new","-",RED))

# ---------------------------------------------------------------- build
wb = Workbook()
ws = wb.active; ws.title = "Journal Edit Schedule"
ws["B1"] = "WIP 11300 Journal Edit Schedule, November 2026"; ws["B1"].font = Font(bold=True, size=14)
ws["B2"] = ("Status: the twenty one licence release journals are posted in Xero and still need adding to the "
            "November column of the schedule. Nothing else below is done, in Xero or on the schedule. "
            "The Done column is blank on every line. Tick Done as each one is made.")
ws["B2"].font = Font(bold=True, color="C00000")

ws["B3"] = "STARTING POSITION"; ws["B3"].font = B
ws["D3"] = "Opening 31 Oct"; ws["D3"].font = B
ws["E3"] = "Closing 30 Nov (from the raw tabs)"; ws["E3"].font = B
ws["G3"] = "ENDING POSITION (once the corrections are done)"; ws["G3"].font = B
ws["B4"] = "Raw Copy of WIP Schedule"; ws["D4"] = SCH_OPEN; ws["E4"] = SCH_CLOSE
ws["G4"] = "Corrected WIP Sheet 30112026"; ws["J4"] = SCH_END
ws["M4"] = ("Schedule side: add the two CSIRO rows, fill the November column for everything already in Xero, then "
            "add the four journals still to create.")
ws["B5"] = "Raw Xero WIP 11300"; ws["D5"] = XERO_OPEN; ws["E5"] = XERO_CLOSE
ws["G5"] = "Corrected Xero WIP 11300"; ws["J5"] = XERO_END
ws["M5"] = "Xero side: post the four journals still to create. Everything else is already in Xero."
ws["B6"] = "Variance to clear"; ws["E6"] = "=E4-E5"
ws["G6"] = "Variance"; ws["J6"] = "=J4-J5"
ws["B7"] = ("The two raw tabs are not at the same date and that is deliberate. The schedule tab is the corrected "
            "31 October schedule with the November column still empty, so it closes at 166,317.47 credit. The Xero "
            "tab runs to 30 November and closes at 161,782.61 credit, which is the Closing Balance line on the "
            "export. The 4,534.86 between them is November movement Xero already holds and the schedule has not "
            "picked up, plus journal #72109 carried over from October.")
ws["B8"] = ("The Xero export was pulled before the twenty one licence release journals were posted on 16 December. "
            "They are dated 30 November, so they belong in November. They are listed below and the schedule needs "
            "them. Re-export 11300 at the end to verify.")
for c in ("D4","D5","E4","E5","E6","J4","J5","J6"):
    ws[c].number_format = "#,##0.00"; ws[c].font = B

hdr = ["Item","Journal","Line to change","Xero now","Schedule says","Effect on variance","Variance after","What to do in Xero","Done"]
HR = 9
for i,h in enumerate(hdr):
    c = ws.cell(row=HR, column=2+i, value=h); c.font = B; c.fill = HEAD; c.border = thin

r = HR + 2
var_cell_prev = None
legend = []
cur = None
for grp, item, jrnl, line, xnow, ssays, narr, schrow, xrow, col in ITEMS:
    if grp != cur:
        cur = grp
        ws.cell(row=r, column=2, value=grp).font = B
        r += 1
    ws.cell(row=r, column=2, value=item).border = thin
    ws.cell(row=r, column=3, value=jrnl).border = thin
    ws.cell(row=r, column=4, value=line).border = thin
    e = ws.cell(row=r, column=5, value=xnow); f = ws.cell(row=r, column=6, value=ssays)
    g = ws.cell(row=r, column=7, value="=E%d-F%d" % (r, r))
    h = ws.cell(row=r, column=8, value=("=$E$6+G%d" % r) if var_cell_prev is None else ("=H%d+G%d" % (var_cell_prev, r)))
    for x in (e, f, g, h): x.number_format = "#,##0.00"; x.border = thin
    n = ws.cell(row=r, column=9, value=narr); n.alignment = WRAP; n.border = thin
    ws.cell(row=r, column=10, value=None).border = thin
    for cc in range(2, 11): ws.cell(row=r, column=cc).fill = col
    var_cell_prev = r
    legend.append((item, schrow, xrow, {id(RED):"RED", id(AMBER):"AMBER", id(BLUE):"BLUE"}[id(col)]))
    r += 1

tr = r + 1
ws.cell(row=tr, column=4, value="TOTAL , the schedule and Xero both close at the same figure").font = B
for col, lo in ((5, HR+2), (6, HR+2), (7, HR+2)):
    x = ws.cell(row=tr, column=col, value="=SUMIF($C$%d:$C$%d,\"<>\",%s%d:%s%d)" % (lo, r-1, gl(col), lo, gl(col), r-1))
    x.value = "=SUM(%s%d:%s%d)" % (gl(col), lo, gl(col), r-1)
    x.font = B; x.number_format = "#,##0.00"

lr = tr + 3
ws.cell(row=lr, column=2, value="WHERE TO FIND EACH ITEM").font = B
for i,h in enumerate(["Item","Schedule row","Xero tab row","Colour","Meaning"]):
    c = ws.cell(row=lr+1, column=2+i, value=h); c.font = B; c.fill = HEAD; c.border = thin
MEAN = {"RED":"Post this journal in Xero and add it to the schedule",
        "AMBER":"Xero is right, change the schedule",
        "BLUE":"A line is missing from the schedule"}
rr = lr + 2
for item, schrow, xrow, colname in legend:
    ws.cell(row=rr, column=2, value=item).border = thin
    ws.cell(row=rr, column=3, value=schrow).border = thin
    ws.cell(row=rr, column=4, value=xrow).border = thin
    ws.cell(row=rr, column=5, value=colname).border = thin
    ws.cell(row=rr, column=6, value=MEAN[colname]).border = thin
    rr += 1
ws.cell(row=rr+1, column=2, value="RED = post this journal in Xero and add it to the schedule.").font = B
ws.cell(row=rr+2, column=2, value="AMBER = Xero is right, change the schedule.").font = B
ws.cell(row=rr+3, column=2, value="BLUE = a line is missing from the schedule.").font = B

ws.column_dimensions["B"].width = 52
ws.column_dimensions["C"].width = 14
ws.column_dimensions["D"].width = 48
for c in "EFGH": ws.column_dimensions[c].width = 15
ws.column_dimensions["I"].width = 95
ws.column_dimensions["J"].width = 9
ws.column_dimensions["M"].width = 60
ws.freeze_panes = "B10"
ws.column_dimensions["D"].width = 60
print("Journal Edit Schedule: %d item rows" % len(ITEMS))

# ---------------------------------------------------------------- What i did
wd = wb.create_sheet("What i did ")
wd["A1"] = "How I worked out the November WIP position"; wd["A1"].font = Font(bold=True, size=14)
wd["A2"] = ("My notes on November and what I based each decision on. Status: none of the corrections on the Journal "
            "Edit Schedule are made yet, in Xero or on the schedule.")
TEXT = """
LOCATING THE JOURNALS
Accounting, then Advanced, then Manual Journals. Journals were located by journal number or narration text.
The October WIP journal is #72092. The CSIRO accrual that came out of it and was re-posted on its own is #72109.
The travel and deposit reclass raised at 31 October is #72077 and its auto-reversal on 1 November is #72076.
The September WIP journal is #71766 and one of its lines reverses on 30 November.
The twenty one November licence releases were sitting as drafts and were posted on 16 December.

WHAT I FOUND
October is posted and the corrections I made last month are in. The Work in Progress Transactions export for
1 July to 30 November shows 11300 opening July at a credit of 380,517.76 and closing October at a credit of
167,687.30. I read that off the export rather than assuming it.
The corrected WIP schedule closes October at a credit of 166,317.47. So there is 1,369.83 between the two.
It is one journal, #72109, the CSIRO HP Poly phone accrual. I took those two lines out of the October journal
last month and re-posted them separately once I confirmed CSIRO had been invoiced on INV-10648 on 25 September.
Xero has them and the schedule does not. Nothing else in the year is out.
Only two things had been posted to 11300 in November before today. The 1 November auto-reversal #72076 of the
October travel reclass, 3,974.31 credit, and the 30 November reversal of one line of the September journal
#71766, 9,879.00 debit. That left 11300 at a credit of 161,782.61 with no November work done.
The twenty one release journals were drafted but not posted. I checked every one of them against the schedule
before posting. All twenty one match the October release amount line for line, which is what a straight line
monthly release should do.

WHAT WAS MISSING ALTOGETHER
Five things that the schedule says should move in November had no draft and nothing posted.
The APA Quarterly All Hands November 2026 package on INV-10521. 13,980.60 across eight lines sitting on the
credit side of WIP as deferred revenue. The event ran on 4 November and the team booked 21 hours to the job in
November, so the revenue is earned.
ART AMM Captioning 25.11.26 and Automic Noumi LTD AGM 5.11.26. Pre-production labour accrued back in September
for events that have now happened. Both reverse.
Aware Super Appspace Licensing on INV-10635 and NSW Property 6PSQ Multi-Tennant Year 5. Both are monthly
releases that simply had no November journal raised.
There was also no pre-production accrual for December events.

BASIS FOR DETERMINING WHICH SIDE EACH LINE BELONGS ON
This is the same basis I used in September and October. Each line is assessed on what the entry is meant to do
to work in progress, not on what has already been posted.
Where an amount is being deferred out of the month, WIP must increase, so the 11300 line sits on the debit side
for a cost and on the credit side for revenue.
Where an amount is being released or reversed into the month, WIP must decrease, so 11300 sits on the other side.
Where a cost has been incurred and the supplier has not billed us yet, and the client has been invoiced in the
month, the cost is earned in the month and is accrued, so the cost account sits on the debit side and 11300 on
the credit side. That is what #72109 does for CSIRO.

HOW THE PRE-PRODUCTION ACCRUAL WAS BUILT
Hours come from the November 2026 Utilisation Report, Raw data tab, November 2026 only. Rates are 130.00 an hour
for production and 95.00 for video, which is what every accrual from September and October was built on.
I accrue work done in the month on events that have not happened yet. Five jobs qualified, all December events.
I checked October as well and none of those jobs had been worked on before November, so there is nothing
cumulative to pick up.
The journal carries an auto-reversing date of 1 December 2026, the same way #72077 did.

CHECKS PERFORMED
That the Subtotal and Total show the same figure on both sides of every journal.
That the Tax Rate is BAS Excluded on every line, these being WIP journals with no GST.
That the Job Number and Cost Centre are completed on every line, as blank entries drop out of departmental
reporting. Every job number was checked against the live Xero Job Numbers tracking list.
That the whole financial year was checked, July to November, not only November.

ITEMS DELIBERATELY LEFT UNCHANGED
The twenty one licence release journals. They were posted correctly and agree to the schedule line by line.
The 1 November reversal #72076 is left alone. It reverses the October accrual and nets those rows to nil.
The 30 November reversal of #71766 is left alone. It is right.

WHAT IS NOT IN THESE FIGURES
There is no November travel reclass. October moved 2,459.31 of flights and accommodation for future events into
WIP. If anything was booked in November for a December event it is not here and it needs a separate line.
Four jobs had November hours and I cannot date the event from the job name. N2 Dance End of Year Concert Videos
2026, ASX Investor Days Sydney and Melbourne 2026, PwC Foldback Monitor Hire, and CBA LES November 2026. If any
of those events fall in December or later, the November work on them adds to the pre-production accrual.

VERIFICATION
Once the corrections are made, the WIP 11300 account transactions are re-exported and the schedule re-totalled,
and the two closing balances should agree to the cent at a credit of 139,088.84.
The Xero balance cell on the schedule needs to point at the November Xero balance. If it is left on October the
check compares the schedule to itself and a variance can never show. That is the same point as last month.
"""
rr = 4
for line in TEXT.strip("\n").split("\n"):
    wd.cell(row=rr, column=2, value=line if line.strip() else None)
    if line.strip() and line.strip() == line.strip().upper() and len(line.strip()) > 8:
        wd.cell(row=rr, column=2).font = B
    rr += 1
wd.column_dimensions["A"].width = 3
wd.column_dimensions["B"].width = 118

# ---------------------------------------------------------------- raw tabs
def copy_raw(src_ws, name, highlight):
    t = wb.create_sheet(name)
    for row in src_ws.iter_rows():
        for c in row:
            if c.value is None: continue
            nc = t.cell(row=c.row, column=c.column, value=c.value)
            if isinstance(c.value, float): nc.number_format = "#,##0.00"
    for rn, fill in highlight.items():
        for cn in range(1, src_ws.max_column + 1):
            t.cell(row=rn, column=cn).fill = fill
    return t

src = openpyxl.load_workbook(OCT_ADJ, data_only=True)["WIP Corrections"]
SCH_HL = {}
for rn in [466,467,468,490,491,494,495,496,497]: SCH_HL[rn] = AMBER
for rn in list(range(425,433))+[488,489,471,472,512,513]: SCH_HL[rn] = RED
for rn in [271,272,279,280,295,296,328,329,330,331,332,333,334,335,336,337,338,339,340,341,
           342,343,344,345,346,347,348,349,350,351,391,392,393,394,395,396,397,398,451,452,469,470]:
    SCH_HL.setdefault(rn, AMBER)
t = copy_raw(src, "Wip schedule", SCH_HL)
t.cell(row=1, column=90, value="RAW TAB. This is the 31 October 2026 WIP schedule, WIP Corrections tab, whole sheet, "
                               "every row and every column. Nothing filtered, sorted or retyped. Highlighting is the "
                               "only mark. Pulled 16 December 2026.")
print("Wip schedule: %d x %d" % (src.max_row, src.max_column))

xsrc = openpyxl.load_workbook(XERO_EXP, data_only=True)["Work in Progress Transactions"]
XERO_HL = {348: BLUE, 349: BLUE}
for rn in range(350, 356): XERO_HL[rn] = AMBER
XERO_HL[356] = AMBER
t2 = copy_raw(xsrc, "Raw Xero WIP 11300", XERO_HL)
t2.cell(row=1, column=11, value="RAW TAB. Xero export Account Transactions, Work in Progress 11300, "
                                "1 July 2026 to 30 November 2026, exactly as downloaded. Pulled 16 December 2026.")
for col, w in (("A",12),("B",17),("C",110),("D",11),("E",13),("F",13),("G",15),("H",13),("I",11)):
    t2.column_dimensions[col].width = w
print("Raw Xero WIP 11300: %d x %d" % (xsrc.max_row, xsrc.max_column))

# ---------------------------------------------------------------- checks
cq = wb.create_sheet("Checks and Questions")
cq["B1"] = "November 2026, what is inconsistent and what I will be asked"; cq["B1"].font = Font(bold=True, size=14)
cq["B2"] = "Everything on this tab is read from the files sent to me on 16 December 2026 and from Xero on the same day. Nothing here is corrected yet."
ROWS = [
 ("1.  WORK IN PROGRESS , November", None, None, None, None),
 ("What","Figure","Where","Why it matters",None),
 ("Nothing is corrected yet, in Xero or on the schedule","-","All tabs","Every figure on this file is the position as it stands today. The Done column is blank on every line.",None),
 ("November WIP had not been done at all","161,782.61 credit","Raw Xero WIP 11300","Only two reversals had hit 11300 in November. No release journals, no accruals, no revenue recognition.",None),
 ("Twenty one release journals sat as drafts","46,618.31","Xero draft journals","All twenty one tie to the schedule line for line. They were posted on 16 December.",None),
 ("APA Quarterly All Hands November package not released","13,980.60","Wip schedule rows 425 to 432","The event ran on 4 November. The revenue was invoiced in advance on INV-10521 and is still sitting in deferred revenue.",None),
 ("Two pre-production accruals not reversed","260.00","Wip schedule rows 488 and 489","ART 25.11.26 and Automic 5.11.26. Both events have happened.",None),
 ("Two monthly releases had no journal raised","4,629.13","Wip schedule rows 471, 472, 512 and 513","Aware Super Appspace and NSW Property 6PSQ Year 5. Neither was drafted.",None),
 ("No pre-production accrual for December events","3,683.75","November 2026 Utilisation Report","Work done in November on five December events. Revenue is not earned until the event.",None),
 ("Schedule does not agree to Xero 11300","1,369.83","Journal Edit Schedule","One journal, #72109, the CSIRO accrual. In Xero, not on the schedule.",None),
 ("Schedule Xero balance cell still holds the October figure","-166,317.47","Wip schedule CC3","The check compares the schedule to itself, so a variance can never show. Same point as last month.",None),
 (None,None,None,None,None),
 ("2.  WHAT I COULD NOT SETTLE FROM THE FILES", None, None, None, None),
 ("No November travel reclass","2,459.31 in October","Xero 11300","October moved flights and accommodation for future events into WIP. I cannot see November travel bookings in the utilisation report. If anything was booked in November for a December event it is not in these figures.",None),
 ("Four jobs I cannot date","N2 Dance, ASX Investor Days, PwC Foldback Monitor Hire, CBA LES November 2026","November 2026 Utilisation Report","They had November hours. If the event is December or later, the work adds to the pre-production accrual.",None),
 ("ASX CEO Connect video hours","24.75 hours","November 2026 Utilisation Report","That is more than half of one person's chargeable month on a single job for a 1 December event. Worth an eyeball before posting.",None),
 (None,None,None,None,None),
 ("3.  THE QUESTIONS THEY WILL ASK, AND THE ANSWER", None, None, None, None),
 ("Question","The answer",None,None,None),
 ("Does the WIP schedule agree to Xero?","Not yet. There is 1,369.83 to clear and it is one journal, #72109. Once the two CSIRO rows go on the schedule and the four outstanding journals are posted, both sides close at 139,088.84 credit.",None,None,None),
 ("Was October done properly?","Yes. The corrections from last month are posted. The export shows 11300 closing October at 167,687.30 credit.",None,None,None),
 ("Why is November revenue so much lower than October?","October carried the AGM season. November income is 444,886.33 against 1,056,257.95. Releasing the APA package and the deferred revenue above adds back to November.",None,None,None),
 ("Is November finished?","No. Four journals are still to post and the schedule still needs the November column and the two CSIRO rows.",None,None,None),
]
rr = 4
for a,b,c,d,e in ROWS:
    if a is None: rr += 1; continue
    ca = cq.cell(row=rr, column=2, value=a)
    if a.startswith(("1.","2.","3.")) or a in ("What","Question"): ca.font = B
    if b: cq.cell(row=rr, column=3, value=b)
    if c: cq.cell(row=rr, column=4, value=c)
    if d: cq.cell(row=rr, column=5, value=d).alignment = WRAP
    rr += 1
cq.column_dimensions["B"].width = 56
cq.column_dimensions["C"].width = 22
cq.column_dimensions["D"].width = 34
cq.column_dimensions["E"].width = 86

wb.save(OUT)
print("saved", OUT)
