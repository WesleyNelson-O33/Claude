"""Xero manual journal import files for the November AL, LSL and TIL journals,
taken line for line from the Journals tab of the November workbook. Same layout as
the October files: positive amount = debit, negative = credit."""
import csv, json, openpyxl, os, sys

OUTD = sys.argv[1]
WB = os.path.join(OUTD, "202611_AL-LSL_Provision.xlsx")
rep = json.load(open(os.path.join(OUTD, "november-build.json")))
HEAD = ["*Narration", "*Date", "Description", "*AccountCode", "*TaxRate", "*Amount",
        "TrackingName1", "TrackingOption1", "TrackingName2", "TrackingOption2"]
DATE, TAX = "30/11/2026", "BAS Excluded"

JOB = {"9000": "9000 - OFFICE / ADMIN [CTS]", "9100": "9100 - PRODUCTION [PRD]",
       "9105": "9105 - ONSITE (including PROD backup)", "9125": "9125 - VIDEO DEPT [VID]",
       "9200": "9200 - INTEGRATION [INT]", "9400": "9400 - CONSULTING [CONS]",
       "585": "585 - CBA Team Leader [ONS]", "587": "587 - CBA Tech TN [ONS]",
       "724": "724 - DTTL SYD NTSL [ONS]", "725": "725 - DTTL Mel Tech FT 1 [ONS]",
       "732": "732 - Bank West Contract [ONS]", "1350": "1350 - CBA Brisbane ONS [ONS]",
       "1400": "1400 - DTTL Mel Tech FT 2 [ONS]", "1401": "1401 - DTTL SYD FT Tech 2 [ONS]",
       "1530": "1530 - DTTL BNE Onsite [ONS]", "1862": "1862 - DTTL ADL Onsite [ONS]",
       "2402": "2402 - DTTL SYD FT Tech 1 [ONS]", "2598": "2598 - DTTL WA Tech [ONS]",
       "2846": "2846 - DTTL National STL [ONS]", "2849": "2849 - DTTL SYD Internal [ONS]",
       "2880": "2880 - Ricoh - QANTAS [ONS]"}
CC = {"9000": "CTS", "9100": "PRODUCTION", "9105": "ONSITE", "9125": "VIDEO",
      "9200": "INTEGRATION", "9400": "CONSULTING"}
def cc(job): return CC.get(job, "ONSITE")      # every numbered client job is an ONSITE job

def write(name, narration, lines):
    lines = [l for l in lines if round(l[1], 2) != 0]
    tot = round(sum(l[1] for l in lines), 2)
    assert tot == 0, (name, tot)
    with open(os.path.join(OUTD, name), "w", newline="") as fh:
        w = csv.writer(fh); w.writerow(HEAD)
        for acct, amt, job in lines:
            w.writerow([narration, DATE, narration, acct, TAX, "%.2f" % amt,
                        "Cost Centres", cc(job), "Job Numbers", JOB[job]])
    return len(lines), round(sum(l[1] for l in lines if l[1] > 0), 2)

out = {}
# ---- Annual leave: expense by department, then the provision
nar = "AL Provision - Nov 2026"
al = rep["AL"]["lines"]
lines = [("65102", al["BS103"], "9000"), ("65102", al["BS104"], "9100"),
         ("65102", al["BS105"], "9105"), ("65102", al["BS106"], "9125"),
         ("65102", al["BS107"], "9200"), ("65102", al["BS108"], "9400")]
lines.append(("21230", -round(sum(l[1] for l in lines), 2), "9000"))
out["AL"] = write("2026-11 AL Provision Xero Journal.csv", nar, lines)

# ---- Long service leave
nar = "LSL Provision - Nov 2026"
ls = rep["LSL"]["lines"]
lines = [("65101", ls["OFFICE / ADMIN"], "9000"), ("65101", ls["PRODUCTION (excl VIDEO)"], "9100"),
         ("65101", ls["ONSITE (including PRD backup)"], "9105"), ("65101", ls["VIDEO DEPT"], "9125"),
         ("65101", ls["INTEGRATION"], "9200"), ("65101", ls["Consulting"], "9400")]
lines.append(("21240", -round(sum(l[1] for l in lines), 2), "9000"))
out["LSL"] = write("2026-11 LSL Provision Xero Journal.csv", nar, lines)

# ---- Time in lieu: salary and super debits, payable credit, one block per job
nar = "Time in Lieu - November 2026"
ACC = {"9100": ("55015", "56015"), "9125": ("55020", "56020"), "9200": ("65132", "65120"),
       "9400": ("65136", "65120"), "9000": ("65131", "65120")}
lines, cents = [], 0
for row, job, loc, d in rep["journal_til_rows"]:
    d = round(d, 2)
    if not d: continue
    sal = round(d / 1.12, 2); sup = round(sal * 0.12, 2)
    if round(sal + sup, 2) != d:
        sup = round(d - sal, 2); cents += 1
    sa, su = ACC.get(job, ("55010", "56010"))
    lines += [(sa, sal, job), (su, sup, job), ("21410", -d, job)]
out["TIL"] = write("2026-11 Time in Lieu Xero Journal.csv", nar, lines)
out["TIL_super_cent_adjustments"] = cents
out["TIL_total"] = round(sum(l[1] for l in lines if l[1] > 0), 2)
print(json.dumps(out, indent=1))
