import sys, zipfile
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1], data_only=False)
ws = wb[sys.argv[2]]
cols = ["A","B","C","E","F","G","I","J","K","L","M","N","O","P","T","X","AB","AF","BH","BJ","BL","BN","BO"]
wbv = load_workbook(sys.argv[1], data_only=True)
wsv = wbv[sys.argv[2]]
def v(r,c):
    x = wsv[c+str(r)].value
    if x is None: return ""
    if isinstance(x,float):
        return ("%.2f"%x).rstrip("0").rstrip(".")
    return str(x).strip()
lo = int(sys.argv[3]); hi = int(sys.argv[4])
for r in range(lo,hi+1):
    parts=[]
    for c in cols:
        s=v(r,c)
        if s not in ("","0"):
            parts.append("%s=%s"%(c,s))
    if parts:
        print("r%-4d %s"%(r," | ".join(parts)))
