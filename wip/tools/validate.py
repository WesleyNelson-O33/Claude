import sys, zipfile, re, collections
from lxml import etree
NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; N="{%s}"%NS
def cidx(c):
    n=0
    for ch in c: n=n*26+ord(ch)-64
    return n
z=zipfile.ZipFile(sys.argv[1])
names=z.namelist()
prob=[]
# style count
nxf=0
try:
    st=etree.fromstring(z.read('xl/styles.xml'))
    cx=st.find(N+'cellXfs'); nxf=int(cx.get('count')) if cx is not None else len(cx)
    nxf=len(cx)
except Exception as e: prob.append(('styles',str(e)))
nsst=0
try:
    ss=etree.fromstring(z.read('xl/sharedStrings.xml')); nsst=len(ss.findall(N+'si'))
except KeyError: pass
print('cellXfs=%d sharedStrings=%d' % (nxf,nsst))
for part in [n for n in names if re.match(r'xl/worksheets/sheet\d+\.xml$',n)]:
    try: r=etree.fromstring(z.read(part))
    except Exception as e:
        prob.append((part,'XML parse: %s'%e)); continue
    lastrow=0; sis=collections.defaultdict(list); hosts={}
    for row in r.iter(N+'row'):
        rn=int(row.get('r'))
        if rn<=lastrow: prob.append((part,'row order %d after %d'%(rn,lastrow)))
        lastrow=rn
        last=0; seen=set()
        for c in row.findall(N+'c'):
            ref=c.get('r')
            m=re.fullmatch(r'([A-Z]{1,3})(\d+)',ref or '')
            if not m: prob.append((part,'bad cell ref %r row %d'%(ref,rn))); continue
            ci=cidx(m.group(1))
            if ci>16384: prob.append((part,'col>16384: %s'%ref))
            if int(m.group(2))!=rn: prob.append((part,'cell %s in row %d'%(ref,rn)))
            if ci in seen: prob.append((part,'dup cell %s'%ref))
            seen.add(ci)
            if ci<=last: prob.append((part,'cell order %s after col %d'%(ref,last)))
            last=ci
            s=c.get('s')
            if s is not None:
                if not s.isdigit() or int(s)>=nxf: prob.append((part,'bad style s=%r on %s'%(s,ref)))
            t=c.get('t'); v=c.find(N+'v')
            if t=='s':
                if v is None or not v.text or not v.text.isdigit() or int(v.text)>=nsst:
                    prob.append((part,'bad sst index on %s: %r'%(ref, v.text if v is not None else None)))
            f=c.find(N+'f')
            if f is not None and f.get('t')=='shared':
                si=f.get('si')
                if si is None: prob.append((part,'shared f with no si on %s'%ref))
                else:
                    sis[si].append(ref)
                    if f.get('ref'): hosts.setdefault(si,[]).append((ref,f.get('ref')))
    for si,refs in sis.items():
        h=hosts.get(si)
        if not h: prob.append((part,'si=%s used by %d cells, NO host'%(si,len(refs))))
        elif len(h)>1: prob.append((part,'si=%s has %d hosts'%(si,len(h))))
    # host ref must cover its cells
    for si,h in hosts.items():
        hr=h[0][1]; m=re.fullmatch(r'([A-Z]{1,3})(\d+):([A-Z]{1,3})(\d+)',hr)
        if not m:
            m2=re.fullmatch(r'([A-Z]{1,3})(\d+)',hr)
            if not m2: prob.append((part,'si=%s bad host ref %r'%(si,hr))); continue
            c1=c2=cidx(m2.group(1)); r1=r2=int(m2.group(2))
        else:
            c1,r1,c2,r2=cidx(m.group(1)),int(m.group(2)),cidx(m.group(3)),int(m.group(4))
        for ref in sis[si]:
            mm=re.fullmatch(r'([A-Z]{1,3})(\d+)',ref); cc,rr=cidx(mm.group(1)),int(mm.group(2))
            if not (c1<=cc<=c2 and r1<=rr<=r2):
                prob.append((part,'si=%s cell %s outside host ref %s'%(si,ref,hr))); break
print('problems:', len(prob))
seenmsg=collections.Counter()
for p,m in prob:
    k=(p,re.sub(r'\d+','#',m))
    seenmsg[k]+=1
    if seenmsg[k]<=3: print('  %-28s %s'%(p,m))
for k,v in seenmsg.items():
    if v>3: print('  ... %s %s  x%d'%(k[0],k[1],v))
