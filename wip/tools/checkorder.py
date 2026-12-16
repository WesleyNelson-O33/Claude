"""Every XML part in the output must keep the child-element order of the part it
came from. Excel enforces the schema sequence and refuses a file that breaks it."""
import sys, zipfile
from lxml import etree
a=zipfile.ZipFile(sys.argv[1]); b=zipfile.ZipFile(sys.argv[2])
an,bn=set(a.namelist()),set(b.namelist())
bad=0
for n in sorted(an & bn):
    if not n.endswith(('.xml','.rels','.vml')): continue
    try:
        ra=etree.fromstring(a.read(n)); rb=etree.fromstring(b.read(n))
    except Exception: continue
    ta=[etree.QName(c).localname for c in ra if isinstance(c.tag,str)]
    tb=[etree.QName(c).localname for c in rb if isinstance(c.tag,str)]
    if ta!=tb:
        bad+=1
        print('ORDER CHANGED  %s'%n); print('   was:',ta); print('   now:',tb)
for n in sorted(bn-an):
    print('NEW PART %s'%n)
for n in sorted(an-bn):
    print('REMOVED PART %s'%n)
print('parts with changed child order:', bad)
