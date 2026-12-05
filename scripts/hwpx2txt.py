import zipfile, sys, re
from lxml import etree
P='{http://www.hancom.co.kr/hwpml/2011/paragraph}'
for path in sys.argv[1:-1]:
    z=zipfile.ZipFile(path); out=[]
    for n in sorted(x for x in z.namelist() if re.match(r'Contents/section\d+\.xml',x)):
        t=etree.fromstring(z.read(n))
        for p in t.iter(P+'p'):
            if p.find('.//'+P+'p') is not None: continue  # leaf paragraphs only
            s=''.join(x.text or '' for x in p.iter(P+'t')).strip()
            if s: out.append(s)
    import os; name=os.path.basename(path).rsplit('.',1)[0]
    open(f"{sys.argv[-1]}/{name}.txt",'w',encoding='utf-8').write('\n'.join(out))
    print(name, len(out), 'lines', sum(map(len,out)), 'chars')
