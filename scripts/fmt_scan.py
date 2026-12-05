import re, sys, os, collections
from lxml import etree
d = sys.argv[1]
ns = {'hh':'http://www.hancom.co.kr/hwpml/2011/head','hp':'http://www.hancom.co.kr/hwpml/2011/paragraph'}
h = etree.parse(os.path.join(d,'Contents','header.xml'))
fonts = {}
for ff in h.iterfind('.//hh:fontface', ns):
    if ff.get('lang')=='HANGUL':
        for f in ff.iterfind('hh:font', ns): fonts[f.get('id')] = f.get('face')
cps = {}
for cp in h.iterfind('.//hh:charPr', ns):
    fr = cp.find('hh:fontRef', ns)
    cps[cp.get('id')] = (fonts.get(fr.get('hangul')), int(cp.get('height'))/100)
pps = {}
for pp in h.iterfind('.//hh:paraPr', ns):
    ls = pp.find('.//hh:lineSpacing', ns)
    pps[pp.get('id')] = (ls.get('type'), ls.get('value')) if ls is not None else None
styles = [s.get('name') for s in h.iterfind('.//hh:style', ns)]
print('HANGUL fonts:', len(fonts), '| charPr:', len(cps), '| paraPr:', len(pps), '| styles:', len(styles))
fontchars = collections.Counter(); sizechars = collections.Counter(); combo = collections.Counter(); lsp = collections.Counter(); persec = {}
for sec in sorted(os.listdir(os.path.join(d,'Contents'))):
    if not sec.startswith('section'): continue
    t = etree.parse(os.path.join(d,'Contents',sec)); c = collections.Counter()
    for p in t.iterfind('.//hp:p', ns):
        for r in p.iterfind('hp:run', ns):
            n = sum(len(x.text or '') for x in r.iterfind('hp:t', ns))
            if not n: continue
            f, s = cps.get(r.get('charPrIDRef'), ('?',0))
            fontchars[f]+=n; sizechars[s]+=n; combo[(f,s)]+=n; c[f]+=n
            lsp[pps.get(p.get('paraPrIDRef'))]+=n
    persec[sec] = c.most_common(5)
tot = sum(fontchars.values())
print('\n[글꼴별 글자수 비중]')
for f,n in fontchars.most_common(25): print(f'{n/tot*100:5.1f}%  {f}')
print('\n[크기별]')
for s,n in sorted(sizechars.items(), key=lambda x:-x[1])[:15]: print(f'{n/tot*100:5.1f}%  {s}pt')
print('\n[줄간격]')
for s,n in lsp.most_common(10): print(f'{n/tot*100:5.1f}%  {s}')
print('\n[섹션별 상위 글꼴]')
for k,v in persec.items(): print(k, v)
print('\n[스타일 일부]', styles[:40])
