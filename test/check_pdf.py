# Every letter in a made PDF must have a real shape, and the expected words must be readable.
import sys,io,fitz
from fontTools.ttLib import TTFont
want={'report':['Annual supply review','Collect quotes','Region 30','Page 1 of','1.','resumé'.replace('e','é',1)],'sales':['Quarterly sales by product line','00100','RM1,234.50','01 Jan 2026','80.0%','Item 11-18'],'deck':['Growth plan','Open two shops','2028','Shape'],'mail':['Delivery schedule for January','Mei Tan','First van on Monday','plan.xlsx','20 boxes']}
bad=0
for n,ws in want.items():
    d=fitz.open(f'test/out/{n}.pdf');t=' '.join(' '.join(p.get_text().split()) for p in d);seen=set()
    for w in ws:
        if w not in t: print(n,'missing text:',w);bad=1
    for p in d:
        for f in p.get_fonts():
            if f[0] in seen: continue
            seen.add(f[0]);T=TTFont(io.BytesIO(d.extract_font(f[0])[3]),lazy=False);g=T['glyf'];e=sum(1 for k in g.keys() if g[k].numberOfContours==0)
            if e>3: print(n,f[3],'empty shapes:',e,'of',len(g.keys()));bad=1
print('pdf check','FAILED' if bad else 'passed');sys.exit(bad)
