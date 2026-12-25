from PIL import Image,ImageDraw
import sys
S=1024;im=Image.new('RGB',(S,S),'#ffffff');d=ImageDraw.Draw(im)
def path(p,c):
    d.line(p,fill=c,width=84,joint='curve')
    for x,y in p: d.ellipse([x-42,y-42,x+42,y+42],fill=c)
path([(-60,200),(330,200),(600,470)],'#0a5cff');path([(-60,824),(330,824),(600,554)],'#f0a800');path([(-60,408),(360,408),(560,480)],'#00874c');path([(-60,616),(360,616),(560,544)],'#e2541b');path([(620,512),(1100,512)],'#d3122a')
d.ellipse([460,352,780,672],fill='#ffffff',outline='#111418',width=52)
for s in (180,192,512): im.resize((s,s),Image.LANCZOS).save(f'app/icon-{s}.png')
