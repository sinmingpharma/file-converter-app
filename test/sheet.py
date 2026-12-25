import sys;from PIL import Image
o,*fs=sys.argv[1:];ims=[Image.open(f).convert('RGB') for f in fs];n=min(4,len(ims));w=max(i.width for i in ims)+8;h=max(i.height for i in ims)+8
s=Image.new('RGB',(w*n,h*-(-len(ims)//n)),'#888')
for k,i in enumerate(ims): s.paste(i,(k%n*w+4,k//n*h+4))
s.save(o)
