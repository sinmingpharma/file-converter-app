# Prepares the open fonts for the phone: no hinting, even glyph lengths (the PDF font trimmer needs that), neutral names.
from fontTools.ttLib import TTFont; from fontTools import subset; import os,glob
src={'sans':'/usr/share/fonts/truetype/liberation/LiberationSans','serif':'/usr/share/fonts/truetype/liberation/LiberationSerif','mono':'/usr/share/fonts/truetype/liberation/LiberationMono','carlito':'/usr/share/fonts/truetype/crosextra/Carlito','caladea':'/usr/share/fonts/truetype/crosextra/Caladea'}
new={'sans':'Office A','serif':'Office T','mono':'Office M','carlito':'Office C','caladea':'Office D'}
for f in glob.glob('app/fonts/*.ttf'): os.remove(f)
for k,p in src.items():
  for s in('Regular','Bold','Italic','BoldItalic'):
    f=TTFont(f'{p}-{s}.ttf');o=subset.Options();o.hinting=False;o.layout_features=['mark','mkmk','ccmp','locl'];o.name_IDs=[0,13,14];o.notdef_outline=True;o.legacy_kern=False
    z=subset.Subsetter(o);z.populate(unicodes=f.getBestCmap().keys());z.subset(f)
    n=f['name']
    for i,v in((1,new[k]),(2,s),(3,f'{new[k]} {s}'),(4,f'{new[k]} {s}'),(6,new[k].replace(' ','')+'-'+s)): n.setName(v,i,3,1,0x409)
    f['glyf'].padding=4; f.save(f'app/fonts/{k}-{s}.ttf')
