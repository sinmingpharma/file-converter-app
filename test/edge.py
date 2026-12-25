# Awkward files: scanned pages, two columns, locked, damaged, landscape, old formats, long tables.
import fitz,docx,openpyxl,random
from docx.enum.section import WD_ORIENT,WD_SECTION
from docx.shared import Inches
L='The supply team closed the year with lower costs and shorter delivery times across all three of its warehouses. '
d=fitz.open('test/in/lo/report.pdf');o=fitz.open()
for p in d: q=o.new_page(width=p.rect.width,height=p.rect.height);q.insert_image(q.rect,stream=p.get_pixmap(dpi=110).tobytes('jpg'))
o.save('test/in/scan.pdf')
d.save('test/in/locked.pdf',encryption=fitz.PDF_ENCRYPT_AES_256,user_pw='x',owner_pw='y')
o=fitz.open();p=o.new_page();p.insert_text((50,60),'Newsletter',fontsize=24,fontname='hebo')
for k in range(2): p.insert_textbox((50+k*255,90,290+k*255,700),(('LEFT ' if k==0 else 'RIGHT ')+L*14),fontsize=10,fontname='tiro')
o.save('test/in/columns.pdf');open('test/in/broken.docx','wb').write(b'hello');open('test/in/old.doc','wb').write(b'\xd0\xcf');open('test/in/fake.pdf','wb').write(b'not a pdf')
d=docx.Document();d.add_paragraph('Portrait part');s=d.add_section(WD_SECTION.NEW_PAGE);s.orientation=WD_ORIENT.LANDSCAPE;s.page_width,s.page_height=s.page_height,s.page_width;d.add_paragraph('Landscape part')
t=d.add_table(rows=2,cols=3,style='Table Grid');t.cell(0,0).merge(t.cell(0,1)).text='Merged';t.cell(1,0).text='A\tB';d.add_page_break();d.add_paragraph('After the break');d.save('test/in/mixed.docx')
w=openpyxl.Workbook();s=w.active
for i in range(3000): s.append([i]+[random.randint(0,99999) for _ in range(9)])
w.save('test/in/long.xlsx')
w=openpyxl.Workbook();w.save('test/in/empty.xlsx')
