import docx,openpyxl,pptx,io,os,datetime
from docx.shared import Pt,RGBColor,Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl.styles import Font,PatternFill,Border,Side,Alignment
from pptx.util import Inches as I,Pt as P
from pptx.dml.color import RGBColor as C
from pptx.enum.shapes import MSO_SHAPE as M
from PIL import Image,ImageDraw
os.makedirs('test/in',exist_ok=True)
im=Image.new('RGB',(400,200),'#1d6fd8');ImageDraw.Draw(im).ellipse([120,20,280,180],fill='#ffc400');im.save('test/in/pic.png')
d=docx.Document()
def fld(p,code):
    for t in ('begin',code,'separate','9','end'):
        r=p.add_run()
        if t in('begin','separate','end'): e=OxmlElement('w:fldChar');e.set(qn('w:fldCharType'),t)
        elif t==code: e=OxmlElement('w:instrText');e.text=code
        else: e=OxmlElement('w:t');e.text=t
        r._r.append(e)
s=d.sections[0];s.header.paragraphs[0].text='Northwind Trading';f=s.footer.paragraphs[0];f.alignment=A.CENTER;f.add_run('Page ');fld(f,'PAGE');f.add_run(' of ');fld(f,'NUMPAGES')
d.add_heading('Annual supply review',0);d.add_heading('Summary',1)
L='The supply team closed the year with lower costs and shorter delivery times across all three warehouses. '
p=d.add_paragraph(L*3);p.add_run('Costs fell by 12%').bold=True;p.add_run(' while ');r=p.add_run('demand rose');r.italic=True;r.font.color.rgb=RGBColor(0xc0,0,0);p.add_run('.')
for t in('Renew the transport contract','Close the north depot','Hire two planners'): d.add_paragraph(t,style='List Bullet')
for t in('Collect quotes','Compare terms','Sign'): d.add_paragraph(t,style='List Number')
d.add_heading('Figures',1);t=d.add_table(rows=1,cols=4,style='Light Grid Accent 1')
for c,x in zip(t.rows[0].cells,('Region','Orders','Cost','Change')): c.text=x
for i in range(30):
    for c,x in zip(t.add_row().cells,(f'Region {i+1}',f'{1000+i*37:,}',f'{5000+i*111:,}.50',f'-{i}%')): c.text=x
d.add_picture('test/in/pic.png',width=Inches(3));q=d.add_paragraph('Centred closing line');q.alignment=A.CENTER
j=d.add_paragraph(L*4);j.alignment=A.JUSTIFY;d.add_paragraph('中文测试：年度报告 résumé €')
for i in range(3): d.add_paragraph(L*5)
d.save('test/in/report.docx')
w=openpyxl.Workbook();s=w.active;s.title='Sales';s['A1']='Quarterly sales by product line, all regions combined';s['A1'].font=Font(bold=True,size=16);s.merge_cells('A1:F1')
th=Side(style='thin',color='888888');B=Border(left=th,right=th,top=th,bottom=th)
for c,h in enumerate(('Code','Product','Date','Qty','Price','Share'),1):
    x=s.cell(3,c,h);x.font=Font(bold=True,color='FFFFFF');x.fill=PatternFill('solid',fgColor='1F6E43');x.border=B;x.alignment=Alignment(horizontal='center')
for i in range(80):
    for c,(v,f) in enumerate(((f'00{100+i}',None),(f'Product {i+1}',None),(datetime.date(2026,1,1)+datetime.timedelta(i),'dd mmm yyyy'),(i*7+3,'#,##0'),(1234.5+i*10,'"RM"#,##0.00'),((i+1)/100,'0.0%')),1):
        x=s.cell(4+i,c,v);x.border=B
        if f:x.number_format=f
s['B84']='Total';s['D84']='=SUM(D4:D83)';s.column_dimensions['B'].width=22;s.column_dimensions['C'].width=14;s.column_dimensions['E'].width=13
s2=w.create_sheet('Wide');[s2.cell(r,c,f'Item {r}-{c}') for r in range(1,12) for c in range(1,19)]
w.save('test/in/sales.xlsx')
p=pptx.Presentation();p.slide_width=I(13.333);p.slide_height=I(7.5)
s=p.slides.add_slide(p.slide_layouts[0]);s.shapes.title.text='Growth plan';s.placeholders[1].text='Next year';s.background.fill.solid();s.background.fill.fore_color.rgb=C(0x12,0x2b,0x4a);s.shapes.title.text_frame.paragraphs[0].runs[0].font.color.rgb=C(255,255,255)
s=p.slides.add_slide(p.slide_layouts[1]);s.shapes.title.text='What we will do';b=s.placeholders[1].text_frame;b.text='Open two shops'
for t,l in(('In the city centre',1),('Train new staff',0)): q=b.add_paragraph();q.text=t;q.level=l
s=p.slides.add_slide(p.slide_layouts[5]);s.shapes.title.text='Numbers';t=s.shapes.add_table(4,3,I(1),I(2),I(6),I(2.4)).table
for r in range(4):
    for c in range(3): t.cell(r,c).text=('Year','Shops','Staff')[c] if r==0 else str((2025+r,r*4,r*31)[c])
for k,(m,x) in enumerate(((M.ROUNDED_RECTANGLE,8),(M.OVAL,10.2),(M.RIGHT_ARROW,8))):
    z=s.shapes.add_shape(m,I(x),I(2 if k<2 else 4),I(2),I(1.4));z.text='Shape'
s.shapes.add_picture('test/in/pic.png',I(10.2),I(4),width=I(2.4));p.save('test/in/deck.pptx')
from email.message import EmailMessage
m=EmailMessage();m['Subject']='Delivery schedule for January';m['From']='Mei Tan <mei@example.com>';m['To']='Sam Lee <sam@example.com>';m['Cc']='ops@example.com';m['Date']='Mon, 21 Dec 2026 09:30:00 +0800'
m.set_content('plain');m.add_alternative('<html><head><style>body{font-family:Arial;font-size:14px} .h{background:#eef;color:#036}</style></head><body><p>Hi Sam,</p><p>Here is the <b>January</b> schedule:</p><ul><li>First van on Monday</li><li>Second van on Friday</li></ul><table class="h" border="1" cellpadding="6"><tr><td>Van</td><td>Load</td></tr><tr><td>1</td><td>20 boxes</td></tr></table><img src="cid:p1" width="200"><img src="https://example.com/t.gif"><p>Thanks,<br>Mei</p></body></html>',subtype='html')
m.get_payload()[1].add_related(open('test/in/pic.png','rb').read(),'image','png',cid='<p1>');m.add_attachment(b'x',maintype='application',subtype='octet-stream',filename='plan.xlsx');open('test/in/mail.eml','wb').write(m.as_bytes())

# Photos: one stored sideways with a "turn me" mark, as phones do, and one wide. The red corner is top left when upright.
def photo(name, w, h, turn=None):
    from PIL import Image, ImageDraw
    im = Image.new('RGB', (w, h), '#dfe8f5'); d = ImageDraw.Draw(im); d.rectangle((0, 0, w // 4, h // 4), fill='red'); d.text((w // 2, h // 2), name, fill='black', font_size=w // 12)
    ex = Image.Exif()
    if turn: im = im.transpose(Image.Transpose.ROTATE_90); ex[0x112] = 6
    im.save('test/in/' + name, quality=90, exif=ex)
photo('turned.jpg', 3000, 4000, True); photo('wide.jpg', 4000, 3000)
