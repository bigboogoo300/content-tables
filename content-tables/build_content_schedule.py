
import math, os, re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L

SRC=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'original.xlsx')
OUT=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'ตารางคอนเทนต์_ธ.ค.2569_ฉบับอ่านง่าย.xlsx')
wb=openpyxl.load_workbook(SRC)
FONT='Tahoma'
def F(sz=11,b=False,color='222222',i=False): return Font(name=FONT,size=sz,bold=b,color=color,italic=i)
def fill(c): return PatternFill('solid',start_color=c,end_color=c)
NAVY='1F3864'; BLUE='2F75B5'
thin=Side(style='thin',color='D0D5DD'); med=Side(style='medium',color=NAVY)
def border(top=thin): return Border(left=thin,right=thin,bottom=thin,top=top)
CENTER=Alignment(horizontal='center',vertical='center',wrap_text=True)
LEFT=Alignment(horizontal='left',vertical='center',wrap_text=True)

CATS=[('1.','D9EAD3'),('2.','FCE5CD'),('3.','D9D2E9'),('4.','FFF2CC'),('5.','F4CCCC'),('6.','CFE2F3'),('7.','D0E0E3'),('พิเศษ','F8D7E8')]
def catfill(v):
    v=str(v or '')
    for p,c in CATS:
        if v.startswith(p): return c
    return None
TYPE={'รูป':('2E75B6','FFFFFF'),'วิดีโอ':('C0392B','FFFFFF')}
STATUS=[('ยังไม่ทำ','D9D9D9','404040'),('ถ่ายแล้ว','FFE699','7F6000'),('โพสต์แล้ว','A9D18E','1E4620'),('สลับหัวข้อ','F4B183','7F3F00')]

def title_bar(ws,text,last_col,h=36):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=last_col)
    c=ws.cell(1,1); c.font=F(15,True,'FFFFFF'); c.fill=fill(NAVY); c.alignment=Alignment(horizontal='left',vertical='center',indent=1)
    for k in range(2,last_col+1): ws.cell(1,k).fill=fill(NAVY)
    ws.row_dimensions[1].height=h
def header_row(ws,r,last_col,h=28):
    for k in range(1,last_col+1):
        c=ws.cell(r,k); c.font=F(11,True,'FFFFFF'); c.fill=fill(BLUE); c.alignment=CENTER; c.border=border()
    ws.row_dimensions[r].height=h
def page(ws,last_col,rows_end,title_rows=None,landscape=True):
    ws.page_setup.orientation='landscape' if landscape else 'portrait'
    ws.page_setup.paperSize=9
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr=openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.print_area='A1:%s%d'%(L(last_col),rows_end)
    if title_rows: ws.print_title_rows=title_rows
    ws.page_margins.left=ws.page_margins.right=0.4; ws.page_margins.top=ws.page_margins.bottom=0.5
    ws.print_options.horizontalCentered=True

# ---------------- branch sheets ----------------
WID={'A':13,'B':8,'C':9,'D':29,'E':36,'F':58,'G':15,'H':14,'I':16,'J':22,'K':28}
branches=[n for n in wb.sheetnames if n.startswith('สาขา')]
for n in branches:
    ws=wb[n]
    ws.conditional_formatting=type(ws.conditional_formatting)()
    title_bar(ws,None,11)
    header_row(ws,2,11)
    for k,v in WID.items(): ws.column_dimensions[k].width=v
    last=ws.max_row
    day_idx=-1; prev=None
    for r in range(3,last+1):
        date=ws.cell(r,1).value
        first = date!=prev
        if first: day_idx+=1
        prev=date
        band='FFFFFF' if day_idx%2==0 else 'EEF3FA'
        datefill='DCE6F5' if day_idx%2==0 else 'C9D9EE'
        top=med if first else thin
        for k in range(1,12):
            c=ws.cell(r,k); c.border=border(top); c.font=F(11); c.fill=fill(band); c.alignment=LEFT
        d=ws.cell(r,1); d.fill=fill(datefill); d.alignment=CENTER
        d.font=F(12,True,NAVY) if first else F(10,False,'8A94A6')
        t=ws.cell(r,2); t.alignment=CENTER; t.font=F(11,True,'333333')
        ty=ws.cell(r,3); bg,fg=TYPE.get(ty.value,('FFFFFF','000000')); ty.fill=fill(bg); ty.font=F(11,True,fg); ty.alignment=CENTER
        cf=catfill(ws.cell(r,4).value)
        if cf: ws.cell(r,4).fill=fill(cf)
        ws.cell(r,4).font=F(11,True,'333333')
        ws.cell(r,5).font=F(11,True,'222222')
        ws.cell(r,7).alignment=CENTER; ws.cell(r,8).alignment=CENTER; ws.cell(r,8).font=F(11,True)
        ws.row_dimensions[r].height=34
    rng='H3:H%d'%last
    for v,bg,fg in STATUS:
        ws.conditional_formatting.add(rng,CellIsRule(operator='equal',formula=['"%s"'%v],fill=fill(bg),font=Font(name=FONT,bold=True,color=fg)))
    ws.conditional_formatting.add('A3:G%d'%last,FormulaRule(formula=['$H3="โพสต์แล้ว"'],font=Font(color='7F7F7F')))
    ws.freeze_panes='C3'
    ws.auto_filter.ref='A2:K%d'%last
    ws.sheet_view.showGridLines=False
    ws.sheet_view.zoomScale=100
    ws.sheet_properties.tabColor=BLUE
    page(ws,11,last,'1:2')

# ---------------- guide ----------------
g=wb['คู่มือพนักงาน']
GW={'A':30,'B':46,'C':38,'D':38,'E':18,'F':44}
for k,v in GW.items(): g.column_dimensions[k].width=v
title_bar(g,None,6,40)
def est_lines(text,width):
    if not text: return 1
    tot=0
    for part in str(text).split('\n'):
        tot+=max(1,math.ceil(len(part)*1.12/width))
    return tot
r=2; N=g.max_row
for _r in range(2,N+1):
    for _k in range(1,7): g.cell(_r,_k).fill=PatternFill(fill_type=None)
sections={}  # row -> kind
for r in range(2,N+1):
    a=g.cell(r,1).value
    if a and re.match(r'^\d\)',str(a)): sections[r]='sec'
table_hdr={6:6,15:4}
table_rows={}
for hr,cols in table_hdr.items():
    rr=hr+1
    while rr<=N and g.cell(rr,1).value: table_rows[rr]=cols; rr+=1
for r in range(2,N+1):
    a=g.cell(r,1).value
    empty=all(g.cell(r,k).value is None for k in range(1,7))
    if empty: g.row_dimensions[r].height=10; continue
    if r in sections:
        g.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6)
        for k in range(1,7): g.cell(r,k).fill=fill('DCE6F5'); g.cell(r,k).border=Border(bottom=Side(style='medium',color=NAVY))
        g.cell(r,1).font=F(13,True,NAVY); g.cell(r,1).alignment=Alignment(vertical='center',indent=1)
        g.row_dimensions[r].height=28
    elif r in table_hdr:
        header_row(g,r,table_hdr[r],26)
    elif r in table_rows:
        cols=table_rows[r]; mx=1
        for k in range(1,cols+1):
            c=g.cell(r,k); c.alignment=Alignment(vertical='top',wrap_text=True,horizontal='left'); c.border=border(); c.font=F(11,k==1,'222222')
            if k==1:
                cf=catfill(c.value) if table_hdr and r<14 else None
                if cf: c.fill=fill(cf)
            elif r%2==0: c.fill=fill('F7F9FC')
            if k==1 and 16<=r<=21: c.fill=fill('F2F5FA')
            mx=max(mx,est_lines(c.value,g.column_dimensions[L(k)].width))
        if r>=16 and r<=21:
            tc=g.cell(r,2); bg,fg=TYPE.get(tc.value,('FFFFFF','000000')); tc.fill=fill(bg); tc.font=F(11,True,fg); tc.alignment=Alignment(horizontal='center',vertical='top')
            g.cell(r,1).alignment=Alignment(horizontal='center',vertical='top')
        g.row_dimensions[r].height=max(24,mx*17+8)
    else:
        # key / value row: merge B:F for readability
        if r>1:
            g.merge_cells(start_row=r,start_column=2,end_row=r,end_column=6)
        ka=g.cell(r,1); ka.font=F(11,True,NAVY); ka.alignment=Alignment(vertical='top',wrap_text=True); ka.fill=fill('F2F5FA')
        kb=g.cell(r,2); kb.font=F(11); kb.alignment=Alignment(vertical='top',wrap_text=True)
        for k in range(1,7): g.cell(r,k).border=Border(bottom=thin)
        w=sum(g.column_dimensions[L(k)].width for k in range(2,7))
        important = r>=54 and r<=62
        if important: ka.fill=fill('FDECEA'); ka.font=F(11,True,'A61C1C')
        g.row_dimensions[r].height=max(24,est_lines(kb.value,w)*17+8)
g.sheet_view.showGridLines=False
g.sheet_properties.tabColor='7F7F7F'
page(g,6,N,landscape=True)

# ---------------- library ----------------
lb=wb['คลังหัวข้อใหม่']
title_bar(lb,None,5,34); header_row(lb,2,5)
for k,v in {'A':28,'B':38,'C':70,'D':16,'E':8}.items(): lb.column_dimensions[k].width=v
for r in range(3,lb.max_row+1):
    mx=1
    for k in range(1,6):
        c=lb.cell(r,k); c.font=F(11,k==2); c.border=border(); c.alignment=CENTER if k in (4,5) else LEFT
        c.fill=fill('FFFFFF' if r%2 else 'F7F9FC')
    cf=catfill(lb.cell(r,1).value)
    if cf: lb.cell(r,1).fill=fill(cf)
    lb.row_dimensions[r].height=max(32,est_lines(lb.cell(r,3).value,70)*17+8)
lb.freeze_panes='A3'; lb.auto_filter.ref='A2:E%d'%lb.max_row
lb.sheet_view.showGridLines=False; lb.sheet_properties.tabColor='7F7F7F'
page(lb,5,lb.max_row,'1:2')

# ---------------- dropdown sheet ----------------
dd=wb['ตัวเลือกดรอปดาวน์']
for k in range(1,7):
    dd.column_dimensions[L(k)].width=16
    for r in range(1,5):
        v,bg,fg=STATUS[r-1]; c=dd.cell(r,k); c.fill=fill(bg); c.font=F(11,True,fg); c.alignment=CENTER; c.border=border()
dd.sheet_properties.tabColor='BFBFBF'

# ---------------- overview ----------------
ov=wb.create_sheet('ภาพรวม',0)
ov.sheet_view.showGridLines=False; ov.sheet_properties.tabColor='1E8E3E'
for k,v in {'A':18,'B':15,'C':15,'D':15,'E':15,'F':15,'G':15,'H':18}.items(): ov.column_dimensions[k].width=v
ov.cell(1,1).value='ภาพรวมแผนคอนเทนต์ ธันวาคม 2569 — ร้านมือถือ 6 สาขา'
title_bar(ov,None,8,40)
ov.merge_cells('A2:H2'); c=ov['A2']; c.value='ตัวเลขในตารางนี้คำนวณอัตโนมัติจากคอลัมน์ "สถานะ" ของแต่ละสาขา — เปลี่ยนสถานะในแท็บสาขา ตัวเลขที่นี่จะอัปเดตเอง'
c.font=F(10,False,'666666',True); c.alignment=Alignment(vertical='center',indent=1); ov.row_dimensions[2].height=22
def section(r,text):
    ov.merge_cells(start_row=r,start_column=1,end_row=r,end_column=8)
    for k in range(1,9): ov.cell(r,k).fill=fill('DCE6F5'); ov.cell(r,k).border=Border(bottom=Side(style='medium',color=NAVY))
    ov.cell(r,1).value=text; ov.cell(r,1).font=F(13,True,NAVY); ov.cell(r,1).alignment=Alignment(vertical='center',indent=1); ov.row_dimensions[r].height=28
section(4,'1) สถานะงานรายสาขา')
heads=['สาขา']+[s[0] for s in STATUS]+['รวมโพสต์','% โพสต์แล้ว']
for k,h in enumerate(heads,1):
    c=ov.cell(5,k,h); c.font=F(11,True,'FFFFFF'); c.fill=fill(BLUE); c.alignment=CENTER; c.border=border()
for k,(v,bg,fg) in enumerate(STATUS,2):
    c=ov.cell(5,k); c.fill=fill(bg); c.font=F(11,True,fg)
ov.row_dimensions[5].height=28
for i,n in enumerate(branches):
    r=6+i
    c=ov.cell(r,1,n); c.hyperlink="#'%s'!A1"%n; c.font=Font(name=FONT,size=11,bold=True,color='1155CC',underline='single'); c.alignment=CENTER
    for k in range(2,6):
        ov.cell(r,k).value="=COUNTIF('%s'!$H$3:$H$188,%s$5)"%(n,L(k))
    ov.cell(r,6).value="=COUNTA('%s'!$E$3:$E$188)"%n
    ov.cell(r,7).value='=IF(F%d=0,0,D%d/F%d)'%(r,r,r)
    ov.row_dimensions[r].height=24
tr=6+len(branches)
ov.cell(tr,1,'รวมทุกสาขา')
for k in range(2,7): ov.cell(tr,k).value='=SUM(%s6:%s%d)'%(L(k),L(k),tr-1)
ov.cell(tr,7).value='=IF(F%d=0,0,D%d/F%d)'%(tr,tr,tr)
ov.row_dimensions[tr].height=26
for r in range(6,tr+1):
    for k in range(1,8):
        c=ov.cell(r,k); c.border=border()
        if k>1: c.font=F(11,r==tr); c.alignment=CENTER
        if k==7: c.number_format='0.0%'
        if r==tr: c.fill=fill('EEF3FA'); 
    if r==tr: ov.cell(r,1).font=F(11,True,NAVY); ov.cell(r,1).alignment=CENTER
ov.merge_cells(start_row=5,start_column=7,end_row=5,end_column=8)
for r in range(6,tr+1): ov.merge_cells(start_row=r,start_column=7,end_row=r,end_column=8)
for r in range(5,tr+1): ov.cell(r,8).border=border()
ov.conditional_formatting.add('G6:G%d'%tr,DataBarRule(start_type='num',start_value=0,end_type='num',end_value=1,color='63BE7B',showValue=True))
# time table
r0=tr+2
section(r0,'2) เวลาโพสต์ประจำวัน (ทุกสาขา วันละ 6 โพสต์ ภายในเวลางาน 08:30–18:00)')
hr=r0+1
for k,(a,b,txt) in enumerate([(1,1,'เวลา'),(2,2,'ประเภท'),(3,6,'หมวด'),(7,8,'ช่องทางหลัก')]):
    if b>a: ov.merge_cells(start_row=hr,start_column=a,end_row=hr,end_column=b)
    for q in range(a,b+1):
        c=ov.cell(hr,q); c.fill=fill(BLUE); c.border=border()
    c=ov.cell(hr,a,txt); c.font=F(11,True,'FFFFFF'); c.alignment=CENTER
ov.row_dimensions[hr].height=26
for i in range(6):
    r=hr+1+i; gr=16+i
    vals=[g.cell(gr,k).value for k in range(1,5)]
    spans=[(1,1),(2,2),(3,6),(7,8)]
    for (a,b),v in zip(spans,vals):
        if b>a: ov.merge_cells(start_row=r,start_column=a,end_row=r,end_column=b)
        for q in range(a,b+1):
            c=ov.cell(r,q); c.border=border(); c.fill=fill('FFFFFF' if i%2==0 else 'F7F9FC')
        c=ov.cell(r,a,v); c.font=F(11); c.alignment=LEFT
    ov.cell(r,1).font=F(12,True,NAVY); ov.cell(r,1).alignment=CENTER
    t=ov.cell(r,2); bg,fg=TYPE[t.value]; t.fill=fill(bg); t.font=F(11,True,fg); t.alignment=CENTER
    ov.row_dimensions[r].height=max(26,est_lines(vals[2],62)*17+8)
# legend
lr=hr+8
section(lr,'3) คำอธิบายสี')
ov.merge_cells(start_row=lr+1,start_column=1,end_row=lr+1,end_column=3)
ov.cell(lr+1,1,'หมวด').font=F(11,True,NAVY)
ov.merge_cells(start_row=lr+1,start_column=5,end_row=lr+1,end_column=8)
ov.cell(lr+1,5,'ประเภทโพสต์ / สถานะ').font=F(11,True,NAVY)
names=['1. ส่งมอบเครื่องขาย','2. ซ่อม / ส่งมอบเครื่องซ่อม','3. ผ่อนเครื่อง','4. รับซื้อ–ฝาก–ขาย','5. ข่าวสาร (เตือนภัย / ในพื้นที่ / นอกพื้นที่)','6. ปัญหาที่ลูกค้ามาหน้าร้าน','7. สินค้าหน้าร้าน','พิเศษ – วันสำคัญ / เทศกาล']
for i,(nm,(p,col)) in enumerate(zip(names,CATS)):
    r=lr+2+i
    ov.merge_cells(start_row=r,start_column=1,end_row=r,end_column=3)
    for q in range(1,4): ov.cell(r,q).fill=fill(col); ov.cell(r,q).border=border()
    ov.cell(r,1,nm).font=F(11,True,'333333'); ov.cell(r,1).alignment=Alignment(vertical='center',indent=1,wrap_text=True)
    ov.row_dimensions[r].height=24
right=[('รูป',TYPE['รูป'][0],'FFFFFF','โพสต์ภาพ / อัลบั้ม'),('วิดีโอ',TYPE['วิดีโอ'][0],'FFFFFF','คลิปแนวตั้ง 9:16')]+[(s,bg,fg,d) for (s,bg,fg),d in zip(STATUS,['ยังไม่ได้เริ่ม','ถ่าย / เตรียมงานแล้ว รอโพสต์','โพสต์เรียบร้อย','สลับกับหัวข้ออื่นในสัปดาห์เดียวกัน'])]
for i,(s,bg,fg,d) in enumerate(right):
    r=lr+2+i
    ov.merge_cells(start_row=r,start_column=5,end_row=r,end_column=5)
    c=ov.cell(r,5,s); c.fill=fill(bg); c.font=F(11,True,fg); c.alignment=CENTER; c.border=border()
    ov.merge_cells(start_row=r,start_column=6,end_row=r,end_column=8)
    ov.cell(r,6,d).font=F(10,False,'444444'); ov.cell(r,6).alignment=Alignment(vertical='center',indent=1)
page(ov,8,lr+10)
ov.page_setup.fitToHeight=1
wb.active=0
for ws in wb: ws.sheet_view.tabSelected=(ws.title=='ภาพรวม')
wb.save(OUT)
print('saved')
