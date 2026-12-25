# -*- coding: utf-8 -*-
import datetime as dt, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ตารางเช็กชื่อลงโพสต์_6สาขา_ธ.ค.2569.xlsx")
FONT = "Tahoma"
NAVY = "1B365D"
BRANCHES = ["เอราวัณ", "หนองด่าน\n(ปิด อา.)", "โคกอิโต้น", "เหมืองแบ่ง", "หนองใหญ่", "พรประเสริฐ"]
SHORT = ["เอราวัณ", "หนองด่าน", "โคกอิโต้น", "เหมืองแบ่ง", "หนองใหญ่", "พรประเสริฐ"]
BHEAD = [("D6E4F0", "1E3A5F"), ("E6DDF0", "4C1D95"), ("DCEBDD", "14532D"),
         ("FBE6D0", "7C2D12"), ("D3EBEA", "134E4A"), ("F6DDE3", "831843")]
WD = ["จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส.", "อา."]
days = [dt.date(2026, 12, d) for d in range(1, 32)]
SUN = [d.weekday() == 6 for d in days]

thin = Side(style="thin", color="C9CFD8")
med = Side(style="medium", color="64748B")
hair = Side(style="hair", color="DDE2E8")
dbl = Side(style="double", color="1B365D")

def f(sz=10, b=False, color="1F2937", u=None, i=False):
    return Font(name=FONT, size=sz, bold=b, color=color, underline=u, italic=i)
def fill(c): return PatternFill("solid", fgColor=c, bgColor=c)
C = Alignment(horizontal="center", vertical="center", wrap_text=True)
Lf = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

def page(ws, landscape=True):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for m in ("left", "right"): setattr(ws.page_margins, m, 0.3)
    for m in ("top", "bottom"): setattr(ws.page_margins, m, 0.35)
    ws.page_margins.header = 0.2; ws.page_margins.footer = 0.2
    ws.sheet_view.showGridLines = False
    ws.print_options.horizontalCentered = True

wb = Workbook()

# ============ TAB 1 ============
ws = wb.active
ws.title = "เช็ครายวัน 6 สาขา"
T1 = ws.title
ws.merge_cells("A1:P1"); ws["A1"] = "ตารางเช็กชื่อการลงโพสต์รายวัน — นัท-โมบาย 6 สาขา (ธันวาคม 2569)"
ws["A1"].font = f(15, True, "FFFFFF"); ws["A1"].fill = fill(NAVY); ws["A1"].alignment = C
ws.merge_cells("A2:P2")
ws["A2"] = 'กรอกจำนวนรูปและคลิปที่ลงจริงแต่ละวัน (เป้าวันละ รูป 3 + คลิป 3 = 6 โพสต์)  |  ช่องเทา "ปิด" = หนองด่านปิดวันอาทิตย์  |  เลือกจากดรอปดาวน์หรือพิมพ์ตัวเลขได้'
ws["A2"].font = f(10, False, NAVY); ws["A2"].fill = fill("E8EEF6"); ws["A2"].alignment = C
ws.row_dimensions[1].height = 28; ws.row_dimensions[2].height = 20

ws.merge_cells("A3:A4"); ws["A3"] = "วันที่"
for i, b in enumerate(BRANCHES):
    c1 = 2 + 2 * i
    ws.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c1 + 1)
    ws.cell(3, c1, b)
    ws.cell(4, c1, "รูป"); ws.cell(4, c1 + 1, "คลิป")
for col, txt in ((14, "รวม\nทั้งวัน"), (15, "เป้าวันนั้น\n(ครบ/สาขาเปิด)"), (16, "หมายเหตุ (หัวหน้าตรวจ)")):
    ws.merge_cells(start_row=3, start_column=col, end_row=4, end_column=col)
    ws.cell(3, col, txt)
for r in (3, 4):
    for c in range(1, 17):
        cell = ws.cell(r, c)
        cell.alignment = C; cell.font = f(10, True, "FFFFFF")
        cell.fill = fill(NAVY)
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
for i in range(6):
    bg, fg = BHEAD[i]
    for c in (2 + 2 * i, 3 + 2 * i):
        for r in (3, 4):
            ws.cell(r, c).fill = fill(bg); ws.cell(r, c).font = f(11 if r == 3 else 10, True, fg)
            ws.cell(r, c).border = Border(left=med if c == 2 + 2 * i else thin,
                                          right=med if c == 3 + 2 * i else thin, top=thin, bottom=med)
for c in (1, 14, 15, 16):
    ws.cell(4, c).border = Border(left=med if c in (1, 14) else thin, right=med if c == 16 else thin, top=thin, bottom=med)
ws.row_dimensions[3].height = 30; ws.row_dimensions[4].height = 18

FIRST, LAST = 5, 35
for k, d in enumerate(days):
    r = FIRST + k
    sun = SUN[k]
    a = ws.cell(r, 1, f"{WD[d.weekday()]} {d.day} ธ.ค.")
    a.alignment = C
    a.font = f(10, True, "B91C1C" if sun else NAVY)
    a.fill = fill("E3E8F0" if sun else ("FFFFFF" if k % 2 == 0 else "F7F9FC"))
    a.border = Border(left=med, right=med, top=thin, bottom=thin)
    for c in range(2, 17):
        cell = ws.cell(r, c)
        cell.alignment = C
        cell.font = f(10)
        left = med if c in (2, 4, 6, 8, 10, 12, 14) else thin
        right = med if c in (13, 16) else thin
        cell.border = Border(left=left, right=right, top=thin, bottom=thin)
        if c % 2 == 1 and 2 <= c <= 13:
            pass
        if k % 2 == 1 and c >= 14:
            cell.fill = fill("F7F9FC")
    if sun:
        for c in (4, 5):
            ws.cell(r, c, "ปิด")
            ws.cell(r, c).fill = fill("E5E7EB"); ws.cell(r, c).font = f(10, False, "6B7280")
    ws.cell(r, 14, f'=IF(COUNT(B{r}:M{r})=0,"",SUM(B{r}:M{r}))').font = f(10, True, NAVY)
    comp = "+".join(f'IF(AND(ISNUMBER({L(p)}{r}),{L(p)}{r}>=3,ISNUMBER({L(p+1)}{r}),{L(p+1)}{r}>=3),1,0)' for p in (2, 4, 6, 8, 10, 12))
    opn = "6" + "".join(f'-IF(OR({L(p)}{r}="ปิด",{L(p)}{r}="หยุด"),1,0)' for p in (2, 4, 6, 8, 10, 12))
    ws.cell(r, 15, f'=IF(COUNT(B{r}:M{r})=0,"",({comp})&"/"&({opn}))').font = f(10, True)
    ws.cell(r, 16).alignment = Lf
    ws.row_dimensions[r].height = 19

# data validation on open cells
dv = DataValidation(type="list", formula1='"0,1,2,3,4,5,6,ปิด,หยุด"', allow_blank=True,
                    showErrorMessage=False, showDropDown=False)
dv.promptTitle = "จำนวนที่ลงจริง"; dv.prompt = "ใส่ 0–6 หรือเลือก ปิด/หยุด (พิมพ์เลขมากกว่า 6 ได้)"
dv.showInputMessage = False
ws.add_data_validation(dv)
for k in range(31):
    r = FIRST + k
    for c in range(2, 14):
        if SUN[k] and c in (4, 5):
            continue
        dv.add(ws.cell(r, c))

rng = f"B{FIRST}:M{LAST}"
top = f"B{FIRST}"
ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({top}="ปิด",{top}="หยุด")'], fill=fill("E5E7EB"), font=f(10, False, "6B7280"), stopIfTrue=True))
ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({top}),{top}>=3)'], fill=fill("D1FAE5"), font=f(10, True, "065F46"), stopIfTrue=True))
ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({top}),{top}>=1,{top}<3)'], fill=fill("FEF3C7"), font=f(10, False, "92400E"), stopIfTrue=True))
ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({top}),{top}=0)'], fill=fill("FEE2E2"), font=f(10, True, "991B1B"), stopIfTrue=True))
orng = f"O{FIRST}:O{LAST}"
ws.conditional_formatting.add(orng, FormulaRule(formula=[f'AND(O{FIRST}<>"",LEFT(O{FIRST},FIND("/",O{FIRST})-1)=MID(O{FIRST},FIND("/",O{FIRST})+1,3))'], fill=fill("D1FAE5"), font=f(10, True, "065F46")))
ws.conditional_formatting.add(orng, FormulaRule(formula=[f'AND(O{FIRST}<>"",LEFT(O{FIRST},FIND("/",O{FIRST})-1)<>MID(O{FIRST},FIND("/",O{FIRST})+1,3))'], fill=fill("FEF3C7"), font=f(10, True, "92400E")))

# footer
labels = {36: "รวมลงจริง", 37: "เป้าหมายเดือนนี้", 38: "วันที่ลงครบ\n(≥3 ทั้งรูป+คลิป)", 39: "% ครบเป้า (โพสต์)"}
for r, lab in labels.items():
    ws.cell(r, 1, lab)
    for c in range(1, 17):
        cell = ws.cell(r, c)
        cell.fill = fill("EEF2F8"); cell.alignment = C; cell.font = f(10, True, NAVY)
        cell.border = Border(left=med if c in (1, 2, 4, 6, 8, 10, 12, 14) else thin,
                             right=med if c in (13, 16) else thin,
                             top=dbl if r == 36 else thin, bottom=thin)
    ws.cell(r, 1).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 20
for c in range(2, 14):
    cl = L(c)
    ws.cell(36, c, f"=SUM({cl}{FIRST}:{cl}{LAST})")
    ws.cell(37, c, f'=(31-COUNTIF({cl}{FIRST}:{cl}{LAST},"ปิด")-COUNTIF({cl}{FIRST}:{cl}{LAST},"หยุด"))*3')
for i in range(6):
    p, q = L(2 + 2 * i), L(3 + 2 * i)
    for r in (38, 39):
        ws.merge_cells(f"{p}{r}:{q}{r}")
    opendays = f'(31-COUNTIF({p}{FIRST}:{p}{LAST},"ปิด")-COUNTIF({p}{FIRST}:{p}{LAST},"หยุด"))'
    ws[f"{p}38"] = f'=COUNTIFS({p}{FIRST}:{p}{LAST},">=3",{q}{FIRST}:{q}{LAST},">=3")&"/"&{opendays}'
    ws[f"{p}39"] = f'=IF(({p}37+{q}37)=0,0,({p}36+{q}36)/({p}37+{q}37))'
    ws[f"{p}39"].number_format = "0%"
ws["N38"] = f'=SUMPRODUCT(VALUE(LEFT(O{FIRST}:O{LAST},FIND("/",O{FIRST}:O{LAST}&"/")-1)))'
ws["N36"] = "=SUM(N5:N35)"
ws["N37"] = "=SUM(B37:M37)"
ws["N38"] = f'=COUNTIF(O{FIRST}:O{LAST},"6/6")+COUNTIF(O{FIRST}:O{LAST},"5/5")+COUNTIF(O{FIRST}:O{LAST},"4/4")+COUNTIF(O{FIRST}:O{LAST},"3/3")&"/31 วัน"'
ws["N39"] = "=IF(N37=0,0,N36/N37)"; ws["N39"].number_format = "0%"
ws.merge_cells("O38:P38"); ws["O38"] = "← วันที่ทุกสาขาที่เปิด ลงครบเป้า"; ws["O38"].font = f(9, False, "475569"); ws["O38"].alignment = Lf
ws.row_dimensions[38].height = 28
ws["A36"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws.merge_cells("A41:P41")
ws["A41"] = 'เขียว = ลงครบเป้า (3 รูป / 3 คลิปขึ้นไป)   |   เหลือง = ลงแล้ว 1–2 (ยังไม่ครบ)   |   แดง = 0 (ไม่ได้ลง)   |   เทา "ปิด" = ร้านปิดวันอาทิตย์ (หนองด่าน)   |   ช่องว่าง = ยังไม่ตรวจ'
ws["A41"].font = f(9, False, "374151"); ws["A41"].alignment = C; ws["A41"].fill = fill("F3F4F6")
ws.row_dimensions[41].height = 20

widths = {"A": 19}
for c in range(2, 14): widths[L(c)] = 6.2
widths.update({"N": 8, "O": 11, "P": 24})
for k, v in widths.items(): ws.column_dimensions[k].width = v
ws.freeze_panes = "B5"
ws.print_title_rows = "1:4"
page(ws)
ws.sheet_properties.tabColor = NAVY

# ============ TAB 2 ============
s = wb.create_sheet("สรุปรายสาขา")
Q = f"'{T1}'!"
s.merge_cells("A1:K1"); s["A1"] = "สรุปผลการลงโพสต์รายสาขา — นัท-โมบาย 6 สาขา (ธันวาคม 2569)"
s["A1"].font = f(15, True, "FFFFFF"); s["A1"].fill = fill(NAVY); s["A1"].alignment = C
s.row_dimensions[1].height = 28
s.merge_cells("A2:K2"); s["A2"] = "ตัวเลขทั้งหมดดึงจากแท็บ \"เช็ครายวัน 6 สาขา\" อัตโนมัติ — ไม่ต้องกรอกเอง"
s["A2"].font = f(10, False, NAVY); s["A2"].fill = fill("E8EEF6"); s["A2"].alignment = C

s.merge_cells("A3:K3"); s["A3"] = "สรุปรวมทั้งเดือน"
s["A3"].font = f(11, True, NAVY); s["A3"].alignment = Lf
hdr = ["สาขา", "วันเปิดทำการ", "เป้ารูป", "ลงรูปจริง", "เป้าคลิป", "ลงคลิปจริง", "เป้ารวม", "ลงรวมจริง", "วันที่ลงครบเป้า", "วันที่ไม่ครบ/ขาด*", "% ครบเป้า"]
for c, h in enumerate(hdr, 1):
    cell = s.cell(4, c, h); cell.font = f(10, True, "FFFFFF"); cell.fill = fill(NAVY); cell.alignment = C
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
s.row_dimensions[4].height = 30
for i in range(6):
    r = 5 + i
    p, q = L(2 + 2 * i), L(3 + 2 * i)
    bg, fg = BHEAD[i]
    s.cell(r, 1, SHORT[i] + (" (ปิด อา.)" if i == 1 else "")).font = f(10, True, fg)
    s.cell(r, 1).fill = fill(bg); s.cell(r, 1).alignment = Lf
    pr = f"{Q}{p}{FIRST}:{p}{LAST}"; qr = f"{Q}{q}{FIRST}:{q}{LAST}"
    s.cell(r, 2, f'=31-COUNTIF({pr},"ปิด")-COUNTIF({pr},"หยุด")')
    s.cell(r, 3, f"={Q}{p}37"); s.cell(r, 4, f"={Q}{p}36")
    s.cell(r, 5, f"={Q}{q}37"); s.cell(r, 6, f"={Q}{q}36")
    s.cell(r, 7, f"={Q}{p}37+{Q}{q}37"); s.cell(r, 8, f"={Q}{p}36+{Q}{q}36")
    s.cell(r, 9, f'=COUNTIFS({pr},">=3",{qr},">=3")&"/"&B{r}')
    # checked days (either cell numeric) minus complete days
    s.cell(r, 10, f'=COUNT({pr})+COUNT({qr})-SUMPRODUCT(({pr}<>"")*({qr}<>"")*ISNUMBER({pr})*ISNUMBER({qr}))-COUNTIFS({pr},">=3",{qr},">=3")')
    s.cell(r, 11, f"=IF(G{r}=0,0,H{r}/G{r})"); s.cell(r, 11).number_format = "0%"
    for c in range(1, 12):
        s.cell(r, c).border = Border(left=thin, right=thin, top=thin, bottom=thin)
        s.cell(r, c).alignment = C if c > 1 else Lf
        if c > 1: s.cell(r, c).font = f(10)
    s.row_dimensions[r].height = 20
r = 11
s.cell(r, 1, "รวม 6 สาขา")
for c, cl in zip(range(2, 9), "BCDEFGH"):
    s.cell(r, c, f"=SUM({cl}5:{cl}10)")
s.cell(r, 9, "—"); s.cell(r, 10, "=SUM(J5:J10)")
s.cell(r, 11, "=IF(G11=0,0,H11/G11)"); s.cell(r, 11).number_format = "0%"
for c in range(1, 12):
    cell = s.cell(r, c); cell.font = f(10, True, NAVY); cell.fill = fill("E8EEF6"); cell.alignment = C if c > 1 else Lf
    cell.border = Border(left=thin, right=thin, top=dbl, bottom=med)
s.row_dimensions[r].height = 20

# weekly
s.merge_cells("A13:H13"); s["A13"] = "สรุปรายสัปดาห์ (โพสต์รวม รูป + คลิป ต่อสาขา)"
s["A13"].font = f(11, True, NAVY); s["A13"].alignment = Lf
wh = ["สัปดาห์ (ช่วงวันที่)"] + [SHORT[i] + (" (ปิด อา.)" if i == 1 else "") for i in range(6)] + ["รวมทุกสาขา"]
for c, h in enumerate(wh, 1):
    cell = s.cell(14, c, h); cell.font = f(10, True, "FFFFFF"); cell.fill = fill(NAVY); cell.alignment = C
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    if 2 <= c <= 7:
        bg, fg = BHEAD[c - 2]; cell.fill = fill(bg); cell.font = f(10, True, fg)
s.row_dimensions[14].height = 24
weeks = [("สัปดาห์ 1 (อ. 1 – อา. 6 ธ.ค.)", 1, 6), ("สัปดาห์ 2 (จ. 7 – อา. 13 ธ.ค.)", 7, 13),
         ("สัปดาห์ 3 (จ. 14 – อา. 20 ธ.ค.)", 14, 20), ("สัปดาห์ 4 (จ. 21 – อา. 27 ธ.ค.)", 21, 27),
         ("สัปดาห์ 5 (จ. 28 – พฤ. 31 ธ.ค.)", 28, 31)]
for k, (lab, d1, d2) in enumerate(weeks):
    r = 15 + k; r1, r2 = FIRST + d1 - 1, FIRST + d2 - 1
    s.cell(r, 1, lab).alignment = Lf
    for i in range(6):
        p, q = L(2 + 2 * i), L(3 + 2 * i)
        s.cell(r, 2 + i, f"=SUM({Q}{p}{r1}:{p}{r2})+SUM({Q}{q}{r1}:{q}{r2})")
    s.cell(r, 8, f"=SUM(B{r}:G{r})").font = f(10, True, NAVY)
    for c in range(1, 9):
        s.cell(r, c).border = Border(left=thin, right=thin, top=thin, bottom=thin)
        if c > 1: s.cell(r, c).alignment = C
        if c == 1 or c > 1 and s.cell(r, c).font.b is not True: s.cell(r, c).font = f(10) if c != 8 else f(10, True, NAVY)
    s.row_dimensions[r].height = 20
r = 20
s.cell(r, 1, "รวมทั้งเดือน").alignment = Lf
for c in range(2, 9):
    cl = L(c); s.cell(r, c, f"=SUM({cl}15:{cl}19)")
for c in range(1, 9):
    cell = s.cell(r, c); cell.font = f(10, True, NAVY); cell.fill = fill("E8EEF6"); 
    if c > 1: cell.alignment = C
    cell.border = Border(left=thin, right=thin, top=dbl, bottom=med)

s.merge_cells("A22:K23")
s["A22"] = ('* วันที่ไม่ครบ/ขาด นับเฉพาะวันที่เริ่มกรอกตัวเลขแล้วแต่ไม่ครบ 3 รูป + 3 คลิป (วันที่ยังไม่กรอกไม่นับเป็นขาด)\n'
            'หากต้องการใช้เดือนถัดไป ให้คัดลอกไฟล์แล้วเปลี่ยนวันที่/วันในสัปดาห์ และตรวจวันอาทิตย์ของหนองด่าน')
s["A22"].font = f(9, False, "475569"); s["A22"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
s["A22"].fill = fill("F3F4F6")
for c, w in zip("ABCDEFGHIJK", [30, 12, 10, 11, 10, 11, 10, 11, 14, 15, 11]):
    s.column_dimensions[c].width = w
page(s); s.sheet_properties.tabColor = "3B6BA5"

# ============ TAB 3 ============
t = wb.create_sheet("เช็กชื่อผู้ลงโพสต์")
t.merge_cells("A1:H1"); t["A1"] = "บันทึกชื่อพนักงานที่ลงโพสต์ / หมายเหตุลา-หยุด — ธันวาคม 2569"
t["A1"].font = f(15, True, "FFFFFF"); t["A1"].fill = fill(NAVY); t["A1"].alignment = C
t.row_dimensions[1].height = 28
t.merge_cells("A2:H2"); t["A2"] = 'ใส่ชื่อพนักงานที่รับผิดชอบลงโพสต์ของสาขานั้นในวันนั้น หรือเขียน "ลา" / "หยุด"  |  ช่องเทา "ปิด" = หนองด่านปิดวันอาทิตย์'
t["A2"].font = f(10, False, NAVY); t["A2"].fill = fill("E8EEF6"); t["A2"].alignment = C
heads = ["วันที่"] + [SHORT[i] + (" (ปิด อา.)" if i == 1 else "") for i in range(6)] + ["หมายเหตุ"]
for c, h in enumerate(heads, 1):
    cell = t.cell(3, c, h); cell.alignment = C
    cell.border = Border(left=med if c > 1 else med, right=med, top=thin, bottom=med)
    if 2 <= c <= 7:
        bg, fg = BHEAD[c - 2]; cell.fill = fill(bg); cell.font = f(10, True, fg)
    else:
        cell.fill = fill(NAVY); cell.font = f(10, True, "FFFFFF")
t.row_dimensions[3].height = 24
for k, d in enumerate(days):
    r = 4 + k; sun = SUN[k]
    a = t.cell(r, 1, f"{WD[d.weekday()]} {d.day} ธ.ค."); a.alignment = C
    a.font = f(10, True, "B91C1C" if sun else NAVY)
    a.fill = fill("E3E8F0" if sun else ("FFFFFF" if k % 2 == 0 else "F7F9FC"))
    a.border = Border(left=med, right=med, top=thin, bottom=thin)
    for c in range(2, 9):
        cell = t.cell(r, c); cell.alignment = C; cell.font = f(10)
        cell.border = Border(left=med, right=med, top=thin, bottom=thin)
        if k % 2 == 1: cell.fill = fill("F7F9FC")
    if sun:
        t.cell(r, 3, "ปิด"); t.cell(r, 3).fill = fill("E5E7EB"); t.cell(r, 3).font = f(10, False, "6B7280")
    t.cell(r, 8).alignment = Lf
    t.row_dimensions[r].height = 19
t.column_dimensions["A"].width = 15
for c in range(2, 8): t.column_dimensions[L(c)].width = 18
t.column_dimensions["H"].width = 30
t.freeze_panes = "B4"
t.print_title_rows = "1:3"
page(t); t.sheet_properties.tabColor = "6B8E6B"

# ============ TAB 4 ============
u = wb.create_sheet("ลิงก์ 6 สาขา")
u.merge_cells("A1:F1"); u["A1"] = "ลิงก์เพจ Facebook และ Google Maps — นัท-โมบาย 6 สาขา"
u["A1"].font = f(15, True, "FFFFFF"); u["A1"].fill = fill(NAVY); u["A1"].alignment = C
u.row_dimensions[1].height = 28
u.merge_cells("A2:F2"); u["A2"] = "กดที่ลิงก์เพื่อเปิดเพจหรือแผนที่ของแต่ละสาขา ใช้เช็กโพสต์จริงบนเพจได้ทันที"
u["A2"].font = f(10, False, NAVY); u["A2"].fill = fill("E8EEF6"); u["A2"].alignment = C
for c, h in enumerate(["สาขา", "เวลาเปิด–ปิด", "เบอร์โทร", "Facebook เพจ", "Google Maps", "พื้นที่ / หมายเหตุ"], 1):
    cell = u.cell(3, c, h); cell.font = f(10, True, "FFFFFF"); cell.fill = fill(NAVY); cell.alignment = C
    cell.border = Border(left=thin, right=thin, top=thin, bottom=med)
u.row_dimensions[3].height = 22
DATA = [
 ("นัทโมบาย เอราวัณ", "เปิดทุกวัน 08:00–18:00", "080-007-7375", "https://www.facebook.com/profile.php?id=61596026417752", "https://maps.app.goo.gl/UPSyPzyZ2K59BYic8", "ต.ผาอินทร์แปลง อ.เอราวัณ จ.เลย"),
 ("นัทโมบาย หนองด่าน", "จ.–ส. 08:00–17:30 (ปิดวันอาทิตย์)", "098-802-2006", "https://www.facebook.com/nath.mobay.hnxng.dan", "https://maps.app.goo.gl/rMv62RwV7QinEqxM9", "บ้านหนองด่าน ต.ด่านช้าง อ.นากลาง จ.หนองบัวลำภู"),
 ("นัทโมบาย โคกอิโต้น", "เปิดทุกวัน 08:00–17:30", "061-109-1236", "https://www.facebook.com/nath.mobay.kho.kxi.to.n", "https://maps.app.goo.gl/W2PzHWdUoDNhwgwW8", "บ้านนาอุดม (แยกโคกอิโต้น) ต.ผาสามยอด อ.เอราวัณ จ.เลย"),
 ("นัทโมบาย เหมืองแบ่ง", "เปิดทุกวัน 08:00–18:00", "065-301-8287", "https://www.facebook.com/nath.mobay.ban.hemuxng.b.ng", "https://maps.app.goo.gl/XUZxXDP3gAMuy9Yz8", "บ้านเหมืองแบ่ง ต.หนองหญ้าปล้อง อ.วังสะพุง จ.เลย"),
 ("นัทโมบาย หนองใหญ่", "เปิดทุกวัน 08:15–18:00", "093-545-9209", "https://www.facebook.com/profile.php?id=61580288892032", "https://maps.app.goo.gl/1CGVyMJKkpW92ofAA", "บ้านหนองใหญ่ ต.ผาอินทร์แปลง อ.เอราวัณ จ.เลย"),
 ("นัทโมบาย พรประเสริฐ", "เปิดทุกวัน 08:15–18:00", "065-047-8117", "https://www.facebook.com/profile.php?id=61582662573318", "https://maps.app.goo.gl/U4NvcNV1rgqweffz7", "บ้านพรประเสริฐ–บ้านวังม่วง ต.เอราวัณ อ.เอราวัณ จ.เลย"),
]
for i, (nm, hrs, ph, fb, mp, area) in enumerate(DATA):
    r = 4 + i; bg, fg = BHEAD[i]
    u.cell(r, 1, nm).font = f(11, True, fg); u.cell(r, 1).fill = fill(bg); u.cell(r, 1).alignment = Lf
    u.cell(r, 2, hrs).alignment = C
    u.cell(r, 3, ph).alignment = C
    for c, url, txt in ((4, fb, "เปิดเพจ Facebook"), (5, mp, "เปิด Google Maps")):
        cell = u.cell(r, c, f'=HYPERLINK("{url}","{txt}")')
        cell.font = f(10, False, "1D4ED8", u="single"); cell.alignment = C
    u.cell(r, 6, area).alignment = Lf
    for c in range(1, 7):
        u.cell(r, c).border = Border(left=thin, right=thin, top=thin, bottom=thin)
        if c in (2, 3, 6): u.cell(r, c).font = f(10)
    u.row_dimensions[r].height = 26
u.merge_cells("A11:F11")
u["A11"] = "เว็บไซต์ร้าน: https://www.nutmobileloei.com"
u["A11"].hyperlink = "https://www.nutmobileloei.com"
u["A11"].font = f(10, False, "1D4ED8", u="single"); u["A11"].alignment = Lf
for c, w in zip("ABCDEF", [24, 30, 15, 22, 22, 52]):
    u.column_dimensions[c].width = w
page(u); u.sheet_properties.tabColor = "1D4ED8"

wb.save(OUT)
print("saved", OUT, wb.sheetnames)
