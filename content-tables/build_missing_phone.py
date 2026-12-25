import datetime as dt, json, glob, os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ตารางเช็กขายเครื่องไม่ลงเบอร์โทร_6สาขา_ธ.ค.2569.xlsx")
T1, T2, T3, T4 = "บันทึกรายการไม่ลงเบอร์", "เช็ครายวัน 6 สาขา", "สรุปรายพนักงาน-สาขา", "คู่มือ-ตัวเลือก"
NAVY = "1B365D"
BRANCHES = ["เอราวัณ", "หนองด่าน", "โคกอิโต้น", "เหมืองแบ่ง", "หนองใหญ่", "พรประเสริฐ"]
BCOL = dict(zip(BRANCHES, ["D6E4F0", "E6DDF0", "DCEBDD", "FBE6D0", "D3EBEA", "F6DDE3"]))
WD = ["จ.", "อ.", "พ.", "พฤ.", "ศ.", "ส.", "อา."]
thin = Side(style="thin", color="B8C2D1")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
def F(sz=10, b=False, color="000000", i=False): return Font(name="Tahoma", size=sz, bold=b, color=color, italic=i)
def fill(c): return PatternFill("solid", fgColor=c)
C = Alignment(horizontal="center", vertical="center", wrap_text=True)
L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALT = "F7F9FC"

# Quick-jump link between tabs, placed in L1 (outside the printed A:K area)
def jump(ws, formula):
    c = ws["L1"]; c.value = formula
    c.font = F(10, True, "0369A1"); c.fill = fill("E0F2FE"); c.alignment = C
    c.border = BORDER
    ws.column_dimensions["L"].width = 26

def title(ws, rng, text, sub, subrng):
    ws.merge_cells(rng); ws.merge_cells(subrng)
    a = ws[rng.split(":")[0]]; a.value = text; a.font = F(15, True, "FFFFFF"); a.fill = fill(NAVY); a.alignment = C
    b = ws[subrng.split(":")[0]]; b.value = sub; b.font = F(10, False, "334155"); b.fill = fill("E8EEF6"); b.alignment = C
    ws.row_dimensions[1].height = 30; ws.row_dimensions[2].height = 22

def hdr(cell, text, bg=NAVY, color="FFFFFF", sz=10):
    cell.value = text; cell.font = F(sz, True, color); cell.fill = fill(bg); cell.alignment = C; cell.border = BORDER

def setup(ws, fitH, area):
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = fitH
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4
    ws.page_margins.header = ws.page_margins.footer = 0.2
    ws.print_options.horizontalCentered = True
    ws.print_area = area
    ws.sheet_view.showGridLines = False

wb = openpyxl.Workbook()
ws1 = wb.active; ws1.title = T1
ws2 = wb.create_sheet(T2); ws3 = wb.create_sheet(T3); ws4 = wb.create_sheet(T4)
Q = f"'{T1}'!"
N = 203

# ---------------- Tab 4 ----------------
title(ws4, "A1:F1", "คู่มือการใช้งานและรายการตัวเลือก — ตารางเช็กขายเครื่องไม่ลงเบอร์โทรศัพท์ (ธันวาคม 2569)",
      "ตารางนี้สำหรับหัวหน้าตรวจบิลขายของแต่ละสาขา และบันทึกทุกเคสที่ขายเครื่องไปแล้วแต่ไม่ได้ลงเบอร์โทรศัพท์ลูกค้า", "A2:F2")
guide = [
    ("แท็บ 1  บันทึกรายการไม่ลงเบอร์", "กรอก 1 แถวต่อ 1 บิล/เครื่องที่ขายไปแล้วแต่ไม่ลงเบอร์โทร (วันที่ขาย, สาขา, ชื่อพนักงานผู้ขาย, เลขที่บิล, รุ่นเครื่อง, ประเภทการขาย, ลักษณะที่ขาด, สถานะแก้ไข) — เป็นข้อมูลต้นทางของทุกแท็บ"),
    ("วิธีตรวจประจำวัน", "เปิดบิล/รายการขายของแต่ละสาขา ถ้าพบบิลที่ไม่มีเบอร์โทรลูกค้า ให้เพิ่ม 1 แถวในแท็บ 1 แล้วอัปเดต “สถานะแก้ไข” เมื่อตามเก็บเบอร์ได้"),
    ("ชื่อพนักงาน", "สะกดชื่อพนักงานให้เหมือนกันทุกครั้ง (เช่น ใช้ชื่อเล่นเดียวกัน) เพราะแท็บ 3 นับยอดรายคนจากชื่อที่ตรงกันทุกตัวอักษร"),
    ("แท็บ 2  เช็ครายวัน 6 สาขา", "ตารางแบบเช็กชื่อ นับจำนวนเคสอัตโนมัติรายวันของแต่ละสาขา: หากยังไม่ได้ลงหรือไม่มีเคสจะแสดง “ไม่มี” (เขียวอ่อน) | 1 = เหลือง | 2 ขึ้นไป = แดง | “ปิด” = หนองด่านวันอาทิตย์ (6, 13, 20, 27 ธ.ค.) — คอลัมน์หมายเหตุใช้จดผลตรวจของหัวหน้า"),
    ("แท็บ 3  สรุปรายพนักงาน-สาขา", "สรุปยอดรายสาขาทั้งเดือน, แยก 5 สัปดาห์ และสรุปรายพนักงาน (พิมพ์ชื่อพนักงานในคอลัมน์ A ของตารางที่ 3 เพื่อดูยอดรายคน)"),
    ("สีสถานะแก้ไข", "แดง = ยังไม่แก้  |  เขียว = ตามเก็บเบอร์แล้ว  |  เหลือง = ติดต่อลูกค้าไม่ได้  |  เทา = ยกเว้น/หมายเหตุ"),
    ("ใช้ต่อเดือนถัดไป", "ทำสำเนาไฟล์ แล้วเปลี่ยนเดือนในหัวตารางและวันที่ในแท็บ 2 จากนั้นล้างข้อมูลที่กรอกในแท็บ 1 (อย่าลบแถวหรือสูตร)"),
]
for i, (k, v) in enumerate(guide):
    r = 3 + i
    h_ = ws4.cell(r, 1, k); h_.font = F(10, True, NAVY); h_.fill = fill("E8EEF6"); h_.alignment = L; h_.border = BORDER
    ws4.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    c = ws4.cell(r, 2, v); c.font = F(10); c.alignment = L
    for cc in range(2, 7): ws4.cell(r, cc).border = BORDER
    ws4.row_dimensions[r].height = 32
ws4.row_dimensions[10].height = 18
ws4.merge_cells("A10:F10")
c = ws4["A10"]; c.value = "รายการตัวเลือกสำหรับดรอปดาวน์ (ห้ามลบ/ย้าย — แท็บ 1 และ 3 อ้างอิงช่วงนี้)"; c.font = F(9, True, "6B7280", True); c.alignment = L
lists = {
    "A": ("รายชื่อสาขา", BRANCHES),
    "B": ("ประเภทการขาย", ["เงินสด", "ผ่อน/ไฟแนนซ์", "เทิร์น/แลกเครื่อง", "อื่นๆ"]),
    "C": ("ลักษณะที่ขาด", ["ไม่ลงเบอร์โทรศัพท์", "เบอร์ไม่ครบ/ผิด", "ไม่ระบุชื่อและเบอร์", "อื่นๆ"]),
    "D": ("สถานะแก้ไข", ["ยังไม่แก้", "ตามเก็บเบอร์แล้ว", "ติดต่อลูกค้าไม่ได้", "ยกเว้น/หมายเหตุ"]),
}
for col, (name, vals) in lists.items():
    hdr(ws4[f"{col}11"], name)
    for i in range(6):
        cell = ws4[f"{col}{12+i}"]
        cell.border = BORDER; cell.alignment = C; cell.font = F(10)
        if i < len(vals):
            cell.value = vals[i]
            if col == "A": cell.fill = fill(BCOL[vals[i]]); cell.font = F(10, True)
ws4.row_dimensions[11].height = 20
for rr in range(12, 18): ws4.row_dimensions[rr].height = 19
ws4.row_dimensions[18].height = 10
ws4.merge_cells("A19:F19")
c = ws4["A19"]; c.value = "ข้อมูลอ้างอิง 6 สาขา นัท-โมบาย"; c.font = F(11, True, NAVY); c.alignment = L
for j, h in enumerate(["สาขา", "เวลาเปิด–ปิด", "เบอร์โทร", "พื้นที่ / หมายเหตุ"]):
    if j == 3: ws4.merge_cells("D20:F20")
    hdr(ws4.cell(20, j + 1), h)
refs = [
    ("เอราวัณ", "เปิดทุกวัน 08:00–18:00", "080-007-7375", "ต.ผาอินทร์แปลง อ.เอราวัณ จ.เลย"),
    ("หนองด่าน", "จ.–ส. 08:00–17:30 (ปิดวันอาทิตย์)", "098-802-2006", "บ้านหนองด่าน ต.ด่านช้าง อ.นากลาง จ.หนองบัวลำภู"),
    ("โคกอิโต้น", "เปิดทุกวัน 08:00–17:30", "061-109-1236", "บ้านนาอุดม (แยกโคกอิโต้น) ต.ผาสามยอด อ.เอราวัณ จ.เลย"),
    ("เหมืองแบ่ง", "เปิดทุกวัน 08:00–18:00", "065-301-8287", "บ้านเหมืองแบ่ง ต.หนองหญ้าปล้อง อ.วังสะพุง จ.เลย"),
    ("หนองใหญ่", "เปิดทุกวัน 08:15–18:00", "093-545-9209", "บ้านหนองใหญ่ ต.ผาอินทร์แปลง อ.เอราวัณ จ.เลย"),
    ("พรประเสริฐ", "เปิดทุกวัน 08:15–18:00", "065-047-8117", "บ้านพรประเสริฐ–บ้านวังม่วง ต.เอราวัณ อ.เอราวัณ จ.เลย"),
]
bj = []
print("branches.json:", bj)
if bj:
    print(json.dumps(json.load(open(bj[0], encoding="utf-8")), ensure_ascii=False)[:4000])
for i, (b, h, ph, area) in enumerate(refs):
    rr = 21 + i
    ws4.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=6)
    for j, v in enumerate([b, h, ph, area]):
        cell = ws4.cell(rr, j + 1, v or None); cell.border = BORDER; cell.font = F(10); cell.alignment = C if j < 3 else L
        if j == 3:
            for cc in range(4, 7): ws4.cell(rr, cc).border = BORDER
    ws4.cell(rr, 1).fill = fill(BCOL[b]); ws4.cell(rr, 1).font = F(10, True)
    ws4.row_dimensions[rr].height = 20
for col, w in zip("ABCDEF", [30, 34, 22, 24, 14, 24]): ws4.column_dimensions[col].width = w
setup(ws4, 1, "A1:F26")

# ---------------- Tab 1 ----------------
title(ws1, "A1:K1", "บันทึกเคสขายเครื่องไม่ลงเบอร์โทรศัพท์ลูกค้า — นัท-โมบาย 6 สาขา (ธันวาคม 2569)",
      'ดับเบิลคลิกช่อง "วันที่ขาย" เพื่อเปิดปฏิทินเลือกวัน (ต้องใส่ทั้งวันที่ขาย + สาขา ยอดจึงขึ้นหน้าเช็ครายวัน 6 สาขา)  |  สะกดชื่อพนักงานให้เหมือนกันทุกครั้ง', "A2:K2")
h1 = ["ลำดับ", "วันที่ขาย", "สาขา", "ชื่อพนักงานผู้ขาย", "เลขที่บิล / อ้างอิง", "รุ่นเครื่องที่ขาย", "ประเภทการขาย", "ลักษณะที่ขาด", "สถานะแก้ไข", "วันที่ตามแก้ครบ", "หมายเหตุหัวหน้า"]
for j, h in enumerate(h1): hdr(ws1.cell(3, j + 1), h)
ws1.row_dimensions[3].height = 32
for r in range(4, N + 1):
    ws1.row_dimensions[r].height = 22
    bg = "FFFFFF" if (r % 2 == 0) else ALT
    for j in range(1, 12):
        cell = ws1.cell(r, j); cell.border = BORDER; cell.fill = fill(bg); cell.font = F(10)
        cell.alignment = L if j in (4, 6, 11) else C
    ws1.cell(r, 1).value = f'=IF(AND(B{r}="",C{r}="",D{r}=""),"",ROW()-3)'
    ws1.cell(r, 1).font = F(10, False, "6B7280")
    ws1.cell(r, 2).number_format = "dd/mm/yyyy"
    ws1.cell(r, 10).number_format = "dd/mm/yyyy"
    ws1.cell(r, 5).number_format = "@"
S = f"'{T4}'!"
def dv_list(ref, sq):
    dv = DataValidation(type="list", formula1=ref, allow_blank=True, showDropDown=False)
    dv.add(sq); return dv
dv = DataValidation(type="date", operator="between", formula1="DATE(2026,12,1)", formula2="DATE(2026,12,31)",
                    allow_blank=True, errorStyle="information", showErrorMessage=True,
                    errorTitle="วันที่นอกเดือนธันวาคม 2569", error="ปกติควรเป็นวันที่ในเดือนธันวาคม 2569 (1–31 ธ.ค.) ต้องการใช้วันที่นี้ต่อหรือไม่?")
dv.promptTitle = "วันที่ขาย"; dv.prompt = "ดับเบิลคลิกเพื่อเปิดปฏิทินเลือกวันที่ขาย (ค.ศ. เช่น 01/12/2026)"; dv.showInputMessage = True
dv.add(f"B4:B{N}"); ws1.add_data_validation(dv)
d2 = DataValidation(type="date", operator="greaterThanOrEqual", formula1="DATE(2026,12,1)", allow_blank=True, errorStyle="information", showErrorMessage=False)
d2.add(f"J4:J{N}"); ws1.add_data_validation(d2)
ws1.add_data_validation(dv_list(f"{S}$A$12:$A$17", f"C4:C{N}"))
ws1.add_data_validation(dv_list(f"{S}$B$12:$B$15", f"G4:G{N}"))
ws1.add_data_validation(dv_list(f"{S}$C$12:$C$15", f"H4:H{N}"))
ws1.add_data_validation(dv_list(f"{S}$D$12:$D$15", f"I4:I{N}"))
STAT = [("ยังไม่แก้", "FEE2E2", "991B1B", True), ("ตามเก็บเบอร์แล้ว", "D1FAE5", "065F46", True),
        ("ติดต่อลูกค้าไม่ได้", "FEF3C7", "92400E", False), ("ยกเว้น/หมายเหตุ", "E5E7EB", "4B5563", False)]
for s, bg, fg, b in STAT:
    ws1.conditional_formatting.add(f"I4:I{N}", CellIsRule(operator="equal", formula=[f'"{s}"'], fill=fill(bg), font=F(10, b, fg)))
for b in BRANCHES:
    ws1.conditional_formatting.add(f"C4:C{N}", CellIsRule(operator="equal", formula=[f'"{b}"'], fill=fill(BCOL[b]), font=F(10, True, "1F2937")))
ws1.freeze_panes = "A4"
ws1.auto_filter.ref = f"A3:K{N}"
ws1.print_title_rows = "1:3"
for col, w in zip("ABCDEFGHIJK", [7, 13, 14, 20, 17, 22, 16, 19, 18, 14, 30]): ws1.column_dimensions[col].width = w
jump(ws1, f'=HYPERLINK("#\'{T2}\'!A1","ไปหน้าเช็ครายวัน 6 สาขา →")')
setup(ws1, 0, f"A1:K{N}")

# ---------------- Tab 2 ----------------
title(ws2, "A1:K1", "ตารางเช็กรายวัน: จำนวนเคสขายเครื่องไม่ลงเบอร์โทร — ธันวาคม 2569",
      'นับอัตโนมัติจากแท็บ "บันทึกรายการไม่ลงเบอร์" (ไม่พบเคส/ยังไม่ได้ลง = "ไม่มี" สีเขียว | 1 = เหลือง | 2 ขึ้นไป = แดง) | หนองด่านปิดวันอาทิตย์', "A2:K2")
hdr(ws2["A3"], "วัน"); hdr(ws2["B3"], "วันที่")
for j, b in enumerate(BRANCHES):
    hdr(ws2.cell(3, 3 + j), b + ("\n(ปิด อา.)" if b == "หนองด่าน" else ""), BCOL[b], "1F2937", 11)
hdr(ws2["I3"], "รวมเคส\nวันนั้น"); hdr(ws2["J3"], "ยังไม่แก้\n(ของวันนั้น)"); hdr(ws2["K3"], "หมายเหตุหัวหน้า")
ws2.row_dimensions[3].height = 34
for d in range(1, 32):
    r = 3 + d
    day = dt.date(2026, 12, d); wd = day.weekday(); sun = wd == 6
    ws2.row_dimensions[r].height = 19
    bg = "EEF1F5" if sun else ("FFFFFF" if d % 2 == 1 else ALT)
    a = ws2.cell(r, 1, WD[wd]); a.font = F(10, True, "B91C1C" if sun else "1F2937")
    bcell = ws2.cell(r, 2, day); bcell.number_format = "dd/mm/yyyy"; bcell.font = F(10, True, "B91C1C" if sun else "1F2937")
    for j, b in enumerate(BRANCHES):
        cnt = f'COUNTIFS({Q}$B$4:$B${N},$B{r},{Q}$C$4:$C${N},"{b}")'
        cell = ws2.cell(r, 3 + j)
        cell.value = f'=IF({cnt}>0,{cnt},"ปิด")' if (b == "หนองด่าน" and sun) else f'=IF({cnt}=0,"ไม่มี",{cnt})'
        cell.font = F(10)
    ws2.cell(r, 9).value = f'=IF(SUM(C{r}:H{r})=0,"ไม่มี",SUM(C{r}:H{r}))'; ws2.cell(r, 9).font = F(10, True)
    unf = f'COUNTIFS({Q}$B$4:$B${N},$B{r},{Q}$I$4:$I${N},"ยังไม่แก้")'
    ws2.cell(r, 10).value = f'=IF({unf}=0,"ไม่มี",{unf})'; ws2.cell(r, 10).font = F(10, True)
    for j in range(1, 12):
        cell = ws2.cell(r, j); cell.border = BORDER; cell.alignment = C; cell.fill = fill(bg)
    ws2.cell(r, 11).alignment = L
rng = "C4:H34"
ws2.conditional_formatting.add(rng, FormulaRule(formula=['C4="ปิด"'], fill=fill("E5E7EB"), font=F(10, False, "6B7280")))
ws2.conditional_formatting.add(rng, FormulaRule(formula=['OR(C4="ไม่มี",AND(ISNUMBER(C4),C4=0))'], fill=fill("F0FDF4"), font=F(10, False, "156434")))
ws2.conditional_formatting.add(rng, FormulaRule(formula=["AND(ISNUMBER(C4),C4=1)"], fill=fill("FEF3C7"), font=F(10, True, "92400E")))
ws2.conditional_formatting.add(rng, FormulaRule(formula=["AND(ISNUMBER(C4),C4>=2)"], fill=fill("FEE2E2"), font=F(10, True, "991B1B")))
ws2.conditional_formatting.add("I4:J34", FormulaRule(formula=["AND(ISNUMBER(I4),I4>=1)"], font=F(10, True, "991B1B")))
ws2.conditional_formatting.add("I4:J34", FormulaRule(formula=['I4="ไม่มี"'], fill=fill("F0FDF4"), font=F(10, False, "156434")))

foot = [(35, "รวมเคสทั้งเดือน"), (36, "จำนวนวันที่พบเคส (≥1)"), (37, "เคสที่ยังไม่แก้"), (38, "เคสที่ตามเก็บเบอร์แล้ว")]
for rr, lab in foot:
    ws2.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    c = ws2.cell(rr, 1, lab); c.font = F(10, True, NAVY); c.alignment = Alignment(horizontal="right", vertical="center")
    ws2.row_dimensions[rr].height = 20
    for j in range(1, 12):
        cell = ws2.cell(rr, j); cell.border = BORDER; cell.fill = fill("E8EEF6")
        if j > 2: cell.alignment = C; cell.font = F(10, True)
for j in range(6):
    col = get_column_letter(3 + j); b = BRANCHES[j]
    ws2[f"{col}35"] = f"=SUM({col}4:{col}34)"
    ws2[f"{col}36"] = f'=COUNTIF({col}4:{col}34,">0")'
    ws2[f"{col}37"] = f'=COUNTIFS({Q}$C$4:$C${N},"{b}",{Q}$I$4:$I${N},"ยังไม่แก้")'
    ws2[f"{col}38"] = f'=COUNTIFS({Q}$C$4:$C${N},"{b}",{Q}$I$4:$I${N},"ตามเก็บเบอร์แล้ว")'
ws2["I35"] = "=SUM(I4:I34)"; ws2["J35"] = "=SUM(J4:J34)"
ws2["I36"] = '=COUNTIF(I4:I34,">0")'
ws2["I37"] = "=SUM(C37:H37)"; ws2["I38"] = "=SUM(C38:H38)"
ws2.merge_cells("A40:K40")
c = ws2["A40"]; c.value = "สี:  เขียวอ่อน = ไม่มี (ไม่พบเคส/ยังไม่ได้ลง)   |   เหลือง = 1 เคส   |   แดง = 2 เคสขึ้นไป   |   เทา “ปิด” = หนองด่านวันอาทิตย์   |   ค่าในตารางคำนวณจากแท็บ 1 อัตโนมัติ ไม่ต้องพิมพ์เอง"
c.font = F(9, False, "4B5563"); c.fill = fill("F3F4F6"); c.alignment = C
ws2.row_dimensions[40].height = 20
ws2.freeze_panes = "C4"
for col, w in zip("ABCDEFGHIJK", [6, 13, 13, 13, 13, 13, 13, 13, 10, 11, 30]): ws2.column_dimensions[col].width = w
jump(ws2, f'=HYPERLINK("#\'{T1}\'!A1","← ไปหน้าบันทึกรายการ")')
setup(ws2, 1, "A1:K40")

# ---------------- Tab 3 ----------------
title(ws3, "A1:I1", "สรุปเคสขายเครื่องไม่ลงเบอร์โทรศัพท์ รายสาขาและรายพนักงาน — ธันวาคม 2569",
      'ตัวเลขทั้งหมดคำนวณอัตโนมัติจากแท็บ "บันทึกรายการไม่ลงเบอร์" และ "เช็ครายวัน 6 สาขา" — ไม่ต้องกรอกเอง (ยกเว้นชื่อพนักงานในตารางที่ 3)', "A2:I2")
def section(r, text):
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
    c = ws3.cell(r, 1, text); c.font = F(11, True, NAVY); c.alignment = L
    ws3.row_dimensions[r].height = 20
section(3, "ตารางที่ 1  สรุปรายสาขา (ทั้งเดือน)")
t1h = ["สาขา", "วันเปิดทำการ", "เคสทั้งหมด", "ยังไม่แก้", "ตามเก็บเบอร์แล้ว", "ติดต่อไม่ได้", "ยกเว้น/หมายเหตุ", "วันที่พบเคส", "% แก้ไขครบ"]
for j, h in enumerate(t1h): hdr(ws3.cell(4, j + 1), h)
ws3.row_dimensions[4].height = 30
for j, b in enumerate(BRANCHES):
    r = 5 + j; col2 = get_column_letter(3 + j)
    ws3.row_dimensions[r].height = 19
    vals = [b,
            (f"=31-SUMPRODUCT(--(WEEKDAY('{T2}'!$B$4:$B$34)=1))" if b == "หนองด่าน" else 31),
            f'=COUNTIF({Q}$C$4:$C${N},A{r})',
            f'=COUNTIFS({Q}$C$4:$C${N},A{r},{Q}$I$4:$I${N},"ยังไม่แก้")',
            f'=COUNTIFS({Q}$C$4:$C${N},A{r},{Q}$I$4:$I${N},"ตามเก็บเบอร์แล้ว")',
            f'=COUNTIFS({Q}$C$4:$C${N},A{r},{Q}$I$4:$I${N},"ติดต่อลูกค้าไม่ได้")',
            f'=COUNTIFS({Q}$C$4:$C${N},A{r},{Q}$I$4:$I${N},"ยกเว้น/หมายเหตุ")',
            f'=COUNTIF(\'{T2}\'!{col2}4:{col2}34,">0")',
            f'=IF(C{r}=0,"-",E{r}/C{r})']
    for k, v in enumerate(vals):
        cell = ws3.cell(r, k + 1, v); cell.border = BORDER; cell.font = F(10); cell.alignment = C
    ws3.cell(r, 1).fill = fill(BCOL[b]); ws3.cell(r, 1).font = F(10, True)
    ws3.cell(r, 9).number_format = "0%"
r = 11
tot = ["รวมทั้งเดือน", "=SUM(B5:B10)", "=SUM(C5:C10)", "=SUM(D5:D10)", "=SUM(E5:E10)", "=SUM(F5:F10)", "=SUM(G5:G10)", None, '=IF(C11=0,"-",E11/C11)']
for k, v in enumerate(tot):
    cell = ws3.cell(r, k + 1, v); cell.border = BORDER; cell.font = F(10, True, NAVY); cell.fill = fill("E8EEF6"); cell.alignment = C
ws3.cell(r, 9).number_format = "0%"
ws3.row_dimensions[r].height = 20
ws3.row_dimensions[12].height = 8
section(13, "ตารางที่ 2  สรุปรายสัปดาห์ (จำนวนเคสไม่ลงเบอร์ ต่อสาขา)")
for j, h in enumerate(["สัปดาห์", "เอราวัณ", "หนองด่าน", "โคกอิโต้น", "เหมืองแบ่ง", "หนองใหญ่", "พรประเสริฐ", "รวมสัปดาห์"]):
    hdr(ws3.cell(14, j + 1), h, BCOL[h] if h in BCOL else NAVY, "1F2937" if h in BCOL else "FFFFFF")
ws3.row_dimensions[14].height = 22
weeks = [("สัปดาห์ 1 (อ. 1 – อา. 6 ธ.ค.)", 4, 9), ("สัปดาห์ 2 (จ. 7 – อา. 13 ธ.ค.)", 10, 16),
         ("สัปดาห์ 3 (จ. 14 – อา. 20 ธ.ค.)", 17, 23), ("สัปดาห์ 4 (จ. 21 – อา. 27 ธ.ค.)", 24, 30),
         ("สัปดาห์ 5 (จ. 28 – พฤ. 31 ธ.ค.)", 31, 34)]
for i, (lab, a, b_) in enumerate(weeks):
    r = 15 + i; ws3.row_dimensions[r].height = 19
    ws3.cell(r, 1, lab)
    for j in range(6):
        col2 = get_column_letter(3 + j)
        ws3.cell(r, 2 + j, f"=SUM('{T2}'!{col2}{a}:{col2}{b_})")
    ws3.cell(r, 8, f"=SUM(B{r}:G{r})")
    bg = "FFFFFF" if i % 2 == 0 else ALT
    for k in range(1, 9):
        cell = ws3.cell(r, k); cell.border = BORDER; cell.font = F(10, k == 8); cell.alignment = C if k > 1 else L; cell.fill = fill(bg)
r = 20
ws3.cell(r, 1, "รวมทั้งเดือน")
for j in range(7):
    col = get_column_letter(2 + j); ws3.cell(r, 2 + j, f"=SUM({col}15:{col}19)")
for k in range(1, 9):
    cell = ws3.cell(r, k); cell.border = BORDER; cell.font = F(10, True, NAVY); cell.fill = fill("E8EEF6"); cell.alignment = C if k > 1 else L
ws3.row_dimensions[r].height = 20
ws3.row_dimensions[21].height = 8
section(22, "ตารางที่ 3  สรุปรายพนักงาน")
ws3.merge_cells("A23:I23")
c = ws3["A23"]; c.value = 'พิมพ์ชื่อพนักงานในคอลัมน์ A (สะกดให้ตรงกับแท็บ "บันทึกรายการไม่ลงเบอร์") ระบบจะนับเคสของแต่ละคนให้เอง'
c.font = F(9, False, "4B5563", True); c.alignment = L
ws3.row_dimensions[23].height = 18
for j, h in enumerate(["ชื่อพนักงาน", "สาขาหลัก (เลือก)", "เคสทั้งหมด", "ยังไม่แก้", "ตามเก็บเบอร์แล้ว", "ติดต่อไม่ได้", "% แก้ไขครบ", "หมายเหตุ"]):
    hdr(ws3.cell(24, j + 1), h)
ws3.row_dimensions[24].height = 22
S0, S1 = 25, 49
for r in range(S0, S1 + 1):
    ws3.row_dimensions[r].height = 18
    ws3.cell(r, 3, f'=IF(A{r}="","",COUNTIF({Q}$D$4:$D${N},A{r}))')
    for k, st in zip((4, 5, 6), ("ยังไม่แก้", "ตามเก็บเบอร์แล้ว", "ติดต่อลูกค้าไม่ได้")):
        ws3.cell(r, k, f'=IF(A{r}="","",COUNTIFS({Q}$D$4:$D${N},A{r},{Q}$I$4:$I${N},"{st}"))')
    ws3.cell(r, 7, f'=IF(A{r}="","",IF(C{r}=0,"-",E{r}/C{r}))'); ws3.cell(r, 7).number_format = "0%"
    bg = "FFFFFF" if (r - S0) % 2 == 0 else ALT
    for k in range(1, 9):
        cell = ws3.cell(r, k); cell.border = BORDER; cell.font = F(10); cell.alignment = C if k > 1 else L; cell.fill = fill(bg)
ws3.add_data_validation(dv_list(f"{S}$A$12:$A$17", f"B{S0}:B{S1}"))
for b in BRANCHES:
    ws3.conditional_formatting.add(f"B{S0}:B{S1}", CellIsRule(operator="equal", formula=[f'"{b}"'], fill=fill(BCOL[b]), font=F(10, True, "1F2937")))
ws3.conditional_formatting.add(f"D{S0}:D{S1}", CellIsRule(operator="greaterThan", formula=["0"], fill=fill("FEE2E2"), font=F(10, True, "991B1B")))
r = 50
ws3.cell(r, 1, "รวม (ตามรายชื่อที่กรอก)")
for k in range(3, 7):
    col = get_column_letter(k); ws3.cell(r, k, f"=SUM({col}{S0}:{col}{S1})")
ws3.cell(r, 7, f'=IF(C{r}=0,"-",E{r}/C{r})'); ws3.cell(r, 7).number_format = "0%"
for k in range(1, 9):
    cell = ws3.cell(r, k); cell.border = BORDER; cell.font = F(10, True, NAVY); cell.fill = fill("E8EEF6"); cell.alignment = C if k > 1 else L
ws3.row_dimensions[r].height = 20
for col, w in zip("ABCDEFGHI", [32, 16, 13, 13, 17, 13, 18, 14, 13]): ws3.column_dimensions[col].width = w
setup(ws3, 1, "A1:I50")

wb.save(OUT)
print("saved", OUT)
