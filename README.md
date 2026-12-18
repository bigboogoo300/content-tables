# Nut-Mobile 6-Branch Daily Social Content Planner (`nutphone`)

ระบบวางแผนและสร้างตารางคอนเทนต์โซเชียลรายวันสำหรับร้านมือถือ **"นัท-โมบาย" ทั้ง 6 สาขา** (วันละ 6 โพสต์/สาขา: รูป 3 + วิดีโอ 3 ในเวลางาน `08:30–18:00 น.`)

อ่านวิธีคิดและกติกาทั้งหมดได้ที่ [phone-shop-content-method.md](phone-shop-content-method.md)

## โครงสร้างโปรเจกต์

```text
.
├── README.md
├── phone-shop-content-method.md          # คู่มือวิธีคิด กติกา และพร็อมต์สำหรับทำต่อ
└── phone-shop-content/
    ├── generate_plan.py                  # สคริปต์หลักสร้างตารางคอนเทนต์ได้ทุกเดือน/ปี
    ├── topics_data.py                    # คลังหัวข้อ 7 หมวด + ฮุก/ข้อความบนภาพ + ขั้นตอน 5 ข้อ
    ├── audit_dec.py                      # สคริปต์ตรวจตาราง ธ.ค. 2569 และสร้างฉบับอัปเกรด (v2)
    ├── config/
    │   ├── branches.json                 # รายชื่อ 6 สาขา / พื้นที่ / แฮชแท็ก (แก้ชื่อสาขาจริงได้ที่นี่)
    │   └── special_days.json             # วันพิเศษประจำแต่ละเดือน (รองรับ 2026-12, 2027-01, ...)
    ├── output/
    │   ├── dec2569_history.json          # ประวัติหัวข้อ ธ.ค. 2569 (ใช้กันซ้ำเดือนถัดไป)
    │   ├── jan2570_history.json          # ประวัติหัวข้อ ม.ค. 2570 (ใช้กันซ้ำเดือน ก.พ. 2570)
    │   ├── audit_dec2569_report.json     # รายงานผลตรวจตาราง ธ.ค. 2569
    │   ├── safe_update_2026_12_from_d18/ # ชุด writeCells เฉพาะ D:G (18–31 ธ.ค.) ไม่ทับ H:K
    │   └── safe_update_2027_01_from_d1/  # ชุด writeCells เฉพาะ D:G (1–31 ม.ค. 2570)
    └── (สคริปต์เดิมเก็บไว้อ้างอิง: build.py, build_nov.py, newtopics.py, steps.py, fmt.py, nt.json, w0..w5.json)
```

## การติดตั้งและใช้งาน

ต้องใช้ Python 3.10+ และ `openpyxl`:

```bash
pip install openpyxl
```

### 1. สร้างตารางคอนเทนต์เดือนใหม่ (เช่น กุมภาพันธ์ 2570)

1. เพิ่มวันพิเศษของเดือน `2027-02` (เช่น ตรุษจีน 6 ก.พ., วาเลนไทน์ 14 ก.พ.) ใน `phone-shop-content/config/special_days.json`
2. รันคำสั่งเดียวเพื่อสร้างไฟล์ `.xlsx` ครบ 9 แท็บ (พร้อมกันซ้ำจากเดือน ม.ค. 2570):

```bash
python3 phone-shop-content/generate_plan.py \
  --year 2027 \
  --month 2 \
  --exclude-history phone-shop-content/output/jan2570_history.json \
  --save-history phone-shop-content/output/feb2570_history.json \
  --safe-update-from-day 1 \
  --out phone-shop-content/output/content_plan_feb2570.xlsx
```

### 2. แก้ชื่อสาขาจริง / ชื่ออำเภอ
แก้ไขไฟล์ `phone-shop-content/config/branches.json` แล้วรัน `generate_plan.py` ใหม่ ชื่อสาขาและพื้นที่จะถูกใส่ลงในแท็บสาขา แคปชัน และคำแนะนำอัตโนมัติ

### 3. ตรวจและสร้างตาราง ธันวาคม 2569 (v2) ซ้ำ
```bash
python3 phone-shop-content/audit_dec.py
```

## แท็บที่ได้ในไฟล์ Excel / Google Sheets (9 แท็บ)
1. **`คู่มือพนักงาน`**: กติกา 7 หมวด, เวลาโพสต์ `09:00–17:30`, วิธีถ่าย/ตัดต่อ และข้อควรระวัง PDPA/ราคาผ่อน/IMEI
2. **`สาขา 1` – `สาขา 6`**: คอลัมน์ `A:K`, แยกสีตามช่วงเวลา, Dropdown สถานะในคอลัมน์ `H`, ขีดฆ่าอัตโนมัติเมื่อเลือก `โพสต์แล้ว` และแช่แข็งคอลัมน์ `A:B` + แถวหัวตาราง
3. **`คลังหัวข้อสำรอง`**: คลังหัวข้อทั้ง 7 หมวดให้พนักงานสลับใช้เมื่อวันนั้นไม่มีเคสลูกค้าจริง
4. **`สรุปภาพรวม`**: แดชบอร์ดเจ้าของร้านพร้อมสูตร `COUNTIF` นับความคืบหน้าแต่ละสาขา + สัดส่วนกลุ่มเป้าหมายและหมวดคอนเทนต์
