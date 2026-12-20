# COT AI Board — เวอร์ชันคลาวด์ (GitHub Actions)

เว็บบอร์ด COT + Elliott Wave ที่อัปเดตเองทุกวันโดยไม่ต้องเปิดคอม
(CFTC รายสัปดาห์ · ราคา/กราฟรายวันจาก Yahoo)

## สิ่งที่ต้องทำครั้งเดียว (3 ขั้น)

1. **สร้าง repo ใหม่** ที่ https://github.com/new
   - ชื่อ: `cot-board-cloud` · เลือก **Public** · ห้ามติ๊กเพิ่ม README
   - กด Create แล้วคัดลอก URL (ลงท้าย `.git`)

2. **รัน `setup.bat`** (ดับเบิลคลิกในโฟลเดอร์นี้)
   - วาง URL ที่คัดลอกมา แล้ว Enter
   - ถ้าถามรหัส GitHub ให้ล็อกอินเองในหน้าต่างที่เด้งขึ้น

3. **เปิด GitHub Pages** ในหน้า repo:
   - Settings → Pages → Source = **GitHub Actions**
   - แท็บ Actions → เลือก `daily-prices` → **Run workflow**
   - รอ ~3 นาที สีเขียว = เสร็จ เปิดเว็บได้ที่
     `https://ชื่อผู้ใช้.github.io/cot-board-cloud/`

## ตารางอัตโนมัติ

| งาน | เวลาไทย | ทำอะไร |
| --- | --- | --- |
| `daily-prices` | ทุกวัน 07:20 | ต่อแถวราคาปิดใหม่ (Yahoo + ECB) แล้วสร้างเว็บใหม่ |
| `weekly-cot` | เสาร์ 08:00 | ดึง CFTC COT สัปดาห์ใหม่ → คำนวณสูตรใน Excel (LibreOffice) → สร้างเว็บ |

- ตาราง GitHub อาจช้าได้ 5–30 นาที (คิวฟรี)
- ถ้า repo ไม่มีความเคลื่อนไหว 60 วัน GitHub จะปิดตารางเอง —
  เข้าแท็บ Actions กด **Enable workflow** ครั้งเดียวก็กลับมา
- กดสั่งเองได้ทุกเมื่อ: Actions → เลือก workflow → Run workflow

## โครงในโฟลเดอร์

```
data/COT_DATA.xlsx      สมุดงาน (สูตรครบ) อัปเดตทุกเสาร์
data/daily_close.csv    ราคาปิดรายวัน (ต้นทางกราฟ + ค่าสหสัมพันธ์)
engine/daily.py         ต่อราคารายวัน
engine/weekly_update.py ใส่ COT สัปดาห์ใหม่ (openpyxl)
engine/recalc.py        คำนวณสูตรทั้งเล่มด้วย LibreOffice
engine/ew_chart.py      วาดกราฟราคา + ZigZag/Fib 4 รูป (อัตโนมัติ)
engine/build_site.py    สร้างหน้าเว็บลง public/
```

> **หมายเหตุ:** repo เป็น Public — ใครมีลิงก์ก็เปิดดูได้ รวมถึงไฟล์ Excel ต้นฉบับ
> ห้ามใส่ข้อมูลส่วนตัว/รหัสผ่านลงในไฟล์เหล่านี้
