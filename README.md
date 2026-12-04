# ICD — แยก SHED NO. (LKB / BMT / SCT) จากเอกสารขาเข้าทั้งลำ

เว็บ: https://rattanao.github.io/ICD/

ใส่ไฟล์ทั้งลำ (ชื่ออะไรก็ได้ ดูจากเนื้อหา) แล้วเลือก SHED NO. → ได้ชุดเอกสารเฉพาะ SHED นั้นแบบที่ระบบพิมพ์

| SHED | ชื่อไฟล์ | PlaceDelivery | REMARK ตามกฎ | ตัวแดง |
|---|---|---|---|---|
| 0332 | `lkb` | THLKR | สินค้าทั่วไป BY TRAIN · DG (CLASS / UN) และ REEFER BY TRUCK | MF `LKB (ESCO GATE 2)` ทุกหน้า · CNTRS `(ESCO GATE 2)` ใต้ THLKR เหนือเส้น (เลือก GATE 2 / 8) |
| 0110 | `bmt` | THBMT | BY BARGE | MF PORT OF DISCHARGE `LAEM CHABANG` ตามด้วย `/ BMT` สีแดง |
| 0302 | `sct` | THSCT | BY TRUCK | MF PORT OF DISCHARGE `LAEM CHABANG` ตามด้วย `/ SCT` สีแดง |

## ไฟล์ที่ได้

- `clis_<code> (1).txt` (CLIS 325) · `clis_<code> (2).txt` (CLIS 775 มีหัว PSKV, แถวสุดท้าย `Y`) · `clis_<code> (1).xml` (`<LastEntry>Y` ตัวสุดท้าย)
- `mman-<code>.txt` / `.xml` — B/L ของ SHED พร้อมตู้, B/L สุดท้าย `Y`, ReceivedControlNumber จาก CLIS ถ้ามี (ไม่มีก็คงตามเดิม)
- `mf-<code>.pdf` / `.xls` — B/L ของ SHED ตัดหมายเหตุ SHED / ประเทศ / CARGO MOVEMENT / TAX ID, PORT TOTAL ใหม่, หน้า GRAND TOTAL
- `cntrs-<code>.pdf` / `.xls` — เฉพาะ SHED NUMBER นั้น, ITEM เริ่ม 1, Port Of Delivery, Total Summary ของ SHED

## REMARK

REMARK ทุกตู้ต้องมีข้อความ — ถ้าว่าง หน้าเว็บขึ้นเตือนเป็นแถวสีแดง กด **เติม BY.. ตามกฎ** หรือเลือกเองทีละตู้
แล้วเติมให้ครบใน CLIS ทุกไฟล์ (txt 325 / 775 / xml) และต่อท้าย REMARK ใน CNTRS

## ตรวจว่าทุกไฟล์ตรงกัน

ตู้ (CLIS / MMAN / MF / CNTRS) · B/L (MMAN / MF) · น้ำหนัก (CLIS / CNTRS) · REMARK (CLIS / CNTRS)

## Excel ที่เหมือนระบบทุกจุด

ไฟล์ .xls จากเว็บมีค่าครบตามตำแหน่งเดิมแต่ไม่มีเส้น / สี — ถ้าต้องการแบบเดียวกับระบบ (เส้นประคั่น B/L, แถบเทา, ฟอนต์) ใช้สคริปต์ (ต้องมี Excel):

```
python -X utf8 scripts/split_shed.py <job folder> --shed 0332 [--gate 2|8] [--fill-remark] [--remark CNTR="BY TRUCK"]
```

ไฟล์ถูกประมวลผลในเบราว์เซอร์เท่านั้น ไม่มีการอัปโหลด · Project by Ms. Rattana Mudlae, Import DOC.
