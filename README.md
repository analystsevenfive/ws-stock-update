# WS Stock Update

ระบบอ่านไฟล์ CSV/XLSX และกรอกเอกสารปรับปรุงเพิ่ม–ลดสินค้าใน WINSpeed อัตโนมัติ

## ติดตั้ง

```powershell
python -m pip install -r requirements.txt
if (!(Test-Path config.ini)) { Copy-Item config.example.ini config.ini }
```

ตรวจสอบว่า path ของ WINSpeed และชื่อสาขาใน `config.ini` ถูกต้องก่อนเริ่มใช้งาน

## ทดสอบตัวอ่านไฟล์

```powershell
python reader.py "tests\demo BK.csv"
```

## รันระบบเฝ้าโฟลเดอร์

ประมวลผลไฟล์ที่อยู่ใน `inbox` หนึ่งรอบแล้วจบ:

```powershell
python watcher.py --once
```

เฝ้าไฟล์ใหม่ต่อเนื่อง (หยุดด้วย Ctrl+C):

```powershell
python watcher.py
```

ระบบทำงานทีละไฟล์และรอจนไฟล์เขียนเสร็จก่อนอ่าน:

- `review` — กรอกและตรวจสอบผ่านในโหมดทดลอง แต่ไม่ได้บันทึก
- `done` — บันทึกจริงสำเร็จเท่านั้น
- `error` — ข้อมูลไม่ถูกต้องหรือ WINSpeed ทำงานไม่สำเร็จ
- `logs/ws-stock-update.log` — ประวัติการทำงาน
- `logs/shots` — ภาพหน้าจอประกอบผลลัพธ์

ชื่อไฟล์ต้องมีรหัสสาขาเพียงหนึ่งรหัสจาก `BB`, `BK`, `PK`, `SM` และรองรับ `.csv`, `.xlsx`, `.xlsm`

ตารางรองรับรายการเกิน 15 แถวโดยเลื่อน DataWindow ทีละแถว ควรทดลองไฟล์ยาวกับ WINSpeed ของแต่ละเครื่องในโหมด `allow_save = false` ก่อนใช้งานจริง เพราะการตอบสนองของ PowerBuilder อาจต่างกันตามเวอร์ชัน

## ความปลอดภัย

ค่าเริ่มต้นใน `config.ini` คือ `allow_save = false` จึงกรอกเพื่อตรวจสอบแล้วปิดโดยไม่บันทึก ห้ามเปิดเป็น `true` จนกว่าจะพัฒนาและทดสอบขั้น Save กับฐานข้อมูลทดสอบเรียบร้อย ปัจจุบันตัวโปรแกรมจะรายงานข้อผิดพลาดหากพยายามใช้ Save จริง

## ทดสอบโปรแกรม

```powershell
python -m unittest discover -s tests -v
```
