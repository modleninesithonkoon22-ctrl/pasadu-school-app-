# ตั้งค่าเมนูบันทึกเลขที่ให้ใช้ Google Sheets

## สิ่งที่ต้องมี

1. Google Sheets ที่แปลงจากไฟล์ Excel แล้ว
2. Service Account JSON จาก Google Cloud
3. แชร์ Google Sheets ให้ email ของ service account เป็น `Editor`
4. เปิดใช้ Google Drive API ถ้าต้องการให้ปุ่ม `ขึ้นปีงบใหม่` สำเนาไฟล์ปีใหม่ได้

## วิธีตั้งค่าในแอพ

ลิงก์ที่ได้รับ:

```text
https://docs.google.com/spreadsheets/d/1bE-hXEvIWJgENhQGQPy7zepimERkLnys/edit
```

Sheet ID คือ:

```text
1bE-hXEvIWJgENhQGQPy7zepimERkLnys
```

1. คัดลอกไฟล์ `.env.example` เป็น `.env`
2. เปิด `.env`
3. ใส่ `GOOGLE_SHEET_ID`
   - เอาจาก URL Google Sheets
   - ตัวอย่าง URL:
     `https://docs.google.com/spreadsheets/d/1abcDEF123456/edit`
   - ค่า Sheet ID คือ `1abcDEF123456`
4. ใส่ชื่อไฟล์ที่จะแสดงในเว็บ เช่น:
   `GOOGLE_SHEET_NAME=เลข69`
5. วางไฟล์ service account เป็น:
   `google-service-account.json`
6. เปิด Google Sheets แล้วกด Share
7. แชร์ให้ email ในไฟล์ service account เช่น:
   `xxxx@xxxx.iam.gserviceaccount.com`
8. ให้สิทธิ์เป็น `Editor`
9. รีสตาร์ตเว็บ

## เปิด Google Drive API สำหรับปุ่มขึ้นปีงบใหม่

ถ้ากด `ขึ้นปีงบใหม่` แล้วไม่สำเร็จ ให้เปิด API นี้ในโปรเจกต์เดียวกับ service account:

```text
https://console.developers.google.com/apis/api/drive.googleapis.com/overview?project=987877477962
```

กด `Enable` แล้วรอสักครู่ จากนั้นลองกดปุ่มในเว็บอีกครั้ง

## ถ้ามีหลายปีงบ

ใช้ `GOOGLE_SHEETS_MAP` ใน `.env` เช่น:

```text
GOOGLE_SHEETS_MAP={"เลข69":"SHEET_ID_69","เลข70":"SHEET_ID_70"}
GOOGLE_SERVICE_ACCOUNT_FILE=google-service-account.json
```

จากนั้นในเว็บจะมีตัวเลือก `เลข69`, `เลข70` เหมือนเลือกไฟล์ Excel เดิม

## หมายเหตุ

- เมื่อเปิด Google Sheets แล้ว เมนูบันทึกเลขที่จะอ่าน/เขียนจาก Google Sheets
- ปุ่มอัปโหลด Excel และลบไฟล์ปีงบไม่ใช้กับ Google Sheets โดยตรง
- ปุ่มขึ้นปีงบใหม่จะสำเนา Google Sheet เดิมเป็นไฟล์ปีใหม่ และล้างรายการเก่าให้เมื่อเปิด Google Drive API แล้ว
