# วิธีเอาเว็บระบบพัสดุขึ้น Cloud

ไฟล์ในโฟลเดอร์นี้พร้อม deploy แล้ว:

- `app.py` ระบบเว็บหลัก
- `static/` หน้าเว็บและโลโก้
- `templates/` ไฟล์ Word ต้นฉบับ
- `number_files/` ไฟล์ Excel เลขที่
- `requirements.txt` รายการไลบรารี Python
- `render.yaml` ค่าเริ่มต้นสำหรับ Render

## วิธีง่ายสุด: ใช้ Render

1. สมัครหรือเข้าเว็บ Render
2. เอาโฟลเดอร์ `outputs/pasadu-app` ขึ้น GitHub
3. ใน Render กด `New` แล้วเลือก `Web Service`
4. เลือก GitHub repo ที่อัปโหลดไว้
5. ถ้าอัปโหลดทั้งโปรเจกต์ใหญ่ ให้ตั้ง `Root Directory` เป็น `outputs/pasadu-app`
6. ตั้งค่า:
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `python app.py`
7. กด Deploy
8. Render จะให้ลิงก์เว็บ เช่น `https://pasadu-school-app.onrender.com`

## เรื่องข้อมูลที่ครูทุกคนเห็นร่วมกัน

เว็บนี้ตอนนี้เก็บข้อมูลเลขที่ในไฟล์ Excel ในโฟลเดอร์ `number_files/`

ถ้า deploy แบบธรรมดา ข้อมูลอาจหายเมื่อ Cloud restart หรือ deploy ใหม่ได้ ควรเลือกอย่างใดอย่างหนึ่ง:

1. ใช้ Persistent Disk ของ Cloud แล้วเก็บ `number_files/` ไว้ใน disk ถาวร
2. เปลี่ยนระบบเลขที่ไปใช้ Google Sheets เป็นฐานข้อมูลกลาง
3. ใช้ฐานข้อมูลจริง เช่น PostgreSQL ถ้าต้องการระบบใหญ่ขึ้น

ถ้าต้องการให้ครูทุกคนเปิดได้ตลอดจากนอกโรงเรียน แนะนำ Cloud + Google Sheets หรือ Cloud + Database มากกว่าเปิดจากคอมส่วนตัว
