# Deploy Streamlit App (วิธีที่ 1: Streamlit Community Cloud)

เอกสารนี้สรุปขั้นตอนแบบจับมือทำสำหรับนำ `it_job_logger_web.py` ขึ้นเป็นเว็บแอปบน Streamlit Cloud

## 0) ต้องมีอะไรบ้าง
- บัญชี GitHub (สมัครฟรีที่ https://github.com)
- ไฟล์ `it_job_logger_web.py` (สคริปต์ของคุณ)
- ไฟล์ในโฟลเดอร์นี้: `requirements.txt`, `.gitignore`

## 1) สร้าง GitHub Repository
1) ล็อกอิน GitHub → คลิกปุ่ม **+** มุมขวาบน → **New repository**
2) ตั้งชื่อ repo (เช่น `it-job-logger-web`) → เลือก **Public** → กด **Create repository**

## 2) อัปโหลดไฟล์ขึ้น GitHub
วิธีง่าย: อัปโหลดผ่านหน้าเว็บ
1) เปิดหน้า repo → คลิก **Add file → Upload files**
2) ลากไฟล์เหล่านี้ใส่กล่องอัปโหลด:  
   - `it_job_logger_web.py`  
   - `requirements.txt`  
   - `.gitignore`  
3) เลื่อนลง → ใส่ข้อความช่อง **Commit changes** (เช่น "initial commit") → กด **Commit changes**

> `.gitignore` จะช่วยกันไม่ให้ไฟล์ Excel ที่แอปสร้าง (เช่น `*.xlsx`) ถูก push ขึ้น repo

## 3) Deploy บน Streamlit Cloud
1) เข้า https://streamlit.io → **Sign in** (เลือกล็อกอินด้วย GitHub)
2) คลิก **New app**
3) เลือก Repository = repo ที่สร้าง, Branch = `main`
4) ใส่ **Main file path** = `it_job_logger_web.py`
5) กด **Deploy**
6) รอสักครู่ จะได้ URL แอปสาธารณะ ใช้งานได้ทุกที่

## 4) อัปเดต/แก้ไขแอป
- แก้โค้ดใน GitHub แล้ว **Commit & Push** → Streamlit จะ redeploy ให้อัตโนมัติ
- ถ้าเพิ่มไลบรารีใหม่ ต้องเพิ่มชื่อแพ็กเกจใน `requirements.txt` ด้วย

## 5) การเก็บไฟล์ Excel
- โฮสต์ฟรีของ Streamlit จะไม่รับประกันการเก็บไฟล์ถาวร (ไฟล์อาจหายเมื่อมีการอัปเดต/รีสตาร์ท)
- แนะนำให้ผู้ใช้กดปุ่ม **ดาวน์โหลดไฟล์** ในแอปเป็นระยะ หรือภายหลังเชื่อมต่อกับพื้นที่เก็บถาวร (เช่น Google Drive/S3)

## 6) แก้ปัญหาที่พบบ่อย
- **ModuleNotFoundError**: ลืมระบุชื่อแพ็กเกจใน `requirements.txt`
- **หน้าเว็บขึ้น Error เรื่องไฟล์/โฟลเดอร์**: ตรวจสอบพาธไฟล์ให้เป็นพาธสัมพัทธ์ (relative path) และมีสิทธิ์เขียน
- **ภาษาไทยเพี้ยน**: บันทึกไฟล์ด้วย UTF-8 (โดยเฉพาะชื่อชีต/คอลัมน์)

เสร็จแล้ว! คุณก็จะได้เว็บแอปใช้งานได้ทุกที่บน URL ที่ Streamlit ให้มา
