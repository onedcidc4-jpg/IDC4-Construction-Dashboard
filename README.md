# INET-IDC4 Construction Project Dashboard (GitHub Pages + Google Sheets)

ชุดไฟล์นี้ปรับให้ใช้งานบน **GitHub Pages** ได้โดยตรง โดยใช้ **Google Sheets (ผ่าน Google Apps Script Web App)** เป็นฐานข้อมูลแบบ **2 ทาง (อ่าน + บันทึกอัตโนมัติ)** ไม่ต้องเปิดเครื่อง Node.js / localhost ทิ้งไว้

## โครงสร้างไฟล์
- `index.html` — หน้า Landing Page (INET) + Dashboard หลัก (Dark Glass + Gantt + S-Curve + Two-Way Google Sheets Sync)
- `assets/idc4-hero.jpg` — ภาพมุมสูงอาคาร INET-IDC4
- `assets/inet-logo.png` — โลโก้ INET (Internet Thailand Public Company Limited)
- `.nojekyll` — ป้องกัน GitHub Pages ไม่ให้ตัดไฟล์/โฟลเดอร์ออก
- `google-apps-script/Code.gs` — โค้ด Backend สำหรับวางใน Google Sheets

## ขั้นตอนติดตั้ง (ทำครั้งเดียว ~5 นาที)

### ขั้นตอนที่ 1: ตั้งค่า Google Sheets + Apps Script
1. สร้าง Google Sheet ใหม่ (เช่นตั้งชื่อ `IDC4_Construction_DB`)
2. กดเมนู **Extensions → Apps Script**
3. ลบโค้ดเดิมออกทั้งหมด แล้วคัดลอกโค้ดจากไฟล์ `google-apps-script/Code.gs` ไปวาง → กด **Save**
4. กด **Deploy → New deployment**
   - กดรูปเฟืองเลือก **Web app**
   - **Execute as:** `Me`
   - **Who has access:** `Anyone` (หรือเฉพาะคนในองค์กรที่อนุญาตให้เข้าถึง)
5. กด **Deploy** → อนุญาตสิทธิ์ (Authorize access) → คัดลอก **Web app URL** (ลงท้ายด้วย `/exec`)

### ขั้นตอนที่ 2: นำขึ้น GitHub Pages
1. สร้าง Repository ใหม่บน GitHub (เช่น `idc4-construction-dashboard`)
2. อัปโหลดไฟล์ทั้งหมดในโฟลเดอร์นี้ขึ้น Repository (ให้ `index.html` อยู่ที่ระดับบนสุด/root)
   - *(แนะนำ)* หากต้องการให้ทุกคนที่เปิดลิงก์ GitHub Pages เชื่อม Google Sheet เดียวกันอัตโนมัติ ให้เปิด `index.html` แล้วใส่ Web App URL ในบรรทัด:
     ```js
     const DEFAULT_SHEETS_API_URL = "https://script.google.com/macros/s/YOUR_DEPLOY_ID/exec";
     ```
3. ไปที่ **Settings → Pages**
   - Source: **Deploy from a branch**
   - Branch: `main` / `/ (root)` → กด **Save**
4. รอ 1–2 นาที จะได้ลิงก์ `https://<username>.github.io/<repo-name>/`

### ขั้นตอนที่ 3: ส่งข้อมูลเริ่มต้น 34 งานเข้า Google Sheet
1. เปิดหน้าเว็บ → กด **เข้าสู่เว็บไซต์** → กดปุ่ม **JSON / Google Sheets**
2. วาง Web App URL (ถ้ายังไม่ได้ใส่ใน `DEFAULT_SHEETS_API_URL`)
3. กดปุ่ม **บันทึกข้อมูลทั้งหมดขึ้น Sheets** — ระบบจะสร้างแท็บ `Tasks` (34 งานจริง) และ `Snapshots` (4 สัปดาห์ตั้งต้น) ใน Google Sheet ให้อัตโนมัติ
4. หลังจากนี้ทุกครั้งที่แก้ `%`, เพิ่ม/ลบงาน, บันทึกปัญหาหน้างาน หรือบันทึก Snapshot ระบบจะซิงค์ขึ้น Google Sheet อัตโนมัติทันที

> หมายเหตุ: ช่องเก็บข้อมูล Google Sheet จำกัดไม่เกิน 50,000 ตัวอักษร/เซลล์ ระบบจึงซิงค์ข้อความ หมายเหตุ ความรุนแรง ตัวเลข และ Snapshot ได้เต็มที่ ส่วนรูปภาพขนาดใหญ่จะเก็บไว้ในเบราว์เซอร์ (`localStorage`) เมื่ออยู่บน GitHub Pages เพื่อไม่ให้เกินขีดจำกัดเซลล์
