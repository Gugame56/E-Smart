# E-Smart Office (Vercel + Google Sheets / Apps Script)

โปรเจกต์นี้ย้ายหน้าเว็บของ **E-Smart Office** มาโฮสต์บน **Vercel** (ผ่าน GitHub) โดยยังคงใช้ **Google Sheets** และ **Google Drive** เดิมเป็นฐานข้อมูลผ่าน Google Apps Script RPC Bridge (`doPost`)

## โครงสร้างโปรเจกต์

- `apps-script/` — โค้ด Google Apps Script ทั้งหมด (`AppScript/`, `Pages/`, `Script/`, `Html/`, `appsscript.json`) รวมถึง `AppScript/RpcBridge.js`
- `public/gas-bridge.js` — ตัวจำลอง `google.script.run`, `google.script.url`, และ `google.script.history` สำหรับฝั่งเบราว์เซอร์
- `api/gas.js` — Vercel Serverless Function (`/api/gas`) ทำหน้าที่ส่งคำสั่งจากหน้าเว็บไปยัง Apps Script Web App
- `scripts/build.mjs` — รวมไฟล์ HTML/CSS/JS จาก `apps-script/Html/Index.html` เป็น `dist/index.html`
- `scripts/dev.mjs` — เซิร์ฟเวอร์ทดสอบบนเครื่อง (`npm run dev`)

## ขั้นตอนการตั้งค่าบน Google Apps Script & Vercel

1. **ตั้งค่า Secret ใน Google Apps Script:**
   - เปิดโปรเจกต์ Apps Script (`1vi2LfVvmMTOgYXQhcWWBVSLGJiegc_we_cKxHL8BuxTTRlK-NRJbz7k0`)
   - ไปที่ **Project Settings (ตั้งค่าโปรเจกต์)** → **Script Properties (คุณสมบัติของสคริปต์)**
   - เพิ่ม Property ชื่อ `GAS_API_SECRET` พร้อมกำหนดรหัสลับแบบสุ่ม (เช่น `e-smart-secret-xxxx`)
   - กด **Deploy → Manage deployments** (หรือสร้าง Deployment ใหม่เป็น Web App, Execute as: `Me`, Who has access: `Anyone`) แล้วคัดลอก Web App URL (`/exec`)

2. **Deploy ขึ้น Vercel:**
   - เชื่อมต่อ Repository `Gugame56/E-Smart` ใน Vercel Dashboard
   - ตั้งค่า **Environment Variables** ใน Vercel Project:
     - `GAS_WEBAPP_URL` = URL ของ Web App (`/exec`) จากขั้นตอนที่ 1
     - `GAS_API_SECRET` = ค่าเดียวกับ `GAS_API_SECRET` ใน Apps Script
   - กด Deploy (Vercel จะรัน `npm run build` และเสิร์ฟไฟล์จาก `dist/` พร้อม `/api/gas` อัตโนมัติ)

3. **ทดสอบบนเครื่อง (Local):**
   ```bash
   cp .env.example .env.local
   # แก้ไข GAS_WEBAPP_URL และ GAS_API_SECRET ใน .env.local
   npm run dev
   ```
