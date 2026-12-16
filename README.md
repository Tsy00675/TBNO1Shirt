# ระบบสั่งจองเสื้อ TO BE NUMBER ONE ปี 2027 (อำเภอท่าสองยาง)

ระบบรับจองเสื้อออนไลน์ จัดการสต็อก กระทบยอดบัญชี (แยกยอดโอน vs เงินสดหน้างาน) และเชื่อมต่อ LINE OA (`@759iuyzn`) บน Google Apps Script + Google Sheets

## โครงสร้างไฟล์
- `Code.gs` : Backend Google Apps Script (API, LINE Webhook, Gemini AI, Google Sheets DB)
- `Index.html` : Frontend Web App (หน้าสั่งจอง, เช็กสถานะ/แนบสลิป, ยอดจองหน่วยงาน, แอดมินแดชบอร์ด, รายงาน A4)
- `.gitignore` : ป้องกันการเผลออัปโหลดไฟล์รหัสลับหรือไฟล์ระบบขึ้น GitHub

## ข้อแนะนำด้านความปลอดภัย
- **ตั้งค่า Repository บน GitHub เป็น Private เท่านั้น**
- เก็บค่าลับ (LINE Channel Access Token, Gemini API Key, รหัส PIN เจ้าหน้าที่) ไว้ในชีต `Settings` บน Google Sheets โดยตรง ไม่ต้องใส่ลงในโค้ด

## วิธี Deploy บน Google Apps Script
1. เปิดโปรเจกต์ Google Apps Script ของระบบ
2. นำเนื้อหาจาก `Code.gs` และ `Index.html` ไปวางทับไฟล์เดิมแล้วบันทึก
3. กด **Deploy > Manage deployments > Edit (ไอคอนดินสอ) > Version: New version > Deploy**
