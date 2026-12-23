# Timeline จัดซื้อจัดจ้าง (หาผู้รับจ้าง) — ข้อมูลกลางบน Google Apps Script

หน้าเว็บ: https://tracking-documentation.github.io/procure/timeline/
ข้อมูลเก็บใน Google Sheet (ชีต `settings`, `projects`, `holidays`, `progress`, `log`) ผ่าน Apps Script

## ติดตั้ง (ครั้งเดียว)
1. สร้าง Google Sheet ใหม่ → ส่วนขยาย › Apps Script
2. วางโค้ด `Code.gs` · กด + เพิ่มไฟล์สคริปต์ชื่อ `Seed` แล้ววางไฟล์ `Seed.gs` (ข้อมูลตั้งต้น ส่งแยก ไม่อยู่ใน GitHub)
3. เลือกฟังก์ชัน `setup` → Run → อนุญาตสิทธิ์
4. Deploy › New deployment › ประเภท Web app · Execute as **Me** · Who has access **Anyone** → คัดลอก URL `/exec`
5. ใส่ URL ใน `timeline/index.html` ที่ `const TL_API` (หรือเปิดหน้าเว็บด้วย `?api=URL` ครั้งแรก)
6. แก้โค้ดภายหลัง: Deploy › Manage deployments › Edit › Version: New version (URL เดิม)

## สิทธิ์
- ทุกคนที่มีลิงก์อ่านได้ ไม่ต้องล็อกอิน
- รหัสผู้ปรับแผน: แก้ทุกอย่าง · รหัสผู้บันทึกผล: บันทึกได้เฉพาะช่องใน `PROG_FIELDS` (ตอนนี้ช่อง “แบบ”) — ตรวจที่เซิร์ฟเวอร์
- ทุกการบันทึกเก็บประวัติในชีต `log` · กู้ข้อมูลย้อนหลังได้จาก ไฟล์ › ประวัติเวอร์ชัน ของ Google Sheet
- อย่าแชร์ Google Sheet ให้คนทั่วไปแก้ไข ให้แก้ผ่านหน้าเว็บ
