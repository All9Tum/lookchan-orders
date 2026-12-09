# LOOK CHAN Dessert · ระบบรับออเดอร์

เว็บแอปรับออเดอร์อาลัว (กระปุก / ถุง / แพคคู่) สำหรับทีมขาย 3 คน — แอดมินกรอกออเดอร์บนมือถือ หลังบ้านเห็นยอดผลิตและคิวแพ็ค

- หน้าเว็บ: `index.html` (GitHub Pages)
- ฐานข้อมูล: Google Sheet + Apps Script (`apps-script/Code.gs`)
- ตั้งค่า URL ของ Apps Script ใน `config.js`

## ติดตั้ง backend
1. เปิด Google Sheet > ส่วนขยาย > Apps Script วางโค้ดจาก `apps-script/Code.gs`
2. รันฟังก์ชัน `setup` หนึ่งครั้ง (อนุญาตสิทธิ์)
3. Deploy > New deployment > Web app · Execute as: Me · Who has access: Anyone
4. คัดลอก Web app URL ใส่ `config.js`

สลิปโอนเก็บในโฟลเดอร์ Google Drive ชื่อ `LOOK CHAN slips`

## หน้าเว็บ (GitHub Pages)
เผยแพร่จาก branch `gh-pages` → https://all9tum.github.io/lookchan-orders/ (ลิงก์สั้น https://tinyurl.com/lookchan-app)
อัปเดตหน้าเว็บ: `git push origin main && git push origin main:gh-pages`
