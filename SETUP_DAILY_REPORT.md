# ส่งรายงานประจำวันจากอีเมลเข้า Slip Tracker (ทำครั้งเดียว ~10 นาที)

อีเมล "รายงานประจำวัน LIV CLINIC" จาก `support@medisense.cloud` มียอดขายแยกสาขาและช่องทาง (เงินสด / บัตร / โอน)
ระบบใช้ยอดนี้ **บวกเงินเข้าบัญชีในยอดคงเหลือโดยประมาณ** (`/balance` และข้อความวันที่ 5) — ไม่มีการส่ง LINE รายวัน

สคริปต์รันใน Gmail ของคุณเอง ทุก 1 ชั่วโมง แตะเฉพาะอีเมลจากผู้ส่งและหัวเรื่องนี้ ส่งแล้วติดป้าย `slip-tracker-sent` (ไม่ส่งซ้ำ)

## 1. ตั้งรหัสลับใน Railway
1. คิดรหัสยาว ๆ สุ่ม ๆ อย่างน้อย 32 ตัว (เช่นใช้ password manager สร้าง) — **ห้ามส่งในแชท**
2. Railway → service **slip-tracker-bot** → **Variables** → **New Variable**
   - Name: `DAILY_REPORT_TOKEN` · Value: รหัสนั้น → Save → (ถ้ามีแถบ **Deploy / Apply changes** ด้านบน กดด้วย)

## 2. สร้างสคริปต์ (ด้วยบัญชี Gmail ที่ได้รับรายงาน)
1. เปิด https://script.google.com → **New project** → ตั้งชื่อ `Slip Tracker daily report`
2. ลบโค้ดเดิมในไฟล์ `Code.gs` → วางโค้ดทั้งหมดจากไฟล์ `apps-script/daily-report.gs` ใน repo → 💾 Save
3. ⚙️ **Project Settings** (เฟืองซ้ายมือ) → เลื่อนลง **Script properties** → **Add script property** 2 อัน:
   - `APP_URL` = `https://slip-tracker-bot-production.up.railway.app`
   - `TOKEN` = รหัสเดียวกับข้อ 1
4. กลับไปหน้าโค้ด (<> Editor) → ช่องเลือกฟังก์ชันด้านบนเลือก **`setup`** → กด **▶ Run**
5. Google จะขอสิทธิ์ (อ่าน Gmail, เชื่อมต่อภายนอก, ตั้งเวลา) → **Review permissions** → เลือกบัญชี → ถ้าขึ้น "Google hasn't verified this app" กด **Advanced → Go to Slip Tracker daily report (unsafe)** (เป็นสคริปต์ของคุณเอง) → **Allow**
6. ดู **Execution log** ด้านล่าง — ถ้าไม่มีบรรทัดแดง แปลว่าส่งอีเมลย้อนหลัง 45 วันเข้าระบบแล้ว

## 3. ตรวจในเว็บ
แท็บ **Report** → การ์ด **💸 Where sales money goes** → บรรทัดบนสุดควรขึ้น `📨 Daily sales e-mails: N day(s), last …`
แล้วตรวจว่าแต่ละสาขา เงินโอน / บัตร / เงินสด เข้าบัญชีถูก และใส่ % ค่าธรรมเนียมบัตร

| ข้อความใน Execution log | แปลว่า |
|---|---|
| `→ 401 … wrong token` | `TOKEN` ในสคริปต์ไม่ตรงกับ `DAILY_REPORT_TOKEN` ใน Railway |
| `→ 503 … not set` | ยังไม่ได้ตั้ง `DAILY_REPORT_TOKEN` หรือ Railway ยังไม่ redeploy |
| `→ 422 …` | รูปแบบอีเมลเปลี่ยน — ส่งอีเมลฉบับนั้นให้ผู้ดูแลระบบ |

## ยกเลิก
script.google.com → โปรเจกต์ → ⏰ **Triggers** → ลบ trigger · หรือลบ `DAILY_REPORT_TOKEN` ใน Railway
