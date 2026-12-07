# tool-for-katai

สคริปต์ดึง **Test Steps** จาก Jira (Zephyr) แล้วสร้างไฟล์ Excel จาก `src/Template.xlsx` ให้อัตโนมัติ
ใช้ได้ทั้ง **macOS / Windows** และเลือกได้ว่าจะใช้ **Chrome** หรือ **Edge**

---

## ติดตั้ง

ต้องมี [Node.js](https://nodejs.org/) (v20 ขึ้นไป) และ [pnpm](https://pnpm.io/)

```bash
pnpm install
```

ต้องมี Google Chrome หรือ Microsoft Edge ติดตั้งในเครื่อง

---

## วิธีใช้

### 1. Login ครั้งแรก (ทำครั้งเดียวต่อ browser)

```bash
pnpm make "<jira-url>" --only-login
```

- เลือก browser (1 = Chrome, 2 = Edge)
- จะเปิด browser ขึ้นมา → **login Jira ให้เรียบร้อย** → ปิด browser
- ครั้งต่อไป browser ที่เลือกจะจำการ login ไว้

> Chrome กับ Edge ใช้โปรไฟล์แยกกัน ถ้าเปลี่ยน browser ต้อง login ใหม่อีกครั้ง

### 2. สร้างไฟล์ Excel

```bash
pnpm make "<jira-url>"
```

สคริปต์จะถาม 2 อย่าง:

```
เลือก browser ที่จะใช้:
  1) Chrome
  2) Edge
กรอกหมายเลข (ค่าเริ่มต้น 1): 1
กรอกจำนวนวินาทีที่จะรอให้หน้าโหลด (ค่าเริ่มต้น 15): 10
```

- **browser**: กด Enter = Chrome
- **จำนวนวินาที**: เวลารอให้หน้า Jira โหลด ถ้าเน็ตช้า/ข้อมูลเยอะให้ใส่มากขึ้น (กด Enter = 15 วินาที)

เมื่อเสร็จ ไฟล์จะถูกบันทึกที่ `src/test-steps/<วันที่ เวลา>.xlsx` และส่งแจ้งเตือนเข้า Discord

> ใส่ URL ใน `"..."` เสมอ เพราะ URL ของ Jira มักมีตัวอักษรพิเศษ เช่น `?` `&`

---

## ตั้งค่าเพิ่มเติม (ไม่บังคับ)

| Environment variable  | ใช้ทำอะไร                                                   |
| --------------------- | ----------------------------------------------------------- |
| `BROWSER_PATH`        | ระบุ path ของ browser เอง กรณีสคริปต์หาไม่เจอ              |
| `DISCORD_WEBHOOK_URL` | เปลี่ยน Discord webhook ที่ใช้แจ้งเตือน                      |

ตัวอย่าง:

```bash
# macOS
BROWSER_PATH="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" pnpm make "<jira-url>"
```

```powershell
# Windows (PowerShell)
$env:BROWSER_PATH="C:\Program Files\Google\Chrome\Application\chrome.exe"; pnpm make "<jira-url>"
```

---

## แก้ปัญหาที่พบบ่อย

| อาการ                                              | วิธีแก้                                                                                    |
| -------------------------------------------------- | ------------------------------------------------------------------------------------------ |
| `ไม่พบ iframe ของ test steps`                      | ยังไม่ได้ login → รัน `--only-login` ก่อน หรือเพิ่มจำนวนวินาทีที่รอ                         |
| `ไม่พบ chrome/edge`                                | ตั้งค่า `BROWSER_PATH`                                                                     |
| `เชื่อมต่อ browser ที่ port 9222 ไม่ได้`             | สคริปต์จะลองเชื่อมต่อซ้ำ 30 วินาทีอยู่แล้ว ถ้ายังไม่ได้ ให้ปิด browser ที่เปิดค้างแล้วรันใหม่ |
| `Cannot read properties of undefined (reading 'goto')` | แก้แล้วในเวอร์ชันนี้ (สร้างแท็บใหม่ให้อัตโนมัติ) ถ้ายังเจอให้ปิด browser ที่ค้างแล้วรันใหม่ |
| จำนวนแถวไม่ครบ                                     | เพิ่มจำนวนวินาทีที่รอ                                                                     |

> **Port 9222 ถูกใช้อยู่?** ถ้ามี Chrome/Edge ที่เปิดด้วย `--remote-debugging-port=9222` ค้างอยู่ สคริปต์อาจไปเชื่อมกับตัวนั้นแทน ให้ปิดทุกหน้าต่างก่อนรัน
>
> - macOS: `lsof -i :9222` เพื่อดูว่าโปรแกรมไหนใช้อยู่
> - Windows: `netstat -ano | findstr 9222`

---

## การทำงานโดยสรุป

1. เปิด Chrome/Edge ด้วยโปรไฟล์แยก (`<temp>/playwright-profile-<browser>`) พร้อม debug port 9222
2. เชื่อมต่อด้วย Playwright (ลองซ้ำจนกว่า browser จะพร้อม) และเปิด Jira URL
3. รอตามจำนวนวินาทีที่กรอก แล้วหา iframe ของ Zephyr (url มี `/test_steps/`)
4. อ่านข้อมูลแต่ละแถว → คัดลอก `Template.xlsx` → เขียนข้อมูลลง sheet `TC` และเพิ่ม sheet ของแต่ละ step
5. แจ้งเตือน Discord แล้วปิด browser

---

## โครงสร้างไฟล์

```
src/
  Template.xlsx        # ต้นแบบ Excel
  test-steps/          # ไฟล์ผลลัพธ์ที่สร้างขึ้น
tests/
  make-test-step.ts    # สคริปต์หลัก
```

ค่าที่ปรับได้ (เช่น selector, แถวเริ่มต้นใน Excel, จำนวน sheet ใน template) อยู่ที่ส่วน **Config** ด้านบนของ `tests/make-test-step.ts`
