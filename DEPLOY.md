# วิธีเอาเว็บขึ้น GitHub Pages

ได้ลิงก์แบบ `https://<ชื่อบัญชี>.github.io/<ชื่อ-repo>/`
เหมือนที่ https://lmpt2marine-dev.github.io/application-vessel-schedule-dashboard/

**ฟรีถาวร ไม่มีวันหมดอายุ ไม่ต้องต่ออายุ ไม่มีวันหลับ** เพราะเป็นไฟล์ HTML ล้วน
ไม่ต้องมี server รัน — เครื่องคุณปิดเว็บก็ยังอยู่

โฟลเดอร์นี้ตั้ง git ไว้ให้แล้ว และ commit แรกเสร็จเรียบร้อย เหลือแค่ต่อกับ GitHub

---

## ตั้งค่าครั้งแรก (~10 นาที)

### 1. สร้าง repo บน GitHub

เข้า https://github.com/new

| ช่อง | ใส่ |
|---|---|
| Repository name | `vessel-schedule-dashboard` (หรือชื่ออื่นที่ชอบ) |
| Public / Private | **Public** (บัญชีฟรีต้อง public ถึงจะใช้ Pages ได้) |
| Add README / .gitignore / license | **ไม่ต้องติ๊กอะไรเลย** |

กด **Create repository**

### 2. เชื่อม repo แล้ว push

เปิด Git Bash หรือ PowerShell ในโฟลเดอร์นี้ แล้วรัน (เปลี่ยน `<ชื่อบัญชี>` กับ `<ชื่อ-repo>`):

```bash
git remote add origin https://github.com/<ชื่อบัญชี>/<ชื่อ-repo>.git
git push -u origin main
```

ครั้งแรกจะเด้ง browser ให้ login GitHub — กด Authorize ให้เรียบร้อย

### 3. เปิด GitHub Pages

ในหน้า repo บน GitHub:

**Settings** → เมนูซ้าย **Pages** → ตั้งค่า:

| ช่อง | เลือก |
|---|---|
| Source | Deploy from a branch |
| Branch | `main` |
| Folder | **`/docs`** ← สำคัญ |

กด **Save** แล้วรอ 1-2 นาที

### 4. เสร็จ

เปิด `https://<ชื่อบัญชี>.github.io/<ชื่อ-repo>/` ได้เลย
ส่งลิงก์นี้ให้ใครก็ได้ ทั้งในและนอกบริษัท

---

## การใช้งานประจำ — อัปเดตตารางเรือ

หลังแก้ไฟล์ Excel เสร็จ **ดับเบิลคลิก `UPDATE_WEB.bat`** จบ

สคริปต์จะสร้างหน้าเว็บใหม่ commit แล้ว push ให้อัตโนมัติ
เว็บอัปเดตภายใน 1-2 นาที

อยากสร้างหลายปี:

```
UPDATE_WEB.bat 2025 2026 2027
```

ถ้าอยากทำเองทีละขั้น:

```bash
python build_static.py 2026
git add -A
git commit -m "update schedule"
git push
```

---

## อัปเดต Actual volume อัตโนมัติ ตอนกด macro ปิดงาน

ข้อมูลเว็บแบ่งเป็น 2 ชั้น อัปเดตคนละจังหวะ:

| ชั้น | มาจาก | อัปเดตเมื่อไหร่ | ใครทำ |
|---|---|---|---|
| แผน (ชื่อเรือ, Berth, LM, วันที่) | `Work plan for LO.xlsm` | ดีเลย์ได้ | เครื่องที่มี Work plan รัน `UPDATE_WEB.bat` |
| ตัวเลขจริง (Actual volume, เวลา IMS) | `CO Card.xlsm` | ทันทีที่ปิดงาน | macro บนเครื่องใครก็ได้ |

ชั้นแผนถูกเก็บไว้ใน `data/vessels.json` ทำให้ build เว็บได้**โดยไม่ต้องมีไฟล์
Excel สักไฟล์** GitHub จึงสร้างเว็บเองได้เมื่อ macro ส่งตัวเลขมา

### ตั้งค่าครั้งเดียว

**1. สร้าง token**

GitHub > Settings > Developer settings > Personal access tokens >
**Fine-grained tokens** > Generate new token

| ช่อง | ใส่อะไร |
|---|---|
| Repository access | Only select repositories > `lmpt1-ship-schedule` |
| Permissions > Repository | **Actions: Read and write** (อันเดียว ไม่ต้องให้อย่างอื่นเลย) |
| Expiration | ตั้งเตือนไว้ในปฏิทินด้วย พอหมดอายุต้องสร้างใหม่ |

> token นี้ **เขียนไฟล์ใน repo ไม่ได้แม้แต่ไฟล์เดียว** ทำได้อย่างเดียวคือ
> สั่งให้ workflow ทำงาน การ commit เป็นหน้าที่ของ `GITHUB_TOKEN` ของ
> workflow เอง ซึ่งไม่มีใครเอาออกไปได้

**2. เอาโค้ดเข้า Excel**

เปิด `CO Card.xlsm` > Alt+F11 > **Insert > Module** > วางเนื้อหาของ
`tools/PublishShipSchedule.bas` ลงไป

> **ห้ามใช้ File > Import File** โปรเจกต์ VBA ของไฟล์นี้ฝัง codepage 1252
> มาแต่เกิด ไม่ว่าจะบันทึกไฟล์เป็น encoding ไหน Import ก็อ่านภาษาไทยเพี้ยน
> และเคยทำ token เพี้ยนจนได้ 401 มาแล้ว การวางผ่าน clipboard ส่งเป็น
> Unicode จึงรอด

**3. ตั้ง token**

Alt+F8 > `SetToken` > วาง token > OK > **Ctrl+S เซฟไฟล์**

token ถูกเก็บเป็น defined name ซ่อนในตัวไฟล์ ไม่ได้อยู่ในโค้ด ดังนั้น
วางโค้ดทับกี่รอบก็ไม่หาย และเปลี่ยน token ทีหลังไม่ต้องแก้โค้ด

**4. ทดสอบ**

Alt+F8 > `TestPublishNow` จะเด้งกล่องบอกทีละชั้นว่าผ่านถึงไหน:
เจอชีตมั้ย > เก็บได้กี่ลำ > JSON หน้าตายังไง > token ขึ้นต้นด้วยอะไร > HTTP เท่าไหร่

> HTTP 204 แปลว่า GitHub **รับคำสั่งแล้ว** เท่านั้น ยังไม่ได้แปลว่าข้อมูลถูก
> ถ้าข้อมูลผิดรูปแบบจะไปตายบน GitHub ซึ่ง Excel มองไม่เห็น ต้องไปดูที่
> https://github.com/chytq/lmpt1-ship-schedule/actions

**5. ต่อเข้ากับ macro เดิม**

ใน `CreateUnloadingOperationsEmail` เติมบรรทัดนี้ก่อน `End Sub`:

```vb
    Call PublishActualVolume
```

เท่านี้ทุกครั้งที่มีคนกดสร้างอีเมลปิดงาน ตัวเลขของเรือ 25 ลำล่าสุดจะถูกส่งขึ้น
GitHub แล้วเว็บจะอัปเดตเองใน 1-2 นาที ถ้าส่งไม่สำเร็จ (เน็ตล่ม/token หมดอายุ)
macro จะแจ้งเตือนแต่**ไม่ทำให้ขั้นตอนสร้างอีเมลพัง**

### ด่านกันพลาด

ฝั่ง GitHub ตรวจทุกค่าก่อนเผยแพร่ (`tools/apply_figures.py`) ถ้าไม่ผ่านจะหยุด
ทันทีและ**ไม่แตะเว็บของเดิม**:

- ปริมาณต้องอยู่ใน 0-300,000 m3 / เวลาขนถ่าย 0-240 ชม. / ramp 0-48 ชม.
- ส่งมาเกิน 300 ลำต่อครั้ง = ผิดปกติ ตีกลับ
- JSON พัง หรือเลข cargo ไม่ถูกต้อง = ตีกลับ
- เลข cargo ที่ยังไม่มีในชั้นแผน = ข้ามไปเฉย ๆ (เดี๋ยวรอบหน้าก็เจอ)
- ถ้าตัวเลขเหมือนเดิม = ไม่สร้าง commit

### อัปเดตชั้นแผน

เวลาเพิ่มเรือใหม่ / แก้ Berth / แก้ Loading Master ใน Work plan ให้รัน
`UPDATE_WEB.bat` บนเครื่องที่มีไฟล์นั้น เหมือนเดิมทุกอย่าง — มันจะอัปเดตทั้ง
เว็บและ `data/vessels.json` ให้พร้อมกัน

## เรื่องที่ต้องรู้

**repo เป็น public** — ใครก็เห็นทั้งโค้ดและข้อมูลตารางเรือ
(ไฟล์ Excel ต้นฉบับ **ไม่ได้** ขึ้นไปด้วย มีแต่หน้าเว็บที่ render แล้ว)
ถ้าอยากให้ repo เป็น private แต่ยังใช้ Pages ได้ ต้องใช้บัญชีแบบเสียเงิน
(GitHub Pro $4/เดือน หรือใช้บัญชี Organization ของบริษัท)

**ข้อมูลบนเว็บนิ่ง** — ไม่ได้อ่าน Excel สดแบบตอนรันบนเครื่อง
ต้องกด `UPDATE_WEB.bat` ทุกครั้งที่ตารางเปลี่ยน ถึงจะอัปเดต

**สร้างล่วงหน้าทุกเดือน** — ปุ่มเลือกเดือน/ปีบนเว็บใช้ได้ปกติ
เพราะ build ไว้ครบทั้ง 12 เดือนของแต่ละปีที่ระบุ

---

## ทางเลือกอื่นที่ไม่ใช่ GitHub Pages

| วิธี | ค่าใช้จ่าย | ข้อมูลอัปเดตเอง | ข้อสังเกต |
|---|---|---|---|
| **GitHub Pages** (แนะนำ) | ฟรี | ไม่ (กดปุ่มอัปเดต) | ไม่มีวันหลับ ไม่ต้องดูแล |
| Netlify Drop | ฟรี | ไม่ | ลากโฟลเดอร์ `docs` ไปวางที่ app.netlify.com/drop ได้ลิงก์ทันที ไม่ต้องสมัคร |
| Cloudflare Pages | ฟรี | ไม่ | เหมือน GitHub Pages ต่อกับ repo เดียวกันได้ เร็วกว่าในไทย |
| PythonAnywhere | ฟรี | ใช่ (อัปโหลดผ่าน /admin) | ต้องกดต่ออายุทุก 3 เดือน |
| Server บริษัท | ขอ IT | ใช่ (อ่าน shared drive สด) | เสถียรสุด อ่าน Excel ตรงจาก network drive ได้ |
| Render free | ฟรี | ไม่แน่นอน | ไฟล์อัปโหลดหายตอน restart + หลับหลังไม่มีคนเข้า 15 นาที |

ถ้าอยากได้แบบ **อ่าน Excel สดโดยไม่ต้องกดอัปเดต** ต้องใช้ตัวที่รัน Python ได้
(PythonAnywhere หรือ server บริษัท) — ดูหัวข้อ "หน้าผู้ดูแล" ใน README.md
