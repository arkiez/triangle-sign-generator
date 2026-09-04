# Design: Workspace Studio UI Redesign and GitHub Updater

**วันที่:** 2026-09-04
**สถานะ:** อนุมัติขอบเขตฟีเจอร์; แยก implementation plan เป็น 2 ชุด
**โปรเจกต์:** Triangle Sign Generator
**เวอร์ชันปัจจุบัน:** 1.5.0

## สรุป

ปรับหน้าหลักของโปรแกรมสร้างป้ายสามเหลี่ยมเป็น **Workspace Studio** แบบสองบานหน้าต่าง: ฝั่งซ้ายเป็นพื้นที่ตั้งค่าที่จัดกลุ่มและพับเก็บได้ ฝั่งขวาเป็นตัวอย่างเอกสารที่มองเห็นตลอดเวลา พร้อมเพิ่มระบบตรวจสอบและติดตั้งเวอร์ชันใหม่จาก GitHub Releases แบบไม่บล็อกการใช้งานและต้องให้ผู้ใช้ยืนยันก่อนติดตั้ง

ไฟล์ mockup ที่ใช้ตรวจหน้าตาอยู่ที่ [mockup/ui-redesign.html](../../../mockup/ui-redesign.html) และ design tokens อยู่ที่ [design-system/triangle-sign-generator/MASTER.md](../../../design-system/triangle-sign-generator/MASTER.md)

## บริบทจาก project ปัจจุบัน

- `app.py` เป็น GUI หลักด้วย Tkinter มีโหมดทีละคน/นำเข้ารายชื่อ, แบบป้าย 1/2, โลโก้, ตัวอย่าง, บันทึก DOCX, เปิด Word, PDF และพิมพ์
- `merge_engine.py` รับผิดชอบการ merge template DOCX และการจัดการขนาดข้อความ/โลโก้
- `data_io.py` อ่าน Excel/CSV และ normalize ชื่อหัวตารางภาษาไทย/อังกฤษ
- `word_io.py` ใช้ Word COM สำหรับเปิด, PDF, พิมพ์ และ PyMuPDF สำหรับ preview PDF
- build ปัจจุบันเป็น PyInstaller one-file EXE โดย `build_exe.bat` ตั้งชื่อไฟล์ตาม `APP_VERSION`
- ไฟล์ build ที่ใช้งานอยู่คือ `dist/TriangleSign-v1.5.0.exe`; ไฟล์เวอร์ชันเก่าถูกย้ายออกจาก workspace เพื่อไม่ให้ปะปนกับชุดปัจจุบัน

## เป้าหมาย

1. ลดการ scroll และลดความรู้สึกว่าเป็นฟอร์มยาว โดยคง workflow เดิมที่ผู้ใช้คุ้นเคย
2. ทำให้ข้อมูลที่กำลังจะสร้างและผลลัพธ์อยู่ในบริบทเดียวกัน
3. ทำให้สถานะของ preview, export, validation และ update อธิบายได้และกู้คืนได้
4. ใช้ palette ที่ผู้ใช้อนุมัติเป็นภาษาภาพหลักทั้งระบบ
5. ให้ผู้ใช้ตรวจสอบ/ติดตั้ง release ใหม่จาก repository `arkiez/triangle-sign-generator` ได้โดยไม่ต้องเข้าเว็บเองทุกครั้ง

## นอกขอบเขต

- ไม่เปลี่ยนรูปแบบข้อมูล Excel/CSV หรือชื่อ merge field ของ template
- ไม่เปลี่ยน engine การสร้าง DOCX, Word COM, PDF หรือการพิมพ์ในงาน redesign นี้
- ไม่เพิ่ม login, telemetry, analytics หรือบริการ backend ใหม่
- ไม่ติดตั้งอัปเดตแบบเงียบ และไม่บังคับให้เชื่อมต่ออินเทอร์เน็ตเพื่อสร้างเอกสาร
- ไม่เปลี่ยนรูปแบบการแจกจ่ายหลักจาก one-file EXE ใน release แรกของ updater

## ฟีเจอร์ที่อนุมัติสำหรับรอบนี้

ฟีเจอร์ทั้งห้านี้ออกแบบสำหรับการใช้งานภายในสำนักงาน เก็บการตั้งค่าไว้ในเครื่อง และไม่มีขั้นตอน login หรือบริการออนไลน์เพิ่มเติม

### 1. Preset / ชุดการตั้งค่า

ผู้ใช้สร้างชื่อชุดการตั้งค่า เช่น `ป้ายฝ่ายบุคคล` หรือ `ป้ายประชุม` แล้วเรียกใช้ซ้ำจากหน้า Workspace ได้ ชุดการตั้งค่าประกอบด้วยแบบป้าย, ค่าฟอนต์, สถานะ/ตำแหน่ง/ขนาดโลโก้ และ `export_profile_id` ที่เลือกใช้ แต่ไม่เก็บชื่อบุคคลหรือแถวข้อมูลส่วนตัวไว้ใน preset

- เก็บใน `%LOCALAPPDATA%\TriangleSignGenerator\presets.json`
- มี `ค่าเริ่มต้น`, `บันทึกเป็นชุดใหม่`, `เขียนทับ`, `ทำสำเนา` และ `ลบ` พร้อม confirmation
- ถ้า preset อ้างถึงไฟล์โลโก้ที่ไม่มีแล้ว ให้โหลดค่าที่เหลือและแสดงคำเตือนแก้ไขได้ ไม่ทำให้โปรแกรมเปิดไม่ได้
- การกดใช้ preset ต้องอัปเดต preview และ validation state โดยไม่ลบข้อมูลที่ผู้ใช้กรอกอยู่จนกว่าจะยืนยัน

### 2. ตรวจสอบข้อมูลรายชื่อ Batch

เมื่อเลือกไฟล์ Excel/CSV โปรแกรมอ่าน header ผ่านกฎ normalize ที่มีอยู่ใน `data_io.py` แล้วตรวจข้อมูลเป็นรายแถว:

- ตรวจ field ที่จำเป็นตามแบบป้ายที่เลือก
- trim ช่องว่างและแจ้งค่าที่ว่าง, header ที่ไม่รู้จัก และแถวที่ซ้ำ
- ถือว่าแถวซ้ำเมื่อค่าที่ normalize แล้วของ `ชื่อ + ตำแหน่ง + หน่วยงาน` เหมือนกัน
- แสดงสถานะ `ผ่าน`, `ต้องแก้ไข`, `ซ้ำ` ในตาราง พร้อมข้อความสาเหตุ
- ปุ่มสร้างไฟล์รวม/แยกถูกป้องกันเมื่อมีแถวผิด และมีทางเลือกที่ผู้ใช้กดยืนยันเองว่า `สร้างเฉพาะรายการที่ถูกต้อง`
- ให้แก้ไขค่าบนตารางแล้วตรวจซ้ำโดยไม่ต้องเลือกไฟล์ใหม่

### 3. Preview หลายหน้า

ในโหมดนำเข้ารายชื่อ preview แสดงจำนวนรายการ/จำนวนหน้า, thumbnail ของแต่ละรายการ และกระดาษของรายการที่เลือก ผู้ใช้คลิกแถวหรือ thumbnail เพื่อดูข้อมูลก่อน export ได้

- รายการที่มี validation error แสดงสถานะใน thumbnail และเปิดดูสาเหตุได้
- render งานหนักแบบ background; UI แสดง progress และยัง scroll/เลือกข้อมูลส่วนอื่นได้เมื่อปลอดภัย
- preview ใช้ output model เดียวกับการสร้าง DOCX/PDF เพื่อไม่ให้ภาพตัวอย่างกับไฟล์จริงใช้ค่าคนละชุด
- thumbnail watermark `ตัวอย่าง` ไม่ถูกส่งออกไป และมี `พอดีกระดาษ`/zoom ที่ใช้ร่วมกับ single mode

### 4. รูปแบบการส่งออก (Export Profile)

Export profile คือชุดกติกาการบันทึกไฟล์ที่ตั้งชื่อและเลือกใช้ซ้ำได้ แยกจาก preset เพื่อให้เปลี่ยนรูปแบบการส่งออกโดยไม่ต้องเปลี่ยนหน้าตาป้าย

แต่ละ profile เก็บ:

- รูปแบบไฟล์หลัก: DOCX หรือ PDF เมื่อ capability พร้อม
- วิธีรวมไฟล์: ไฟล์เดียว หรือแยกไฟล์ต่อราย
- รูปแบบชื่อไฟล์ เช่น `{name}_{position}` พร้อมการแทนค่าอักขระที่ Windows ใช้ไม่ได้
- โฟลเดอร์ปลายทางล่าสุด/ค่าเริ่มต้น
- นโยบายไฟล์ซ้ำ: ถามทุกครั้ง, เติม timestamp, หรือข้ามรายการ

profile เก็บเฉพาะการตั้งค่าใน `%LOCALAPPDATA%\TriangleSignGenerator\export_profiles.json` ไม่เก็บข้อมูลบุคคล หากโฟลเดอร์เดิมหายให้ fallback ไปยัง dialog เลือกโฟลเดอร์และแจ้งเหตุผล

### 5. Update Center ผ่าน GitHub

ใช้การออกแบบ updater ในหัวข้อ `GitHub updater design` ด้านล่างเป็น source of truth: ตรวจ release stable แบบ background, ดาวน์โหลด asset ที่ตรง version, ตรวจ SHA-256, ขอคำยืนยัน และติดตั้งผ่าน helper พร้อม fallback ไปหน้าดาวน์โหลดเมื่อสิทธิ์ไม่พอ

Update Center เป็นส่วนรองของงานเอกสาร: ไม่บล็อก startup, ไม่ส่งข้อมูลเอกสารไปภายนอก และไม่ทำงานอัตโนมัติหลังดาวน์โหลดโดยไม่มีการยืนยัน

## ลำดับการทำงานรวม

```text
เปิดโปรแกรม
  ├─ โหลด preset/export profile และ session ล่าสุด (ถ้ามี)
  ├─ แสดง Workspace + preview ให้ใช้งานก่อน
  └─ ตรวจ GitHub เบื้องหลังโดยไม่ block

เลือกแบบป้าย/ชุดการตั้งค่า
  ├─ โหมดทีละคน → ตรวจ field → render preview → export
  └─ โหมดรายชื่อ → อ่าน/normalize → validate รายแถว → preview thumbnails → export เฉพาะรายการที่ยืนยัน
```

Preset และ export profile เป็นข้อมูลการตั้งค่าแยกจากข้อมูลบุคคล ส่วน preview, validation และ export ต้องรับ state ชุดเดียวกันจาก Workspace เพื่อป้องกันผลลัพธ์ไม่ตรงกัน

## แนวทางที่เลือก

### Workspace Studio แบบสองบานหน้าต่าง

หน้าต่างขั้นต่ำ 1024 × 680 px และเป้าหมาย 1180 × 760 px แบ่งเป็น:

- **App bar 64–68 px:** triangle mark, ชื่อโปรแกรม, เวอร์ชัน, สถานะ และปุ่ม `ตรวจสอบอัปเดต`
- **Setup pane ประมาณ 420 px:** หัวข้อ, ตัวเลือกแบบป้าย/โหมดข้อมูล, ข้อมูลหลัก, accordion สำหรับตัวเลือกเสริม และ action bar ด้านล่าง
- **Preview pane:** toolbar ของ preview, กระดาษตัวอย่าง, zoom, และ status footer

ฝั่งซ้าย scroll ได้เฉพาะเนื้อหาตั้งค่าเมื่อพื้นที่ไม่พอ ส่วน preview toolbar, กระดาษ และ action bar ยังอยู่ในตำแหน่งที่คาดเดาได้ การจัดวางจะ stack ฝั่งตั้งค่าก่อนฝั่ง preview เมื่อหน้าต่างแคบมาก แต่ห้ามซ่อน preview หรือ action หลัก

### ตัวเลือกที่พิจารณาแล้ว

1. **Wizard หลายขั้น:** ช่วยลดสิ่งรบกวนในแต่ละหน้า แต่ทำให้สลับกลับไปแก้ข้อมูลและเทียบกับ preview ยาก
2. **Command center/dashboard:** รวมทุกอย่างไว้บนหน้าเดียว แต่ทำให้โปรแกรมเอกสารดูซับซ้อนและเพิ่มภาระการตัดสินใจ
3. **Workspace Studio:** รักษาโครงสร้างการทำงานเดิม, preview อยู่ข้างข้อมูล, ลดความสูงด้วยการพับตัวเลือกเสริม จึงเลือกแนวทางนี้

## Visual design

### Palette ที่อนุมัติ

สีจากภาพอ้างอิงถูกตั้งเป็น token กลางดังนี้:

| Token | Hex | บทบาท |
|---|---|---|
| `--color-primary` | `#EB7D00` | ปุ่มหลัก `สร้างตัวอย่าง` และการกระทำสำคัญ |
| `--color-on-primary` | `#2E2910` | ตัวอักษร/ไอคอนบนปุ่มสีส้ม |
| `--color-ink` | `#2E2910` | app bar, heading, ข้อความหลัก |
| `--color-secondary` | `#2C5745` | selected state, สถานะพร้อมใช้งาน, action รอง |
| `--color-highlight` | `#EBE3A7` | selected surface, callout, segmented control |

ใช้ utility tokens สำหรับพื้นหลังและขอบ: `#F8F7F0` (background), `#FFFFFF` (surface), `#FCFBF6` (field), `#D8D1A4` (border), `#655F47` (muted), `#B42318` (error)

การตัดสินใจด้าน contrast:

- ข้อความบนปุ่มสีส้มใช้ `#2E2910` ไม่ใช้สีขาว เพราะสีขาวบน `#EB7D00` ไม่ผ่านเป้าหมาย contrast 4.5:1 สำหรับข้อความปกติ
- ข้อความสีเข้มใช้บน surface สีขาว/ครีม และข้อความสีขาวใช้บน app bar สี `#2E2910` หรือพื้น forest `#2C5745`
- focus state ใช้เส้นขอบสีส้ม 2 px และ offset 2 px ไม่พึ่งสีเพียงอย่างเดียว

### Typography และ iconography

- ใช้ `Kanit` ที่มีอยู่ใน `fonts/` เพื่อให้โปรแกรม desktop ใช้งานแบบ offline ได้ และใช้ fallback `Leelawadee UI`, `Tahoma`, `Segoe UI`
- Title 20 px bold, section heading 15 px bold, body/control 13 px, hint/status 11 px
- ไอคอนเป็น outline vector ที่ชุดเดียวกัน โดย implementation ใน Tkinter ใช้ Canvas drawing ขนาดเล็กหรือ path ที่ bundle ไว้
- ห้ามใช้ emoji เป็น icon ของปุ่ม, accordion, preview, status หรือ app bar

### Component rules

- **App bar:** dark ink, triangle mark, ชื่อโปรแกรม, version, status pill, update action
- **Segmented control:** ใช้เฉพาะแบบป้ายและโหมดข้อมูล, สูงอย่างน้อย 36 px, state ที่เลือกใช้ forest พร้อมข้อความสีขาว
- **Section:** surface สีขาว, border 1 px, radius 10 px, padding 16 px; ข้อมูลเปิดเป็นค่าเริ่มต้น, โลโก้และรูปแบบตัวอักษรพับเก็บ
- **Field:** label อยู่เหนือช่องกรอก, ช่องที่จำเป็นมีคำว่า `จำเป็น`, validation แสดงข้อความและแนวทางแก้ใต้ช่อง
- **Primary button:** orange fill + ink text, สูง 36–40 px; secondary เป็น surface สีขาว/โปร่งใส + border
- **Preview:** พื้นที่ canvas สีอ่อน, กระดาษสีขาว, toolbar มี zoom และ `พอดีกระดาษ`; watermark `ตัวอย่าง` ไม่ถูกส่งออกไปในไฟล์จริง
- **Motion:** ใช้เฉพาะ transition สั้น 150–200 ms; ไม่ใช้ gradient, glassmorphism, glow หรือ hover ที่ทำให้ layout ขยับ และเคารพ reduced-motion เมื่อระบบตรวจพบได้

## User flow และ state

### เปิดโปรแกรม

1. แสดงหน้าหลักและทำให้ฟอร์มใช้งานได้ก่อน
2. หลังหน้าต่างแสดงแล้ว จึงเริ่มตรวจสอบ GitHub แบบ background
3. ถ้าตรวจสอบสำเร็จแต่ไม่มีเวอร์ชันใหม่ ไม่เปิด modal; แสดงสถานะสั้น ๆ ใน app bar/status
4. ถ้า network ใช้งานไม่ได้ ให้แสดงสถานะ retry แบบไม่รบกวน และยังสร้าง DOCX ได้ตามปกติ

### สร้าง preview และเอกสาร

1. ผู้ใช้เลือกแบบป้ายและโหมดข้อมูล
2. ผู้ใช้กรอกข้อมูลหรือเลือกไฟล์ Excel/CSV
3. กด `สร้างตัวอย่าง`; ปุ่มเปลี่ยนเป็นสถานะกำลังทำงานและงานหนักอยู่ off the UI thread
4. สำเร็จแล้ว preview สะท้อนข้อมูลล่าสุดและ status เป็น `สร้างตัวอย่างแล้ว`
5. หากข้อมูลไม่ครบ ให้คงค่าที่กรอกไว้, ชี้ช่องที่ต้องแก้, และไม่ล้างข้อมูลผู้ใช้
6. `บันทึก DOCX`, `เปิดใน Word`, `ส่งออก PDF`, `พิมพ์` ใช้ action เดิมและแสดง progress/success/error ในบริเวณ status เดียวกัน

### สถานะที่ต้องมีใน UI

| พื้นที่ | สถานะ | พฤติกรรม |
|---|---|---|
| Preview | ว่าง | แสดงไอคอนเอกสารแบบเวกเตอร์, คำแนะนำถัดไป |
| Preview | กำลังสร้าง | แสดง progress/ข้อความ, ป้องกัน action ที่ชนกัน |
| Preview | พร้อมใช้งาน | แสดงกระดาษตัวอย่างและข้อมูลล่าสุด |
| Preview | ผิดพลาด | บอกสาเหตุสั้น ๆ, ปุ่ม `ลองอีกครั้ง`, แนวทางกู้คืน |
| Update | กำลังตรวจสอบ | ปุ่ม disabled ชั่วคราว, หน้าหลักยังใช้งานได้ |
| Update | ล่าสุดแล้ว | แสดง `เป็นเวอร์ชันล่าสุด`, ไม่เปิด modal |
| Update | มีเวอร์ชันใหม่ | แสดง version, สรุป release note, ขนาดไฟล์ และตัวเลือกติดตั้ง/เปิดหน้าดาวน์โหลด |
| Update | กำลังดาวน์โหลด | แสดง progress และ `ยกเลิก`, ไม่ปิดโปรแกรมเอง |
| Update | พร้อมติดตั้ง | ขอคำยืนยันก่อนปิดโปรแกรมและแทนที่ EXE |
| Update | offline/error | แสดง `ตรวจสอบอีกครั้ง`, ไม่ทำให้ workflow เอกสารหยุด |

## GitHub updater design

### แหล่งข้อมูล release

ใช้ public endpoint:

```text
GET https://api.github.com/repos/arkiez/triangle-sign-generator/releases/latest
```

request มี `Accept: application/vnd.github+json`, `User-Agent: TriangleSignGenerator/<current-version>` และ timeout 10 วินาที การตอบกลับที่ใช้คือ `tag_name`, `name`, `body`, `html_url`, `published_at` และ `assets[]` โดยเลือก release ที่เป็น stable เท่านั้น

### Version comparison

- version ปัจจุบันมาจากค่ากลางเดียวกับที่แสดงใน app bar และ build filename
- ตัด prefix `v` จาก `tag_name` แล้วเปรียบเทียบเป็น SemVer `major.minor.patch`
- ไม่แจ้ง prerelease และไม่ downgrade แม้ release จะเก่ากว่า
- tag ที่ผิดรูปแบบ, release ที่ไม่มี EXE หรือ checksum ที่ขาดหาย ถือเป็น update error ที่กู้คืนได้

### การตรวจสอบอัตโนมัติ

- ตรวจครั้งแรกหลังหน้าต่างแสดง โดยไม่ block main thread
- throttle การตรวจอัตโนมัติไม่เกินหนึ่งครั้งต่อ 24 ชั่วโมง
- เก็บ metadata แบบไม่ระบุตัวตนไว้ที่ `%LOCALAPPDATA%\TriangleSignGenerator\update.json`: `last_checked_at`, `last_result`, `last_seen_version`
- ปุ่ม `ตรวจสอบอัปเดต` ตรวจทันทีและข้าม throttle ได้
- ไม่ส่งข้อมูลผู้ใช้, path ของเอกสาร, ชื่อ, หรือข้อมูล telemetry ไป GitHub

### Download และความถูกต้องของไฟล์

1. เลือก asset ชื่อ `TriangleSign-vX.Y.Z.exe` ให้ตรงกับ version ที่ตรวจพบ
2. เลือก checksum asset ชื่อ `TriangleSign-vX.Y.Z.exe.sha256`
3. ดาวน์โหลดแบบ stream ไปยังโฟลเดอร์ชั่วคราวเฉพาะงานใน `%TEMP%`
4. คำนวณ SHA-256 ของไฟล์ที่ดาวน์โหลดและเทียบกับ checksum ก่อนเปิดไฟล์ใด ๆ
5. ถ้า checksum ไม่ตรง ให้ลบ staging file ที่สร้างในงานนั้น, แจ้งข้อผิดพลาด, และไม่แตะ EXE ปัจจุบัน
6. ถ้า asset หาย, response ไม่สมบูรณ์, disk เต็ม, หรือ network หลุด ให้คงโปรแกรมเดิมและเสนอ `เปิดหน้าดาวน์โหลด`

### Install แบบให้ผู้ใช้ยืนยัน

ใช้ self-hosted helper mode สำหรับ PyInstaller one-file EXE:

1. หลัง checksum ผ่าน ให้ผู้ใช้เห็นขนาดไฟล์/เวอร์ชันและกดยืนยัน `ดาวน์โหลดและติดตั้ง`
2. โปรแกรมคัดลอกตัวเองไปเป็น helper ชั่วคราวใน `%TEMP%` แล้วเปิด helper ด้วย argument ที่ตรวจสอบแล้ว: PID เดิม, path ของ staged EXE, target EXE และ version
3. โปรแกรมหลักปิดตามปกติ
4. helper รอจน PID เดิมหายไป แล้วสำรอง target เดิมเป็นไฟล์ชั่วคราว, ใช้ `os.replace` แทนที่แบบ atomic เท่าที่ Windows อนุญาต, ลบ staging/backup เมื่อสำเร็จ และเปิด EXE ใหม่
5. ถ้า target เขียนไม่ได้เพราะสิทธิ์, โปรแกรมยังเปิดอยู่, ไฟล์ถูกล็อก, หรือ helper ทำงานไม่สำเร็จ ให้ restore backup ถ้ามีและเปิดหน้า release เพื่อให้ติดตั้งด้วยตนเอง
6. source-mode ที่รันผ่าน Python จะไม่พยายามแทนที่ `.py`; ให้เปิดหน้า release หรือดาวน์โหลด asset แทน

ไม่มีการติดตั้งจนกว่าผู้ใช้จะยืนยัน และไม่มีการปิดโปรแกรมระหว่างการตรวจสอบหรือดาวน์โหลด

### Release contract และ CI

เมื่อสร้าง tag `vX.Y.Z` บน repository:

- CI ต้องตรวจว่า tag ตรงกับ `APP_VERSION`
- สร้าง `TriangleSign-vX.Y.Z.exe` ด้วย PyInstaller one-file พร้อม templates, fonts, splash และ dependency ที่มีอยู่
- สร้าง `TriangleSign-vX.Y.Z.exe.sha256`
- สร้าง GitHub Release แบบ stable พร้อม release notes และ upload assets ทั้งสองไฟล์
- CI ต้องมี smoke test ที่ import modules, สร้าง DOCX แบบไม่ใช้ Word และตรวจว่า asset/checksum ถูกสร้างครบ
- workflow ต้องไม่ publish release จาก branch ที่ไม่มี tag version ที่ถูกต้อง

## ผลกระทบต่อโค้ดที่วางแผนไว้

งาน implementation จะแยก concern โดยไม่ย้าย logic merge ที่ทำงานอยู่:

- `app.py`: ประกอบ Workspace Studio, binding state, background callbacks และ update banner/dialog
- `ui_theme.py` หรือชั้น theme ที่เหมาะสม: รวม color/font/spacing tokens และ factory ของ control ที่ใช้ร่วมกัน
- `preset_store.py`: อ่าน/เขียน/validate preset แบบ local และจัดการ missing logo path
- `export_profiles.py`: model, persistence และ filename rendering สำหรับ export profile
- `batch_validation.py`: normalize/validate รายแถว, duplicate detection และผลลัพธ์ที่ UI แสดงได้โดยไม่ผูกกับ Tkinter
- `preview_model.py`: state ของ single/batch preview, thumbnail metadata และ selected row โดยใช้ output data ชุดเดียวกับ export
- `update_service.py`: endpoint, timeout, SemVer comparison, release asset selection, stream download และ SHA-256 verification; ไม่มี import Tkinter
- `update_runner.py`: staging, self-hosted helper mode, wait-for-process, backup/replace/relaunch และ fallback
- `tests/test_preset_store.py`, `tests/test_export_profiles.py`, `tests/test_batch_validation.py` และ `tests/test_preview_model.py`: ทดสอบ model/store/validation ด้วย temporary directories และ fake render results
- `tests/test_update_service.py` และ `tests/test_update_runner.py`: ทดสอบด้วย fake HTTP/file/process seams ไม่เรียก GitHub จริงในการทดสอบปกติ
- `build_exe.bat`: ใช้ version source เดียว, สร้าง asset ที่ชื่อแน่นอน และมีโหมด CI ที่ไม่ใช้ `pause`
- `.github/workflows/release.yml`: build, checksum, smoke test และ publish GitHub Release
- `README_TH.txt`: วิธีใช้งานหน้าตาใหม่, ความต้องการ Word, และวิธี fallback เมื่อติดตั้งอัปเดตอัตโนมัติไม่ได้

เพื่อให้แต่ละส่วนทดสอบและ review ได้เป็นอิสระ จะแตกเป็นสอง implementation plans: (1) Workspace + preset/batch/preview/export profile และ (2) GitHub updater + release CI โดย plan ที่สองจะใช้ update-status interface จาก plan แรก

## เกณฑ์ยอมรับ

### UI redesign

- เปิดโปรแกรมแล้วเห็น template/mode, ข้อมูลหลัก, ปุ่มสร้างตัวอย่าง และ preview ในหน้าต่างเดียวที่ขนาดเป้าหมาย
- ฝั่งข้อมูลหลักเปิดเป็นค่าเริ่มต้น; logo และ typography พับเก็บ; switching template/mode ไม่ทำให้ tab order เสีย
- preview สะท้อนข้อมูลล่าสุด, มี empty/loading/ready/error state และไม่ทำให้ Tkinter ค้างระหว่างงานหนัก
- palette หลักใช้ครบตาม token; ปุ่มส้มใช้ข้อความ `#2E2910`; ไม่มี emoji icon; focus state เห็นชัด
- คำสั่งเดิมสำหรับ DOCX, Word, PDF และ Print ยังทำงานได้
- preset บันทึกและเรียกใช้ซ้ำได้โดยไม่เก็บข้อมูลบุคคลในไฟล์ preset
- batch validation ระบุแถวผิด/ซ้ำ, แก้ไขในตารางได้ และต้องมี explicit confirmation ก่อนข้ามแถวผิด
- preview หลายหน้าแสดง thumbnail, selected row และจำนวนหน้าที่สอดคล้องกับ output
- export profile สร้างชื่อไฟล์ตาม pattern, จัดการไฟล์ซ้ำตามนโยบาย และ fallback เมื่อโฟลเดอร์เดิมใช้ไม่ได้

### GitHub updater

- startup check ทำงานเบื้องหลังและไม่ขัดขวางการสร้างเอกสารเมื่อ GitHub ใช้งานไม่ได้
- manual check ข้าม throttle ได้และแสดง latest/up-to-date/update-available/error อย่างชัดเจน
- update available เลือก asset ที่ตรง version, ตรวจ SHA-256 ก่อน install และไม่แก้ EXE หาก checksum ไม่ตรง
- การติดตั้งต้องมี explicit confirmation, ปิดโปรแกรมผ่าน helper, replace/relaunch ได้ หรือ restore/fallback ได้เมื่อสิทธิ์ไม่พอ
- release workflow สร้าง EXE และ checksum ตามชื่อที่ updater คาดหวัง และตรวจ tag กับ application version

## การแยก implementation plan

1. `2026-09-04-workspace-studio-features.md` — UI redesign, state model, preset, batch validation, multi-page preview และ export profile
2. `2026-09-04-github-updater.md` — update service, download/checksum, self-hosted helper, UI status integration และ release workflow

## แผนตรวจสอบก่อนส่งมอบ

1. เปิด mockup ที่ `mockup/ui-redesign.html` และทดสอบ segmented control, accordion, zoom, preview state และ update banner
2. รัน unit tests ของ version parsing, asset selection, checksum, throttle และ failure paths
3. รัน smoke test สร้าง DOCX แบบ single/batch โดยไม่พึ่ง network
4. ทดสอบ manual บน Windows: เปิด/บันทึก/preview/PDF/print, keyboard traversal, resize window และ offline GitHub
5. ทดสอบ release ใน staging repository หรือ release asset ที่ไม่ใช่ production ก่อนเปิดใช้กับผู้ใช้จริง
