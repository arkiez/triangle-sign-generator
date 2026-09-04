# Workspace Studio — Page Rules

> **PROJECT:** Triangle Sign Generator
> **PAGE:** Main document-generation workspace
> **STATUS:** Approved direction; implementation follows the design spec

This page overrides only the layout and interaction details below. All colors, typography, accessibility, and forbidden patterns come from `MASTER.md`.

## User job

Create one or many triangular name signs, inspect the result, then export or open the generated document. A user should understand the next action within five seconds of opening the app.

## Screen anatomy

```text
┌──────────────────────────────────────────────────────────────────────────────┐
│ triangle mark  สร้างป้ายสามเหลี่ยม   v1.5.0   พร้อมใช้งาน  ตรวจสอบอัปเดต     │
├───────────────────────────────┬──────────────────────────────────────────────┤
│ ตั้งค่าป้าย                    │ ตัวอย่างเอกสาร                  100%  − + │
│ คำอธิบายสั้น                   │                                              │
│ [แบบป้าย] [โหมดข้อมูล]         │            ┌──────────────┐                  │
│                                 │            │  ป้ายตัวอย่าง │                  │
│ ข้อมูล                    ^     │            │ นายสมชาย... │                  │
│   ชื่อ       [................] │            │ ผู้อำนวยการ │                  │
│   ตำแหน่ง   [................] │            └──────────────┘                  │
│   หน่วยงาน  [................] │                                              │
│ โลโก้/ตรา                >     │ สถานะ: พร้อมสร้าง                             │
│ รูปแบบตัวอักษร           >     │                                              │
│                                 ├──────────────────────────────────────────────┤
│ [สร้างตัวอย่าง]  [บันทึก DOCX] │ เคล็ดลับ: กรอกข้อมูลแล้วกดสร้างตัวอย่าง       │
└───────────────────────────────┴──────────────────────────────────────────────┘
```

### App bar

- Left: triangle mark, `สร้างป้ายสามเหลี่ยม`, and a one-line product descriptor.
- Right: `v1.5.0`, status pill, and `ตรวจสอบอัปเดต`.
- When an update is available, show a small orange dot and text `มีเวอร์ชันใหม่` without taking focus automatically.

### Setup pane

1. Intro title and short explanation.
2. Segmented controls: `แบบ 1 — ชื่อ + ตำแหน่ง/หน่วยงาน` and `แบบ 2 — ชื่ออย่างเดียว`; `ทีละคน` and `นำเข้ารายชื่อ`.
3. `ข้อมูล` section expanded by default. Single mode exposes name, position, and organization. Batch mode replaces it with file selection, row count, a compact table, and output grouping.
4. `โลโก้/ตรา` section collapsed by default. Toggle, choose/remove image, position, and dimensions are shown only when opened.
5. `รูปแบบตัวอักษร` section collapsed by default. Preserve current supported font-size controls; expose only controls that affect the selected template.
6. Bottom action bar: orange `สร้างตัวอย่าง`; secondary `บันทึก DOCX`; overflow/secondary actions for `เปิดใน Word`, `ส่งออก PDF`, and `พิมพ์`.

### Preview pane

- Toolbar title `ตัวอย่างเอกสาร`, zoom readout, zoom out/in, and `พอดีกระดาษ`.
- Empty state: vector document icon, `ยังไม่มีตัวอย่าง`, and one sentence explaining the action.
- Ready state: rendered paper with the current name data and a small `ตัวอย่าง` watermark that is not included in output.
- Rendering state: progress indicator and `กำลังสร้างตัวอย่าง...`; actions remain disabled only when unsafe.
- Error state: concise reason, `ลองอีกครั้ง`, and a path to inspect the source data.
- Footer status: `พร้อมสร้าง`, `กำลังสร้าง`, `สร้างสำเร็จ`, or `ต้องแก้ไขข้อมูล`.

## Update interaction on this page

- Startup: after the main window is visible, check GitHub in the background. Do not show a modal on success or network failure.
- Idle: app bar shows current version and `ตรวจสอบอัปเดต`.
- Checking: button label becomes `กำลังตรวจสอบ...` and is disabled; status remains non-blocking.
- Up to date: show `เป็นเวอร์ชันล่าสุด` in the status area and restore the button.
- Available: show `มีเวอร์ชันใหม่ vX.Y.Z` with a notification/banner containing release notes summary, file size, and `ดาวน์โหลดและติดตั้ง` / `เปิดหน้าดาวน์โหลด`.
- Downloading: show progress and a cancel action. The current app remains usable until replacement is ready.
- Ready to install: ask for explicit confirmation, close the app, let the helper replace the frozen EXE, then relaunch it.
- Offline/error: show a non-blocking muted status with `ตรวจสอบอีกครั้ง`; document generation remains available.

## Responsive and window behavior

- At 1180 × 760, both panes are visible without a full-window scroll.
- At 1024 × 680, the setup pane keeps 400 px and the preview pane keeps at least 480 px; setup content scrolls internally.
- If the OS window becomes narrower, stack setup above preview and keep the action bar visible after setup content.
- Restore last window size and section expansion state only if doing so does not hide the primary action.

## QA scenarios

- Launch with no data: empty preview, clear next step, no disabled-looking dead end.
- Enter valid single-person data: preview reflects all changed fields without blocking typing.
- Switch to template 2: position and organization controls disappear, preview updates, tab order remains valid.
- Switch to batch import: file/table controls replace single-person fields and show row validation.
- Toggle logo on/off: preview and export use the same state.
- Start a preview/export: visible progress, no frozen window, success/error recovery.
- GitHub unavailable: status communicates retry, but DOCX generation still works.
- New release available: explicit download/install confirmation and checksum failure recovery.
