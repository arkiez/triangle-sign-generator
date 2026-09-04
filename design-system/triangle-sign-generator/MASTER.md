# Triangle Sign Generator — Design System Master

> This is the source of truth for the redesigned Windows desktop UI. The page file for a specific screen may add constraints, but it must not contradict these tokens or accessibility rules.

**Project:** Triangle Sign Generator
**Platform:** Python/Tkinter desktop application on Windows
**Design direction:** Workspace Studio — calm, practical, document-first
**Design dials:** Flat and modern | subtle motion | standard information density
**Updated:** 2026-09-04

## Product principles

1. **เห็นงานก่อน** — the preview stays visible while the user edits.
2. **กรอกเท่าที่จำเป็น** — keep common fields open and place optional controls in collapsible sections.
3. **มั่นใจก่อนสร้างไฟล์** — validation, progress, success, and recovery states are explicit.
4. **ใช้งานได้แม้ออฟไลน์** — the core document workflow never depends on the network; updater status is secondary.

## Color tokens

The four colors in the approved palette are the brand colors. Utility neutrals support readable Windows controls without diluting the palette.

| Role | Hex | Token | Usage |
|---|---|---|---|
| Primary / CTA | `#EB7D00` | `--color-primary` | Main create/preview action |
| On primary | `#2E2910` | `--color-on-primary` | Text and icons on orange buttons |
| Brand ink | `#2E2910` | `--color-ink` | App bar, headings, primary text |
| Secondary / success | `#2C5745` | `--color-secondary` | Secondary actions, ready state, selected accents |
| Soft highlight | `#EBE3A7` | `--color-highlight` | Focused/selected surfaces, informative callouts |
| App background | `#F8F7F0` | `--color-background` | Window canvas |
| Surface | `#FFFFFF` | `--color-surface` | Form and preview surfaces |
| Field fill | `#FCFBF6` | `--color-field` | Editable controls |
| Border | `#D8D1A4` | `--color-border` | Dividers and control outlines |
| Muted text | `#655F47` | `--color-muted` | Hints and secondary labels |
| Error | `#B42318` | `--color-error` | Validation and update errors |
| Disabled surface | `#E7E4D4` | `--color-disabled` | Disabled controls |

### Contrast decisions

- Normal text uses `--color-ink` or `--color-secondary` on white/background surfaces.
- Orange buttons use dark ink text. White text on `#EB7D00` is not allowed for normal-size labels because it does not meet the 4.5:1 contrast target.
- White text on the forest app bar is allowed; the contrast is strong enough for headings and controls.
- Focus indication is a 2 px orange outline plus a 2 px breathing gap, never color alone.

## Typography

- **Primary font:** `Kanit`, using the bundled `fonts/Kanit-Regular.ttf` and `fonts/Kanit-Bold.ttf` so the desktop app remains usable offline.
- **Fallbacks:** `Leelawadee UI`, `Tahoma`, `Segoe UI`, sans-serif.
- **Title:** 20 px, bold, line-height 28 px.
- **Section heading:** 15 px, bold, line-height 22 px.
- **Body/control:** 13 px, regular or medium, line-height 20 px.
- **Hint/status:** 11 px, regular, line-height 16 px.
- Use sentence-style Thai labels. Do not use all caps for controls.

## Spacing and shape

Use the 4/8 rhythm throughout: `4, 8, 12, 16, 24, 32` px. Standard section padding is 16 px; the main pane gap is 16 px; control height is 36 px or greater.

| Token | Value | Usage |
|---|---:|---|
| `--space-1` | 4 px | icon-to-label micro gap |
| `--space-2` | 8 px | control internals |
| `--space-3` | 12 px | field and row gaps |
| `--space-4` | 16 px | card/section padding |
| `--space-5` | 24 px | major group separation |
| `--space-6` | 32 px | window breathing room |
| `--radius-sm` | 6 px | fields and compact controls |
| `--radius-md` | 10 px | cards and panels |
| `--radius-pill` | 999 px | status and segmented controls |

Flat surfaces are preferred. Use 1 px borders and tonal fills before shadows. If a shadow is needed for the preview paper or a modal, keep it soft and static; do not use gradients, glassmorphism, glow, or hover movement that shifts layout.

## Layout

- Window minimum: 1024 × 680 px.
- App bar: 64 px high.
- Main area: two panes — setup 420 px minimum and preview fills the remaining width.
- Setup pane may scroll independently; preview toolbar and status remain stable.
- Action bar is sticky at the bottom of the setup pane with one primary action and supporting actions.
- At narrow widths, panes stack in this order: setup, preview. Do not hide the preview or actions.

## Components

### App bar

Use a dark ink background, a simple vector triangle mark, product name, current version, update status, and a text-labelled `ตรวจสอบอัปเดต` button. The update status is informational and must not block document work.

### Segmented control

Use for template type and input mode only. It has a clear label, at least 36 px height, a cream selected surface with dark ink text, and a forest 2 px selection indicator. Every option has a keyboard focus state.

### Form section

Use a white surface, 1 px border, 10 px radius, and 16 px padding. The header includes a vector chevron, a text label, and an optional short hint. Data is expanded by default; logo and advanced typography are collapsed by default.

### Field

Labels sit above the input for long Thai text. Required fields show a small text marker in the label, not color alone. Invalid fields retain their value, show an inline error, and explain how to recover. Placeholder text is never the only label.

### Preview surface

Show a paper-like document preview on a neutral canvas. The preview has empty, ready, rendering, and error states. Zoom controls have text/tooltips and remain keyboard reachable. Do not use an emoji as a placeholder or icon.

### Buttons

- Primary: orange fill, dark ink text, bold label, 36–40 px height.
- Secondary: white or transparent fill, dark ink text, 1 px border.
- Destructive: text/border in error red; requires confirmation for clearing a whole list.
- Every icon button also has an accessible label/tooltip. Use consistent outline vector icons, implemented with small Tkinter Canvas drawings or bundled SVG paths.

## Interaction and accessibility

- Tab order follows the visual workflow: app bar update action → template/mode → data → optional sections → actions → preview controls.
- Focus is visible on every keyboard-reachable control.
- Disable actions only when their prerequisite is missing, and explain the prerequisite beside the action.
- Long-running preview, merge, PDF, and update work runs off the UI thread. Show `กำลังดำเนินการ...`, progress where known, and a recoverable error.
- Respect Windows reduced-motion preference where detectable; default to no decorative animation. Use only 150–200 ms color/focus transitions in the HTML mockup.
- Keep the interface usable when GitHub is unreachable. Never require login, telemetry, or a network connection to generate a DOCX.

## Forbidden patterns

- Emojis as structural icons.
- White text on the orange CTA.
- Gradient backgrounds, glassmorphism, excessive rounded cards, or decorative dashboard charts.
- Hover transforms that move content or cause layout shift.
- Icon-only controls without an accessible name.
- Silent updates, silent file replacement, or update checks that block startup.

## Delivery checklist

- [ ] All four approved palette colors are represented by their named tokens.
- [ ] Orange CTA uses `#2E2910` text and passes contrast review.
- [ ] No emoji icons; icons are consistent vector/Canvas drawings.
- [ ] Keyboard order and visible focus are tested.
- [ ] Loading, success, validation error, offline, and update-available states are specified.
- [ ] Core generation works without GitHub access.
