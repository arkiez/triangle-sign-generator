# Workspace Studio Features Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Rebuild the Tkinter workspace with the approved palette and deliver Preset, batch validation, multi-page preview, and Export Profile while preserving the current document workflow.

**Architecture:** Keep app.py as the composition root, but extract immutable state contracts, local JSON stores, validation, preview state, and filename rules into focused modules with no Tkinter imports. ui_workspace.py owns the two-pane view and callback boundary; the current merge, Word, and file readers remain compatible. Run this plan before the GitHub updater plan so the updater can consume the app-bar update callback.

**Tech Stack:** Python 3.12, Tkinter/ttk, standard-library dataclasses/json/unittest, existing docx-mailmerge2, openpyxl, PyMuPDF, PyWin32, and PyInstaller.

**Spec:** `docs/superpowers/specs/2026-09-04-workspace-studio-github-updater-design.md`

## Global Constraints

- Target Windows window: minimum 1024 × 680 px; target layout 1180 × 760 px with a setup pane about 420 px.
- Approved colors are '#2E2910', '#2C5745', '#EBE3A7', and '#EB7D00'; orange primary controls use '#2E2910' text.
- Use bundled fonts/Kanit-Regular.ttf and fonts/Kanit-Bold.ttf with Leelawadee UI, Tahoma, and Segoe UI fallbacks.
- Preserve template types type1_name_pos and type2_name, existing merge fields, and current public generation APIs.
- Add no runtime dependency; pure tests use 'py -3.12 -m unittest' and temporary directories.
- Store presets and export profiles under '%LOCALAPPDATA%\\TriangleSignGenerator\\'; never store personal names/rows in those files.
- All Tkinter widget access stays on the main thread; preview/merge/PDF/print work stays in the worker.
- Use Canvas/vector icons and accessible labels; do not use emoji or pictographs as structural icons.
- GitHub is not required for Workspace or document generation.

---

## File map

- Create: workspace_models.py — immutable contracts shared by stores, validation, preview, and UI.
- Create: preset_store.py — local JSON CRUD for reusable UI settings.
- Create: export_profiles.py — local JSON CRUD, filename tokens, and conflict policy.
- Create: batch_validation.py — pure row validation, warnings, and duplicate detection.
- Create: preview_model.py — selected page/thumbnail state transitions.
- Create: ui_theme.py — palette, spacing, fonts, and ttk styles.
- Create: ui_workspace.py — Workspace Studio widgets and callback boundary.
- Create tests/__init__.py and tests under tests/ for each pure module and merge options.
- Modify: data_io.py:16-93 — expose detailed import metadata while preserving load_rows().
- Modify: merge_engine.py:96-136,253-382 — accept optional font scale.
- Modify: app.py:59-74,214-249,293-436,618-845,867-979,1081-1231,1294-1568 — compose UI and connect state.
- Modify: README_TH.txt — document the five approved workspace features.

## Shared contracts

Later tasks import these definitions rather than redefining dictionaries in app.py:

Use dataclasses, Enum, and typing.Literal from the standard library.

~~~python
@dataclass(frozen=True)
class PersonRow:
    name: str
    position: str = ""
    org: str = ""
    source_row: int | None = None
    row_id: str = ""

@dataclass(frozen=True)
class ExportProfile:
    id: str
    name: str
    file_format: Literal["docx", "pdf"] = "docx"
    output_mode: Literal["combined", "separate"] = "combined"
    filename_pattern: str = "{name}"
    destination: str = ""
    conflict_policy: Literal["ask", "timestamp", "skip"] = "ask"

@dataclass(frozen=True)
class Preset:
    id: str
    name: str
    template_type: str
    mode: Literal["single", "batch"] = "single"
    batch_output: Literal["combined", "separate"] = "combined"
    logo_enabled: bool = False
    logo_path: str = ""
    logo_x: float = 1.0
    logo_y: float = 1.0
    logo_w: float = 3.0
    logo_h: float = 3.0
    font_scale: int = 100
    export_profile_id: str = "default"
~~~

~~~python
class RowStatus(str, Enum):
    VALID = "valid"
    WARNING = "warning"
    ERROR = "error"

@dataclass(frozen=True)
class RowIssue:
    code: str
    message: str
    status: RowStatus

@dataclass(frozen=True)
class RowValidation:
    row_id: str
    status: RowStatus
    issues: tuple[RowIssue, ...] = ()

@dataclass(frozen=True)
class BatchValidationResult:
    rows: tuple[PersonRow, ...]
    validations: tuple[RowValidation, ...]
    global_issues: tuple[RowIssue, ...] = ()

    @property
    def has_errors(self) -> bool:
        return any(issue.status is RowStatus.ERROR for issue in self.global_issues) or any(
            validation.status is RowStatus.ERROR for validation in self.validations
        )

    @property
    def valid_rows(self) -> tuple[PersonRow, ...]:
        validation_by_id = {validation.row_id: validation for validation in self.validations}
        return tuple(
            row for row in self.rows
            if validation_by_id.get(row.row_id) is None
            or validation_by_id[row.row_id].status is not RowStatus.ERROR
        )

@dataclass(frozen=True)
class LoadedRows:
    rows: tuple[PersonRow, ...]
    source_path: str
    headers: tuple[str, ...] = ()
    unknown_headers: tuple[str, ...] = ()
    issues: tuple[RowIssue, ...] = ()

@dataclass(frozen=True)
class PreviewPage:
    row_id: str
    source_index: int
    status: RowStatus
    issues: tuple[RowIssue, ...] = ()
    image_path: str | None = None

@dataclass(frozen=True)
class PreviewState:
    status: Literal["empty", "rendering", "ready", "error"] = "empty"
    pages: tuple[PreviewPage, ...] = ()
    selected_index: int = 0
    error: str = ""

@dataclass(frozen=True)
class WorkspaceSnapshot:
    template_type: str
    mode: Literal["single", "batch"]
    batch_output: Literal["combined", "separate"]
    single_row: PersonRow
    rows: tuple[PersonRow, ...]
    selected_index: int
    logo: dict[str, object] | None
    font_scale: int = 100
    export_profile_id: str = "default"
~~~

Import Enum, dataclass, and Literal in workspace_models.py. Keep the properties above as the single export gate: global error issues make has_errors true, and valid_rows removes only rows whose matching validation has RowStatus.ERROR; an unvalidated row remains exportable.

### Task 1: Add immutable workspace contracts

**Files:**
- Create: workspace_models.py
- Create: tests/__init__.py
- Create: tests/test_workspace_models.py

**Interfaces:**
- RowStatus values are valid, warning, and error.
- Add RowIssue, RowValidation, BatchValidationResult, LoadedRows, PreviewPage, PreviewState, and WorkspaceSnapshot.
- BatchValidationResult.has_errors -> bool and valid_rows -> tuple[PersonRow, ...] are the export gate.
- PreviewState.status is empty, rendering, ready, or error.

- [ ] **Step 1: Write the failing tests**

~~~python
import unittest
from workspace_models import BatchValidationResult, PersonRow, PreviewState

class WorkspaceModelTests(unittest.TestCase):
    def test_person_row_defaults_are_safe(self):
        row = PersonRow(name="สมชาย")
        self.assertEqual((row.position, row.org), ("", ""))

    def test_empty_preview_is_selected_at_zero(self):
        state = PreviewState()
        self.assertEqual((state.status, state.selected_index, state.pages), ("empty", 0, ()))

    def test_valid_rows_are_exposed(self):
        row = PersonRow(name="สมชาย", row_id="r1")
        result = BatchValidationResult(rows=(row,), validations=())
        self.assertEqual(result.valid_rows, (row,))

if __name__ == "__main__":
    unittest.main()
~~~

- [ ] **Step 2: Run the focused tests**

Run: py -3.12 -m unittest tests.test_workspace_models -v
Expected: FAIL with ModuleNotFoundError for workspace_models.

- [ ] **Step 3: Implement the dataclasses**

Use frozen dataclasses and tuples. WorkspaceSnapshot contains template type, mode, batch output, one PersonRow, all rows, selected index, logo payload, font scale, and export profile id. valid_rows excludes only validations with RowStatus.ERROR.

- [ ] **Step 4: Run the focused tests**

Run: py -3.12 -m unittest tests.test_workspace_models -v
Expected: PASS with 3 tests and 0 failures.

- [ ] **Step 5: Commit**

~~~bash
git add workspace_models.py tests/test_workspace_models.py
git commit -m "feat: add workspace state contracts"
~~~

### Task 2: Add local Preset storage

**Files:**
- Create: preset_store.py
- Create: tests/test_preset_store.py

**Interfaces:**
- PresetStore(path: str | Path), list() -> tuple[Preset, ...], get(preset_id) -> Preset | None.
- upsert(preset) -> None, delete(preset_id) -> None, and default_preset(template_type) -> Preset.
- JSON schema is schema_version 1 plus presets; the built-in id default cannot be changed or deleted.

- [ ] **Step 1: Write the failing tests**

~~~python
import json
import tempfile
import unittest
from pathlib import Path
from preset_store import PresetStore, default_preset
from workspace_models import Preset

class PresetStoreTests(unittest.TestCase):
    def test_missing_file_has_default(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.assertEqual(PresetStore(Path(tmp) / "presets.json").list(),
                             (default_preset("type1_name_pos"),))

    def test_round_trip_excludes_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "presets.json"
            store = PresetStore(path)
            store.upsert(Preset("hr", "ฝ่ายบุคคล", "type1_name_pos"))
            raw = json.loads(path.read_text(encoding="utf-8"))
            self.assertNotIn("rows", raw["presets"][0])
            self.assertEqual(store.get("hr").name, "ฝ่ายบุคคล")

    def test_default_cannot_be_deleted(self):
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError):
                PresetStore(Path(tmp) / "presets.json").delete("default")

if __name__ == "__main__":
    unittest.main()
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_preset_store -v
Expected: FAIL because preset_store.py does not exist.

- [ ] **Step 3: Implement atomic JSON CRUD**

Serialize only Preset fields, validate schema and ranges, return the built-in default first, and write a sibling temporary file followed by os.replace. Generate custom ids with uuid4().hex. Retain a missing logo path as data; the UI reports that warning on apply.

- [ ] **Step 4: Run the tests**

Run: py -3.12 -m unittest tests.test_preset_store -v
Expected: PASS with 3 tests and 0 failures.

- [ ] **Step 5: Commit**

~~~bash
git add preset_store.py tests/test_preset_store.py
git commit -m "feat: add local workspace presets"
~~~

### Task 3: Add Export Profile rules

**Files:**
- Create: export_profiles.py
- Create: tests/test_export_profiles.py

**Interfaces:**
- ExportProfileStore(path) with list/get/upsert/delete matching PresetStore, plus default_export_profile().
- render_filename(pattern, row, index, extension) -> str.
- resolve_output_path(candidate, policy, now=None) -> Path | None.
- Allowed tokens are {name}, {position}, {org}, and {index}.
- The built-in profile id "default" cannot be changed or deleted; its default is combined DOCX output with {name}.

- [ ] **Step 1: Write the failing tests**

~~~python
import tempfile
import unittest
import json
from datetime import datetime
from pathlib import Path
from export_profiles import ExportProfileStore, render_filename, resolve_output_path
from workspace_models import ExportProfile, PersonRow

class ExportProfileTests(unittest.TestCase):
    def test_profile_store_round_trip_excludes_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "export_profiles.json"
            store = ExportProfileStore(path)
            store.upsert(ExportProfile("office", "สำนักงาน", filename_pattern="{index}_{name}"))
            raw = json.loads(path.read_text(encoding="utf-8"))
            self.assertNotIn("rows", raw["profiles"][0])
            self.assertEqual(store.get("office").filename_pattern, "{index}_{name}")

    def test_tokens_are_sanitized(self):
        row = PersonRow("นาย/สมชาย", "ผู้อำนวยการ")
        self.assertEqual(render_filename("{index}_{name}", row, 2, ".docx"),
                         "002_นาย สมชาย.docx")

    def test_unknown_token_is_rejected(self):
        with self.assertRaises(ValueError):
            render_filename("{department}", PersonRow("A"), 1, ".docx")

    def test_timestamp_policy_is_deterministic(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "ป้าย.docx"
            path.write_text("old", encoding="utf-8")
            out = resolve_output_path(path, "timestamp", datetime(2026, 9, 4, 13, 5, 6))
            self.assertEqual(out.name, "ป้าย_20260904-130506.docx")

if __name__ == "__main__":
    unittest.main()
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_export_profiles -v
Expected: FAIL because export_profiles.py does not exist.

- [ ] **Step 3: Implement profile CRUD and output rules**

Use schema version 1 and atomic JSON writes under the local app-data directory. Serialize only ExportProfile fields and return the built-in default first. Sanitize substituted values with merge_engine.sanitize_filename, reject unknown tokens, format index as three digits, and append the extension. ask returns the candidate, timestamp appends YYYYMMDD-HHMMSS, and skip returns None only when the candidate exists.

- [ ] **Step 4: Run the tests**

Run: py -3.12 -m unittest tests.test_export_profiles -v
Expected: PASS with 4 tests and 0 failures.

- [ ] **Step 5: Commit**

~~~bash
git add export_profiles.py tests/test_export_profiles.py
git commit -m "feat: add local export profiles"
~~~

### Task 4: Add detailed import metadata and batch validation

**Files:**
- Modify: data_io.py:16-93
- Create: batch_validation.py
- Create: tests/test_batch_validation.py

**Interfaces:**
- Add data_io.load_rows_detailed(path: str) -> LoadedRows; keep load_rows(path) -> list[dict] unchanged.
- Add validate_rows(rows, template_type, global_issues=()) -> BatchValidationResult.
- Empty name is an error; missing position/organization in type 1 and normalized duplicates are warnings.
- Only errors block export; valid-only export requires explicit user confirmation.

- [ ] **Step 1: Write the failing tests**

~~~python
import unittest
from batch_validation import validate_rows
from workspace_models import PersonRow, RowStatus

class BatchValidationTests(unittest.TestCase):
    def test_empty_name_blocks_export(self):
        result = validate_rows((PersonRow("", row_id="r1"),), "type1_name_pos")
        self.assertTrue(result.has_errors)
        self.assertEqual(result.validations[0].status, RowStatus.ERROR)

    def test_missing_position_is_warning(self):
        result = validate_rows((PersonRow("สมชาย", row_id="r1"),), "type1_name_pos")
        self.assertFalse(result.has_errors)
        self.assertEqual(result.validations[0].status, RowStatus.WARNING)

    def test_duplicate_rows_are_marked(self):
        rows = (PersonRow("สมชาย", row_id="r1"), PersonRow(" สมชาย ", row_id="r2"))
        result = validate_rows(rows, "type2_name")
        self.assertTrue(all(v.status is RowStatus.WARNING for v in result.validations))

if __name__ == "__main__":
    unittest.main()
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_batch_validation -v
Expected: FAIL because batch_validation.py does not exist.

- [ ] **Step 3: Implement detailed loading and pure validation**

Preserve source row, original headers, mapped fields, unknown headers, and empty-name rows in the detailed reader. Keep the compatibility wrapper filtering empty names and returning dictionaries with exactly name, position, and org. Validate casefolded/trimmed duplicate keys; type 2 uses name only and type 1 uses name/position/org.

- [ ] **Step 4: Run focused and compatibility tests**

Run: py -3.12 -m unittest tests.test_batch_validation -v
Expected: PASS with 3 tests and 0 failures.

Run: py -3.12 -c "import data_io; assert all(set(row) == {'name','position','org'} for row in data_io.load_rows('sample_list.xlsx')); print('load_rows compatibility: PASS')"
Expected: load_rows compatibility: PASS.

- [ ] **Step 5: Commit**

~~~bash
git add data_io.py batch_validation.py tests/test_batch_validation.py
git commit -m "feat: validate imported rows before export"
~~~

### Task 5: Add preview page model and font scale

**Files:**
- Create: preview_model.py
- Create: tests/test_preview_model.py
- Modify: merge_engine.py:96-136,253-382
- Create: tests/test_merge_options.py

**Interfaces:**
- build_state(rows, validation) -> PreviewState.
- select_page(state, index) -> PreviewState.
- mark_rendered(state, index, image_path) -> PreviewState.
- Extend generate_one(..., logo=None, font_scale=100) and generate_batch(..., separate=False, logo=None, font_scale=100) with trailing optional arguments.

- [ ] **Step 1: Write failing preview and merge tests**

~~~python
import tempfile
import unittest
from pathlib import Path
from batch_validation import validate_rows
from preview_model import build_state, mark_rendered, select_page
from workspace_models import PersonRow
from merge_engine import generate_one

class PreviewModelTests(unittest.TestCase):
    def test_state_has_one_page_per_row(self):
        rows = (PersonRow("หนึ่ง", row_id="r1"), PersonRow("สอง", row_id="r2"))
        self.assertEqual(len(build_state(rows, validate_rows(rows, "type2_name")).pages), 2)

    def test_selection_is_clamped(self):
        rows = (PersonRow("หนึ่ง", row_id="r1"),)
        state = build_state(rows, validate_rows(rows, "type2_name"))
        self.assertEqual(select_page(state, 99).selected_index, 0)

    def test_rendered_page_is_ready(self):
        rows = (PersonRow("หนึ่ง", row_id="r1"),)
        state = build_state(rows, validate_rows(rows, "type2_name"))
        self.assertEqual(mark_rendered(state, 0, "one.png").status, "ready")

class MergeOptionTests(unittest.TestCase):
    def test_font_scale_argument_is_optional(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "sign.docx"
            self.assertTrue(Path(generate_one("type2_name", "ทดสอบ", out_path=str(out), font_scale=100)).exists())

if __name__ == "__main__":
    unittest.main()
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_preview_model tests.test_merge_options -v
Expected: FAIL because preview_model.py and the font_scale keyword are absent.

- [ ] **Step 3: Implement page transitions and font scaling**

Create one PreviewPage per input row, copy validation status/messages, clamp selection, and keep image paths immutable. Thread font_scale through generate_one(), generate_batch(), and _merge_to_file(); add merge_engine._apply_font_scale(path, scale), clamp to 80–120, scale w:sz/w:szCs in document.xml, write a temporary ZIP, and replace it before _autoshrink. Keep scale 100 as default.

- [ ] **Step 4: Run tests and smoke import**

Run: py -3.12 -m unittest tests.test_preview_model tests.test_merge_options -v
Expected: PASS with 4 tests and 0 failures.

Run: py -3.12 -c "import app, merge_engine, data_io, word_io; print('module smoke: PASS')"
Expected: module smoke: PASS.

- [ ] **Step 5: Commit**

~~~bash
git add preview_model.py tests/test_preview_model.py merge_engine.py tests/test_merge_options.py
git commit -m "feat: add multi-page preview state and font scale"
~~~

### Task 6: Build the new theme and view boundary

**Files:**
- Create: ui_theme.py
- Create: ui_workspace.py

**Interfaces:**
- ui_theme.PALETTE, ui_theme.SPACING, and configure_styles(root, body_font, heading_font) -> ttk.Style.
- WorkspaceView(parent, callbacks, body_font, heading_font).
- read_single() -> PersonRow, read_snapshot_inputs() -> dict[str, object].
- set_batch_rows(rows, validation), set_preview_state(state), set_status(text, kind), set_update_state(view_state), and set_busy(is_busy).

- [ ] **Step 1: Add palette/style constants**

~~~python
PALETTE = {
    "ink": "#2E2910", "forest": "#2C5745", "highlight": "#EBE3A7",
    "primary": "#EB7D00", "background": "#F8F7F0", "surface": "#FFFFFF",
    "field": "#FCFBF6", "border": "#D8D1A4", "muted": "#655F47",
    "error": "#B42318", "disabled": "#E7E4D4",
}
SPACING = (4, 8, 12, 16, 24, 32)
~~~

- [ ] **Step 2: Implement the two-pane view**

Build app bar, setup pane, preview pane, action bar, data table, collapsible logo/typography sections, segmented controls, and preview toolbar in the keyboard order from the spec. Use Canvas for triangle mark, chevron, status dot, and spinner. Expose callbacks; do not perform file/network work in the view.

- [ ] **Step 3: Run static UI checks**

Run: rg -n "📂|🗑|🔍|💾|📄|🖨|▾|▸|●" ui_theme.py ui_workspace.py
Expected: no output.

Run: rg -n "#2E2910|#2C5745|#EBE3A7|#EB7D00|takefocus|set_update_state" ui_theme.py ui_workspace.py
Expected: all colors and focus/update hooks appear.

- [ ] **Step 4: Commit**

~~~bash
git add ui_theme.py ui_workspace.py
git commit -m "feat: add Workspace Studio view"
~~~

### Task 7: Integrate the four workspace features into App

**Files:**
- Modify: app.py:59-74,214-249,293-436,618-845,867-979,1081-1231,1294-1568
- Modify: README_TH.txt

**Interfaces:**
- App._snapshot() -> WorkspaceSnapshot is the only path from Tk variables to workers.
- Add _apply_preset(preset), _save_current_preset(), _delete_selected_preset().
- Add _validate_batch() -> BatchValidationResult.
- Add _preview_worker(snapshot) -> tuple[str, PreviewState].
- Add _resolve_export(profile, snapshot) -> list[str].

- [ ] **Step 1: Add stores and state ownership**

Initialize stores under the local app-data directory, set font_scale = 100, batch_validation = BatchValidationResult((), ()), and preview_state = PreviewState(). Keep current logo variables, capability checks, batch rows, and worker queue during migration.

- [ ] **Step 2: Replace UI construction and remove old icon glyphs**

Replace _build_ui and old colors with WorkspaceView, keep aliases for existing busy buttons, preserve Word/PDF/print callbacks, and connect controls through App callbacks.

- [ ] **Step 3: Wire Preset and Export Profile dialogs**

Implement use/save-overwrite/copy/delete. A preset changes template/mode/batch output/logo/font scale/profile but never replaces non-empty names/rows without confirmation. The profile dialog validates filename tokens before saving.

- [ ] **Step 4: Wire detailed batch load/edit/validation**

Use load_rows_detailed, stable row ids, validate_rows, status tags, source row numbers, and inline revalidation. Block export only for errors; valid-only export requires explicit confirmation.

- [ ] **Step 5: Wire multi-page preview**

The worker creates a unique temporary directory and renders one valid row per page using the existing merge/Word/PyMuPDF path. Return only PreviewState and paths; the main thread updates thumbnails and selected page.

- [ ] **Step 6: Route export through the selected profile**

For separate output, render the profile pattern per row and apply the conflict policy. For combined output, apply the profile destination and conflict policy to the single output file. Preserve me.generate_one, me.generate_batch, wio.export_pdf, wio.open_in_word, and wio.print_doc.

- [ ] **Step 7: Update documentation and run the full suite**

Document local storage, profile tokens, row statuses, keyboard shortcuts, and Word requirements.

Run:
~~~bash
py -3.12 -m unittest discover -s tests -v
py -3.12 -c "import app, merge_engine, data_io, word_io; print('module smoke: PASS')"
~~~
Expected: all tests pass; no pure test calls Word or GitHub.

- [ ] **Step 8: Commit**

~~~bash
git add app.py data_io.py merge_engine.py README_TH.txt ui_theme.py ui_workspace.py workspace_models.py preset_store.py export_profiles.py batch_validation.py preview_model.py tests
git commit -m "feat: redesign workspace and add office workflow tools"
~~~

### Task 8: Manual UI and regression verification

**Files:**
- Test: app.py, mockup/ui-redesign.html, templates/type1_name_pos.docx, templates/type2_name.docx, sample_list.xlsx

- [ ] **Step 1: Verify single-person workflow**

Launch py -3.12 app.py. Confirm data and preview are visible together, enter Thai values, create a preview, save DOCX, and open the generated document with type 1.

- [ ] **Step 2: Verify switching and keyboard order**

Switch to type 2 and confirm position/organization are hidden. Switch to batch, load sample_list.xlsx, edit a row with keyboard, and confirm table status updates without losing selection.

- [ ] **Step 3: Verify validation and thumbnails**

Add an empty-name row, duplicate row, and no-position row. Confirm only empty name blocks export, warnings remain visible, valid-only export requires explicit confirmation, and thumbnails match valid rows.

- [ ] **Step 4: Verify profiles and existing actions**

Create a separate profile with {index}_{name}, run DOCX export with ask and timestamp, and run the existing PDF/Word/Print capability checks. Confirm no file is overwritten without the chosen policy.

- [ ] **Step 5: Verify visual rules**

Open mockup/ui-redesign.html and compare app bar, two panes, accordion behavior, primary contrast, preview toolbar, status area, keyboard focus, and reduced-motion behavior with the running app.

- [ ] **Step 6: Record only verified corrections**

Run git status --short and git diff --check. If a documentation-only correction is required, commit it separately with docs: align workspace usage notes.
