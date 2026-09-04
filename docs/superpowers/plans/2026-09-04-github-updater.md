# GitHub Updater Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add a non-blocking GitHub Releases updater that verifies a stable EXE with SHA-256, asks for confirmation, replaces the frozen one-file app safely, and publishes matching release assets through CI.

**Architecture:** Keep network, version, checksum, metadata, and install logic outside Tkinter. UpdateController owns asynchronous state transitions and emits immutable UpdateViewState; app.py renders those states and asks for confirmation. The frozen EXE starts a copied self-hosted helper mode for replacement after the original process exits, so no permanent helper or runtime dependency is required.

**Tech Stack:** Python 3.12 standard library urllib.request/json/hashlib/threading/subprocess/shutil/tempfile/ctypes, Tkinter/ttk, PyInstaller, Windows GitHub Actions, and GitHub CLI on the hosted runner.

**Spec:** `docs/superpowers/specs/2026-09-04-workspace-studio-github-updater-design.md`

## Global Constraints

- Repository is arkiez/triangle-sign-generator; latest endpoint is https://api.github.com/repos/arkiez/triangle-sign-generator/releases/latest.
- Startup checks run after the main window is visible, never block document generation, and are throttled to at most once per 24 hours.
- Manual ตรวจสอบอัปเดต bypasses the throttle; no login, token, telemetry, document data, or personal data is sent.
- Offer only stable SemVer releases newer than APP_VERSION; ignore prereleases and downgrades.
- Assets are TriangleSign-vX.Y.Z.exe and TriangleSign-vX.Y.Z.exe.sha256; SHA-256 must pass before install.
- Download uses a unique %TEMP% staging directory; any failure leaves the current EXE unchanged.
- Installation requires explicit confirmation and uses a copied current EXE in --apply-update helper mode; source-mode Python never replaces .py files.
- Permission, lock, policy, disk, and network failures show a manual release-page fallback and keep the current app usable.
- Add no runtime dependency; HTTP/checksum tests use fakes and never call GitHub.
- UI uses #2E2910, #2C5745, #EBE3A7, and #EB7D00; orange primary buttons use dark ink text.

---

## File map

- Create: update_contract.py — SemVer parser, release/asset data, and immutable UI state.
- Create: update_metadata.py — local last-check persistence and 24-hour throttle.
- Create: update_service.py — GitHub request, stable release parsing, asset selection, download, and verification.
- Create: update_runner.py — copied-EXE helper mode, wait/backup/replace/relaunch, and restore.
- Create: update_controller.py — asynchronous orchestration and state callbacks without Tkinter imports.
- Create: tests/test_update_contract.py, tests/test_update_metadata.py, tests/test_update_service.py, tests/test_update_runner.py, and tests/test_update_controller.py.
- Modify: app.py:214-249,618-845,979,1576-1610 — create controller, render status, show release dialog, and close cleanly.
- Modify: build_exe.bat:5-40 — CI-safe build and artifact validation.
- Create: .github/workflows/release.yml — tag validation, build, checksum, smoke tests, and publish.
- Modify: README_TH.txt — document update states and fallback.

## Handoff contract

The Workspace plan creates WorkspaceView.set_update_state(view_state) and WorkspaceView.on_update. This plan supplies:

~~~python
class UpdateState(str, Enum):
    IDLE = "idle"
    CHECKING = "checking"
    UP_TO_DATE = "up_to_date"
    AVAILABLE = "available"
    DOWNLOADING = "downloading"
    READY = "ready"
    ERROR = "error"

@dataclass(frozen=True)
class UpdateViewState:
    state: UpdateState
    current_version: str
    available_version: str | None = None
    message: str = ""
    progress: float | None = None
    release_url: str | None = None
    release_notes: str = ""
    asset_size: int | None = None
~~~

### Task 1: Add version and updater state contracts

**Files:**
- Create: update_contract.py
- Create: tests/test_update_contract.py

**Interfaces:**
- parse_version(value: str) -> tuple[int, int, int].
- is_newer(current: str, candidate: str) -> bool.
- is_stable_tag(tag: str) -> bool.
- ReleaseAsset(name, download_url, size), ReleaseInfo, UpdateViewState, and UpdateState are immutable.
- ReleaseInfo fields are version, tag_name, release_url, release_notes, exe_asset, checksum_asset, and expected_sha256.

- [ ] **Step 1: Write the failing tests**

~~~python
import unittest
from update_contract import is_newer, is_stable_tag, parse_version

class UpdateContractTests(unittest.TestCase):
    def test_v_prefix(self):
        self.assertEqual(parse_version("v1.6.0"), (1, 6, 0))

    def test_strict_newer_comparison(self):
        self.assertTrue(is_newer("1.5.0", "1.6.0"))
        self.assertFalse(is_newer("1.6.0", "v1.6.0"))
        self.assertFalse(is_newer("1.6.0", "1.5.9"))

    def test_prerelease_is_not_stable(self):
        self.assertFalse(is_stable_tag("v1.6.0-rc.1"))
        self.assertTrue(is_stable_tag("v1.6.0"))

    def test_invalid_version_raises(self):
        with self.assertRaises(ValueError):
            parse_version("release-latest")

if __name__ == "__main__":
    unittest.main()
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_update_contract -v
Expected: FAIL with ModuleNotFoundError for update_contract.

- [ ] **Step 3: Implement the pure contract module**

Use a strict regular expression for optional v plus major.minor.patch, reject suffixes, compare integer tuples, and define the enum/dataclasses shown in Handoff contract. ReleaseInfo includes version, tag_name, release_url, release_notes, exe_asset, checksum_asset, and expected sha256.

- [ ] **Step 4: Run the tests**

Run: py -3.12 -m unittest tests.test_update_contract -v
Expected: PASS with 4 tests and 0 failures.

- [ ] **Step 5: Commit**

~~~bash
git add update_contract.py tests/test_update_contract.py
git commit -m "feat: add updater version contracts"
~~~

### Task 2: Add local check metadata and throttle

**Files:**
- Create: update_metadata.py
- Create: tests/test_update_metadata.py

**Interfaces:**
- UpdateMetadataStore(path: str | Path).
- read() -> dict[str, object].
- should_check(now: datetime, interval: timedelta = timedelta(hours=24)) -> bool.
- record(now: datetime, result: str, version: str | None = None) -> None.

- [ ] **Step 1: Write the failing tests**

~~~python
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from update_metadata import UpdateMetadataStore

class UpdateMetadataTests(unittest.TestCase):
    def test_missing_file_allows_check(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.assertTrue(UpdateMetadataStore(Path(tmp) / "update.json").should_check(datetime(2026, 9, 4, 9)))

    def test_24_hour_window(self):
        with tempfile.TemporaryDirectory() as tmp:
            store = UpdateMetadataStore(Path(tmp) / "update.json")
            checked = datetime(2026, 9, 4, 9)
            store.record(checked, "up_to_date", "1.5.0")
            self.assertFalse(store.should_check(checked + timedelta(hours=23, minutes=59)))
            self.assertTrue(store.should_check(checked + timedelta(hours=24)))

    def test_only_update_metadata_is_written(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "update.json"
            UpdateMetadataStore(path).record(datetime(2026, 9, 4, 9), "available", "1.6.0")
            raw = path.read_text(encoding="utf-8")
            self.assertNotIn("rows", raw)
            self.assertNotIn("personal", raw)

if __name__ == "__main__":
    unittest.main()
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_update_metadata -v
Expected: FAIL because update_metadata.py does not exist.

- [ ] **Step 3: Implement schema-versioned atomic metadata**

Store only last_checked_at, last_result, and last_seen_version as UTC ISO timestamps under the local app-data directory. Malformed or missing metadata returns the safe check-now default. Write through a sibling temporary file and os.replace.

- [ ] **Step 4: Run the tests**

Run: py -3.12 -m unittest tests.test_update_metadata -v
Expected: PASS with 3 tests and 0 failures.

- [ ] **Step 5: Commit**

~~~bash
git add update_metadata.py tests/test_update_metadata.py
git commit -m "feat: throttle updater checks locally"
~~~

### Task 3: Implement the GitHub release client

**Files:**
- Create: update_service.py
- Create: tests/test_update_service.py

**Interfaces:**
- ReleaseClient(repo="arkiez/triangle-sign-generator", opener=urllib.request.urlopen, timeout=10.0).
- fetch_latest(current_version: str) -> ReleaseInfo | None.
- download_and_verify(release: ReleaseInfo, destination: str | Path, progress=None, cancel=None) -> Path.
- select_assets(payload, version) -> tuple[ReleaseAsset, ReleaseAsset].
- parse_checksum(text: str, expected_filename: str) -> str.
- UpdateError is the single user-safe exception type.

- [ ] **Step 1: Write fake-HTTP tests**

Cover newer stable, prerelease/old release, missing exact assets, malformed JSON, checksum mismatch, cancellation, and timeout. Use fake opener responses and assert checksum mismatch leaves the destination directory empty.

~~~python
import tempfile
import unittest
from pathlib import Path
from update_contract import ReleaseAsset, ReleaseInfo
from update_service import ReleaseClient, UpdateError

class BytesResponse:
    def __init__(self, body):
        self.body = body

    def read(self, _size=-1):
        value, self.body = self.body, b""
        return value

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        return False

class ReleaseServiceTests(unittest.TestCase):
    def test_checksum_mismatch_does_not_leave_staged_file(self):
        content = b"not expected"
        wrong_hash = "0" * 64
        exe = ReleaseAsset("TriangleSign-v1.6.0.exe", "https://example.test/exe", len(content))
        checksum = ReleaseAsset("TriangleSign-v1.6.0.exe.sha256", "https://example.test/sha256", 80)
        release = ReleaseInfo("1.6.0", "v1.6.0", "https://example.test/release", "", exe, checksum, wrong_hash)

        def fake_opener(request, timeout=10.0):
            url = request.full_url if hasattr(request, "full_url") else str(request)
            if url == exe.download_url:
                return BytesResponse(content)
            return BytesResponse(f"{wrong_hash}  {exe.name}\n".encode("ascii"))

        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(UpdateError):
                ReleaseClient(opener=fake_opener).download_and_verify(release, Path(tmp))
            self.assertEqual(list(Path(tmp).iterdir()), [])
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_update_service -v
Expected: FAIL because update_service.py does not exist.

- [ ] **Step 3: Implement request, selection, download, and verification**

Build urllib Request with Accept application/vnd.github+json and User-Agent TriangleSignGenerator/<current-version>. Parse tag_name, prerelease, html_url, body, and assets. Require exact EXE and sidecar names for the parsed version, stream the EXE in 64 KiB chunks, report progress, honor cancel, download the sidecar, parse the expected filename/hash pair, and compare lowercase SHA-256 before returning the staged EXE. Wrap HTTPError, URLError, timeout, JSON, asset, disk, and checksum failures in UpdateError.

- [ ] **Step 4: Run service tests**

Run: py -3.12 -m unittest tests.test_update_service -v
Expected: PASS with all service tests and 0 failures; no network is contacted.

- [ ] **Step 5: Commit**

~~~bash
git add update_service.py tests/test_update_service.py
git commit -m "feat: verify GitHub release downloads"
~~~

### Task 4: Implement safe one-file EXE replacement

**Files:**
- Create: update_runner.py
- Create: tests/test_update_runner.py
- Modify: app.py:1576-1610

**Interfaces:**
- launch_install(executable: Path, staged_exe: Path, version: str, pid: int, popen=subprocess.Popen) -> Path.
- wait_for_process_exit(pid, process_exists, timeout=60.0, sleep=time.sleep) -> None.
- apply_staged_update(argv, process_exists, replace=os.replace, launch=subprocess.Popen, sleep=time.sleep) -> int.

- [ ] **Step 1: Write fake-process/file tests**

Test successful wait/replace/relaunch, timeout, locked target, and backup restoration. Inject process_exists, replace, launch, and sleep so tests never kill a process.

~~~python
def test_success_replaces_and_relaunches(self):
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        staged, target = root / "staged.exe", root / "TriangleSign.exe"
        staged.write_bytes(b"new")
        target.write_bytes(b"old")
        launched = []
        code = apply_staged_update(
            ["--apply-update", "42", str(staged), str(target), "1.6.0"],
            process_exists=lambda _pid: False,
            launch=lambda args: launched.append(tuple(args)),
            sleep=lambda _seconds: None,
        )
        self.assertEqual(code, 0)
        self.assertEqual(target.read_bytes(), b"new")
        self.assertEqual(launched, [(str(target),)])
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_update_runner -v
Expected: FAIL because update_runner.py does not exist.

- [ ] **Step 3: Implement copied-EXE helper mode**

launch_install verifies absolute paths, copies the current frozen executable to %TEMP%\\TriangleSign-helper-<pid>.exe, and launches the copy detached with exactly --apply-update <pid> <staged> <target> <version>. apply_staged_update accepts exactly five arguments, waits 60 seconds, moves the old target to a unique backup, uses os.replace for the staged target, launches the target, then removes temporary files only after success. On any error it restores the backup and returns non-zero. Source mode returns non-zero and never replaces Python files.

- [ ] **Step 4: Add the early app entry branch**

Before app.py calls main(), use:

~~~python
if __name__ == "__main__":
    if len(sys.argv) == 6 and sys.argv[1] == "--apply-update":
        raise SystemExit(update_runner.apply_staged_update(sys.argv[1:]))
    main()
~~~

- [ ] **Step 5: Run runner tests**

Run: py -3.12 -m unittest tests.test_update_runner -v
Expected: PASS with all runner tests and 0 failures.

- [ ] **Step 6: Commit**

~~~bash
git add update_runner.py tests/test_update_runner.py app.py
git commit -m "feat: add safe one-file update handoff"
~~~

### Task 5: Orchestrate checks/downloads with UpdateController

**Files:**
- Create: update_controller.py
- Create: tests/test_update_controller.py

**Interfaces:**
- UpdateController(current_version, client, metadata, runner, on_state, schedule_ui=lambda callback: callback(), now=datetime.now, thread_factory=threading.Thread).
- Methods: check_startup(), check_now(), download(), install(), cancel(), and close().
- on_state receives UpdateViewState; schedule_ui is the only callback delivery path.

- [ ] **Step 1: Write failing state tests**

Cover throttled startup, manual check, up-to-date, available, download progress/ready, cancellation, install handoff, and client error. Use FakeClient, FakeMetadata, FakeRunner, synchronous schedule_ui, and temporary release fixtures.

~~~python
import unittest
from update_contract import UpdateState
from update_controller import UpdateController

class FakeMetadata:
    def __init__(self, allowed=True):
        self.allowed = allowed
        self.records = []

    def should_check(self, now, interval=None):
        return self.allowed

    def record(self, now, result, version=None):
        self.records.append((now, result, version))

class FakeClient:
    def __init__(self, release=None, error=None, staged_path=None):
        self.release = release
        self.error = error
        self.staged_path = staged_path

    def fetch_latest(self, current_version):
        if self.error:
            raise self.error
        return self.release

    def download_and_verify(self, release, destination, progress=None, cancel=None):
        if cancel and cancel.is_set():
            raise RuntimeError("cancelled")
        return self.staged_path

class FakeRunner:
    def __init__(self):
        self.calls = []

    def launch_install(self, executable, staged_exe, version, pid):
        self.calls.append((executable, staged_exe, version, pid))

class ImmediateThread:
    def __init__(self, target, daemon=True):
        self.target = target

    def start(self):
        self.target()

class UpdateControllerTests(unittest.TestCase):
    def test_manual_check_reports_up_to_date(self):
        states = []
        controller = UpdateController(
            "1.5.0", FakeClient(release=None), FakeMetadata(False), FakeRunner(),
            states.append, thread_factory=ImmediateThread
        )
        controller.check_now()
        self.assertEqual(states[-1].state, UpdateState.UP_TO_DATE)

    def test_startup_does_not_check_when_throttled(self):
        states = []
        controller = UpdateController(
            "1.5.0", FakeClient(), FakeMetadata(False), FakeRunner(),
            states.append, thread_factory=ImmediateThread
        )
        controller.check_startup()
        self.assertEqual(states, [])
~~~

- [ ] **Step 2: Run the tests**

Run: py -3.12 -m unittest tests.test_update_controller -v
Expected: FAIL because update_controller.py does not exist.

- [ ] **Step 3: Implement the state machine**

check_startup exits when should_check is false. check_now emits CHECKING and starts a daemon worker. The worker calls fetch_latest, records up_to_date/available/error, and delivers through schedule_ui. download emits DOWNLOADING, calls download_and_verify, stores the staged path, and emits READY. install is allowed only in READY and calls launch_install with the frozen executable/current PID. cancel sets a threading.Event; close prevents late callbacks.

- [ ] **Step 4: Run controller tests**

Run: py -3.12 -m unittest tests.test_update_controller -v
Expected: PASS with all controller tests and 0 failures.

- [ ] **Step 5: Commit**

~~~bash
git add update_controller.py tests/test_update_controller.py
git commit -m "feat: orchestrate background update states"
~~~

### Task 6: Attach Update Center to the Workspace

**Files:**
- Modify: app.py:214-249,618-845,979,1576-1610
- Modify: README_TH.txt

**Interfaces:**
- App._on_check_update(), App._on_update_state(state: UpdateViewState), App._show_update_dialog(), and App._confirm_install().
- WorkspaceView.set_update_state(state) renders status pill/button/banner; it performs no HTTP/file work.

- [ ] **Step 1: Instantiate after the window is usable**

Create ReleaseClient, UpdateMetadataStore, and UpdateController after _build_ui(). Schedule self.after(750, self.update_controller.check_startup). Do not call the existing _do() worker because that disables document actions during network activity.

- [ ] **Step 2: Map exact UI states**

Use the Thai copy ตรวจสอบอัปเดต, กำลังตรวจสอบ..., เป็นเวอร์ชันล่าสุด, มีเวอร์ชันใหม่ vX.Y.Z, กำลังดาวน์โหลด..., พร้อมติดตั้ง, and ตรวจสอบอีกครั้ง. Available shows release notes/version/size and actions ดาวน์โหลดและติดตั้ง and เปิดหน้าดาวน์โหลด. Error leaves document controls enabled.

- [ ] **Step 3: Require confirmation**

_confirm_install uses messagebox.askyesno with version and target path. Only Yes calls controller.install. Cancel leaves READY. Download cancel removes only the staging directory.

- [ ] **Step 4: Add fallback and close handling**

Use webbrowser.open(release_url) for manual download and install failure. Call controller.close() before Word shutdown in _on_close(). Source mode offers only the release page.

- [ ] **Step 5: Update README**

Document the 24-hour startup check, manual check, explicit confirmation, checksum, offline behavior, and fallback. State that a release must contain the EXE and .sha256 pair.

- [ ] **Step 6: Run imports and complete unit tests**

Run:
~~~bash
py -3.12 -m unittest discover -s tests -v
py -3.12 -c "import app, update_contract, update_metadata, update_service, update_runner, update_controller; print('updater imports: PASS')"
~~~
Expected: all tests pass and the import command prints updater imports: PASS.

- [ ] **Step 7: Commit UI integration**

~~~bash
git add app.py README_TH.txt update_contract.py update_metadata.py update_service.py update_runner.py update_controller.py tests
git commit -m "feat: add non-blocking GitHub Update Center"
~~~

### Task 7: Make builds and Releases deterministic

**Files:**
- Modify: build_exe.bat:5-40
- Create: .github/workflows/release.yml

**Interfaces:**
- Local build continues to produce dist\\TriangleSign-v%VER%.exe.
- When CI=1, build_exe.bat exits without pause.
- Workflow triggers on tags matching v*.*.* and publishes the EXE/checksum pair.

- [ ] **Step 1: Add CI-safe build exit and artifact check**

Keep existing PyInstaller options/data/hidden imports. Before the final exit, fail when dist\\TriangleSign-v%VER%.exe is absent. Use this exact tail so CI fails while local builds remain pause-visible:

~~~bat
if not exist "dist\TriangleSign-v%VER%.exe" (
  echo Missing build artifact: dist\TriangleSign-v%VER%.exe
  exit /b 1
)
if /I "%CI%"=="1" exit /b 0
pause
~~~

- [ ] **Step 2: Create the Windows release workflow**

Use checkout, setup-python 3.12, install requirements plus pyinstaller/pillow, parse APP_VERSION from app.py, assert the tag version equals it, run set CI=1 and call build_exe.bat, run the full unittest suite and pure DOCX smoke, calculate Get-FileHash -Algorithm SHA256, write lowercase hash plus two spaces plus exact EXE filename to the sidecar, and publish with gh release create. Use GH_TOKEN: ${{ github.token }} only for publishing.

~~~yaml
name: Release
on:
  push:
    tags:
      - "v*.*.*"

jobs:
  windows-release:
    runs-on: windows-latest
    permissions:
      contents: write
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"
      - name: Build and test
        shell: cmd
        run: |
          py -3.12 -m pip install -r requirements.txt pyinstaller pillow
          set CI=1
          call build_exe.bat
          py -3.12 -m unittest discover -s tests -v
          py -3.12 -c "from pathlib import Path; import tempfile; import merge_engine; out=Path(tempfile.mkdtemp())/'smoke.docx'; assert Path(merge_engine.generate_one('type2_name', 'CI smoke', out_path=str(out))).exists()"
      - name: Check tag and checksum
        id: metadata
        shell: pwsh
        run: |
          $version = (Select-String -Path app.py -Pattern '^APP_VERSION\s*=\s*"([^"]+)"$').Matches.Groups[1].Value
          if ("v$version" -ne "${{ github.ref_name }}") { throw "tag/version mismatch" }
          $exe = "dist\TriangleSign-v$version.exe"
          if (-not (Test-Path $exe)) { throw "missing executable" }
          $hash = (Get-FileHash $exe -Algorithm SHA256).Hash.ToLowerInvariant()
          if ($hash.Length -ne 64) { throw "invalid checksum" }
          "$hash  TriangleSign-v$version.exe" | Set-Content "$exe.sha256" -Encoding ascii
          "version=$version" | Out-File -FilePath $env:GITHUB_OUTPUT -Encoding utf8 -Append
      - name: Publish
        shell: pwsh
        env:
          GH_TOKEN: ${{ github.token }}
          VERSION: ${{ steps.metadata.outputs.version }}
        run: |
          gh release create "${{ github.ref_name }}" "dist\TriangleSign-v$env:VERSION.exe" "dist\TriangleSign-v$env:VERSION.exe.sha256" --generate-notes --title "Triangle Sign Generator ${{ github.ref_name }}"
~~~

The workflow uses the tag ref directly and passes the parsed application version through the metadata step, so it does not rely on an unsupported string-trimming expression. The workflow must fail on tag mismatch, missing EXE, invalid checksum, or failed tests.

- [ ] **Step 3: Validate build locally when prerequisites exist**

Run: cmd /c "set CI=1&&call build_exe.bat"
Expected: exit 0 and the current version asset in dist. Run Get-FileHash on the EXE and compare with the generated lowercase sidecar.

- [ ] **Step 4: Commit CI automation**

~~~bash
git add build_exe.bat .github/workflows/release.yml
git commit -m "ci: publish verified Windows releases"
~~~

### Task 8: End-to-end verification and handoff

**Files:**
- Test: update_contract.py, update_metadata.py, update_service.py, update_runner.py, update_controller.py, app.py, build_exe.bat, .github/workflows/release.yml

- [ ] **Step 1: Run deterministic tests**

Run: py -3.12 -m unittest discover -s tests -v
Expected: 0 failures, no network calls, and no Microsoft Word requirement for pure tests.

- [ ] **Step 2: Exercise fake release states**

Use fixtures for up-to-date, newer stable, prerelease-only, missing asset, timeout, malformed JSON, interrupted download, and checksum mismatch. Confirm the current executable remains byte-for-byte unchanged after every failure.

- [ ] **Step 3: Exercise frozen helper on Windows**

Use a disposable copy of the current EXE and staged test EXE. Confirm wait, replace, relaunch, cleanup, and backup restore when the target is locked/read-only.

- [ ] **Step 4: Exercise user-facing behavior**

Run offline, confirm document actions remain available, click manual check, simulate AVAILABLE, cancel download, retry, confirm install dialog, and open the manual release URL. Confirm startup success does not open a modal.

- [ ] **Step 5: Verify release contract**

Use a disposable tag/repository fixture and confirm CI rejects a mismatched APP_VERSION, creates both assets, and publishes names accepted by select_assets().

- [ ] **Step 6: Record only verified documentation corrections**

Run git status --short and git diff --check. If README_TH.txt needs a documentation-only correction after verification, commit that correction separately.
