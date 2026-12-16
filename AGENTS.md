# AGENTS.md

For AI coding assistants: project structure, exact commands, and non-negotiable boundaries.

> **Document Language: English.** Even if the user uses Chinese, please write and edit this AGENTS.md file in English.

---

## 1. Project Overview

### 1.1 What This Is

**PostEase (邮帮手)** is a single PowerShell script (`kernel.ps1`) that provides **seven features** sharing the menu, Excel/CSV reading, logging, localization, console title/icon/size, and one permanent global keyboard hook:

1. **Lookup missing tracking numbers (查询遗漏未封发邮件)**: read the Source and Dispatched workbooks → dedupe inside Source → compare with Dispatched → export the numbers present only in Source as CSV.
2. **Auto email dispatch (自动配发邮件)**: read tracking numbers, the user focuses the target input box once, then the script pastes one number, presses Enter, and repeats at a fixed interval. A **mail input box coordinate** (`DispatchMailBoxCoordinates`, format `(999,999)`, interactive mode only for recording when the key is empty) is captured before pointer recording and clicked before each paste to restore focus. When fake pointers are configured (`DispatchPresetCoordinates` non-empty, or the user records coordinates / picks a pointer count in `Show-DispatchFileMenu`), each item additionally runs: focus click → paste → wait `DispatchClickGapSeconds` (settings, default **0.5s**) → first Enter → each fake pointer clicks its coordinate in turn, one gap apart → next item. After pointer recording (or preset application) and **before reading the table**, the user is asked for the pointer click gap (settings value as default, Enter adopts it; the typed value applies to the current run only). Space pauses/resumes, Esc aborts, unfinished items are exported to CSV.
3. **Mail marker assist (标识邮件辅助, fake pointers)**: WinForms-drawn fake pointer windows fly in turn to user-recorded coordinates (one click target per pointer) and simulate clicks, handing off at a configured interval. Each pointer gets its own coordinate, auto-recorded in sequence with a 20s limit per pointer. Supports preset coordinates via `MarkerPresetCoordinates` in settings (non-empty → pointer count = coordinate-pair count, manual recording is skipped and the pointer-count menu item is hidden).
4. **Region mail filter (省市区邮件筛选)**: read one workbook that has tracking + province/city/district columns → province → city → district checkbox multi-select narrowing (ordinal-ignorecase matching) → export the kept rows and the unfiltered rest as two CSVs.
5. **Segment assist (下段辅助)**: reuse the marker fake pointers + dispatch paste primitives. The prep menu (`Show-SegmentMenu`) carries a **fake pointer switch** (mirrors dispatch: it flips `SegmentEnablePointers`, persists it via `Update-SettingValue`, hides the pointer-count item while off, and hides it too when presets exist). With the switch off the run is paste + Enter only — no mail box coordinate, no pointer recording/clicking. A **mail input box coordinate** (`SegmentMailBoxCoordinates`, format `(999,999)`) is captured before pointer recording and clicked before each paste to restore focus. Per item: focus click (`SegmentMailBoxCoordinates`, captured/recorded once per run when the key is empty) → paste a tracking number into the focused input → first Enter after `SegmentClickGapSeconds` (settings, default 1s) fake pointer 1 clicks its coordinate, then each further pointer clicks 1 interval apart → **no second Enter** → next item. Confirm prompt shows "即将下段 X 条有效邮件号" before a 3-2-1 countdown (user clicks the target input during it). After pointer recording (or preset application) and **before reading the table**, the user is asked for the pointer click gap (settings value as default, Enter adopts it; the typed value applies to the current run only). Supports preset coordinates via `SegmentPresetCoordinates` (same semantics as marker).
6. **Mail barcode generation (邮件条码生成)**: read a table of tracking numbers (reuse `Get-TrackingNumbersFromFile`), preview, then after Enter-confirm + a 3-2-1 countdown a topmost WinForms popup shows each Code128 barcode in turn. Before reading the table the user is prompted for the per-item display interval (`OperationIntervalPrompt` via `Read-InputLine`: Enter adopts the `BarcodeIntervalSeconds` settings default, default 1s, valid 0.1–60, invalid input falls back with a warning — this is the generic prompt key, there is no `BarcodeIntervalPrompt`). The popup disables minimize (`MinimizeBox=false`), allows maximize (`MaximizeBox=true`), and uses `SizeMode=Zoom` + `Dock=Fill` so the barcode scales proportionally and stays centered; `ClientSize` is only set while `WindowState -eq 'Normal'` (setting it while maximized pins the layout to the old size — do not reintroduce). Barcodes are drawn in memory via `System.Drawing` (no image files). Space pauses/resumes, Esc aborts; on abort the remaining numbers are exported via `Export-DispatchRemaining`. Pure-digit even-length numbers use Code C, odd-length mixes B→C, everything else Code B; the checksum is included.

7. **Mail modify assist (邮件修改辅助)**: reuse the segment assist framework. Each pointer records **coordinate + paste value + Enter flag**: the user clicks the coordinate (20s limit), then inputs the text to paste after the pointer hits (empty = click only), then y/n whether an extra Enter follows the paste. Presets persist via `ModifyPresetCoordinates` in settings, format `(x,y,value,enter1or0)` e.g. `(999,999,2000,1),(999,999,1500,0)` (non-empty → pointer count = pair count, recording skipped, pointer-count item hidden). Interval comes from `ModifyClickGapSeconds` (settings, default 1.2s, asked before reading the table via the shared `Read-PointerIntervalSeconds` prompt); it gates every gap in the item. A **mail input box coordinate** (`ModifyMailBoxCoordinates`, format `(999,999)`) is also recorded (or preset) — a fake pointer clicks it before each paste to restore focus lost after Alt+S/Enters. Per item: focus click → paste tracking → Enter after one `ModifyClickGapSeconds` gap → each pointer flies, clicks, pastes its value (extra Enter per flag), one gap between pointers → **Alt+S (`%s`) is sent to save, followed by two Enters (each gap = `ModifyClickGapSeconds`, pause-aware)** → one `ModifyClickGapSeconds` rhythm gap → next item. Space pauses/resumes, Esc aborts and exports remaining via `Export-DispatchRemaining`. Main functions: `Show-ModifyMenu`, `Invoke-ModifyAssist`, `Read-SaveModifyPreset`.

All seven are entered from the arrow-key main menu (query / dispatch / marker / region / segment / barcode / modify, with help and exit under the "Other options" group header); none is a separate program. A second entry, `检查更新 - Check Update.cmd` → `updater.ps1`, is the updater (backup / online update / local package / restore), documented in 1.8.

The product was renamed from an earlier "China Post Tracking Lookup Tool" — the internal C# type names (`ChinaPostGlobalKeyHook`, `ChinaPostMarkerNative`, `ChinaPostWindowIcon`, `ChinaPostWindowHelper`) intentionally keep the old prefix and are **not** dead code.

### 1.2 Stack and Hard Prerequisites

| Item | Notes |
|---|---|
| Language/runtime | PowerShell 5.1+ (7 preferred; launcher tries `pwsh` **7+ only** — PowerShell 6 is .NET Core without WinForms, see 2.1 — then falls back to Windows PowerShell 5.1). Keep `#requires -Version 5.1`; PS7-only syntax is forbidden (`??`, `?.`, ternary, `-Parallel`) |
| Table reading | `.csv` parsed natively by the script; `.xlsx/.xls/.xlsm` via Excel/WPS COM (multi-ProgID probing) |
| Dispatch injection | Clipboard (`Set-Clipboard`, falling back to WinForms) + `WScript.Shell.SendKeys` |
| Global hotkeys / key interception | C# low-level keyboard hook (`SetWindowsHookEx` + `WH_KEYBOARD_LL`) compiled at runtime with `Add-Type` |
| Fake pointers | Runtime-compiled C# `ChinaPostMarkerNative` (`SetCursorPos` / `mouse_event` / `GetAsyncKeyState` / `WindowFromPoint`) + WinForms transparent forms |
| Console chrome | Runtime-compiled C# `ChinaPostWindowIcon` / `ChinaPostWindowHelper` (Win32 `WM_SETICON`, `SetWindowPos` topmost, `SetConsoleWindowInfo`-style resize for `WindowWidth`/`WindowHeight`), plus `$Host.UI.RawUI.WindowTitle`; `Disable-ConsoleQuickEdit` turns off QuickEdit so accidental selections cannot freeze the run |
| Encoding | `.ps1` **must be UTF-8 with BOM**; launcher uses `chcp 65001` |

> Dispatch and marker both need a **foreground desktop session**: they inject real keystrokes or move the real mouse, so headless/remote shells cannot use them.

### 1.3 Directory and File Responsibilities

```
PostEase\
├── kernel.ps1                              Main app script
├── updater.ps1                             Updater script (check update / backup / local package / restore), see 1.8
├── 启动邮帮手 - Launch PostEase.cmd        Double-click entry: probes PowerShell version, then runs kernel.ps1, forwarding args
├── 检查更新 - Check Update.cmd             Double-click entry for updater.ps1 (same PowerShell probing pattern, SCRIPT=%~dp0updater.ps1)
├── AGENTS.md                               This file
├── README.md                               English README (default entry)
├── README.zh-CN.md                         Simplified Chinese README
├── LICENSE                                 License file
├── settings\settings.txt                   Single source of all user config; auto-regenerated with defaults if deleted (UTF-8 BOM); missing keys are backfilled at their template positions on startup and retired keys (see `$retiredKeys`) are removed; `LastFileDialogDir` is rewritten in place by `Update-SettingValue` after every file-dialog pick
├── icon\32x32.ico                          Console/taskbar icon applied at startup
├── testdata\                               Test data
│   ├── 源表格_测试.xlsx                     Lookup Source fixture (contains duplicates)
│   ├── 已封发_测试.xlsx                     Lookup Dispatched fixture
│   ├── 邮件号_200条_测试.xlsx               Generated fixture: 200 unique numbers (9861234500000–9861234500199, column A as text)
│   ├── 邮件号_省市区镇.xlsx                 Region filter fixture: tracking + province/city/district columns
│   ├── 省市区_测试.xlsx                     Region filter fixture (test copy)
│   └── 模拟测试内网页.html                  Local static mock intranet page (with duplicate-detection UI), safe for rehearsing dispatch/marker clicks
```

Runtime output (auto-created, must stay out of version control):

- `report\execution_log.log` — `Initialize-Log` **deletes the old log and recreates it** each session; records environment, window title, menu choices, COM probing, keystroke timing, and error stacks.
- `result\MissingTracking_<yyyyMMdd_HHmmss>.csv`, `result\DispatchRemaining_<yyyyMMdd_HHmmss>.csv`, `result\RegionFilter_<suffix>_<yyyyMMdd_HHmmss>.csv` — `result\` is created on first export.
- `backup\` (updater only) — versioned zips `PostEase_backup_<version>_<stamp>.zip`, newest `$Script:BackupKeep` = 5 kept; `update\` (updater only) — staged update packages. Both are in the updater's exclude lists (`$Script:ProtectedNames` / `$Script:BackupExcludeDirs`), so an update never overwrites them.

> Test workbooks live in `testdata\`; always pass the `testdata\` prefix. The product ships **no local installer folders** — `:NoPowerShell` in the launcher prints official Microsoft download links instead (Windows PowerShell 5.1 → `https://www.microsoft.com/en-us/download/details.aspx?id=54616`, PowerShell 7 MSI guide → `https://learn.microsoft.com/zh-cn/powershell/scripting/install/install-powershell-on-windows?view=powershell-7.6#msi`). Do not re-add `if exist` folder probing or reintroduce installer folders into the repo.

### 1.4 Script Structure (by section, top to bottom)

Re-run `Select-String -Pattern '^function '` before trusting this table; the rows are ordered sections, not fixed line ranges (line numbers drift constantly — do not reintroduce them). Config lives in `settings\settings.txt` (loaded by `Initialize-AppSettings` at the top of `Start-Main`); runtime state blocks sit directly above the section that owns them, not in a top-of-file globals pile. Feature sections carry a `# ========== 名称：说明 ==========` banner and sub-sections use `# ---------- 说明 ----------` dividers.

| Section | Contents |
|---|---|
| Header / `param()` | `#requires` + header + `param()` (`-Lang` / `-SourceFile` / `-DispatchedFile` / `-TrackingColumn` / `-DispatchFile` / `[Nullable[double]]$Interval` / `-NoPause`) + `$Script:AppVersion` |
| `Initialize-AppSettings` | `Initialize-AppSettings`: `$defaults` ordered seed (**single source of config truth**; keys currently: `UiLang`, `PinToTop`, `WindowWidth`/`WindowHeight`, `MailNumberKeywords`, `PointerMinCount`/`PointerMaxCount`/`PointerRecordSeconds`/`PointerClickDelayMs`, `DispatchEnablePointers`/`DispatchClickGapSeconds`/`DispatchPresetCoordinates`/`DispatchMailBoxCoordinates`, `MarkerDefaultIntervalSeconds`/`MarkerPresetCoordinates`, `SegmentClickGapSeconds`/`SegmentPresetCoordinates`/`SegmentMailBoxCoordinates`, `ModifyClickGapSeconds`/`ModifyPresetCoordinates`/`ModifyMailBoxCoordinates`, `BarcodeIntervalSeconds`, `Region*Keywords`, `LastFileDialogDir`), seeds script variables, then loads/overrides from the file (regenerates if missing). Also owns `Update-SettingValue` (single-key in-place write / append; failures `WARN`-only), **dead-config cleanup** (`$retiredKeys` = `AppVersion`, `MarkerDefaultDelayMs`, `HeaderKeywords`, `MarkerMinPointers`, `MarkerMaxPointers`, `MarkerRecordSeconds`, `DefaultInterval`) and **missing-key backfill** at template positions; user-written unknown keys are kept. Defined here, **called at the top of `Start-Main`** |
| Localization | `$Script:Strings` localization table (`zh`/`en`, keys must match one-to-one; run 2.4 to verify) |
| Logging | Logging: `RootDir`/`ReportDir`/`LogPath`/`LogReady` state + `Get-T`, `Get-PowerShellExecutable`, `Format-LogValue`, `Write-Log`, `Write-LogError`, `Initialize-Log` |
| Console helpers | Console helpers: `Write-Rule`, `Get-CleanString`, `Write-Line`, `Read-InputLine`, `Set-ConsoleWindowTitle`, `Set-ConsoleWindowIcon` (Win32 icon), `Initialize-ConsoleWindowHelper` (C# `ChinaPostWindowHelper`), `Set-ConsoleWindowTopMost`, **`Set-ConsoleWindowSize`** (`WindowWidth`/`WindowHeight` with bounds 0-500 / 0-300 cols-rows, 0 = keep), **`Disable-ConsoleQuickEdit`** (prevents typing into the console from freezing the run), **`Set-LegacyConsoleCompat`** (Win7/legacy conhost fallback), `Restore-ConsoleFocus`, `Test-InteractiveConsole`, `Wait-AnyKey` |
| Keyboard hook | Global keyboard hook state (`KeyMap`/`KeyState`/`KeyMonitorReady`/`KeyIntercept`/`SpacePressed`/`EscapePressed`) + `Initialize-KeyMonitor` (C# `ChinaPostGlobalKeyHook`), `Stop-KeyMonitor`, `Enter-KeyIntercept`/`Exit-KeyIntercept`, `Suspend-KeyCapture`/`Resume-KeyCapture` (pass-through during menus), `Get-KeyDownFlags`, `Reset-KeyFlags`, `Clear-BufferedKeys`, `Wait-EscReleased` (held Esc must not leak into the next menu) |
| Dispatch primitives | Dispatch state (`DispatchAborted`, `WshShell`) + primitives: `Wait-DispatchInterval`, `Set-SystemClipboard`, `Send-KeysToTarget`, `Paste-TrackingNumber`, `Export-DispatchRemaining`; shared interval/dialogue helpers: **`Wait-PauseAwareInterval`** (`-Seconds -Index -Total -PausedKey -ResumeKey`, returns `done`/`paused`/`abort`, drains Space/Esc, pause time is subtracted from the remaining gap), **`Wait-EnterKey`** (Enter-only wait, used before countdowns), `Wait-AnyKey` |
| Menus | `Show-ArrowMenu` (`TitleByIndex`/`HintByIndex`/`BlankBeforeIndex`/`GroupHeaderByIndex`/`BlankAfterGroupHeader`; suspends/resumes hook interception internally), `Show-ArrowMultiSelectMenu` (checkbox `[x]/[ ]` + confirm row; non-interactive fallback: numbered list + comma-separated indices), `Show-LanguageMenu`, **`Clear-ScreenSafely`**, `Show-Header` (optional `-ShowSponsor`), `Show-Menu` (8 items: query / dispatch / marker / region / segment / barcode / modify / help / exit — see 2.1) |
| Excel/CSV reading | Excel/CSV reading: `Get-ExcelFileFromDialog` (invisible topmost owner form + `LastFileDialogDir` + `Restore-ConsoleFocus` in `finally`), `Get-OfficeComApp`, `Read-ExcelRows`, `Test-ExcelComAvailable`, native CSV path (`Get-CsvEncoding`, `Get-CsvDelimiter`, `Split-CsvLine`, `Read-CsvRows`), `Read-TableRows` (`.csv` native, others via COM) |
| Data helpers | Data helpers: `Get-TrackingNumber`, `Convert-CellToText`, `Get-ColumnCandidates`, `Find-TrackingColumn`, `Get-TrackingNumbersFromFile` (`Tracking`/`Row`/`Invalid`; shared by dispatch / segment / modify / barcode), `Find-RegionColumn`, `Read-RegionTable` (throws `RegionNoColumn` when any region column is missing) |
| Lookup | `Export-Result`, `Get-FileDisplayName`, `Show-QueryFileMenu`, `Invoke-Lookup` |
| Dispatch menu / region filter | `Show-DispatchFileMenu` (file selection + pointer-count item when `DispatchEnablePointers` and no presets + fake-pointer toggle persisted), `Read-DispatchPresetTargets`, **Region filter**: `Export-RegionResult`, `Show-RegionFileMenu`, `Invoke-RegionFilter` |
| Dispatch run | **Dispatch**: `Invoke-Dispatch`, `Wait-DispatchConfirm`, `Wait-PauseAwareInterval` (per item: mail-box focus click → paste → gap → first Enter → pointer clicks one gap apart; `DispatchClickGapSeconds` default 0.5) |
| Help | `Show-HelpDetail`, `Show-Help` (help pages per feature; each page ends with Enter straight back to the main menu) |
| Fake-pointer engine / marker | **Shared fake-pointer engine** (WinForms sprites fly to targets, used by marker / segment / modify): `Initialize-PointerNative` (C# `ChinaPostMarkerNative`), `New-PointerSprite`, `New-PointerHost`, `New-PointerWindow`, `Set-PointerPosition`, `Set-PointerActive`, `Invoke-PointerFly`, `Invoke-PointerFakeClick`, `Close-Pointers`, `Get-PointerClickPoint`, `Read-PointerClickCoordinate`, `Read-PointerCountPrompt`, `Read-PointerCount`. Then **Mail marker assist**: `Show-MailMarkerMenu`, `Invoke-MailMarker`, `Read-PointerIntervalSeconds` (shared by marker / dispatch / segment / modify: Enter adopts the feature's settings default, valid 0.1–60, invalid input warns and falls back; click-before delay comes from `PointerClickDelayMs`, no prompt) |
| Mail box helpers | **Mail box coordinate helpers** (shared by dispatch / segment / modify; each feature owns its own `*MailBoxCoordinates` settings key and falls back to manual recording when empty): `Get-MailBoxCoordinateFromSettings`, `Read-MailBoxCoordinateStep`, `Invoke-MailBoxFocusClick` (cursor jumps → click → fly home), `Read-SaveCoordinatesChoice` (after manual recording: `y` persists pointer **and** mail-box coordinates to settings, otherwise this run only) |
| Segment assist | **Segment assist (下段辅助)**: `Show-SegmentMenu` (fake pointer switch toggling `SegmentEnablePointers` / pointer-count item hidden when the switch is off or presets exist / select table / start / back), `Invoke-SegmentAssist` (reuses marker pointers + dispatch paste/key primitives; switch off → paste + Enter only, `SegmentMailBoxCoordinates`/presets ignored and no coordinate recording; switch on → mail-box coordinate loaded from `SegmentMailBoxCoordinates` or recorded once, presets parsed only while the switch is on) |
| Modify assist | **Mail modify assist (邮件修改辅助)**: `Read-SaveModifyPreset`, `Show-ModifyMenu` (pointer-count item only when no presets), `Invoke-ModifyAssist` (`ModifyPresetCoordinates` format is `(x,y,pasteValue,enter0|1)`; per item: focus click → paste → Enter → pointers click+paste → Alt+S + two Enters; `ModifyClickGapSeconds` default 1.2) |
| Barcode | **Mail barcode generation (邮件条码生成)**: `ConvertTo-Code128Values` (Code C for even digits, B→C mix for odd, Code B otherwise, with checksum), `New-BarcodeBitmap` (in-memory `System.Drawing`, 2px module, quiet zone 10 modules, number printed below), `Show-BarcodeMenu` (select table / start / back), `Invoke-BarcodeShow` (interactive-only → file menu → interval prompt via `Read-InputLine` against `BarcodeIntervalSeconds` → table read → preview → `Wait-EnterKey` confirm → 3-2-1 countdown → popup per item, Space pause/resume, Esc abort exports remaining) |
| Main loop | Main-loop state (`ExitRequested`, `LastResult`) + `Start-Main` (settings → log → **`Set-LegacyConsoleCompat`** → title → **window size** → icon → topmost → **`Disable-ConsoleQuickEdit`** → PS-version guard → encoding → **permanent hook install** → language → COM need by extension → parameter-driven or interactive main loop) + top-level `try { Start-Main } catch { ... }` |

### 1.5 Key Conventions

- **Configuration lives only in `settings\settings.txt`** (`Key = Value` lines, `#` comments, UTF-8 BOM): `UiLang`, `PinToTop`, `WindowWidth`/`WindowHeight`, `DispatchEnablePointers`, `DispatchClickGapSeconds`, `DispatchPresetCoordinates`, `DispatchMailBoxCoordinates`, `PointerMinCount`, `PointerMaxCount`, `PointerRecordSeconds`, `MarkerDefaultIntervalSeconds`, `PointerClickDelayMs`, `MarkerPresetCoordinates`, `SegmentClickGapSeconds`, `SegmentPresetCoordinates`, `SegmentMailBoxCoordinates`, `ModifyClickGapSeconds`, `ModifyPresetCoordinates` (`(x,y,value,enter1or0)` tuples), `ModifyMailBoxCoordinates`, `BarcodeIntervalSeconds`, `MailNumberKeywords` (renamed from `HeaderKeywords`, which is retired and auto-removed from old settings files), `RegionProvinceKeywords` (`省份,省`), `RegionCityKeywords` (`市,城市,地级市`), `RegionDistrictKeywords` (`区县,区,县`), `LastFileDialogDir`. `DefaultInterval` is retired (dispatch/segment/modify each have their own gap key). The three `*MailBoxCoordinates` keys all use format `(999,999)` and are per-feature independent; empty means manual recording. **`AppVersion` is not a setting** — it is the internal constant `$Script:AppVersion` near the top of the script. Do not hardcode these values elsewhere; the `$defaults` ordered hashtable inside `Initialize-AppSettings` is the only seed (it regenerates a missing file and backfills missing keys so no variable ends up `$null`). `LastFileDialogDir` is runtime-recorded config: `Get-ExcelFileFromDialog` saves the picked directory via `Update-SettingValue` so the next dialog opens there. Runtime state (`ExitRequested`, `LastResult`, hook keys, `WshShell`, path derivations) is **not** config — it stays in the script, in a state block directly above the section that owns it.
  - **Startup key backfill (no overwrite)**: after loading, any key present in `$defaults` but missing from the file is inserted back at its **template-order position** (before the next existing key's comment block; appended at the end only when no later key exists), so a version upgrade adds new keys without ever touching the user's configured values. Idempotent.
  - **Dead-config cleanup**: keys listed in `$retiredKeys` (currently `@('AppVersion', 'MarkerDefaultDelayMs', 'HeaderKeywords', 'MarkerMinPointers', 'MarkerMaxPointers', 'MarkerRecordSeconds', 'DefaultInterval')` — keys that once existed in `$defaults` and were later removed) are deleted from the file along with their comment lines and the blank above them. User-written unknown keys are **never** removed. When you remove a key from `$defaults`, add its name to `$retiredKeys`.
- **Localization**: every user-facing string goes through `Get-T '<key>'`; hardcoding Chinese/English in logic is forbidden. Sole exception: `Show-LanguageMenu` reads `$Script:Strings.zh.*` / `.en.*` directly, since no language is chosen yet.
- **Console chrome at startup**: `Start-Main` runs `Set-ConsoleWindowTitle` → `Set-ConsoleWindowIcon` → `Set-ConsoleWindowSize` (`WindowWidth`/`WindowHeight`) → `Set-ConsoleWindowTopMost` before anything else, and calls `Set-ConsoleWindowTitle` again after the language is settled. The title comes from the `WindowTitle` key; the icon is `icon\32x32.ico` (applied via Win32 because `[Console]` has no icon API); topmost is gated by `$Script:PinToTop`. All three are no-ops when output is redirected and never throw (failures are `WARN`-logged).
- **Two-stage file selection**: lookup starts only after both files are chosen; when both paths are supplied as parameters, selection is skipped entirely. Region filter uses its own single-file menu (`Show-RegionFileMenu`).
- **File-dialog focus**: every dialog run ends with `Restore-ConsoleFocus` in `finally` (invisible topmost owner form keeps the dialog on top; the C# helper taps Alt before `SetForegroundWindow` to bypass Windows foreground restrictions). Do not remove it — without it the console loses focus after picking a file.
- **Menus**: UP/DOWN + Enter to confirm, Esc to go back. Never ask users to type numbers (non-interactive fallback excepted).
- **In-place redraw**: `Show-ArrowMenu` refreshes highlights via `[Console]::SetCursorPosition`, hides the cursor during the menu and restores it in `finally`.
- **Non-interactive fallback**: when output is redirected it degrades to a numbered list + line input; `Test-InteractiveConsole` is the single decision point.
- **WPS compatibility**: ProgID order `Excel.Application` → `Ket/KET/ET/Kingsoft.Application`; the first that works wins, failures logged as `WARN`; properties WPS lacks (`Visible`/`DisplayAlerts`/`AskToUpdateLinks`/`EnableEvents`) each need their own `try/catch`.
- **COM lifecycle**: `Read-ExcelRows` opens read-only; `finally` closes without saving, calls `Quit`, releases all objects, then `GC.Collect()` + `WaitForPendingFinalizers()`.
- **CSV reading**: `Read-CsvRows` detects encoding (BOM → strict UTF-8 → GBK fallback) and delimiter (`,`/Tab/`;`/`|` scoring, quotes never split); `Read-TableRows` dispatches by extension. **CSV-only input requires no spreadsheet suite** (`Start-Main` skips the COM check accordingly).
- **Column detection**: `Find-TrackingColumn` matches headers against `$Script:HeaderKeywords` (loaded from the settings key `MailNumberKeywords`: Chinese `邮件号`/`运单号`/`单号`… and English `tracking`/`waybill`/`number`…), first 5 rows, then falls back to data-column scoring (`TrackingLike` ratio). Keep the keyword list in sync if a new header wording appears.
- **Error messages persist**: always `Wait-AnyKey`, never `Start-Sleep` (the next `Clear-Host` would wipe it anyway). `Start-Sleep` is only legal for timing/simulation (dispatch buffers, pointer animation, polling loops).
- **Logging**: `Write-Log` is a no-op until `Initialize-Log` succeeds; a logging failure disables logging without throwing; `Write-LogError` also records exception type, inner exception, HResult, line, statement, and stack trace.
- **`-TrackingColumn`**: kept in `param()` and logged, but **not used anywhere** — the column is auto-detected by `Find-TrackingColumn`. Do not delete it, and do not wire it up unprompted.
- **Dispatch is keyboard-driven plus optional fake-pointer clicks**: the user focuses the target input box (the intranet session is already logged in, so the script touches neither credentials nor navigation); it only pastes and presses Enter. Fake pointers are gated by the `DispatchEnablePointers` setting (seeded `true` in code but the shipped `settings.txt` template default is `false`, toggled in `Show-DispatchFileMenu` and persisted via `Update-SettingValue`; when off, preset coordinates **and** `DispatchMailBoxCoordinates` are ignored, recording is skipped, and the run is paste+Enter only). When pointers are enabled (`DispatchPresetCoordinates` non-empty → pointer count = coordinate-pair count and manual recording is skipped; otherwise `Show-DispatchFileMenu` offers a pointer-count item and each coordinate is recorded like marker), the per-item flow becomes: mail-box focus click (when `DispatchMailBoxCoordinates` is set) → paste → wait `DispatchClickGapSeconds` (settings, default **0.5s**) → first Enter → each pointer clicks its coordinate in turn, one gap apart. Never add auto-login, element locating, or browser automation.
- **The dispatch interval is unified (like modify assist)**: one `DispatchClickGapSeconds` gap (or `$Interval` param override) gates paste→Enter, Enter→pointer 1, between pointers, and between items, all via `Wait-PauseAwareInterval`; the typed interval applies to the current run only. `Paste-TrackingNumber` keeps the `60ms` pre-paste buffer; the old fixed 150ms post-paste buffer was replaced by the unified gap. `DefaultInterval` is retired.
- **`[Nullable[double]]$Interval`**: `$null` in `param()`; when supplied it overrides the unified gap; values at `<= 0` or `> 60` (in `Invoke-Dispatch`) fall back to `DispatchClickGapSeconds`.
- **Hotkeys use a low-level hook, not `GetKeyState`** (the latter only sees this process's windows). The hook is installed **once and permanently** in `Start-Main` and shared by all modules; if it cannot install, each module reports unavailability without aborting the program.
  - The callback only enqueues into a `ConcurrentQueue<int>`; `Get-KeyDownFlags` drains it from the main loop. Doing real work in the callback stalls system-wide keyboard input.
  - **Interception (`Enter-KeyIntercept`/`Exit-KeyIntercept`)**: during automated flows the hook swallows Space/Esc instead of forwarding; during interactive menus `Suspend/Resume-KeyCapture` lets keys through, otherwise a menu's Esc gets eaten and "Esc does nothing".
  - Every flow (success, abort, error) must reach `Exit-KeyIntercept` / `Stop-KeyMonitor`; never leave a hook installed.
  - **Esc-release hygiene**: a physically held Esc generates OS key repeats that leak into the next menu even after the flags are cleared. `Reset-KeyFlags` therefore also drains the hook queue (`DrainQueue`) and the console input buffer (`Clear-BufferedKeys`), and `Wait-EscReleased` is called after Esc-captured coordinate recording (dispatch / marker / segment) to wait until no new Esc arrives for ~300ms before continuing. Keep both on any path that consumes an Esc.
  - Before interception the keys also reach the focused page: Space inserts a character, Esc may trigger page behaviour. If users report side effects, switch `$Script:KeyMap` / the C# `VK_SPACE`/`VK_ESCAPE` constants to function keys (e.g. F9/F12) rather than disabling the hook.
- **Dispatch progress lines are append-only**: every item prints `正在配发 X / N`; **never** erase the last line with cursor-up tricks (that once hid the final item, was removed deliberately, do not reintroduce).
- **Clipboard is backed up**: `Set-SystemClipboard` backs up the original text clipboard; the flow puts it back in `finally`.
- **Marker essentials**: coordinates are captured by the user clicking once per pointer (20s countdown per step — `PointerRecordSeconds` — Esc returns to the main menu immediately) — unless `MarkerPresetCoordinates` in settings is non-empty, in which case pointer count = coordinate-pair count and manual recording is skipped entirely; pointer count 2–`PointerMaxCount` (default 20), adjusted in `Show-MailMarkerMenu`/`Read-PointerCount` before recording starts (`Show-MailMarkerMenu` hides the pointer-count item when preset coordinates exist); `Read-PointerCount` must receive the current value (otherwise re-entry resets to the minimum); recording runs **in sequence, pointer 1 → N**, each pointer storing its own `(X, Y)` in the `$targets` array (there is no single button+dialog pair); a click is "fake pointer flies to target (cubic-eased `Invoke-PointerFly`) → real cursor teleports and clicks (`Invoke-PointerFakeClick`) → teleports home"; `New-PointerHost` is a hidden owner form and `New-PointerWindow` uses `TransparencyKey`; the run loop pauses on Space, aborts on Esc, caps at 500 rounds, stops after one round when non-interactive; `finally` runs `Close-Pointers` + `Exit-KeyIntercept` and then `Wait-AnyKey`. The pointer engine and the mail-box helpers are **shared** by marker / segment / modify — never duplicate them per feature.
- **Region filter essentials** (`Invoke-RegionFilter`): one workbook must contain the tracking column **and all three** region columns (`Find-RegionColumn` against `RegionProvinceKeywords`/`RegionCityKeywords`/`RegionDistrictKeywords`; missing ones throw `RegionNoColumn` and abort). Filtering is province → city → district, each level a `Show-ArrowMultiSelectMenu` over the distinct non-empty values of the remaining rows (ordinal-ignorecase `HashSet` matching); Esc at any level cancels the whole flow without exporting. Selections are recorded per level (`$nameParts`) and **exported once at the end**, not per level: kept rows → `RegionFilter_<prov>_<city>_<district>_<stamp>.csv` (illegal filename chars replaced with `_`), rows never picked → a second CSV suffixed with the `RegionUnfilteredTag` key. Empty intermediate levels (`RegionNoRows`/`RegionNoValue`) stop early.
- **Segment assist essentials** (`Invoke-SegmentAssist`, interactive-only — no `param()` entry): prep menu (`Show-SegmentMenu`) shows the pointer-count item **only when `SegmentPresetCoordinates` is empty**; preset coordinates (format `(999,999),(999,999)`, parsed with regex, capped at `PointerMaxCount`, invalid pairs ignored → falls back to manual recording) make pointer count = coordinate-pair count and skip manual recording. Manual recording reuses the shared pointer flow (`Read-PointerClickCoordinate`, `PointerRecordSeconds` limit, Esc returns). The fake pointer switch gates **everything pointer-related**: when `SegmentEnablePointers` is off, `SegmentPresetCoordinates`/`SegmentMailBoxCoordinates` are ignored, no coordinate is recorded, and the run is paste + Enter only; the mail-box coordinate is only collected/used while the switch is on (and preset parsing is re-checked after the menu, because the user may have just flipped the switch). Queue building matches dispatch exactly (invalid → skipped, valid → deduped). Per item: mail-box focus click (when `SegmentMailBoxCoordinates` is set, else recorded once per run) → paste → `SegmentClickGapSeconds` → **first Enter** → each fake pointer flies and clicks its own coordinate, 1 interval between pointers (`SegmentClicking` text shows "N 号指针操作中...（间隔 X 秒）") → **no second Enter** → 1s rhythm gap → next item. The confirm prompt suspends hook interception first (`Wait-DispatchConfirm` reads the console, so an active interception would swallow Esc and make "Esc to cancel" dead) and restores it after. Abort exports remaining items via `Export-DispatchRemaining`; every exit path reaches `Close-Pointers` + `Exit-KeyIntercept` + `Wait-AnyKey`.
  - **Mail modify assist essentials** (`Invoke-ModifyAssist`, interactive-only): prep menu `Show-ModifyMenu` (pointer-count item only when `ModifyPresetCoordinates` is empty / select table / start / back). `ModifyPresetCoordinates` uses `(x,y,pasteValue,enter0|1)` tuples (a pointer may paste a value and optionally press Enter). Per item: mail-box focus click (`ModifyMailBoxCoordinates`) → paste tracking number → `ModifyClickGapSeconds` (default 1.2s) → Enter → each pointer clicks its coordinate, pastes its value, and presses Enter when its flag is `1` → **Alt+S then two Enters** to save/confirm → next item. After manual recording `Read-SaveModifyPreset` asks whether to persist to settings.
  - **Mail barcode essentials** (`Invoke-BarcodeShow`, interactive-only; non-interactive prints `DispatchNonInteractive` and returns): file menu `Show-BarcodeMenu` (select table / start / back) → interval prompt typed through `Read-InputLine` (`OperationIntervalPrompt` with the `BarcodeIntervalSeconds` default, valid 0.1–60, invalid → `IntervalInputInvalid` + default retained) → table read + preview → `Wait-EnterKey` confirmation → 3-2-1 countdown → one popup per tracking number (Code128 rendered in memory via `New-BarcodeBitmap`/`ConvertTo-Code128Values`, `SizeMode=Zoom`, centred when maximized); Space pauses, Esc aborts and exports the remaining items via `Export-DispatchRemaining`.

### 1.6 Encoding Constraint (Important)

Windows PowerShell 5.1 parses **BOM-less UTF-8 as ANSI**, causing mojibake, syntax errors, and an immediate crash on double-click launch. Therefore:

- The `.ps1` **must be saved as UTF-8 with BOM**; re-verify after every edit (see 2.3) — never trust what the editor shows.
- `启动邮帮手 - Launch PostEase.cmd` uses `chcp 65001`; keep it at 65001.
- The script sets `[Console]::OutputEncoding = UTF8` when output is redirected and restores it in `Start-Main`'s `finally`.

### 1.7 Windows 7 Legacy Console Compatibility (Important)

Win7/Win8.x legacy conhost has confirmed defects that Win10+ does not (a 0x1F CJK crash was confirmed on Win8.1 as well). All future features must stay compatible with **Windows 7+ and Windows PowerShell 5.1** — never introduce PS7-only syntax (`??`, `?.`, ternary, `-Parallel`), never assume Win10+ console behavior, and never add console writes that would crash on Win7/Win8.x.

1. **0x1F fatal crash on CJK output under codepage 65001**: on Win7 **and Win8.x** (NT 6.2/6.3 confirmed crashing on Win8.1 too), `Write-Host` of any CJK character while the console output codepage is 65001 throws `HostException` "A device attached to the system is not functioning" (Win32 `0x1F`); pure-ASCII writes succeed, which makes it look intermittent. `Set-LegacyConsoleCompat` (called in `Start-Main` right after `Initialize-Log`, before any UI output) detects NT < 10.0 (Win7 / Win8 / Win8.1), switches the output codepage 65001 → 936 (GBK), and applies the TrueType font 新宋体 (NSimSun) via `ChinaPostWindowHelper::SetTruetypeFont` (`SetCurrentConsoleFontEx`); 65001 also forces raster fonts on Win7, which broke CJK display. Failures are `WARN`-only. Win10/Win11 (NT >= 10.0) return early — do not change codepage or font there.
2. **Defensive write fallbacks in menus**: every full-width `-NoNewline` write used by in-place menu redraw (`$paddedWidth` / `$writeRow` in `Show-ArrowMenu`, `$clearRow` / `$writeItem` / title / hint in `Show-ArrowMultiSelectMenu`) is wrapped in try/catch with a downgrade retry (unpadded text, newline form), and pads to `Min(WindowWidth, BufferWidth) - 3`. These fallbacks stay even though the codepage fix removes the known trigger — Win7 conhost can still hit 0x1F transiently (window/buffer resize races, third-party hosts). A failure must degrade to a partial line, never abort the program. When adding new in-place console rendering, copy the same pattern: safe width limit + try/catch downgrade write.

Verification on a Win7/Win8.1 box: the log must contain the GBK switch line `Legacy console: UTF-8 (65001) switched to GBK (936)`, Chinese menus must render fully with a TrueType font, and no `0x1F` may appear.

### 1.8 Updater (`updater.ps1` + `检查更新 - Check Update.cmd`)

A **separate script**, never called from `kernel.ps1`. Entry points:

```powershell
cmd /c "检查更新 - Check Update.cmd"          # interactive menu (online / local package / restore / exit)
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\updater.ps1" -Mode check -NonInteractive
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\updater.ps1" -Mode local -PackagePath ".\update\pkg.zip" -NonInteractive
```

- `param()`: `-Owner` / `-Repo` (default to `$Script:GitHubOwner='Zuoyan233'` / `GitHubRepo='PostEase'`), `-CurrentVersion` (else parsed from `kernel.ps1`), `-CheckAssets` (list release assets), `-Mode` (`check` / `online` / `local` / `restore` / `interactive`, default `interactive`), `-PackagePath`, `-NonInteractive` (calls `Invoke-Updater`/the mode directly without any prompt — this is how `kernel.ps1` would surface update info if ever wired up, and how CI should drive it).
- Sections: header / `param()` → config constants (`$Script:ProtectedNames` = `settings`,`report`,`result`,`update`,`backup`,`.git`; `$Script:BackupExcludeDirs`; `$Script:BackupKeep = 5`; GitHub owner/repo/API/web bases) → console helpers (`Set-UpdaterTitle`, `Write-Row`, `Write-ProgressLine`) → localization table (`zh`/`en`, same one-to-one rule as 2.4) → `Show-ArrowMenu` / `Show-LanguageMenu` (updater's own arrow menu, mirrors kernel's look) → version math (`ConvertTo-VersionParts`, `Compare-AppVersion` — the step-by-step comparison that drives "newer / up-to-date / local newer") → **safety floors** (`Get-BackupArchiveVersion`, `Get-VersionFloor`, `Get-ProgressFloor`, `Assert-NoRollback`) → version probing (`Get-AppVersionFromFile`, `Get-LocalAppVersion`) → GitHub access (`Get-HttpStatusCode`, `Invoke-GitHubApi`, `Get-GitHubLatestRelease`; 403/429 → `RateLimited` + `RateLimitNoToken` hint when `$env:GITHUB_TOKEN` is unset) → backup (`Get-BackupFileList`, `Test-ProtectedRelativePath`, `Format-BackupVersion`, `New-BackupArchive`, `Remove-OldBackups`, `Get-BackupArchives`, `Get-RestoreFileList`, `Invoke-RestoreBackup`, `Invoke-RestoreBackupMenu`) → package handling (`Get-LegacyEncoding`, `Repair-ZipEntryName`, `Read-ZipEntryNames`, `Expand-UpdatePackage`, `Get-PackageFileList`, `Get-PackageVersion`, `Install-Package`, `Update-FromPackage`, `Invoke-OnlineUpdate`, `Get-LocalPackages`, `Initialize-UpdateDir`, `Invoke-LocalUpdate`) → mode dispatch (`Invoke-Updater`, `Resolve-InstalledVersion`, `Write-Rule`, `Show-VersionHeader`, `Read-MenuChoice`, `Invoke-Interactive`, `Wait-BeforeClose`, `Show-FinalHint`).
- **Never overwrite user data**: anything under `$Script:ProtectedNames` is refused by `Test-ProtectedRelativePath`; backups exclude `report`/`result`/`update`/`backup`/`.git`; only the newest 5 archives survive.
- **Never roll back**: `Assert-NoRollback` compares the packaged/restored version against the installed one and refuses to install something older — do not bypass it for convenience.
- Folder names for the updater's data (`backup\`, `update\`) must stay in both exclude lists; adding a new user-data folder means adding it to both `$Script:ProtectedNames` and `$Script:BackupExcludeDirs`.
- The launcher `.cmd` follows the main launcher's pattern: `chcp 65001`, `SCRIPT=%~dp0updater.ps1`, pwsh 7-only candidates then 5.1 fallback, and the same `:NoPowerShell` download links. Keep both launchers in sync conceptually; never point the update launcher at `kernel.ps1`.

---

## 2. Development Workflow

### 2.1 Launch and Manual Acceptance

```powershell
cmd /c "启动邮帮手 - Launch PostEase.cmd"     # recommended manual entry; extra args pass through %*
```

The script can also run directly (execution policy permitting):

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1"
```

The launcher resolves the script as `%~dp0kernel.ps1` (same directory, fixed name) and forwards `%*` verbatim; it exits non-zero on startup failure and points users at `report\`.

The updater launcher `检查更新 - Check Update.cmd` uses the identical probing logic (`MINPS=5.1`, pwsh 7-only candidates first) but resolves `%~dp0updater.ps1` and runs it with `-Command "& '<script>'" %*`; it prints the same official download links in its own `:NoPowerShell` block. Changing the PowerShell probing rules means changing **both** launchers.

**Runtime selection (important)**: the launcher accepts `pwsh` candidates only when their version is **>= 7.0** (`:TryCandidate` takes an optional second parameter as the minimum version, defaulting to `MINPS=5.1`). PowerShell 6.x is deliberately skipped — it runs on .NET Core 2.x which does **not** ship WinForms, so `Add-Type -AssemblyName System.Windows.Forms` fails with `ItemNotFoundException: Cannot find path ...System.Windows.Forms.dll`, breaking the file dialogs, fake pointers, and the barcode popup. PS 5.1 and PS 7+ both bundle WinForms. When only pwsh 6.x exists, the launcher falls back to Windows PowerShell 5.1. Do not reintroduce the PS6 candidate paths (`%ProgramFiles%\PowerShell\6\pwsh.exe` etc.).

### 2.2 Non-Interactive Lookup Smoke Test

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1" `
  -Lang zh `
  -SourceFile ".\testdata\源表格_测试.xlsx" `
  -DispatchedFile ".\testdata\已封发_测试.xlsx" `
  -NoPause
```

- `-NoPause` skips pauses. Both paths together skip the selection menu and run `Invoke-Lookup` directly (supplying only one still opens the interactive menu). Use absolute paths or the `testdata\` prefix.
- Pass criteria: prints `FoundColumn`, `DuplicateSelf`, `DispatchedCount`, then `Found`, and creates `MissingTracking_*.csv` under `result\`. `DuplicateSelf` and `Found` should both be > 0 (read the actual output; do not quote remembered counts).

### 2.2b Non-Interactive Dispatch Smoke Test

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1" `
  -Lang zh `
  -DispatchFile ".\testdata\源表格_测试.xlsx" `
  -Interval 0.5 -NoPause
```

- `-DispatchFile` alone goes straight into `Invoke-Dispatch`; `-Interval` overrides the wait.
- **This injects real keystrokes**: focus a harmless window first (empty Notepad or `testdata\模拟测试内网页.html`); never send test numbers to a real business page.
- Pass criteria: one `正在配发 i / N` line per item (**the last one must be visible**), then `配发完成，共粘贴 N 条邮件号。`; the log shows `Global keyboard hook installed`…`removed` and `Dispatch finished`; consecutive `Dispatch paste:` timestamps differ by ~`interval + 0.22s`.

### 2.2c Global Hook Isolation Test (hook-only changes)

Regex-slice the hook functions into a temp script, `Invoke-Expression` it in a child process (pre-seed `$Script` flags, stub `Write-Log`), then inject synthetic keys with `WScript.Shell.SendKeys(' ')` / `SendKeys('{ESC}')`. Expect `hook installed: True`, Space/Esc flagged independently, and `ready=False` after `Stop-KeyMonitor`. **Delete the temp file immediately.** This proves focus-independent capture only, not that flows consume the flags correctly — that still needs 2.2b.

### 2.2d Region Filter Manual Test (interactive only — no parameters)

The region filter has no `param()` entry, so it can only be driven through the main menu (option 4). Use `testdata\省市区_测试.xlsx` (or `testdata\邮件号_省市区镇.xlsx`). Pass criteria: the log shows `Region columns resolved` with tracking/province/city/district column numbers; each level prints `RegionFilteredCount` with the picked values; the final export creates `RegionFilter_<prov>_..._<stamp>.csv` plus a `RegionFilter_<RegionUnfilteredTag>_*.csv` when unpicked rows exist, both with UTF-8 **BOM** (Excel-safe).

### 2.3 Mandatory Check: Syntax + BOM (after every edit)

Applies to **every edited `.ps1`** (`kernel.ps1` and `updater.ps1`); run the same ParseFile/BOM probe on each:

```powershell
$path = "$PWD\kernel.ps1"
$errs = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$errs)
if ($errs) { $errs | ForEach-Object { "line {0}: {1}" -f $_.Extent.StartLineNumber, $_.Message } } else { 'SYNTAX OK' }
$b = [System.IO.File]::ReadAllBytes($path) | Select-Object -First 3
if (-not ($b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)) { 'WARNING: BOM missing' } else { 'BOM OK' }
```

Repeat with `"$PWD\updater.ps1"` when the updater was touched. Restore a lost BOM with:

```powershell
$p = "$PWD\kernel.ps1"
[System.IO.File]::WriteAllText($p, (Get-Content $p -Raw -Encoding UTF8), [System.Text.UTF8Encoding]::new($true))
```

### 2.4 Localization Key Consistency (after touching `Strings`)

```powershell
$src = Get-Content '.\kernel.ps1' -Raw -Encoding UTF8
$zm = [regex]::Match($src, '(?s)zh\s*=\s*@\{.*?en\s*=\s*@\{')
$em = [regex]::Match($src, '(?s)en\s*=\s*@\{.*?\r?\n    \}\r?\n\}')
$kz = [regex]::Matches($zm.Value, '(?m)^\s{8}(\w+)\s*=') | ForEach-Object { $_.Groups[1].Value }
$ke = [regex]::Matches($em.Value, '(?m)^\s{8}(\w+)\s*=') | ForEach-Object { $_.Groups[1].Value }
"zh: $($kz.Count)  en: $($ke.Count)"; Compare-Object $kz $ke
```

- Normal state: `Compare-Object` prints nothing and the zh/en counts are equal (the count grows as features add keys; it is not a fixed number).
- **Order must match, not just names**: the `en` table must follow the `zh` table key-for-key in the same sequence. `Compare-Object $kz $ke` compares the *ordered* sequences and reports `=>`/`<=` for every key that sits at a different position, so an empty result proves both name and order fidelity. Never "fix" a diff by reordering `zh`; `zh` is the reference order and `en` is dragged into line with it.
- **Group keys by feature**: keep all keys of one feature adjacent, in the order the flow uses them (menu title → menu items → prompts → run-time messages → preset/fallback messages). The prefixes already encode the feature (`Query*`, `Dispatch*`, `Marker*`, `Region*`, `Segment*`, `Barcode*`, `Modify*`, `Help*`). Insert a new key next to its siblings — **never append to the end of the table**, because a tail-appended key is exactly what produced a 76-position drift between the two tables.
- You **must** anchor key names with `^\s{8}` (8-space indent); `^\s+` also captures `HelpLines` array elements and nested hashtable keys.
- **A missing key makes `Get-T` return `$null`, rendering a blank line in the UI** (this bit the project: a Chinese help page referenced an `BackMenu` key that only existed in the English table, so the line was blank). When a difference appears, decide whether to add the key or delete a dead one — never blindly delete the key the Chinese table lacks. Do not add unreferenced keys.
- After any reorder, also confirm no value was touched: compare per-key `{0}`/`{1}` placeholder counts between the two tables, and confirm the `Help*Lines` arrays still hold the same number of lines in `zh` and `en`.

### 2.5 Console Rendering Verification (after changing menu layout / header)

`Show-Header` calls `Clear-Host` and repaints the screen, so line counts cannot be judged by eye. Copy the function under test and its dependencies into a temp `_rv.ps1` (UTF-8 BOM), stub `Show-ArrowMenu`/`Read-InputLine`/`Wait-AnyKey`, render in a child process, and number each line:

```powershell
$out = & 'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe' -NoProfile -ExecutionPolicy Bypass -File '.\_rv.ps1' 2>&1
$i = 0; $out | ForEach-Object { $i++; '{0,2}|{1}' -f $i, $_ }
```

**Delete the temp file immediately afterwards.**

### 2.6 Verification Order After a Change

1. Syntax → `SYNTAX OK`
2. BOM → `BOM OK`
3. Localization keys → no diff between zh/en counts, and no diff in key order (`Compare-Object $kz $ke` on the ordered lists, see 2.4)
4. Lookup smoke test (2.2)
5. Dispatch changes → 2.2b; hook-only changes → 2.2c; region filter changes → 2.2d; segment assist / marker preset changes → manual run only (no `param()` entry; rehearse against `testdata\模拟测试内网页.html`); barcode changes → manual run only (interactive-only; the interval prompt is typed, the popup needs a real desktop)
6. Settings-key changes → run the app once, confirm `settings\settings.txt` gains new keys at their template positions and keeps user values; if a key was retired, confirm its line (and comment) is gone
7. UI changes (menus / header / title / icon) → rendering check (2.5); icon changes need a manual launch to confirm the title bar (automated runs only prove `icon\32x32.ico` exists)
8. Updater changes (`updater.ps1` / `检查更新 - Check Update.cmd`) → 2.3 on `updater.ps1`, then `-Mode check -NonInteractive` (network path, must not touch disk) and `-Mode interactive` for the menu; exercise `-Mode local` only with a disposable copy of the repo, and confirm `settings\`/`report\`/`result\` survive and a `backup\` zip appears
9. Interaction changes → remind the user to re-run `启动邮帮手 - Launch PostEase.cmd` for manual confirmation
10. After any COM-exercising test → confirm no leftover `EXCEL.EXE` / `wps.exe`
11. Changes to console output / menus / encoding → if possible, re-run once on a real Windows 7 machine and confirm no `0x1F` in the log (see 1.7)

---

## 3. Boundaries and Prohibited Actions

### 3.1 Never Change

- **`param()` names and semantics** (`-Lang`/`-SourceFile`/`-DispatchedFile`/`-TrackingColumn`/`-DispatchFile`/`-Interval`/`-NoPause`) — the external calling contract; the launcher forwards arbitrary args through `%*`.
- **`#requires -Version 5.1`; do not introduce PS7-only syntax.**
- **Everything must run on Windows 7 or newer with Windows PowerShell 5.1** — this is a hard compatibility floor, not a nice-to-have. No Win10+-only console APIs, no PS7-only syntax (`??`, `?.`, ternary, `-Parallel`), and any new in-place console rendering must follow the Win7-safe write pattern (safe width limit + try/catch downgrade write, see 1.7).
- **All four `Add-Type` C# blocks must stay C# 5-compatible** (`ChinaPostGlobalKeyHook`, `ChinaPostMarkerNative`, `ChinaPostWindowIcon`, `ChinaPostWindowHelper`): `using` up front, no expression-bodied members (`=>`), no string interpolation, no `out var` — 5.1 compiles with the .NET Framework compiler, which rejects newer syntax.
- **The `ChinaPost` type prefix** even though the product is now PostEase — renaming the classes is churn with no benefit and risks breaking the `-as [type]` guards.
- **Never save the `.ps1` as BOM-less UTF-8 or GBK.**
- **No third-party dependencies** (PSGallery modules / NuGet / Python, etc.); reading goes through COM and built-in .NET only.
- **Never replace the arrow-key menu with numeric input** in interactive mode; never delete the non-interactive fallback branch.
- **Never remove WPS ProgID probe entries**, and never strip the `try/catch` around COM property assignments.
- **The launcher's `:NoPowerShell` block prints official download links, not local folder probes** — do not re-add `if exist` tests against the installer folders, and keep the two URLs intact (5.1 → `.../details.aspx?id=54616`, PowerShell 7 MSI guide → the `learn.microsoft.com` `#msi` page). Never rename `kernel.ps1` without updating `SCRIPT=%~dp0kernel.ps1`. The installer folders no longer exist in the repo — never reintroduce them or reference them in code.
- **Never change this document's language away from English.** Editing `AGENTS.md` does not grant license to rewrite it in the user's language; the reply language and the document language are separate concerns (see the note at the top).
- **Never let the updater bypass its guards**: `Test-ProtectedRelativePath` (`$Script:ProtectedNames`), the backup exclude lists, `Assert-NoRollback`, and `$Script:BackupKeep` are the user's data safety net. Never widen an install/restore scope to "everything", never delete `backup\` archives programmatically, and never rename `kernel.ps1` without checking that the updater's `$Script:KernelFile` still resolves.
- **Never rename `updater.ps1` without updating `检查更新 - Check Update.cmd`** (`SCRIPT=%~dp0updater.ps1`), and never merge the updater into `kernel.ps1` (or vice versa) — the updater must be able to replace `kernel.ps1` while the app is not running.

### 3.2 Never Do

- **Never commit to git** unless the user explicitly asks.
- **Never delete or overwrite the user's real business workbooks**; `testdata\` fixtures may be re-run freely but never hold real data.
- **Never write secrets, credentials, or machine-private paths into the script.**
- **Never use `Start-Sleep` instead of `Wait-AnyKey`** to keep an error on screen.
- **Never hardcode Chinese/English UI text** (language-menu exception aside); always `Get-T`.
- **Never leave temporary debug files** (`_rv.ps1`, `_hooktest.ps1`, etc.) or debug output (debug CSVs under `result\`, debug logs under `report\`).
- **Never run the updater's install/restore path against a work tree that holds uncommitted work** without a copy; `-Mode local` / online update rewrites files in place (only `settings\`/`report\`/`result\`/`update\`/`backup`/`.git` are spared). Backup first, then verify `kernel.ps1` still launches.
- **Never let test keystrokes/mouse clicks hit an unknown window**: focus a throwaway target (empty Notepad or `testdata\模拟测试内网页.html`) or abort early. Real business pages must never receive test data.
- **Never leave a hook installed or fake-pointer forms open on an early-return path**: every exit branch of `Invoke-Dispatch` / `Invoke-MailMarker` / `Invoke-SegmentAssist` / `Invoke-ModifyAssist` / `Invoke-BarcodeShow` must reach `Stop-KeyMonitor` / `Exit-KeyIntercept` / `Close-Pointers` (barcode: close its popup form).

### 3.3 Editing Discipline

- **Changing UI text**: add/remove keys in both tables with identical names **and identical order** (`zh` is the reference sequence; `en` must match it key-for-key), insert the new key next to the existing keys of the same feature prefix instead of at the table tail, then run 2.4.
- **Changing menu layout**: run 2.5 first to locate blank lines. Known blank lines stack from three sources: the trailing `Write-Host ''` in `Show-Header`, the `Write-Host ''` after a menu title, and the leading `Write-Host ''` in `Show-ArrowMenu`. **Target layout: "title → one blank line → items"**, identical for the main and second-level menus.
- **Changing menu indentation**: indentation prefixes come solely from `Show-ArrowMenu` (interactive `'  > '`/`'    '`; fallback `'  * '`/`'    '`; highlighted rows padded to full width with cyan background). Callers must not hand-add indentation inside `$Items` text, or you get double indentation.
- **Adding a menu item / help page**: `Show-Menu`'s `$items` + its `$groupHeaders` (and `-BlankBeforeIndex` / `-BlankAfterGroupHeader`) and `Start-Main`'s `switch` branches must stay in sync (adding "mail marker", "region filter", "segment assist" and "mail barcode generation" each required both, with `switch` indices kept aligned — currently 0 lookup / 1 dispatch / 2 marker / 3 region / 4 segment / 5 barcode / 6 modify / 7 help / 8 exit; `BlankBeforeIndex` is one less than the first index after the feature group, i.e. 6); help pages add a `$items` entry and a `switch` branch in `Show-Help`, with body text via `Show-HelpDetail -Lines <array> -TitleKey <title key>` — never hardcode the detail page (`Show-Help` covers all seven features: query / dispatch / marker / region / segment / barcode / modify).
- **Changing data logic**: preserve "dedupe Source first → compare with Dispatched → keep only Source-unique". Valid rule: `^\d{8,}$` or `^(\d{9,}|[A-Za-z][A-Za-z0-9]{7,})$`. Abnormal entries (too short or containing letters) **must stay in the result flagged `[invalid]`**, never silently discarded (dispatch queues skip them but still print the skipped count).
- **Changing export**: keep the CSV columns `Index,TrackingNumber,SourceRow,File` (rendered via the `CsvHeader*` keys per language), write to `result\`, name `MissingTracking_<yyyyMMdd_HHmmss>.csv` (remaining items: `DispatchRemaining_<yyyyMMdd_HHmmss>.csv`), use `-Encoding UTF8`. Region filter exports keep **7 columns** `Index,TrackingNumber,SourceRow,Province,City,District,File` (with `CsvHeaderProvince`/`CsvHeaderCity`/`CsvHeaderDistrict`) and the `RegionFilter_<suffix>_<stamp>.csv` naming; both must keep the UTF-8 **BOM** so Excel does not mojibake Chinese.
- **Changing logging**: keep `report\execution_log.log`, the `[timestamp] [LEVEL] message` line format, and the "delete the old log at session start" behaviour (see 1.3).
- **Changing the console chrome**: title follows `WindowTitle`; icon path `icon\32x32.ico` must stay a valid `.ico` (Win32 `LoadImage` fails silently otherwise); keep the `IsOutputRedirected` early return and the `WARN`-only failure paths.
- **Do only what was asked**: no drive-by refactoring, no bulk reformatting, no deleting functions that "look unused" without user confirmation (many serve fallback paths — e.g. `Get-PowerShellExecutable`).
- **Always report back**: what changed, which functions/sections (`.ps1`, and `.cmd` if touched) were affected, and check results (syntax / BOM / key consistency / smoke / rendering).

### 3.4 Environment Notes

- The machine is **Windows + PowerShell**; use PowerShell syntax, avoid `cmd.exe`-only constructs, and chain commands with `;` not `&&`.
- WPS personal free edition may not expose COM. If a user reports "no usable spreadsheet component", guide them through `OfficeMissingHint` first. **Do not switch to a pure XML parser unrequested** — that needs user confirmation.
- Excel COM tests launch a spreadsheet process; afterwards confirm no leftover `EXCEL.EXE` / `wps.exe`.
- Windows 7 has only PowerShell 2.0 by default, and Win10+ may lack PowerShell 7. The launcher's `:NoPowerShell` block already prints the official download links, so guide users there first: Windows PowerShell 5.1 → `https://www.microsoft.com/en-us/download/details.aspx?id=54616`, PowerShell 7 (recommended on Win10/11, MSI steps) → `https://learn.microsoft.com/zh-cn/powershell/scripting/install/install-powershell-on-windows?view=powershell-7.6#msi`. There are no local installer bundles to point users at.
- **Launcher output must stay cmd-safe**: `echo` lines hold bare URLs containing `?` and `#`, which are harmless, but a URL with `&` (multi-parameter query) would be parsed as a command separator — quote or caret-escape it before adding one.