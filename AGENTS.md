# AGENTS.md

For AI coding assistants: project structure, exact commands, and non-negotiable boundaries.

> **Document language: English.** Even when the user speaks Chinese, keep this file in English. The reply language and this document's language are separate concerns.
>
> **This document is code-derived, not history-derived.** Sections 1.3–1.5 are rebuildable from the script; sections 2.x are copy-paste runnable; section 3.x records traps that cost real crashes. When code and this document disagree, re-read the code first, then fix the document in the same change.
>
> **No line numbers anywhere.** They drift on every edit. Reference functions and sections by name.

---

## 1. Project Overview

### 1.1 What This Is

**PostEase (邮帮手)** is a PowerShell application made of one entry script, `kernel.ps1`, plus ten modules under `lib\` that the entry dot-sources in a fixed order. Together they bundle seven repetitive China Post desk tasks behind one arrow-key menu. Everything else in the repo is a launcher, the updater, data, or docs.

The seven features:

1. **Lookup missing tracking numbers (查询遗漏未封发邮件)** — read a Source and a Dispatched workbook → dedupe inside Source → keep numbers present only in Source → export CSV.
2. **Automatic email dispatch (自动配发邮件)** — read tracking numbers, the user focuses the target input box once, then the script pastes one number, waits the gap, presses Enter, optionally lets fake pointers click, and repeats. Space pauses, Esc aborts, unfinished items are exported.
3. **Mail marker assist (标识邮件辅助)** — WinForms fake pointer sprites fly one by one to user-recorded coordinates and simulate real clicks, handing off at a fixed interval.
4. **Region mail filter (省市区邮件筛选)** — one workbook carrying tracking + province/city/district columns → province → city → district checkbox multi-select narrowing → export the kept rows and the unpicked rest as two CSVs.
5. **Segment assist (下段辅助)** — reuses the marker pointers and the dispatch paste/Enter primitives. A per-feature fake-pointer switch decides whether pointers run at all; the run ends each item after the first Enter with no second Enter.
6. **Mail barcode generation (邮件条码生成)** — read tracking numbers, preview, confirm, then show each number as a Code128 barcode in a topmost WinForms popup, drawn in memory.
7. **Mail modify assist (邮件修改辅助)** — each pointer records coordinate + paste value + Enter flag; every item ends with `Alt+S` plus two Enters to save and confirm.

All seven are entered from the interactive main menu (indices 0–6, then help and exit under the "Other options" group header). Two features additionally have a non-interactive parameter path: lookup and dispatch. Nothing is a separate executable. A second entry, `检查更新 - Check Update.cmd` → `updater.ps1`, is the updater (see 1.8).

The product was renamed from an earlier "China Post Tracking Lookup Tool". The internal C# type names (`ChinaPostGlobalKeyHook`, `ChinaPostMarkerNative`, `ChinaPostWindowIcon`, `ChinaPostWindowHelper`) deliberately keep the old prefix and are **not** dead code.

### 1.2 Stack and Hard Prerequisites

| Item | Notes |
|---|---|
| Language / runtime | PowerShell **5.1+**, PowerShell 7 preferred. Keep `#requires -Version 5.1`. PS7-only syntax is forbidden (`??`, `?.`, ternary, `-Parallel`). |
| Table reading | `.csv` parsed natively by the script; `.xlsx/.xls/.xlsm` through Excel/WPS COM with multi-ProgID probing. |
| Dispatch / segment / modify injection | Clipboard (`Set-Clipboard`, falling back to WinForms) + `WScript.Shell.SendKeys`. |
| Global hotkeys / key swallowing | Low-level `WH_KEYBOARD_LL` hook installed once at startup via a runtime-compiled C# class (`Add-Type`). |
| Fake pointers | Runtime-compiled C# `ChinaPostMarkerNative` (`SetCursorPos` / `mouse_event` / `GetAsyncKeyState` / `WindowFromPoint`) + WinForms transparent forms. |
| Barcode | In-memory `System.Drawing` bitmaps; no image files on disk. |
| Console chrome | Runtime-compiled C# `ChinaPostWindowIcon` / `ChinaPostWindowHelper` (Win32 `WM_SETICON`, topmost, buffer/window resize, QuickEdit off, legacy TrueType font), plus `$Host.UI.RawUI.WindowTitle`. |
| Encoding | Every `.ps1` **must be UTF-8 with BOM**; both launchers run `chcp 65001`. |
| OS floor | Windows 7+ including legacy conhost (see 1.7). |

> Dispatch, marker, segment, modify, and barcode need a **foreground desktop session** — they move the real cursor or inject real keystrokes, so headless/remote shells cannot use them.

### 1.3 Directory and File Responsibilities

```
PostEase\
├── kernel.ps1                              Entry script: #requires + param() + $Script:AppVersion + $Script:RootDir + ordered dot-source of lib\ + main-loop state + Start-Main + top-level try/catch
├── lib\                                    Feature modules, dot-sourced by kernel.ps1 in list order (never launched directly)
│   ├── settings.ps1                        Initialize-AppSettings / Update-SettingValue / $Script:Strings (zh + en)
│   ├── core.ps1                            Dirs / log / console helpers / keyboard hook / key intercept / send primitives (clipboard, SendKeys, paste, interval wait, remaining export)
│   ├── table.ps1                           OfficeProgIds / Excel COM / CSV parse / data helpers / region table reading
│   ├── menu.ps1                            Show-ArrowMenu / multi-select / language menu / clear / header / home menu / file dialog owner / help
│   ├── lookup.ps1                          Export-Result / lookup flow / dispatch file menu / region filter (export, menu, flow)
│   ├── automation.ps1                      Shared automation core (coords, pointer set, confirm, countdown, per-item loop, summary) + dispatch run + confirm/interval waits
│   ├── marker.ps1                          Fake-pointer engine (ChinaPostMarkerNative) + marker assist
│   ├── segment.ps1                         Mailbox coordinate helpers + segment assist
│   ├── modify.ps1                          Modify assist
│   └── barcode.ps1                         Code128 patterns + barcode generation
├── updater.ps1                             Updater script (check / online / local / restore), see 1.8
├── 启动邮帮手 - Launch PostEase.cmd        Double-click entry: probes PowerShell, then runs kernel.ps1, forwarding args
├── 检查更新 - Check Update.cmd             Double-click entry for updater.ps1 (same probing pattern, SCRIPT=%~dp0updater.ps1)
├── AGENTS.md                               This file (AI rules, English)
├── README.md                               English README (default entry)
├── README.zh-CN.md                         Simplified Chinese README
├── LICENSE                                 License file
├── .gitignore                              Ignores report/, result/, settings/, backup/, update/
├── settings\settings.txt                   Single source of user config; regenerated with defaults if deleted (UTF-8 BOM)
├── icon\32x32.ico                          Console / taskbar icon applied at startup
└── testdata\                               Fixtures only — never real business data
    ├── 源表格_测试.xlsx                     Lookup Source fixture (contains duplicates)
    ├── 已封发_测试.xlsx                     Lookup Dispatched fixture
    ├── 邮件号_200条_测试.xlsx               Generated fixture: 200 unique numbers
    ├── 邮件号_省市区镇.xlsx                 Region filter fixture: tracking + province/city/district
    ├── 省市区_测试.xlsx                     Region filter fixture (test copy)
    └── 模拟测试内网页.html                  Local static mock page — safe target for dispatch/marker rehearsal
```

Runtime output (auto-created, ignored by git, never hand-edited):

- `report\execution_log.log` — `Initialize-Log` deletes the old log and recreates it every session; records environment, title, menu choices, COM probing, send timing, and error stacks.
- `result\MissingTracking_<yyyyMMdd_HHmmss>.csv`, `result\DispatchRemaining_<yyyyMMdd_HHmmss>.csv`, `result\RegionFilter_<suffix>_<yyyyMMdd_HHmmss>.csv`.
- `backup\` (updater only) — `PostEase_backup_<version>_<stamp>.zip`, newest `$Script:BackupKeep = 5` kept.
- `update\` (updater only) — staged update packages.

> The product ships **no local installer folders**. The launchers print official Microsoft download links instead. Do not reintroduce installer folders or `if exist` probing.

### 1.4 Script Structure (by section, top to bottom)

Config lives in `settings\settings.txt`, loaded by `Initialize-AppSettings` at the top of `Start-Main`. Runtime state blocks sit directly above the section that owns them, never in a top-of-file pile. Feature sections carry a `# ========== 名称：说明 ==========` banner; sub-sections use `# ---------- 说明 ----------`.

The code is one entry script plus ten modules. `kernel.ps1` sets `$Script:RootDir` **before** any dot-source, then loads `lib\` by the `$libFiles` array in this fixed order: `settings.ps1` → `core.ps1` → `table.ps1` → `menu.ps1` → `lookup.ps1` → `automation.ps1` → `marker.ps1` → `segment.ps1` → `modify.ps1` → `barcode.ps1`. That list is the single source of load order; file names carry no ordering meaning. `settings.ps1` and `core.ps1` must stay first (everything is defined in terms of the strings and the dirs/log/console/hook/send layer), and the table → menu → lookup → automation block must precede the four feature assists that build on it. To add a module, append its file name to `$libFiles`; never `Import-Module` and never launch a `lib\` file directly.

The table below lists sections by ownership, not by file position. `kernel.ps1` owns the header, main-loop state, `Start-Main`, and the top-level try/catch; every other row lives in the `lib\` module named in its **Module** column.

Re-run the function index below before trusting this table — it lists ordered sections per module, not fixed ranges:

```powershell
foreach ($f in @('.\kernel.ps1') + @(Get-ChildItem '.\lib\*.ps1' | Sort-Object Name | ForEach-Object { $_.FullName })) {
    "=== $(Split-Path -Leaf $f) ==="
    Select-String -Path $f -Pattern '^function ' | ForEach-Object { $_.LineNumber.ToString() + ': ' + $_.Line }
}
```

| Section | Module | Contents |
|---|---|---|
| Header / `param()` | `kernel.ps1` | `#requires` + header comment + `param()` (`-Lang` / `-SourceFile` / `-DispatchedFile` / `-TrackingColumn` / `-DispatchFile` / `[Nullable[double]]$Interval` / `-NoPause`) + `$Script:AppVersion` |
| Module loader | `kernel.ps1` | `$Script:RootDir` derivation, `$libFiles` array (the load-order contract), the dot-source loop |
| Settings | `settings.ps1` | `Initialize-AppSettings`: `$defaults` ordered seed (**single source of config truth**), `$settingKeyComments` (the only place comment text is maintained for both the generated template and key backfill), seeding of `$Script:*`, file parse with per-key validation and range clamps, **retired-key cleanup** (`$retiredKeys`), **template-order backfill** of missing keys. Also owns `Update-SettingValue` (single-key in-place write / append; failures are `WARN`-only). Define here, call at the top of `Start-Main` |
| Localization | `settings.ps1` | `$Script:Strings` with `zh` / `en` tables; currently 229 keys each, verified equal and in identical order (2.4). Every UI string goes through `Get-T` |
| Logging | `core.ps1` | `RootDir` fallback / `ReportDir` / `LogPath` / `LogReady` state + `Get-T`, `Get-PowerShellExecutable`, `Format-LogValue`, `Write-Log`, `Write-LogError`, `Initialize-Log` |
| Console helpers | `core.ps1` | `Write-Rule` (default 64 chars), `Get-CleanString` (NBSP / ideographic space → space), `Write-Line`, `Read-InputLine`, `Set-ConsoleWindowTitle`, `Set-ConsoleWindowIcon`, `Initialize-ConsoleWindowHelper`, `Set-ConsoleWindowTopMost`, `Set-ConsoleWindowSize`, `Disable-ConsoleQuickEdit`, `Set-LegacyConsoleCompat`, `Restore-ConsoleFocus`, `Test-InteractiveConsole`, `Wait-AnyKey` |
| Keyboard hook | `core.ps1` | Hook state (`KeyMap` / `KeyState` / `KeyMonitorReady` / `KeyIntercept` / `SpacePressed` / `EscapePressed`) + `Initialize-KeyMonitor`, `Stop-KeyMonitor`, `Enter-KeyIntercept`, `Exit-KeyIntercept`, `Suspend-KeyCapture`, `Suspend-KeyIntercept`, `Resume-KeyIntercept`, `Resume-KeyCapture`, `Get-KeyDownFlags`, `Clear-BufferedKeys`, `Reset-KeyFlags`, `Wait-EscReleased` |
| Send primitives | `core.ps1` | `Wait-DispatchInterval`, `Set-SystemClipboard`, `Send-KeysToTarget`, `Paste-TrackingNumber`, `Export-DispatchRemaining` |
| Menus | `menu.ps1` | `Show-ArrowMenu` (core renderer: `TitleByIndex` / `HintByIndex` / `Hint2` / `BlankBeforeIndex` / `GroupHeaderByIndex` / `BlankAfterGroupHeader` / `OnSelectionChanged`; returns -1 on Esc), `Show-ArrowMultiSelectMenu`, `Show-LanguageMenu`, `Clear-ScreenSafely`, `Show-Header` (optional `-ShowSponsor`), `Show-Menu` (9 items; group header at index 7; `BlankBeforeIndex 6`) |
| Excel / CSV reading | `table.ps1` | `Get-ExcelFileFromDialog`, `Get-OfficeComApp`, `Read-ExcelRows`, `Test-ExcelComAvailable`, `Get-CsvEncoding`, `Get-CsvDelimiter`, `Split-CsvLine`, `Read-CsvRows`, `Read-TableRows` |
| Data helpers | `table.ps1` | `Get-TrackingNumber`, `Convert-CellToText`, `Get-ColumnCandidates`, `Find-TrackingColumn`, `Get-TrackingNumbersFromFile`, `Find-RegionColumn`, `Read-RegionTable` |
| Lookup | `lookup.ps1` | `Export-Result`, `Get-FileDisplayName`, `Show-QueryFileMenu`, `Invoke-Lookup` |
| Dispatch menu / region filter | `lookup.ps1` | `Show-DispatchFileMenu`, `Export-RegionResult`, `Show-RegionFileMenu`, `Invoke-RegionFilter` |
| Automation core | `automation.ps1` | **Shared by dispatch / segment / modify / barcode** — `Read-DispatchPresetTargets`, `ConvertFrom-PresetCoordinatePairs` (generic `(x,y)` / `(x,y,value,enter)` parser with `-Quiet` / `-WithValue`), `Invoke-PointerValuePaste`, `Get-PointerDpiScale`, `New-PointerSet` (build + self-check + invisible reporting), `Confirm-AutomationRun`, `Start-AutomationCountdown`, `Invoke-AutomationRun` (the one per-item loop), `Write-AutomationSummary` |
| Dispatch run | `automation.ps1` | `Invoke-Dispatch`, `Wait-DispatchConfirm`, `Wait-PauseAwareInterval` |
| Help | `menu.ps1` | `Show-HelpDetail`, `Show-Help` (seven feature pages + back; each page ends with Enter) |
| Fake-pointer engine / marker | `marker.ps1` | `Initialize-PointerNative`, `New-PointerSprite`, `New-PointerHost`, `New-PointerWindow`, `Set-PointerPosition`, `Set-PointerActive`, `Invoke-PointerFly`, `Invoke-PointerFakeClick`, `Close-Pointers`, `Get-PointerClickPoint`, `Read-PointerClickCoordinate`, `Read-PointerCountPrompt`, `Read-PointerCount`, then `Show-MailMarkerMenu`, `Invoke-MailMarker`, `Read-PointerIntervalSeconds` |
| Mail box helpers | `segment.ps1` | `Get-MailBoxCoordinateFromSettings`, `Read-MailBoxCoordinateStep`, `Invoke-MailBoxFocusClick`, `Read-SaveCoordinatesChoice` |
| Segment assist | `segment.ps1` | `Show-SegmentMenu`, `Invoke-SegmentAssist` |
| Modify assist | `modify.ps1` | `Read-SaveModifyPreset`, `Show-ModifyMenu`, `Invoke-ModifyAssist` |
| Barcode | `barcode.ps1` | `ConvertTo-Code128Values`, `New-BarcodeBitmap`, `Show-BarcodeMenu`, `Invoke-BarcodeShow` |
| Main loop | `kernel.ps1` | `Start-Main` (settings → log → legacy console → title → size → icon → topmost → QuickEdit → PS version guard → encoding → permanent hook → language → COM need by extension → parameter or interactive loop) + top-level `try { Start-Main } catch { ... }` |

**The shared automation core is the load-bearing refactor.** `Invoke-Dispatch`, `Invoke-SegmentAssist`, and `Invoke-ModifyAssist` all delegate their per-item loop to `Invoke-AutomationRun` and their tail to `Write-AutomationSummary`, differentiating only through parameters (`-Targets`, `-MailBox`, `-GapSeconds`, `-RunningKey`, `-ClickingKey`, `-AfterClick`, `-AfterItem`). Feature-specific behaviour belongs in those hooks, never in a duplicated loop.

### 1.5 Key Conventions

**Configuration**
- Only `settings\settings.txt` holds config (`Key = Value` lines, `#` comments, UTF-8 BOM). Keys: `UiLang`, `PinToTop`, `WindowWidth`, `WindowHeight`, `MailNumberKeywords`, `PointerMinCount`, `PointerMaxCount`, `PointerRecordSeconds`, `PointerClickDelayMs`, `DispatchEnablePointers`, `DispatchClickGapSeconds`, `DispatchPresetCoordinates`, `DispatchMailBoxCoordinates`, `MarkerDefaultIntervalSeconds`, `MarkerPresetCoordinates`, `SegmentEnablePointers`, `SegmentClickGapSeconds`, `SegmentPresetCoordinates`, `SegmentMailBoxCoordinates`, `ModifyClickGapSeconds`, `ModifyPresetCoordinates`, `ModifyMailBoxCoordinates`, `BarcodeIntervalSeconds`, `RegionProvinceKeywords`, `RegionCityKeywords`, `RegionDistrictKeywords`, `LastFileDialogDir`.
- The `$defaults` ordered hashtable inside `Initialize-AppSettings` is the **only** seed. Never hardcode these values elsewhere. A missing file is regenerated; missing keys are backfilled at their comment-template position without touching user values.
- **Retiring a key**: remove it from `$defaults`, then add its name to `$retiredKeys` (`AppVersion`, `MarkerDefaultDelayMs`, `HeaderKeywords`, `MarkerMinPointers`, `MarkerMaxPointers`, `MarkerRecordSeconds`, `DefaultInterval`). Cleanup deletes the value line, its comment block, and the blank line above; user-written unknown keys are never removed.
- `AppVersion` is **not** a setting — it is `$Script:AppVersion` near the top of `kernel.ps1` (currently `v0.6`).
- `LastFileDialogDir` is runtime-recorded config: `Get-ExcelFileFromDialog` persists it via `Update-SettingValue` after every pick.
- Runtime state (`ExitRequested`, `LastResult`, hook flags, `WshShell`, path derivations) is **not** config.

**Localization**
- Every user-facing string goes through `Get-T '<key>'`. Hardcoded Chinese or English inside logic is forbidden. Sole exception: `Show-LanguageMenu` reads `$Script:Strings.zh.*` / `.en.*` directly because no language is chosen yet.
- `zh` is the reference table. `en` must match key-for-key **and in the same order**. Group keys by feature prefix (`Query*`, `Dispatch*`, `Marker*`, `Region*`, `Segment*`, `Barcode*`, `Modify*`, `Help*`, `Pointer*`) and insert next to siblings — never append at the tail.
- Check with 2.4 after every localization change. A missing key makes `Get-T` return `$null`, which renders a blank UI line instead of an error.

**Console chrome at startup**
- `Start-Main` order: `Set-LegacyConsoleCompat` → `Set-ConsoleWindowTitle` → `Set-ConsoleWindowSize` → `Set-ConsoleWindowIcon` → `Set-ConsoleWindowTopMost` → `Disable-ConsoleQuickEdit`, all before any UI. Title is applied again after the language settles.
- Title text comes from the `WindowTitle` key (`邮帮手 {0}` / `PostEase {0}`); icon is `icon\32x32.ico` via Win32; topmost is gated by `$Script:PinToTop`.
- All of these early-return when output is redirected and never throw; failures are `WARN`-logged.
- `Set-ConsoleWindowSize` raises `BufferWidth/BufferHeight` first, shrinks the window, then pulls the buffer back to the window width to avoid a horizontal scrollbar. Hosts that refuse programmatic resize are tolerated.

**Menus**
- UP/DOWN + Enter to confirm, Esc to go back. Never ask users to type numbers in interactive mode.
- `Show-ArrowMenu` keeps its non-interactive fallback (numbered list + line input). `Test-InteractiveConsole` is the single decision point.
- Indentation prefixes come only from `Show-ArrowMenu` (`'  > '` / `'    '` interactive, `'  * '` / `'    '` fallback). Callers must not add indentation inside `$Items` text.
- `Show-ArrowMenu` suspends and resumes hook interception internally, so a menu's Esc is never eaten.
- `Show-Header` calls `Clear-ScreenSafely` only when not redirected.

**File selection and focus**
- Lookup is two-stage: both files must be chosen before "start". Supplying both as parameters skips selection entirely.
- Every file dialog ends with `Restore-ConsoleFocus` in `finally` (invisible topmost owner form + a synthetic Alt tap before `SetForegroundWindow`). Removing it makes the console lose focus after every pick.

**Reading tables**
- `Read-TableRows` dispatches by extension: `.csv` native, others via COM. CSV-only input needs **no** spreadsheet suite (`Start-Main` checks extensions before probing COM).
- `Read-CsvRows` detects encoding (BOM → strict UTF-8 → GBK fallback) and delimiter (`,` / Tab / `;` / `|` scoring; quotes never split).
- COM order is `Excel.Application` → `Ket/KET/ET/Kingsoft.Application`; the first that works wins, failures are `WARN`. WPS lacks `Visible` / `DisplayAlerts` / `AskToUpdateLinks` / `EnableEvents`, so each property assignment needs its own `try/catch`.
- `Read-ExcelRows` opens read-only; `finally` closes without saving, calls `Quit`, releases objects, then `GC.Collect()` + `WaitForPendingFinalizers()`.
- `Find-TrackingColumn` matches headers against `$Script:HeaderKeywords` (loaded from `MailNumberKeywords`: `邮件号`, `邮件号码`, `运单号`, `快递单号`, `单号`, `包裹号`, `tracking`, `waybill`, `barcode`, `mailno`, `mail_no`, `mail number`, `number`) over the first rows, then falls back to data-column scoring.
- `Find-RegionColumn` matches against `RegionProvinceKeywords` / `RegionCityKeywords` / `RegionDistrictKeywords`. `Read-RegionTable` throws when the tracking column or any region column is missing.

**Data rules**
- Valid number: `^\d{8,}$` or `^(\d{9,}|[A-Za-z][A-Za-z0-9]{7,})$`.
- Queue building (dispatch / segment / modify / barcode): invalid entries are **never silently dropped** — they go to `skipped` and a count is printed; valid entries are deduped with an `OrdinalIgnoreCase` `HashSet`.
- `Export-DispatchRemaining` and `Export-Result` write UTF-8 **with BOM** and quote numbers as `="..."` so Excel keeps leading zeros.
- Exports always go to `result\`, named with `<Feature>_<yyyyMMdd_HHmmss>.csv`.

**Errors and logging**
- Error messages stay on screen via `Wait-AnyKey` (which itself no-ops under `-NoPause` paths where a pause would block automation); never `Start-Sleep`. `Start-Sleep` is legal only for timing buffering, animation, and polling.
- `Write-Log` is a no-op until `Initialize-Log` succeeds; a logging failure disables logging instead of throwing. `Write-LogError` also records exception type, inner exception, HResult, line, statement, and stack trace.
- The log line format is `[timestamp] [LEVEL] message`, and the log is deleted and recreated at session start.

**Keyboard hook**
- The hook is installed **once and permanently** in `Start-Main` and shared by all modules. If installation fails, each automated feature reports unavailability and returns instead of aborting the program.
- The C callback only enqueues into a `ConcurrentQueue<int>`; `Get-KeyDownFlags` drains it on the main loop. Doing real work in the callback stalls system-wide keyboard input.
- Interception (`Enter-KeyIntercept` / `Exit-KeyIntercept`) swallows Space/Esc during automated runs; menus use `Suspend/Resume-KeyCapture` so keys pass through.
- Every flow — success, abort, error — must reach `Exit-KeyIntercept` / `Stop-KeyMonitor` / `Close-Pointers`. Never leave a hook installed or pointer forms open.
- Esc-release hygiene: a physically held Esc repeats into the next menu. `Reset-KeyFlags` drains both the hook queue and the console input buffer; `Wait-EscReleased` is called after any Esc-captured recording so the next screen does not inherit it.
- Before interception, Space/Esc still reach the focused page. If users report side effects, switch `$Script:KeyMap` and the C constants (currently `VK_SPACE` / `VK_EscAPE`) to function keys rather than disabling the hook.

**Dispatch / segment / modify specifics**
- Dispatch is keyboard-driven plus optional pointer clicks: the user opens and logs in; the script only pastes and presses Enter. **Never add auto-login, element locating, or browser automation.**
- Fake pointers are gated by `DispatchEnablePointers` / `SegmentEnablePointers` (seed `true` in code, shipped `settings.txt` default `false`), toggled in the feature menu and persisted via `Update-SettingValue`. When off, preset coordinates **and** the mail-box coordinate are ignored, no recording happens, and the run is paste+Enter only.
- Preset coordinates: non-empty → pointer count = pair count, manual recording skipped, the pointer-count menu item hidden. Parsing is re-checked after the menu because the user may have just flipped the switch.
- Per-item dispatch: mail-box focus click → paste → `DispatchClickGapSeconds` (default 0.5) → first Enter → each pointer clicks its coordinate one gap apart → next item.
- Per-item segment: focus click → paste → `SegmentClickGapSeconds` (default 1) → first Enter → each pointer clicks one gap apart → **no second Enter** → rhythm gap.
- Per-item modify: focus click → paste → `ModifyClickGapSeconds` (default 1.2) → Enter → each pointer clicks, pastes its `value`, and presses Enter when its flag is `1` → `Alt+S` then two Enters → next item.
- One unified per-feature gap gates every step through `Wait-PauseAwareInterval`, which returns `done` / `paused` / `abort` and subtracts pause time from the remaining gap.
- Interval prompts use `Read-PointerIntervalSeconds` (Enter adopts the feature default, valid 0.1–60, invalid input re-asks). Typed values apply to the current run only and never overwrite settings.
- Progress lines are **append-only**: `Invoke-AutomationRun` prints one line per item and never erases the previous line with cursor tricks.
- The clipboard original text is backed up and restored in `finally`.
- The confirmation prompt (`Confirm-AutomationRun`) suspends interception first, because `Wait-DispatchConfirm` reads the console and an active hook would swallow Esc.

**Marker / barcode / region**
- Pointer coordinates are captured by the user clicking once per pointer, one at a time in sequence, each with a `PointerRecordSeconds` (default 20s) limit; Esc returns immediately. `Read-PointerCount` must receive the current value or a re-entry resets to the minimum.
- A pointer "click" = sprite flies cubic-eased to the target → real cursor teleports and clicks → teleports home. `New-PointerHost` is a hidden owner form; `New-PointerWindow` uses `TransparencyKey`; `New-PointerSet` self-checks visibility and logs invisible sprites.
- The marker run loop pauses on Space, aborts on Esc, caps iterations, and stops after one round when non-interactive.
- Barcode popup: topmost WinForms form, `MinimizeBox=$false`, `MaximizeBox=$true`, `SizeMode=Zoom` + `Dock=Fill` so the image scales proportionally and stays centered; `ClientSize` is set **only** while `WindowState -eq 'Normal'` (setting it while maximized pins the layout to the old size — do not reintroduce). Code C for even-length digits, B→C mix for odd, Code B otherwise, checksum included.
- Region filter: one workbook must carry the tracking column and all three region columns. Filtering is province → city → district, each level a `Show-ArrowMultiSelectMenu` over distinct non-empty values of the surviving rows (ordinal-ignorecase). Selections are recorded per level and exported **once at the end**: kept rows → `RegionFilter_<prov>_<city>_<district>_<stamp>.csv`, unpicked rows → a second CSV tagged `RegionUnfilteredTag`. Esc at any level cancels without exporting. Illegal filename characters become `_`.

**Parameters**
- `-Lang` / `-SourceFile` / `-DispatchedFile` / `-DispatchFile` / `-Interval` / `-NoPause` are the external contract; the launcher forwards `%*` verbatim.
- `-TrackingColumn` is accepted and logged but **not used** — the column is auto-detected. Do not delete it and do not wire it up unprompted.
- `[Nullable[double]]$Interval` is `$null` by default; when supplied it overrides the unified gap for dispatch. Values `<= 0` or `> 60` fall back to `DispatchClickGapSeconds`.
- Both `-SourceFile` and `-DispatchedFile` → `Invoke-Lookup` directly. Only `SourceFile` → interactive lookup menu. `-DispatchFile` → `Invoke-Dispatch` directly. The rest → interactive main loop.

### 1.6 Encoding Constraint (Important)

Windows PowerShell 5.1 parses BOM-less UTF-8 as ANSI, producing mojibake, syntax errors, and an immediate crash on double-click launch. Therefore:

- Every `.ps1` must be saved as **UTF-8 with BOM**. Re-verify after every edit (2.3) — never trust what the editor shows.
- Both `.cmd` launchers run `chcp 65001`; keep it.
- `Start-Main` sets `[Console]::OutputEncoding = UTF8` when output is redirected and restores it in `finally`.
- CSV/Excel exports are written with `[System.Text.UTF8Encoding]::new($true)` (BOM on), not `Export-Csv -Encoding UTF8`.

### 1.7 Windows 7 Legacy Console Compatibility (Important)

Legacy conhost on Win7 / Win8.x has confirmed defects that Win10+ does not. All features must stay compatible with **Windows 7+ and Windows PowerShell 5.1**: no Win10+-only console APIs, no PS7-only syntax, no console writes that could crash an old host.

1. **`0x1F` fatal crash on CJK output under codepage 65001.** On NT < 10.0, `Write-Host` of any CJK character while the output codepage is 65001 throws `HostException` "A device attached to the system is not functioning" (Win32 `0x1F`); pure ASCII writes succeed, which makes it look intermittent. `Set-LegacyConsoleCompat` (called at the top of `Start-Main`, before any UI) detects NT < 10.0, switches 65001 → 936 (GBK), and applies the TrueType font 新宋体 via `ChinaPostWindowHelper::SetTruetypeFont`. Failures are `WARN`-only. NT >= 10.0 returns early — never touch codepage or font there.
2. **Defensive write fallbacks in menus.** Every full-width `-NoNewline` write used for in-place redraw is wrapped in try/catch with a downgrade retry (unpadded text, newline form), padded to `Min(WindowWidth, BufferWidth) - 3`. Keep these even though the codepage fix removes the known trigger: third-party hosts and resize races still hit `0x1F`. A failure must degrade to a partial line, never abort the program. When adding in-place rendering, copy the same pattern.

Win7 verification: the log contains the GBK switch line, Chinese menus render in a TrueType font, and no `0x1F` appears.

### 1.8 Updater (`updater.ps1` + `检查更新 - Check Update.cmd`)

A **separate script**, never called from `kernel.ps1`. It must be able to replace `kernel.ps1` and the whole `lib\` directory while the app is not running.

```powershell
cmd /c "检查更新 - Check Update.cmd"                                            # interactive menu
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\updater.ps1" -Mode check -NonInteractive
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\updater.ps1" -Mode local -PackagePath ".\update\pkg.zip" -NonInteractive
```

- `param()`: `-Owner` / `-Repo` (default `$Script:GitHubOwner='Zuoyan233'`, `$Script:GitHubRepo='PostEase'`), `-CurrentVersion` (else parsed from `kernel.ps1`), `-CheckAssets`, `-Mode` (`check` / `online` / `local` / `restore` / `interactive`, default `interactive`), `-Channel` (`stable` / `prerelease`, default `stable`), `-PackagePath`, `-NonInteractive`.
- Config constants: `$Script:ProtectedNames` = `settings`, `report`, `result`, `update`, `backup`, `.git`; `$Script:BackupExcludeDirs` = `report`, `result`, `update`, `backup`, `.git`; `$Script:BackupKeep = 5`; `$Script:KernelFile = Join-Path $Script:RootDir 'kernel.ps1'`; `$Script:PackageNamePattern = '^PostEase_v(\d+(?:\.\d+)*)(?:[._-]?([A-Za-z]+)(?:[._-]?\d+(?:[._-]\d+)*)?)?\.zip$'`.
- Unified exit codes live in `$Script:ExitCode`: `Success 0`, `Failed 1`, `NoSource 2`, `Blocked 3`, `Restored 4`, `RestoreFail 5`, `UpToDate 6`, `Skipped 7`. Never scatter magic numbers.
- Sections: header / `param()` → config constants → console helpers → localization (`zh` / `en`, same one-to-one rule) → `Show-ArrowMenu` / `Show-LanguageMenu` → version math (`ConvertTo-VersionParts`, `ConvertTo-PreReleaseInfo`, `Get-PreReleaseRank`, `Compare-AppVersion`) → safety floors (`Get-VersionFloor`, `Get-ProgressFloor`, `Assert-NoRollback`) → version probing → GitHub access (`Invoke-GitHubApi`, `Get-GitHubLatestRelease`; 403/429 → rate-limit hint) → backup and restore → package handling (`Expand-UpdatePackage`, `Test-PackageIntegrity`, `Install-Package`, `Update-FromPackage`, `Invoke-OnlineUpdate`, `Invoke-LocalUpdate`) → mode dispatch (`Invoke-Updater`, `Invoke-Interactive`, `Show-FinalHint`).
- **Install-time checks are all consolidated in `Test-PackageIntegrity`** (called from `Update-FromPackage` after extraction): kernel version readable (`NoKernelInPackage` if the package yields no version) → name/package/target version all equal (`VersionMismatch`) → package must contain root `kernel.ps1` **and** `lib\` (`PackageIncomplete`). There is no separate zip-level preflight anymore. Anti-rollback is enforced **before** this function: online runs a tag-based precheck before downloading (`Invoke-OnlineUpdate`), local peeks the zip version (`Get-PackageVersionFromZip`) before its confirm prompt. `Assert-NoRollback` / `Get-ProgressFloor` stay defined as guard functions but are no longer called on the install path (the integrity check already guarantees package version == tag, and the prechecks rejected anything older).
- **Never overwrite user data**: `Test-ProtectedRelativePath` refuses anything in `$Script:ProtectedNames`; backups skip the exclude dirs; only the newest 5 archives survive. `lib\` is a **product** directory, not user data: it must never be added to `$Script:ProtectedNames`, or updates can no longer ship module changes. Backup walks the tree recursively, so `lib\` is archived and restored automatically — do not special-case it.
- **Never roll back**: `Assert-NoRollback` / `Get-VersionFloor` / `Get-ProgressFloor` refuse installing or restoring an older version. Do not bypass them.
- A new user-data folder must be added to **both** `$Script:ProtectedNames` and `$Script:BackupExcludeDirs`, and to `.gitignore`.
- The updater launcher mirrors the main launcher (`chcp 65001`, pwsh-7-only candidates first, 5.1 fallback, same `:NoPowerShell` links) but resolves `SCRIPT=%~dp0updater.ps1`. Keep the two launchers conceptually in sync.

---

## 2. Development Workflow

### 2.1 Launch and Manual Acceptance

```powershell
cmd /c "启动邮帮手 - Launch PostEase.cmd"     # recommended manual entry; extra args pass through %*
```

Direct run (execution policy permitting):

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1"
```

Launcher behaviour: resolves `%~dp0kernel.ps1`, probes `where pwsh` (rejected below **7.0**), then `%ProgramFiles%\PowerShell\7`, `%ProgramFiles(x86)%\PowerShell\7`, `%LOCALAPPDATA%\Microsoft\WindowsApps`, `%ProgramData%\Microsoft\Windows\Appx\PowerShell`, then `System32\WindowsPowerShell\v1.0\powershell.exe`, then `where powershell`. **PowerShell 6 is deliberately skipped**: it is .NET Core without WinForms, so `Add-Type -AssemblyName System.Windows.Forms` fails and file dialogs, fake pointers, and the barcode popup break. Do not reintroduce PS6 candidate paths.

### 2.2 Non-Interactive Lookup Smoke Test

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1" `
  -Lang zh `
  -SourceFile ".\testdata\源表格_测试.xlsx" `
  -DispatchedFile ".\testdata\已封发_测试.xlsx" `
  -NoPause
```

- Both paths together skip the selection menu and go straight into `Invoke-Lookup`. Supplying only one still opens the interactive menu.
- Pass criteria: prints column detection, the duplicate count, and the found count, then creates `result\MissingTracking_*.csv` with UTF-8 BOM and `="number"` cells. Read the actual output — do not quote remembered counts.

### 2.2b Non-Interactive Dispatch Smoke Test

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1" `
  -Lang zh `
  -DispatchFile ".\testdata\源表格_测试.xlsx" `
  -Interval 0.5 -NoPause
```

- `-DispatchFile` alone goes straight into `Invoke-Dispatch`; `-Interval` overrides the unified gap.
- **This injects real keystrokes.** Focus a harmless window first (empty Notepad or `testdata\模拟测试内网页.html`). Never send test numbers to a real business page.
- Pass criteria: one progress line per item with **the last one visible**, then the completion summary; the log shows the hook installed and removed and the dispatch finish line; consecutive paste timestamps differ by roughly `interval + ~0.22s`.

### 2.2c Hook Isolation Test (hook-only changes)

Slice the hook functions into a temp script, `Invoke-Expression` it in a child process (pre-seed `$Script` flags, stub `Write-Log`), then inject synthetic keys with `WScript.Shell.SendKeys(' ')` / `SendKeys('{ESC}')`. Expect the hook reported ready, Space and Esc flagged independently, and not ready after `Stop-KeyMonitor`. **Delete the temp file immediately.** This proves focus-independent capture only; consuming the flags is still covered by 2.2b.

### 2.2d Region Filter Manual Test (interactive only)

No `param()` entry, so drive it through the main menu (index 3) with `testdata\省市区_测试.xlsx` or `testdata\邮件号_省市区镇.xlsx`. Pass criteria: the log shows region columns resolved with tracking/province/city/district indices; each level reports the picked value; the final export creates `RegionFilter_<prov>_..._<stamp>.csv` plus the unfiltered CSV when rows remain, both UTF-8 BOM.

### 2.3 Mandatory Check: Syntax + BOM (after every edited `.ps1`)

```powershell
foreach ($path in @("$PWD\kernel.ps1", "$PWD\updater.ps1") + @(Get-ChildItem "$PWD\lib\*.ps1" | Sort-Object Name | ForEach-Object { $_.FullName })) {
    $errs = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$errs)
    if ($errs) { $errs | ForEach-Object { "{0} line {1}: {2}" -f (Split-Path -Leaf $path), $_.Extent.StartLineNumber, $_.Message } } else { "{0}: SYNTAX OK" -f (Split-Path -Leaf $path) }
    $b = [System.IO.File]::ReadAllBytes($path) | Select-Object -First 3
    if (-not ($b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)) { "{0}: WARNING BOM missing" -f (Split-Path -Leaf $path) } else { "{0}: BOM OK" -f (Split-Path -Leaf $path) }
}
```

Restore a lost BOM:

```powershell
$p = "$PWD\kernel.ps1"
[System.IO.File]::WriteAllText($p, (Get-Content $p -Raw -Encoding UTF8), [System.Text.UTF8Encoding]::new($true))
```

The same one-liner works for any file under `lib\` — point `$p` at it.

**Caveat:** the BOM probe proves the *bytes*, not the *content*. If the file was saved as BOM-less UTF-8 first, `Get-Content -Encoding UTF8` reads it correctly, but if an editor rewrote it as GBK the probe cannot recover the text. When in doubt, check a known Chinese line renders instead of mojibake before trusting the fix.

### 2.4 Localization Key Consistency (after touching `Strings`)

```powershell
$src = Get-Content '.\lib\settings.ps1' -Raw -Encoding UTF8
$zm = [regex]::Match($src, '(?s)zh\s*=\s*@\{.*?en\s*=\s*@\{')
$em = [regex]::Match($src, '(?s)en\s*=\s*@\{.*?\r?\n    \}\r?\n\}')
$kz = [regex]::Matches($zm.Value, '(?m)^\s{8}(\w+)\s*=') | ForEach-Object { $_.Groups[1].Value }
$ke = [regex]::Matches($em.Value, '(?m)^\s{8}(\w+)\s*=') | ForEach-Object { $_.Groups[1].Value }
"zh: $($kz.Count)  en: $($ke.Count)"; Compare-Object $kz $ke
```

- Normal state: equal counts and `Compare-Object` prints nothing (229 / 229 when this document was last rebuilt; the number grows with features, so treat equality — not the number — as the pass signal).
- **Order matters, not just names.** `Compare-Object` on the ordered lists reports `=>` / `<=` for any key at a different position, so an empty result proves both name and order fidelity. Never reorder `zh` to silence a diff — `zh` is the reference order.
- The `^\s{8}` anchor is required: `^\s+` also captures nested hashtable keys and `Help*Lines` array elements.
- A missing key makes `Get-T` return `$null` → a blank UI line. Decide whether to add the key or delete a genuinely dead one; never blindly delete the key `zh` lacks, and never add unreferenced keys.
- After any reorder, also confirm placeholder counts (`{0}`, `{1`) match per key and the `Help*Lines` arrays hold the same line count in both languages.
- Apply the same probe to `updater.ps1` when its strings table changes.

### 2.5 Console Rendering Verification (after changing menu layout or header)

`Show-Header` clears and repaints, so line counts cannot be judged by eye. Copy the function under test and its dependencies into a temp `_rv.ps1` (UTF-8 BOM), stub `Show-ArrowMenu` / `Read-InputLine` / `Wait-AnyKey`, render in a child process, and number each line:

```powershell
$out = & 'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe' -NoProfile -ExecutionPolicy Bypass -File '.\_rv.ps1' 2>&1
$i = 0; $out | ForEach-Object { $i++; '{0,2}|{1}' -f $i, $_ }
```

**Delete the temp file immediately afterwards.**

### 2.6 Verification Order After a Change

1. Syntax → `SYNTAX OK` for every touched `.ps1`.
2. BOM → `BOM OK` for every touched `.ps1`.
3. Localization keys → equal counts, no ordered diff (2.4); same probe on `updater.ps1` if touched.
4. Lookup smoke test (2.2).
5. Feature-specific: dispatch changes → 2.2b; hook-only changes → 2.2c; region filter → 2.2d; segment / marker / modify → manual run against `testdata\模拟测试内网页.html`; barcode → manual run (typed interval prompt + real desktop popup).
6. **Shared automation core changes** (`Invoke-AutomationRun`, `Confirm-AutomationRun`, `Start-AutomationCountdown`, `Write-AutomationSummary`, `New-PointerSet`, `ConvertFrom-PresetCoordinatePairs`) → exercise **all** of dispatch, segment, and modify, because a regression there lands in three features at once. At minimum run 2.2b plus two manual runs.
7. Settings-key changes → launch once, confirm `settings\settings.txt` gains new keys at template positions while keeping user values; a retired key's line **and** comment must be gone.
8. UI changes (menu / header / title / icon) → rendering check 2.5; icon changes need a manual launch to confirm the title bar (automated runs only prove the `.ico` exists).
9. Updater changes → 2.3 on `updater.ps1`, then `-Mode check -NonInteractive` (network path, must not touch disk) and `-Mode interactive` for the menu; exercise `-Mode local` only against a disposable copy, then confirm `settings\` / `report\` / `result\` survive and a `backup\` zip appears.
10. Interaction changes → remind the user to re-run `启动邮帮手 - Launch PostEase.cmd` for manual confirmation.
11. After any COM-exercising test → confirm no leftover `EXCEL.EXE` / `wps.exe`.
12. Console output / encoding changes → if a Windows 7 machine is available, run once and confirm no `0x1F` in the log (1.7).

---

## 3. Boundaries and Prohibited Actions

### 3.1 Never Change

- **`param()` names and semantics** (`-Lang` / `-SourceFile` / `-DispatchedFile` / `-TrackingColumn` / `-DispatchFile` / `-Interval` / `-NoPause`) in `kernel.ps1`, and those of `updater.ps1` (`-Owner` / `-Repo` / `-CurrentVersion` / `-CheckAssets` / `-Mode` / `-Channel` / `-PackagePath` / `-NonInteractive`). They are the external calling contract; the launchers forward arbitrary args.
- **`#requires -Version 5.1` and the Win7 floor.** No PS7-only syntax (`??`, `?.`, ternary, `-Parallel`), no Win10+-only console APIs, and new in-place console rendering must follow the safe-width + try/catch downgrade pattern (1.7).
- **All four `Add-Type` C# blocks stay C# 5-compatible** (`ChinaPostGlobalKeyHook`, `ChinaPostMarkerNative`, `ChinaPostWindowIcon`, `ChinaPostWindowHelper`): `using` directives up front, no expression-bodied members, no string interpolation, no `out var`. PS 5.1 compiles with the .NET Framework compiler, which rejects newer syntax.
- **The `ChinaPost` type prefix**, even though the product is PostEase. Renaming is churn and risks breaking the `-as [type]` guards.
- **Never save a `.ps1` as BOM-less UTF-8 or GBK.**
- **No third-party dependencies** (PSGallery modules, NuGet, Python). COM and built-in .NET only.
- **Never replace the arrow-key menu with numeric input** in interactive mode, and never delete the non-interactive fallback branch.
- **Never remove WPS ProgID probe entries**, and never strip the per-property `try/catch` around COM assignments.
- **Launchers**: keep `chcp 65001`, the pwsh-7-only candidates, the 5.1 fallback, and the exact `:NoPowerShell` URLs (`https://www.microsoft.com/en-us/download/details.aspx?id=54616` and the `learn.microsoft.com` `#msi` page). Never rename `kernel.ps1` without updating `SCRIPT=%~dp0kernel.ps1`, and never rename `updater.ps1` without updating `SCRIPT=%~dp0updater.ps1`.
- **This document stays in English.** Editing `AGENTS.md` is not a license to translate it.
- **Updater guards stay intact**: `Test-ProtectedRelativePath`, `$Script:ProtectedNames`, `$Script:BackupExcludeDirs`, `Assert-NoRollback`, `Get-VersionFloor` / `Get-ProgressFloor`, `$Script:BackupKeep`, and `$Script:KernelFile`. Never widen an install/restore scope to "everything", never delete `backup\` archives programmatically.
- **Never merge the updater into `kernel.ps1`** (or vice versa).
- **The entry + `lib\` split is a hard boundary.** `kernel.ps1` stays the entry only (header, `$Script:RootDir`, `$libFiles` dot-source loop, main-loop state, `Start-Main`, top-level try/catch). Feature code lives in a `lib\` module. Never inline a module back into `kernel.ps1` to "simplify", never reorder `$libFiles` (`settings` → `core` → `table` → `menu` → `lookup` → `automation` → `marker` → `segment` → `modify` → `barcode`), and never make a `lib\` file executable on its own. Inside `lib\`, resolve paths through `$Script:RootDir`, **never** `$PSScriptRoot` — after dot-source it points at `lib\`, not the app root.

### 3.2 Never Do

- **Never commit to git** unless the user explicitly asks.
- **Never delete or overwrite the user's real business workbooks.** `testdata\` may be re-run freely but must never hold real data.
- **Never write secrets, credentials, or machine-private paths into the script.**
- **Never use `Start-Sleep` to keep an error on screen** — use `Wait-AnyKey`.
- **Never hardcode Chinese/English UI text** (language-menu exception aside).
- **Never leave temporary debug files** (`_rv.ps1`, `_hooktest.ps1`, debug CSVs in `result\`, debug logs in `report\`).
- **Never run the updater's install/restore path against a work tree holding uncommitted work** without a copy; it rewrites files in place (only the protected dirs are spared).
- **Never send test keystrokes or clicks to an unknown window** — focus a throwaway target or abort early.
- **Never leave a hook installed or pointer forms open on an early-return path.** Every exit branch of `Invoke-Dispatch` / `Invoke-MailMarker` / `Invoke-SegmentAssist` / `Invoke-ModifyAssist` / `Invoke-BarcodeShow` must reach `Stop-KeyMonitor` / `Exit-KeyIntercept` / `Close-Pointers` (barcode: close its popup form).
- **Never erase automation progress lines** with cursor-up tricks (it once hid the final item and was removed deliberately).

### 3.3 Editing Discipline

- **UI text**: add/remove keys in both `zh` and `en` with identical names **and identical order**, inserting next to the same feature prefix — never at the tail. Then run 2.4.
- **Menu layout**: run 2.5 first. Known blank-line sources are the trailing `Write-Host ''` in `Show-Header`, the blank after a menu title, and the leading `Write-Host ''` in `Show-ArrowMenu`. Target layout is "title → one blank line → items", identical for main and sub-menus.
- **Menu indentation**: prefixes come only from `Show-ArrowMenu`. Callers must not hand-add indentation.
- **Menu item / help page**: `Show-Menu`'s `$items`, its `$groupHeaders`, its `-BlankBeforeIndex` and `Start-Main`'s `switch` must stay in sync (currently 0 lookup / 1 dispatch / 2 marker / 3 region / 4 segment / 5 barcode / 6 modify / 7 help / 8 exit; group header at 7, `BlankBeforeIndex 6`). Help needs a `$items` entry plus a `switch` branch in `Show-Help` reading `Help*Lines` via `Show-HelpDetail`; never hardcode a detail page.
- **Automation logic**: change `Invoke-AutomationRun` or its hooks, not a copied loop. New per-item behaviour belongs in `-AfterClick` / `-AfterItem`, and any new parameter must default to preserving all three existing features' behaviour.
- **Adding a feature**: register the new prefix in the `zh`/`en` tables, add menu/help entries, own its settings keys in `$defaults` (plus `$retiredKeys` when removing one), and reuse `Invoke-AutomationRun` / the pointer engine / the mail-box helpers rather than duplicating them.
- **Retiring a setting**: remove from `$defaults` **and** add to `$retiredKeys`, otherwise the dead line stays in users' files forever.
- **Data logic**: preserve "dedupe Source first → compare with Dispatched → keep only Source-unique". Invalid entries stay flagged, never silently dropped.
- **Export**: keep the 4 columns `Index,TrackingNumber,SourceRow,File` for lookup / remaining (rendered via `CsvHeader*` keys) and the 7 columns `Index,TrackingNumber,SourceRow,Province,City,District,File` for region, with `RegionFilter_<suffix>_<stamp>.csv` naming and UTF-8 BOM.
- **Logging**: keep `report\execution_log.log`, the `[timestamp] [LEVEL] message` format, and delete-and-recreate at session start.
- **Console chrome**: title from `WindowTitle`, icon at `icon\32x32.ico` (must stay a valid `.ico`; Win32 `LoadImage` fails silently), the `IsOutputRedirected` early returns, and `WARN`-only failures.
- **Do only what was asked**: no drive-by refactoring, no bulk reformatting, no deleting functions that "look unused" without asking — several serve fallback paths (e.g. `Get-PowerShellExecutable`, `Suspend-KeyIntercept`).
- **Always report back**: what changed, which functions/sections were touched (`.ps1`, and `.cmd` if applicable), and which of 2.3 / 2.4 / 2.5 / 2.2x were run.

### 3.4 Environment Notes

- Windows + PowerShell. Use PowerShell syntax; do not chain with `&&` — use `;`. Avoid `cmd.exe`-only constructs in new scripts.
- WPS personal free edition may not expose COM. If a user reports "no usable spreadsheet component", guide them through `OfficeMissing` / `OfficeMissingHint`. Do not switch to a pure XML parser without user confirmation.
- Excel COM tests launch a spreadsheet process; afterwards confirm no leftover `EXCEL.EXE` / `wps.exe`.
- Windows 7 ships PowerShell 2.0 only, and Win10+ may lack PowerShell 7. Point users at the launcher's `:NoPowerShell` download links first; there are no local installer bundles.
- **Launcher output must stay cmd-safe**: `echo` lines hold URLs with `?` and `#` (harmless), but a URL containing `&` would be read as a command separator — quote or caret-escape it before adding one.
- Windows Terminal may refuse `SetWindowSize`; the code logs a `WARN` and continues, which is expected, not a bug to "fix" by forcing the buffer.