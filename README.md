# PostEase

A PowerShell-based China Post processing assistant that gathers repetitive tracking-number tasks — lookup, dispatching, marking, region filtering, segment assist, barcode display, and modify assist — into a single arrow-key menu.

> This is the English version. The Simplified Chinese version is in [README.zh-CN.md](README.zh-CN.md).

---

## 1. Overview

PostEase is implemented in a single entry program, [kernel.ps1](kernel.ps1), which dot-sources the feature modules under `lib\`. It provides **seven features** that share one arrow-key menu, Excel/CSV reading, logging, localization, console title/icon/size handling, and one permanent global keyboard hook. Every feature is entered from the main menu; there is no separate executable.

The main menu has nine items: tracking lookup, automatic dispatch, mail marker assist, region mail filter, segment assist, mail barcode generation, mail modify assist, plus "Help" and "Exit" under an "Other options" group.

## 2. Features

| # | Feature | Description |
|---|---|---|
| 1 | Tracking lookup | Read the Source and Dispatched workbooks, dedupe inside Source, compare, and export numbers found only in Source as CSV |
| 2 | Automatic dispatch | Per item: focus the mail input box → paste → wait the gap → Enter → fake pointers click in turn → next item. Space pauses, Esc aborts, unfinished items are exported |
| 3 | Mail marker assist | Record one coordinate per fake pointer, then the pointers fly to their coordinates and simulate clicks, handing off at a fixed interval |
| 4 | Region mail filter | Province → city → district checkbox multi-select; exports the kept rows and the unpicked rest as two CSVs |
| 5 | Segment assist | Reuses the fake-pointer and paste/Enter primitives; its prep menu carries a pointer switch (off = paste + Enter only, no second Enter) |
| 6 | Mail barcode generation | Shows each tracking number as a Code128 barcode in a topmost popup, drawn in memory with no image files; Space pauses, Esc aborts |
| 7 | Mail modify assist | Each pointer records coordinate + paste value + Enter flag; every item ends with `Alt+S` and two Enters |

Shared behaviour:

- Automatic column detection by header keywords, falling back to data-column scoring.
- Queue building dedupes inside the source and skips abnormal entries (too short or containing letters) while reporting the skipped count — they are never silently discarded.
- A preview (first 10 items) is shown before starting: Enter to confirm, Esc to cancel, then a 3-2-1 countdown.
- During runs, Space pauses / resumes and Esc aborts; the remaining items are exported to `result\`.

## 3. Requirements

| Item | Requirement |
|---|---|
| OS | Windows 7 or newer (legacy Win7/Win8.x console compatible) |
| Runtime | Windows PowerShell 5.1+ or PowerShell 7+ |
| Table reading | `.csv` is parsed natively; `.xlsx/.xls/.xlsm` need Microsoft Excel or WPS Spreadsheets installed |
| Injection features | Dispatch, marker, segment, and modify need a foreground desktop session (they inject real keystrokes and mouse actions) |
| Encoding | `kernel.ps1` must be UTF-8 with BOM; the launcher runs `chcp 65001` |

>[!Warning]
>Windows PowerShell 6.x is not supported. Use Windows PowerShell 5.1 or Windows PowerShell 7 higher version instead.


If PowerShell is missing, the launcher prints official download links; open them in a browser, install, then reboot:

- Windows PowerShell 5.1: <https://www.microsoft.com/en-us/download/details.aspx?id=54616>
- Windows PowerShell 7 (recommended on Windows 10 / 11, MSI install guide): <https://learn.microsoft.com/zh-cn/powershell/programing/install/install-powershell-on-windows?view=powershell-7.6#msi>

## 4. Quick Start

1. Double-click [启动邮帮手 - Launch PostEase.cmd](启动邮帮手%20-%20Launch%20PostEase.cmd) — the recommended entry, which probes for a usable PowerShell.
2. On first run, choose the UI language (简体中文 / English).
3. Use UP/DOWN to move, Enter to confirm, Esc to go back, and pick a feature.
4. Most features require "Select table file" before "Start"; rehearse first with the `testdata\` samples and `模拟测试内网页.html`.

The program can also be run directly (execution policy permitting):

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1"
```

## 5. settings.txt

Configuration lives in `settings\settings.txt` (`Key = Value` lines, `#` comments, UTF-8 BOM). It is the single source of configuration; deleting it regenerates the file from built-in defaults, and missing keys are backfilled at their template positions on upgrade without ever overwriting user values.

Key settings (defaults taken from the in-program `$defaults` table):

| Key | Default | Description |
|---|---|---|
| `UiLang` | `zh` | UI language |
| `PinToTop` | `true` | Keep the console on top |
| `WindowWidth` / `WindowHeight` | `90` / `28` | Startup window size (0 = keep current) |
| `MailNumberKeywords` | `邮件号,运单号,单号,…` | Header keywords for the tracking column |
| `PointerMinCount` / `PointerMaxCount` | `2` / `20` | Min/max fake pointer count |
| `PointerRecordSeconds` | `20` | Coordinate recording timeout per step |
| `PointerClickDelayMs` | `0` | Delay before each fake click (ms) |
| `DispatchEnablePointers` | `false` | Enable fake pointers for dispatch |
| `DispatchClickGapSeconds` | `0.5` | Unified dispatch gap |
| `DispatchPresetCoordinates` | empty | Dispatch preset coordinates, `(999,999),(999,999)` |
| `DispatchMailBoxCoordinates` | empty | Dispatch mail input box coordinate, `(999,999)` |
| `SegmentEnablePointers` | `false` | Enable fake pointers for segment assist |
| `SegmentClickGapSeconds` | `1` | Unified segment gap |
| `SegmentPresetCoordinates` / `SegmentMailBoxCoordinates` | empty | Segment preset coordinates / mail box coordinate |
| `MarkerDefaultIntervalSeconds` | `2` | Default marker handover interval |
| `MarkerPresetCoordinates` | empty | Marker preset coordinates |
| `ModifyClickGapSeconds` | `1.2` | Unified modify gap |
| `ModifyPresetCoordinates` | empty | Modify preset, `(x,y,pasteValue,enter0or1)` |
| `ModifyMailBoxCoordinates` | empty | Modify mail input box coordinate |
| `BarcodeIntervalSeconds` | `1` | Per-barcode display interval (0.1–60) |
| `RegionProvinceKeywords` / `RegionCityKeywords` / `RegionDistrictKeywords` | `省份,省` / `市,城市,地级市` / `区县,区,县` | Region column header keywords |
| `LastFileDialogDir` | empty | Last picked directory, recorded automatically |

## 6. Output Files

These directories are created automatically at run time; keep them out of version control:

| Path | Content |
|---|---|
| `report\execution_log.log` | Deleted and recreated each session; records environment, menu choices, COM probing, keystroke timing, and error stacks |
| `result\MissingTracking_<yyyyMMdd_HHmmss>.csv` | Lookup result (index, tracking number, source row, file name) |
| `result\DispatchRemaining_<yyyyMMdd_HHmmss>.csv` | Remaining items after an aborted dispatch / segment / modify / barcode run |
| `result\RegionFilter_<region>_<yyyyMMdd_HHmmss>.csv` | Kept region rows (with province/city/district); unpicked rows go to a second CSV tagged "unfiltered" |

All exports are UTF-8 **with BOM** so Excel renders Chinese correctly.

## 7. Project Layout

```
PostEase\
├── kernel.ps1                              Main entry: parses arguments, dot-sources lib modules in dependency order, starts the main loop
├── updater.ps1                             Update program: online check, upgrade, backup and restore
├── 检查更新 - Check Update.cmd             Start check for updates
├── 启动邮帮手 - Launch PostEase.cmd        Double-click entry: probes PowerShell, then runs the program
├── AGENTS.md                               Development rules for AI assistants (English)
├── README.md                               This file (English, default entry)
├── README.zh-CN.md                         Simplified Chinese README
├── LICENSE                                 Open-source license
├── .gitignore                              VCS ignore rules (report / result / settings and other run-time artifacts)
├── icon\32x32.ico                          Console / taskbar icon applied at startup
├── lib\                                    Feature modules, dot-sourced by kernel.ps1 in a fixed dependency order
│   ├── settings.ps1                        Default settings, settings.txt loading / generation, UI strings
│   ├── core.ps1                            Directories and log, console title / icon / top-most, global key hook and send primitives
│   ├── table.ps1                           Excel (.xlsx/.xls/.xlsm) and CSV reading, COM calls, column detection
│   ├── menu.ps1                            Arrow menus, clear screen, header, home menu and help
│   ├── lookup.ps1                          Tracking lookup, export, dispatch file menu, region filter
│   ├── automation.ps1                      Shared automation core: dispatch run, preview confirm, interval control
│   ├── marker.ps1                          Mail marker assist
│   ├── segment.ps1                         Segment assist and mailbox coordinate recording
│   ├── modify.ps1                          Mail modify assist
│   └── barcode.ps1                         Mail barcode generation (Code128 popup)
├── settings\settings.txt                   All user configuration (auto-generated on first run)
├── report\execution_log.log                Execution log (deleted and recreated each session)
├── result\                                 Output results (index, tracking number, source row, file name)
├── testdata\                               Test data and the local mock page
│   ├── 源表格_测试.xlsx                    Source table sample for lookup
│   ├── 已封发_测试.xlsx                    Dispatched table sample
│   ├── 邮件号_200条_测试.xlsx              Tracking numbers for dispatch / marker / segment / modify
│   ├── 省市区_测试.xlsx                    Province/city/district filter sample
│   ├── 邮件号_省市区镇.xlsx                Tracking number ↔ region mapping sample
│   └── 模拟测试内网页.html                 Local mock page for operations
├── backup\                                 Backup folder
└── update\                                 Local update package folder
```

`settings`, `report`, `result`, `backup`, and `update` are created automatically at run time and are subject to `.gitignore` and the upgrade-protected list.

## 8. FAQ

| Symptom | Suggestion |
|---|---|
| Launch fails or Chinese text is garbled | Confirm `kernel.ps1` is UTF-8 with BOM |
| "No spreadsheet component" when reading xlsx | Install WPS Office or Microsoft Excel |
| Space / Esc not responding | Run in a normal foreground terminal; when the global keyboard hook cannot install, the feature reports unavailability |
| Text pasted into the wrong place | Do not switch windows or click elsewhere during a run; press Esc to abort first |
| Console rendering issues on Win7 / Win8.x | The program switches the codepage to 936 and sets a TrueType font automatically; check `report\execution_log.log` if issues persist |

## 9. Boundaries

- The tool relies on simulated keyboard and mouse actions. It **never touches credentials, element locating, or browser automation** — the user opens and logs into the target page.
- Back up `settings\settings.txt` before upgrading, then migrate custom values into the regenerated file to avoid issues caused by retired keys.
- All files under `testdata\` are samples; never put real business data there.
- Do not grab the mouse or keyboard while dispatch / marker / segment / modify / barcode runs, or actions may land on the wrong control.