#requires -Version 5.1
# PostEase - 邮帮手

# 参数：-Lang(zh/en) -SourceFile/-DispatchedFile(查询) -TrackingColumn(预留未用) -DispatchFile(配发) -Interval(0.3~60) -NoPause(跳过停顿)
param(
    [ValidateSet('zh', 'en')]
    [string]$Lang,
    [string]$SourceFile,
    [string]$DispatchedFile,
    [string]$TrackingColumn,
    [string]$DispatchFile,
    [Nullable[double]]$Interval,
    [switch]$NoPause
)

# 版本号
$Script:AppVersion = 'v0.6'

# 根目录以本入口文件为准；所有 lib 内的路径均使用 $Script:RootDir，不依赖 $PSScriptRoot
$Script:RootDir = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Script:RootDir)) { $Script:RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path }
if ([string]::IsNullOrWhiteSpace($Script:RootDir)) { $Script:RootDir = (Get-Location).Path }

# 按依赖顺序加载各模块；顺序即定义顺序，不可调整
$libFiles = @(
    'settings.ps1'
    'core.ps1'
    'table.ps1'
    'menu.ps1'
    'lookup.ps1'
    'automation.ps1'
    'marker.ps1'
    'segment.ps1'
    'modify.ps1'
    'barcode.ps1'
)
foreach ($libFile in $libFiles) {
    $libPath = Join-Path $Script:RootDir ('lib\' + $libFile)
    . $libPath
}

# ---------- 主循环运行时状态 ----------
$Script:ExitRequested = $false   # 主循环退出标志，启动时必须重置
$Script:LastResult = $null       # 最近一次查询结果，运行期临时数据

# 程序入口：1) 日志/标题/图标/置顶/版本/编码 2) 定语言（参数优先）3) 按扩展名定 COM 需求 4) 参数驱动或交互主循环
# 全程 try/finally，结束时恢复控制台编码并写会话结束日志
function Start-Main {
    # 加载 settings\settings.txt（唯一配置来源，缺失时自动生成）
    Initialize-AppSettings
    Initialize-Log
    Set-LegacyConsoleCompat
    Set-ConsoleWindowTitle
    Set-ConsoleWindowSize
    Set-ConsoleWindowIcon
    Set-ConsoleWindowTopMost
    Disable-ConsoleQuickEdit
    if ($PSVersionTable.PSVersion.Major -lt 5) {
        Write-Host 'This script requires PowerShell 5.1 or newer.' -ForegroundColor Red
        Write-Log ('Unsupported PowerShell version: {0}' -f $PSVersionTable.PSVersion) 'ERROR'
        return
    }

    $origEncoding = [Console]::OutputEncoding
    try {
        if ([Console]::IsOutputRedirected) {
            [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
        }
    }
    catch {
        Write-Log ('Failed to switch console encoding: {0}' -f $_.Exception.Message) 'WARN'
    }

    # 全局键盘监听启动时安装并常驻，所有模块共用；失败时各模块自行提示，不中断程序
    [void](Initialize-KeyMonitor)

    try {
        if (-not $Lang) {
            if (-not (Show-LanguageMenu)) {
                Write-Log 'Application exited at the language menu'
                return
            }
        }
        else {
            $Script:UiLang = $Lang
            Write-Log ('Language from parameter: {0}' -f $Lang)
        }

        Write-Log ('UI language: {0}' -f $Script:UiLang)
        Set-ConsoleWindowTitle

        $needsCom = $true
        # 仅当输入文件全为 .csv 时才不需要表格软件（CSV 由脚本自行解析）
        if ($SourceFile -and $SourceFile.EndsWith('.csv', [System.StringComparison]::OrdinalIgnoreCase) -and
            $DispatchedFile -and $DispatchedFile.EndsWith('.csv', [System.StringComparison]::OrdinalIgnoreCase)) {
            $needsCom = $false
        }
        if ($DispatchFile -and $DispatchFile.EndsWith('.csv', [System.StringComparison]::OrdinalIgnoreCase)) {
            $needsCom = $false
        }
        if ($needsCom -and -not (Test-ExcelComAvailable)) {
            Write-Host ''
            Write-Line ('  ' + (Get-T 'OfficeMissing')) 'Red'
            Write-Line ('  ' + (Get-T 'OfficeMissingHint')) 'Yellow'
            Write-Log 'Application aborted: no spreadsheet COM engine available' 'ERROR'
            if (-not $NoPause) { Wait-AnyKey }
            return
        }
        if (-not $needsCom) {
            Write-Log 'Spreadsheet COM engine is not required: all supplied files are CSV'
        }

        # 带全量参数时跳过主页直接执行，便于批处理/计划任务调用
        if ($SourceFile -and $DispatchedFile) {
            Write-Log 'Non-interactive mode: both workbook paths were supplied'
            Invoke-Lookup
            return
        }

        if ($DispatchFile) {
            Write-Log 'Non-interactive mode: dispatch file supplied'
            Invoke-Dispatch
            return
        }

        # 交互主循环：显示主页并分派，退出或取消时结束
        while (-not $Script:ExitRequested) {
            $index = Show-Menu
            switch ($index) {
                0 {
                    Write-Log 'Action: lookup'
                    Invoke-Lookup
                }
                1 {
                    Write-Log 'Action: dispatch'
                    Invoke-Dispatch
                }
                2 {
                    Write-Log 'Action: marker'
                    Invoke-MailMarker
                }
                3 {
                    Write-Log 'Action: region filter'
                    Invoke-RegionFilter
                }
                4 {
                    Write-Log 'Action: segment assist'
                    Invoke-SegmentAssist
                }
                5 {
                    Write-Log 'Action: mail barcode generation'
                    Invoke-BarcodeShow
                }
                6 {
                    Write-Log 'Action: modify assist'
                    Invoke-ModifyAssist
                }
                7 {
                    Write-Log 'Action: help'
                    Show-Help
                }
                8 {
                    Write-Log 'Action: exit'
                    $Script:ExitRequested = $true
                }
                default {
                    Write-Log 'Main menu cancelled, exiting'
                    $Script:ExitRequested = $true
                }
            }
        }
    }
    catch {
        Write-LogError 'Unhandled error in the main flow' $_
        throw
    }
    finally {
        Exit-KeyIntercept
        Stop-KeyMonitor
        try { [Console]::OutputEncoding = $origEncoding } catch { }
        Write-Log '========== Session end =========='
    }
}

# 顶层入口：调用 Start-Main；致命错误写日志并提示位置，等待按键
try {
    Start-Main
}
catch {
    Write-LogError 'Fatal error, the application stopped unexpectedly' $_
    Write-Host ''
    Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Red
    Write-Host ('  Log file: ' + $Script:LogPath) -ForegroundColor DarkGray
    Write-Host ''
    try { [void](Read-InputLine) } catch { }
}