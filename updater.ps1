#requires -Version 5.1
# PostEase Updater - 邮帮手更新器

param(
    [string]$Owner,
    [string]$Repo,
    [string]$CurrentVersion,
    [switch]$CheckAssets,
    [ValidateSet('check', 'online', 'local', 'restore', 'interactive')]
    [string]$Mode = 'interactive',
    [ValidateSet('stable', 'prerelease')]
    [string]$Channel = 'stable',
    [string]$PackagePath,
    [switch]$NonInteractive
)

# ---------- 配置参数 ----------

# 升级保护名单：这些目录/文件属于用户数据或运行产出，升级时永不写入
$Script:ProtectedNames = @('settings', 'report', 'result', 'update', 'backup', '.git')

# 备份黑名单：以下目录全部排除，其余目录内容一律纳入备份
$Script:BackupExcludeDirs = @('report', 'result', 'update', 'backup', '.git')

# 备份保留份数：超出按修改时间删除最旧的
$Script:BackupKeep = 5

# 启动时控制台窗口尺寸：宽度单位字符列，高度单位字符行，0 表示不改
$Script:WindowWidth = 90
$Script:WindowHeight = 40

# 更新源地址（修改仓库时只改这里）
$Script:GitHubOwner = 'Zuoyan233' # 仓库所有者
$Script:GitHubRepo = 'PostEase' # 仓库名称
$Script:GitHubApiBase = 'https://api.github.com' # 远程仓库基础 URL
$Script:GitHubWebBase = 'https://github.com' # 远程仓库 Web URL

# 统一退出码：所有模式与提示语共用同一套语义，避免散落的魔法数字
$Script:ExitCode = [pscustomobject]@{
    Success     = 0 # 已完成更新 / 检查完成
    Failed      = 1 # 查询或下载失败、用户取消
    NoSource    = 2 # 无可用更新源（无 release 或离线包）
    Blocked     = 3 # 防回滚拒绝
    Restored    = 4 # 恢复备份成功
    RestoreFail = 5 # 恢复备份失败
    UpToDate    = 6 # 已是最高版本
    Skipped     = 7 # 用户放弃安装
}

if (-not $Owner) { $Owner = $Script:GitHubOwner }
if (-not $Repo) { $Repo = $Script:GitHubRepo }

$Script:RootDir = $PSScriptRoot
$Script:KernelFile = Join-Path $Script:RootDir 'kernel.ps1'
$Script:BackupDir = Join-Path $Script:RootDir 'backup'
$Script:UpdateDir = Join-Path $Script:RootDir 'update'

# ---------- 控制台编码设置 ----------
# Windows 7 / 8 / 8.1 的老控制台回退到 GBK（936），Windows 10 以上使用 UTF-8
$Script:LegacyConsole = $false
try {
    $osVersion = [Environment]::OSVersion.Version
    $Script:LegacyConsole = ($osVersion.Major -lt 10)
}
catch {
    $Script:LegacyConsole = $false
}
if (-not [Console]::IsOutputRedirected) {
    if ($Script:LegacyConsole) {
        try {
            [Console]::OutputEncoding = [System.Text.Encoding]::GetEncoding(936)
            $OutputEncoding = [System.Text.Encoding]::GetEncoding(936)
        }
        catch {
        }
        try {
            if ([Console]::InputEncoding.CodePage -ne 936) {
                [void](chcp 936)
            }
        }
        catch {
        }
    }
    else {
        try {
            [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
            $OutputEncoding = [System.Text.UTF8Encoding]::new($false)
            [Console]::InputEncoding = [System.Text.UTF8Encoding]::new($false)
            try {
                if (([Console]::OutputEncoding.CodePage) -ne 65001) {
                    [void](chcp 65001)
                    [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
                }
            }
            catch {
            }
        }
        catch {
        }
    }
}

# ---------- 多语言文案表：zh/en 键名 ----------

$Script:Strings = @{
    zh = @{
        LangOptionZh       = '简体中文'
        LangOptionEn       = 'English'
        ChooseLanguage     = '请选择语言'
        Title              = '邮帮手更新器'
        Copyright          = 'Copyright (C) {0} Zuoyan233. All rights reserved.'
        LocalVersion       = '版本'
        NotDetected        = '未检测到'
        MenuTitle          = '请选择操作'
        MenuOnline         = '在线更新（从远程仓库下载并安装）'
        ChannelTitle       = '请选择更新通道'
        ChannelTitleShort  = '通道'
        MenuOnlineStable   = '正式版'
        MenuOnlinePre      = '预发布版'
        MenuLocal          = '本地更新（扫描 update 目录中的离线包）'
        MenuRestore        = '还原备份（从 backup 目录恢复文件）'
        MenuExit           = '退出更新器'
        ArrowHint          = '使用 ↑ ↓ 方向键选择，按 Enter 确认，按 Esc 退出'
        ChannelHint        = '使用 ↑ ↓ 方向键选择，按 Enter 确认，按 Esc 返回主菜单'
        LatestVersion      = '最新版本'
        Source             = '来源'
        ReleaseTitle       = '名称'
        PublishedAt        = '发布时间'
        Page               = '页面'
        StatusUpdate       = '有新版本可用'
        ConfirmUpdateTitle = '检测到新版本，是否立即更新？'
        ConfirmUpdateYes   = '立即更新'
        ConfirmUpdateNo    = '暂不更新'
        ConfirmUpdateLog   = '查看更新日志'
        UpdateSkipped      = '已跳过更新'
        StatusUpToDate     = '您已是最新版本'
        PreTag             = '预发布'
        AssetsTitle        = '发布资产'
        AssetsEmpty        = '该 Release 未附带上传文件'
        NotesTitle         = '更新说明'
        NoRelease          = '该仓库尚无 Release'
        QueryFailed        = '查询失败'
        CheckingUpdate     = '正在检查更新'
        StatusLabel        = '状态'
        CheckNetwork       = '请检查网络或代理设置'
        RateLimited        = '请求被远程仓库限流，请稍后重试'
        RateLimitNoToken   = '未认证请求每小时 60 次；设置环境变量 GITHUB_TOKEN 可提高限额后重试'
        BackupTitle        = '备份'
        NothingToBackup    = '无既有文件需要备份（首次安装）'
        BackedUpHint       = '旧版本已备份'
        OverwriteCount     = '将升级 {0} 个文件'
        DeleteCount        = '将删除 {0} 个文件'
        Extracting         = '正在解压'
        PackageVersion     = '包内版本'
        RejectedDowngrade  = '已拒绝：目标版本 {0} 低于基准 {1}，禁止降级'
        NoKernelInPackage  = '已拒绝：包内无法读取其中的版本号，请检查包是否完整'
        VersionMismatch    = '已拒绝：包名版本 {0} 与目标版本 {1} 不一致'
        ExtractFailed      = '解压失败'
        PackageIncomplete  = '已拒绝：包内缺少 lib 目录，包不完整'
        BackupFailed       = '备份失败：{0}'
        BackupAbort        = '已拒绝：备份失败，未升级任何文件'
        UpdateError        = '更新失败：{0}'
        OverwriteFailed    = '升级失败'
        RestoreFromBackup  = '可用备份恢复'
        PackageNotFound    = '找不到文件'
        Cancelled          = '已取消'
        Cancel             = '取消'
        CreateDir          = '已创建目录'
        CreateDirFailed    = '创建目录失败'
        NoValidPackage     = 'update 目录中没有符合规范的离线包'
        FoundPackages      = '在 update 目录中发现 {0} 个离线包'
        AutoSelectPackage  = '自动选用最新离线包'
        AutoSelectBackup   = '自动选用最新备份'
        OnlineNoAsset      = 'Release 中未找到符合 PostEase_v<版本>.zip 规范的资产'
        Downloading        = '正在下载'
        DownloadFailed    = '下载失败'
        FinalDone          = '更新完成，重新启动主程序即可生效'
        FinalFailedHint    = '文件未改动，可重新执行本更新器后再试'
        FinalNoSource      = '未找到可用的更新来源'
        FinalBlockedHint   = '文件未改动，请改用不低于当前版本的更新包'
        PressAnyKey        = '按任意键退出 ...'
        PressToReturn      = '按任意键返回主页 ...'
        UpdaterError       = '更新器异常'
        DirPromptTitle     = '离线包目录'
        BackupDirTitle     = '备份目录'
        RestoreChoose      = '请选择要还原的备份'
        RestoreHint        = '还原将忽略升级保护名单与备份黑名单，按包内结构全量写回'
        RestoreCount       = '将从备份还原 {0} 个文件'
        RestoreDone        = '还原完成，重新启动主程序即可生效'
        RestoreFailed      = '还原失败，部分文件可能未写回'
        RestoreNoBackup    = 'backup 目录中没有可用的备份包，格式为 PostEase_v<版本>.zip 或 PostEase_v<版本>-beta.x.zip'
    }
    en = @{
        LangOptionZh       = '简体中文'
        LangOptionEn       = 'English'
        ChooseLanguage     = 'Choose your language'
        Title              = 'PostEase Updater'
        Copyright          = 'Copyright (C) {0} Zuoyan233. All rights reserved.'
        LocalVersion       = 'Version'
        NotDetected        = 'not detected'
        MenuTitle          = 'Choose an action'
        MenuOnline         = 'Online update (download and install from the remote repository)'
        ChannelTitle       = 'Choose an update channel'
        ChannelTitleShort  = 'Channel'
        MenuOnlineStable   = 'Stable'
        MenuOnlinePre      = 'Prerelease'
        MenuLocal          = 'Local update (scan offline packages in update folder)'
        MenuRestore        = 'Restore backup (restore files from backup folder)'
        MenuExit           = 'Exit updater'
        ArrowHint          = 'Use UP / DOWN arrow keys to select, Enter to confirm, Esc to exit'
        ChannelHint        = 'Use UP / DOWN arrow keys to select, Enter to confirm, Esc to return to main menu'
        LatestVersion      = 'Latest version'
        Source             = 'Source'
        ReleaseTitle       = 'Title'
        PublishedAt        = 'Published'
        Page               = 'Page'
        StatusUpdate       = 'Update available'
        ConfirmUpdateTitle = 'A new version is available, update now?'
        ConfirmUpdateYes   = 'Update now'
        ConfirmUpdateNo    = 'Not now'
        ConfirmUpdateLog   = 'View release notes'
        UpdateSkipped      = 'Update skipped'
        StatusUpToDate     = 'Already up to date'
        PreTag             = 'prerelease'
        AssetsTitle        = 'Assets'
        AssetsEmpty        = 'This release has no uploaded assets'
        NotesTitle         = 'Release notes'
        NoRelease          = 'No release found in this repository'
        QueryFailed        = 'Query failed'
        CheckingUpdate     = 'Checking for updates'
        StatusLabel        = 'Status'
        CheckNetwork       = 'Check your network or proxy settings'
        RateLimited        = 'Request rate-limited by the remote repository, please retry later'
        RateLimitNoToken   = '60 requests/hour unauthenticated; set the GITHUB_TOKEN environment variable and retry'
        BackupTitle        = 'Backup'
        NothingToBackup    = 'nothing to back up (first install)'
        BackedUpHint       = 'Previous files backed up'
        OverwriteCount     = 'About to upgrade {0} file(s)'
        DeleteCount        = 'About to delete {0} file(s)'
        Extracting         = 'Extracting'
        PackageVersion     = 'Package version'
        RejectedDowngrade  = 'Rejected: target {0} is lower than baseline {1}, downgrade blocked'
        NoKernelInPackage  = 'Rejected: package version cannot be read, please check if the package is complete'
        VersionMismatch    = 'Rejected: package name version {0} does not match target version {1}'
        ExtractFailed      = 'Extract failed'
        PackageIncomplete  = 'Rejected: lib directory missing in the package'
        BackupFailed       = 'Backup failed: {0}'
        BackupAbort        = 'Rejected: backup failed, no files upgraded'
        UpdateError        = 'Update failed: {0}'
        OverwriteFailed    = 'Upgrade failed'
        RestoreFromBackup  = 'Restore from backup'
        PackageNotFound    = 'File not found'
        Cancelled          = 'Cancelled'
        Cancel             = 'Cancel'
        CreateDir          = 'Created directory'
        CreateDirFailed    = 'Failed to create directory'
        NoValidPackage     = 'No valid package found in update folder'
        FoundPackages      = 'Found {0} package(s) in update folder'
        AutoSelectPackage  = 'Auto-selected newest package'
        AutoSelectBackup   = 'Auto-selected newest backup'
        OnlineNoAsset      = 'No asset following the PostEase_v<version>.zip rule found in release'
        Downloading        = 'Downloading'
        DownloadFailed    = 'Download failed'
        FinalDone          = 'Update done, restart the app to take effect'
        FinalFailedHint    = 'Files unchanged, run this updater again to retry'
        FinalNoSource      = 'No update source available'
        FinalBlockedHint   = 'Files unchanged, use a package whose version is not lower than the current one'
        PressAnyKey        = 'Press any key to exit ...'
        PressToReturn      = 'Press any key to return to the home menu ...'
        UpdaterError       = 'Updater error'
        DirPromptTitle     = 'Package folder'
        BackupDirTitle     = 'Backup folder'
        RestoreChoose      = 'Choose a backup to restore'
        RestoreHint        = 'Restore ignores the upgrade-protected list and backup blacklist, writing back every file in the archive'
        RestoreCount       = 'About to restore {0} file(s) from backup'
        RestoreDone        = 'Restore done, restart the app to take effect'
        RestoreFailed      = 'Restore failed, some files may not be written back'
        RestoreNoBackup    = 'No usable backup archive found in backup folder, format is PostEase_v<version>.zip or PostEase_v<version>-beta.x.zip'
    }
}

$Script:UiLang = 'zh'
$Script:LangFlagDetected = $false

function Get-T {
    param([string]$Key)
    $table = $Script:Strings[$Script:UiLang]
    if ($null -eq $table) { $table = $Script:Strings.zh }
    $value = $table[$Key]
    if ($null -eq $value) { return '' }
    return $value
}

function Write-Line {
    param([string]$Text = '', [ConsoleColor]$Color = [ConsoleColor]::Gray)
    Write-Host ('  ' + $Text) -ForegroundColor $Color
}

function Get-DisplayWidth {
    param([string]$Text)
    $width = 0
    foreach ($ch in $Text.ToCharArray()) {
        $code = [int]$ch
        if ($code -ge 0x1100 -and (
                ($code -le 0x115F) -or
                ($code -ge 0x2E80 -and $code -le 0xA4CF) -or
                ($code -ge 0xAC00 -and $code -le 0xD7A3) -or
                ($code -ge 0xF900 -and $code -le 0xFAFF) -or
                ($code -ge 0xFE30 -and $code -le 0xFE6F) -or
                ($code -ge 0xFF00 -and $code -le 0xFF60) -or
                ($code -ge 0xFFE0 -and $code -le 0xFFE6)
            )) {
            $width += 2
        }
        else {
            $width += 1
        }
    }
    return $width
}

function Write-Row {
    param([string]$Label, [string]$Value, [ConsoleColor]$Color = [ConsoleColor]::Gray)
    Write-Host ('  ' + $Label + ': ' + $Value) -ForegroundColor $Color
}

function Show-ReleaseDetails {
    param($Release, [string]$Channel = 'stable')
    Write-Row (Get-T 'ChannelTitleShort') (Get-T ($(if ($Channel -eq 'prerelease') { 'MenuOnlinePre' } else { 'MenuOnlineStable' }))) 'DarkGray'
    if ($Release.Prerelease) {
        Write-Row (Get-T 'StatusLabel') (Get-T 'PreTag') 'Magenta'
    }
    Write-Row (Get-T 'Source') $Release.Source 'DarkGray'
    if ($Release.Name -and $Release.Name -ne $Release.TagName) {
        Write-Row (Get-T 'ReleaseTitle') $Release.Name 'DarkGray'
    }
    if ($Release.PublishedAt) {
        Write-Row (Get-T 'PublishedAt') $Release.PublishedAt 'DarkGray'
    }
    Write-Row (Get-T 'Page') $Release.Url 'DarkGray'
    if ($Release.Body) {
        Write-Host ''
        Write-Line (Get-T 'NotesTitle') 'White'
        foreach ($line in (($Release.Body -split "`r?`n") | Select-Object -First 20)) {
            Write-Line ('  ' + $line) 'Gray'
        }
    }
    Write-Rule '=' 64
}

function Test-SupportsCursorPosition {
    if ([Console]::IsOutputRedirected) { return $false }
    try {
        [void][Console]::CursorTop
        return $true
    }
    catch {
        return $false
    }
}

function Write-ProgressLine {
    param([string]$Text, [ConsoleColor]$Color = [ConsoleColor]::Gray)
    if (-not (Test-SupportsCursorPosition)) {
        Write-Line $Text $Color
        return
    }
    $Script:ProgressLineTop = [Console]::CursorTop
    Write-Line $Text $Color
}

function Complete-ProgressLine {
    param([string]$Text = '', [ConsoleColor]$Color = [ConsoleColor]::DarkGray)
    $hasText = -not [string]::IsNullOrEmpty($Text)
    if ($null -eq $Script:ProgressLineTop) {
        if ($hasText) { Write-Line $Text $Color }
        return
    }
    $row = $Script:ProgressLineTop
    $Script:ProgressLineTop = $null
    try {
        $width = [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 3)
        [Console]::SetCursorPosition(0, $row)
        Write-Host (' ' * $width) -NoNewline
        [Console]::SetCursorPosition(0, $row)
    }
    catch {
        if ($hasText) { Write-Line $Text $Color }
        return
    }
    if (-not $hasText) {
        try { [Console]::SetCursorPosition(0, $row) } catch { }
        return
    }
    $line = '  ' + $Text
    $limit = [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 1)
    if ((Get-DisplayWidth $line) -gt $limit) {
        $line = $line.Substring(0, [Math]::Min($line.Length, $limit))
    }
    try { Write-Host $line -ForegroundColor $Color } catch { }
    $nextTop = $row + 1
    try { [Console]::SetCursorPosition(0, $nextTop) } catch { }
}

function Test-InteractiveConsole {
    if ([Console]::IsInputRedirected -or [Console]::IsOutputRedirected) { return $false }
    try {
        [void][Console]::CursorLeft
        return $true
    }
    catch {
        return $false
    }
}

function Clear-BufferedKeys {
    try {
        while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) }
    }
    catch {
    }
}

function Read-InputLine {
    param([string]$Prompt = '')

    if ([Console]::IsInputRedirected) {
        $line = [Console]::In.ReadLine()
        return $line
    }

    if ([string]::IsNullOrEmpty($Prompt)) {
        $value = Read-Host
    }
    else {
        Write-Host $Prompt -NoNewline -ForegroundColor Gray
        $value = Read-Host
    }
    return [string]$value
}

function Set-UpdaterTitle {
    if ([Console]::IsOutputRedirected) { return }
    $title = Get-T 'Title'
    try {
        $Host.UI.RawUI.WindowTitle = $title
    }
    catch {
        try { [Console]::Title = $title } catch { }
    }
}

# 编译控制台 Win32 辅助类型（只编译一次）
function Initialize-ConsoleHelper {
    if ('PostEaseConsoleHelper' -as [type]) { return $true }
    try {
        $src = @(
            'using System;',
            'using System.Runtime.InteropServices;',
            'public static class PostEaseConsoleHelper {',
            '    [DllImport("kernel32.dll")] private static extern IntPtr GetStdHandle(int nStdHandle);',
            '    [DllImport("kernel32.dll")] private static extern bool GetConsoleMode(IntPtr hConsoleHandle, out int lpMode);',
            '    [DllImport("kernel32.dll")] private static extern bool SetConsoleMode(IntPtr hConsoleHandle, int dwMode);',
            '    public static bool DisableQuickEdit() {',
            '        IntPtr h = GetStdHandle(-10);',
            '        if (h == IntPtr.Zero || h == (IntPtr)(-1)) { return false; }',
            '        int mode;',
            '        if (!GetConsoleMode(h, out mode)) { return false; }',
            '        int newMode = (mode & ~0x0040) | 0x0080;',
            '        return SetConsoleMode(h, newMode);',
            '    }',
            '    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] private static extern bool SetCurrentConsoleFontEx(IntPtr hConsoleOutput, bool bMaximumWindowMode, ref CONSOLE_FONT_INFO_EX lpConsoleCurrentFontEx);',
            '    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]',
            '    public struct CONSOLE_FONT_INFO_EX {',
            '        public int cbSize;',
            '        public int nFont;',
            '        public short dwFontSizeX;',
            '        public short dwFontSizeY;',
            '        public int FontFamily;',
            '        public int FontWeight;',
            '        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]',
            '        public string FaceName;',
            '    }',
            '    public static bool SetTruetypeFont(string faceName, int sizeY) {',
            '        IntPtr h = GetStdHandle(-11);',
            '        if (h == IntPtr.Zero || h == (IntPtr)(-1)) { return false; }',
            '        CONSOLE_FONT_INFO_EX f = new CONSOLE_FONT_INFO_EX();',
            '        f.cbSize = Marshal.SizeOf(typeof(CONSOLE_FONT_INFO_EX));',
            '        f.nFont = 0;',
            '        f.dwFontSizeX = 0;',
            '        f.dwFontSizeY = (short)sizeY;',
            '        f.FontFamily = 54;',
            '        f.FontWeight = 400;',
            '        f.FaceName = faceName;',
            '        return SetCurrentConsoleFontEx(h, false, ref f);',
            '    }',
            '}'
        ) -join "`n"
        Add-Type -TypeDefinition $src
        return $true
    }
    catch {
        return $false
    }
}

# 关闭控制台快速编辑模式，避免误点窗口时进入"选择"状态、暂停输出
function Disable-ConsoleQuickEdit {
    if ([Console]::IsOutputRedirected) { return }
    if (-not (Initialize-ConsoleHelper)) { return }
    try {
        [void][PostEaseConsoleHelper]::DisableQuickEdit()
    }
    catch {
    }
}

$Script:LegacyConsoleCompatDone = $false
# 修复 Windows 7 / 8 / 8.1 老控制台：UTF-8（65001）回退 GBK（936），并写入 TrueType 中文字体
function Set-LegacyConsoleCompat {
    if ([Console]::IsOutputRedirected) { return }
    if ($Script:LegacyConsoleCompatDone) { return }
    if (-not $Script:LegacyConsole) { return }
    $Script:LegacyConsoleCompatDone = $true
    try {
        if ([Console]::OutputEncoding.CodePage -eq 65001) {
            [Console]::OutputEncoding = [System.Text.Encoding]::GetEncoding(936)
            $OutputEncoding = [System.Text.Encoding]::GetEncoding(936)
        }
    }
    catch {
    }
    try {
        if ([Console]::InputEncoding.CodePage -ne 936) {
            [void](chcp 936)
        }
    }
    catch {
    }
    if (Initialize-ConsoleHelper) {
        try {
            [void][PostEaseConsoleHelper]::SetTruetypeFont('新宋体', 16)
        }
        catch {
        }
    }
}

function Set-ConsoleWindowSize {
    if ([Console]::IsOutputRedirected) { return }
    $w = [int]$Script:WindowWidth
    $h = [int]$Script:WindowHeight
    if ($w -le 0 -and $h -le 0) { return }
    try {
        if ($w -gt 0 -and [Console]::BufferWidth -lt $w) { [Console]::BufferWidth = $w }
        if ($h -gt 0 -and [Console]::BufferHeight -lt $h) { [Console]::BufferHeight = $h }
        $curW = [Console]::WindowWidth
        $curH = [Console]::WindowHeight
        $newW = if ($w -gt 0) { $w } else { $curW }
        $newH = if ($h -gt 0) { $h } else { $curH }
        if ($newW -ne $curW -or $newH -ne $curH) {
            [Console]::SetWindowSize($newW, $newH)
        }
        if ([Console]::BufferWidth -gt $newW) { [Console]::BufferWidth = $newW }
    }
    catch {
    }
}

# 让控制台窗口以设置尺寸显示：交互模式下每次都调用（窗口可能被用户拉小）
function Reset-ConsoleWindowFrame {
    if (-not (Test-InteractiveConsole)) { return }
    try { [Console]::SetCursorPosition(0, 0) } catch { }
    Set-ConsoleWindowSize
}

function Clear-ScreenSafely {
    $ok = $false
    try {
        [Console]::Clear()
        $ok = $true
    }
    catch {
    }
    if (-not $ok) {
        try {
            Clear-Host
            $ok = $true
        }
        catch {
        }
    }
    if (-not $ok) {
        try {
            [Console]::Write(([string][char]27) + '[2J' + ([string][char]27) + '[H')
            $ok = $true
        }
        catch {
        }
    }
    try {
        [Console]::SetCursorPosition(0, 0)
    }
    catch {
    }
}

# 方向键菜单（统一实现，Win7/8 老控制台与 Win10+ 现代化终端共用同一套布局）
function Show-ArrowMenu {
    param(
        [string]$Title,
        [string[]]$Items,
        [int]$SelectedIndex = 0,
        [scriptblock]$OnSelectionChanged = $null,
        [scriptblock]$TitleRef = $null,
        $TitleColor = $null,
        [string]$HintKey = 'ArrowHint'
    )

    if ($null -eq $Items -or $Items.Count -eq 0) { return -1 }

    $titleRef = $TitleRef
    $hasTitle = [bool]($Title -or $TitleRef)

    if (-not (Test-InteractiveConsole)) {
        $fallbackTitle = if ($titleRef) { & $titleRef } else { $Title }
        if ($fallbackTitle) {
            if ($null -ne $TitleColor) { Write-Host ('  ' + $fallbackTitle) -ForegroundColor $TitleColor }
            else { Write-Host ('  ' + $fallbackTitle) }
        }
        for ($i = 0; $i -lt $Items.Count; $i++) {
            $marker = if ($i -eq $SelectedIndex) { '>' } else { ' ' }
            Write-Host ('  {0} {1}' -f $marker, $Items[$i]) -ForegroundColor Gray
        }
        Write-Line (Get-T $HintKey) 'DarkGray'
        $fallback = Read-InputLine ''
        if ($null -eq $fallback -or $fallback.Trim() -eq '') { return -1 }
        $parsed = 0
        if ([int]::TryParse($fallback.Trim(), [ref]$parsed)) {
            if ($parsed -ge 1 -and $parsed -le $Items.Count) { return $parsed - 1 }
        }
        return -1
    }

    Write-Host ''
    $menuTop = 0
    try { $menuTop = [Console]::CursorTop } catch { $menuTop = 0 }
    $itemsTop = if ($hasTitle) { $menuTop + 2 } else { $menuTop }
    $hintTop = $itemsTop + $Items.Count

    $safeWidth = {
        param()
        try {
            return [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 3)
        }
        catch {
            return 78
        }
    }

    $paddedText = {
        param([string]$text)
        $limit = & $safeWidth
        $displayWidth = Get-DisplayWidth $text
        return ($text + (' ' * [Math]::Max(0, $limit - $displayWidth)))
    }

    $clearLine = {
        param([int]$row)
        try {
            $width = & $safeWidth
            [Console]::SetCursorPosition(0, $row)
            Write-Host (' ' * $width) -NoNewline
            [Console]::SetCursorPosition(0, $row)
        }
        catch {
        }
    }

    $writeRow = {
        param([int]$row, [string]$text, $fg, $bg = $null)
        try {
            [Console]::SetCursorPosition(0, $row)
        }
        catch {
            try {
                if ($null -ne $fg) { Write-Host $text -ForegroundColor $fg }
                else { Write-Host $text }
            }
            catch { }
            return
        }
        $padText = & $paddedText $text
        try {
            if ($null -ne $bg) {
                if ($null -ne $fg) {
                    Write-Host $padText -ForegroundColor $fg -BackgroundColor $bg -NoNewline
                }
                else {
                    Write-Host $padText -BackgroundColor $bg -NoNewline
                }
            }
            else {
                if ($null -ne $fg) {
                    Write-Host $padText -ForegroundColor $fg -NoNewline
                }
                else {
                    Write-Host $padText -NoNewline
                }
            }
        }
        catch {
            try {
                if ($null -ne $fg) { Write-Host $text -ForegroundColor $fg }
                else { Write-Host $text }
            }
            catch { }
        }
    }

    $renderAll = {
        param([int]$index)
        $currentTitle = if ($titleRef) { & $titleRef } else { $Title }
        if ($hasTitle) {
            & $writeRow $menuTop ('  ' + $currentTitle) $TitleColor
            & $clearLine ($menuTop + 1)
        }
        for ($i = 0; $i -lt $Items.Count; $i++) {
            $row = $itemsTop + $i
            if ($i -eq $index) {
                & $writeRow $row ('  > ' + $Items[$i]) 'Black' 'Cyan'
            }
            else {
                & $writeRow $row ('    ' + $Items[$i]) 'Gray'
            }
        }
        & $clearLine $hintTop
        & $writeRow ($hintTop + 1) ('  ' + (Get-T $HintKey)) 'DarkGray'
        try { [Console]::SetCursorPosition(0, $hintTop + 2) } catch { }
    }

    & $renderAll $SelectedIndex
    if ($OnSelectionChanged) { & $OnSelectionChanged $SelectedIndex }

    try { [Console]::CursorVisible = $false } catch { }

    Clear-BufferedKeys
    try {
        while ($true) {
            $key = [Console]::ReadKey($true)
            switch ($key.Key) {
                ([ConsoleKey]::UpArrow) {
                    $SelectedIndex--
                    if ($SelectedIndex -lt 0) { $SelectedIndex = $Items.Count - 1 }
                    & $renderAll $SelectedIndex
                    if ($OnSelectionChanged) { & $OnSelectionChanged $SelectedIndex }
                }
                ([ConsoleKey]::DownArrow) {
                    $SelectedIndex++
                    if ($SelectedIndex -ge $Items.Count) { $SelectedIndex = 0 }
                    & $renderAll $SelectedIndex
                    if ($OnSelectionChanged) { & $OnSelectionChanged $SelectedIndex }
                }
                ([ConsoleKey]::Enter) {
                    if ($OnSelectionChanged) { & $OnSelectionChanged $SelectedIndex }
                    return $SelectedIndex
                }
                ([ConsoleKey]::Escape) {
                    return -1
                }
            }
        }
    }
    finally {
        try { [Console]::CursorVisible = $true } catch { }
        try { [Console]::SetCursorPosition(0, $hintTop + 2) } catch { }
    }
}

# 启动时语言选择菜单：zh / en，返回 $true 表示已选择
function Show-LanguageMenu {
    $items = @($Script:Strings.zh.LangOptionZh, $Script:Strings.en.LangOptionEn)

    $applyLang = {
        param([int]$index)
        $Script:UiLang = if ($index -eq 0) { 'zh' } else { 'en' }
        Set-UpdaterTitle
    }

    $index = Show-ArrowMenu -Items $items -SelectedIndex 0 -OnSelectionChanged $applyLang -TitleRef { Get-T 'ChooseLanguage' } -TitleColor ([ConsoleColor]::Cyan)
    if ($index -lt 0) { return $false }
    $Script:LangFlagDetected = $true

    if (-not [Console]::IsOutputRedirected) {
        Clear-ScreenSafely
    }
    return $true
}


# ---------- 版本比较：主版本逐段按数字比较，预发布后缀按语义比较 ----------

# 解析版本：主版本数字段 + 预发布标记 + 预发布序号
function ConvertTo-VersionParts {
    param([string]$Text)
    if (-not $Text) { return @() }
    $m = [regex]::Match($Text, '\d+(?:\.\d+)*')
    if (-not $m.Success) { return @() }
    $parts = @()
    foreach ($seg in ($m.Value -split '\.')) {
        $parts += [int]$seg
    }
    return $parts
}

# 解析预发布后缀：返回 @{ Kind = 标记词; Seq = 序号数组 }，稳定版返回 Kind 为空
function ConvertTo-PreReleaseInfo {
    param([string]$Text)
    $empty = [pscustomobject]@{ Kind = ''; Seq = @() }
    if (-not $Text) { return $empty }

    $rest = $Text
    $m = [regex]::Match($rest, '\d+(?:\.\d+)*')
    if ($m.Success) { $rest = $rest.Substring($m.Index + $m.Length) }

    $m = [regex]::Match($rest, '([A-Za-z]+)[.-]?(\d+(?:[.-]\d+)*)?')
    if (-not $m.Success) { return $empty }

    $seq = @()
    if ($m.Groups[2].Success) {
        foreach ($seg in ($m.Groups[2].Value -split '[.-]')) {
            if ($seg) { $seq += [int]$seg }
        }
    }
    return [pscustomobject]@{ Kind = $m.Groups[1].Value.ToLowerInvariant(); Seq = $seq }
}

# 预发布标记的先后顺序：越靠前越早（alpha < beta < rc），未知标记视为介于 rc 与正式版之间
function Get-PreReleaseRank {
    param([string]$Kind)
    switch ($Kind) {
        'alpha' { return 1 }
        'beta' { return 2 }
        'rc' { return 3 }
        '' { return 0 }
        default { return 4 }
    }
}

function Compare-AppVersion {
    param([string]$Left, [string]$Right)
    $lp = ConvertTo-VersionParts $Left
    $rp = ConvertTo-VersionParts $Right
    $max = [Math]::Max($lp.Count, $rp.Count)
    for ($i = 0; $i -lt $max; $i++) {
        $l = 0
        $r = 0
        if ($i -lt $lp.Count) { $l = $lp[$i] }
        if ($i -lt $rp.Count) { $r = $rp[$i] }
        if ($l -lt $r) { return -1 }
        if ($l -gt $r) { return 1 }
    }

    # 主版本相同：稳定版（无预发布后缀）高于任何预发布版本
    $lPre = ConvertTo-PreReleaseInfo $Left
    $rPre = ConvertTo-PreReleaseInfo $Right
    $lHas = [bool]$lPre.Kind
    $rHas = [bool]$rPre.Kind
    if ($lHas -ne $rHas) { return $(if ($lHas) { -1 } else { 1 }) }
    if (-not $lHas) { return 0 }

    $lRank = Get-PreReleaseRank $lPre.Kind
    $rRank = Get-PreReleaseRank $rPre.Kind
    if ($lRank -ne $rRank) { return $(if ($lRank -lt $rRank) { -1 } else { 1 }) }
    if ($lPre.Kind -ne $rPre.Kind -and $lRank -eq 4 -and $rRank -eq 4) {
        return [string]::CompareOrdinal($lPre.Kind, $rPre.Kind)
    }

    $seqMax = [Math]::Max($lPre.Seq.Count, $rPre.Seq.Count)
    for ($j = 0; $j -lt $seqMax; $j++) {
        $ls = 0
        $rs = 0
        if ($j -lt $lPre.Seq.Count) { $ls = $lPre.Seq[$j] }
        if ($j -lt $rPre.Seq.Count) { $rs = $rPre.Seq[$j] }
        if ($ls -lt $rs) { return -1 }
        if ($ls -gt $rs) { return 1 }
    }
    return 0
}

# 统一提取脚本文本中的 $Script:AppVersion 声明值（所有版本探测共用同一正则）
function Read-AppVersionFromText {
    param([string]$Text)
    if (-not $Text) { return '' }
    $m = [regex]::Match($Text, "AppVersion\s*=\s*'([^']*)'")
    if ($m.Success) { return $m.Groups[1].Value }
    return ''
}

# 读取 zip 条目文本：条目缺失或读取失败返回空串，由调用方决定语义
function Read-ZipEntryText {
    param($Archive, $EntrySelector)
    $entry = & $EntrySelector $Archive
    if (-not $entry) { return '' }
    $reader = $null
    try {
        $reader = New-Object System.IO.StreamReader($entry.Open())
        return $reader.ReadToEnd()
    }
    catch {
        return ''
    }
    finally {
        if ($reader) { $reader.Dispose() }
    }
}

# ---------- 防回滚：以"历史最高版本"为硬下限，任何降级一律拒绝 ----------
# 不落盘任何独立记录文件：历史最高版本从现存备份 zip 内留存的 kernel.ps1 读取

# 从单个备份 zip 中读取留存的 kernel.ps1 版本号
function Get-BackupArchiveVersion {
    param([string]$ZipPath)

    if (-not ('System.IO.Compression.ZipFile' -as [type])) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    }

    try {
        $archive = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    }
    catch {
        return ''
    }

    try {
        $text = Read-ZipEntryText -Archive $archive -EntrySelector {
            param($a)
            $a.Entries | Where-Object { $_.FullName -eq 'kernel.ps1' } | Select-Object -First 1
        }
        return (Read-AppVersionFromText -Text $text)
    }
    catch {
    }
    finally {
        $archive.Dispose()
    }
    return ''
}

# 读取版本下限：取现存备份中最高的 kernel.ps1 版本（无备份则视为无下限）
function Get-VersionFloor {
    if (-not (Test-Path -LiteralPath $Script:BackupDir -PathType Container)) { return '' }

    $floor = ''
    $backups = Get-ChildItem -LiteralPath $Script:BackupDir -Filter 'PostEase_backup_v*.zip' -File -ErrorAction SilentlyContinue
    foreach ($bak in $backups) {
        $v = Get-BackupArchiveVersion -ZipPath $bak.FullName
        if (-not $v) { continue }
        if (-not $floor) { $floor = $v; continue }
        if ((Compare-AppVersion -Left $v -Right $floor) -gt 0) { $floor = $v }
    }
    return $floor
}

# 计算防回滚基准：取"当前文件版本"与"历史最高版本"两者较高者
function Get-ProgressFloor {
    param([string]$InstalledVersion)
    $floor = Get-VersionFloor
    if (-not $floor) { return $InstalledVersion }
    if (-not $InstalledVersion) { return $floor }
    if ((Compare-AppVersion -Left $floor -Right $InstalledVersion) -ge 0) { return $floor }
    return $InstalledVersion
}

# 硬防回滚校验：目标版本必须 >= 基准，否则拒绝（无任何绕过路径）
function Assert-NoRollback {
    param([string]$TargetVersion, [string]$BaselineVersion)
    if (-not $BaselineVersion) {
        return $true
    }
    $cmp = Compare-AppVersion -Left $TargetVersion -Right $BaselineVersion
    if ($cmp -lt 0) {
        Write-Line ((Get-T 'RejectedDowngrade') -f $TargetVersion, $BaselineVersion) 'Red'
        return $false
    }
    return $true
}

# 规范包名的后缀模式：数字主版本 + 可选预发布标记（alpha/beta/rc + 序号）
$Script:PackageNamePattern = '^PostEase_v(\d+(?:\.\d+)*)(?:[._-]?([A-Za-z]+)(?:[._-]?\d+(?:[._-]\d+)*)?)?\.zip$'

# 从包名中提取完整版本串（含预发布标记），不匹配规范名时返回空
function Get-VersionFromPackageName {
    param([string]$PackageName)
    if (-not $PackageName) { return '' }
    $fileName = Split-Path -Leaf $PackageName
    $m = [regex]::Match($fileName, $Script:PackageNamePattern, 'IgnoreCase')
    if (-not $m.Success) { return '' }

    $version = $m.Groups[1].Value
    if ($m.Groups[2].Success) {
        $kind = $m.Groups[2].Value.ToLowerInvariant()
        $seqText = $fileName.Substring($m.Groups[2].Index + $m.Groups[2].Length)
        $seqText = $seqText -replace '\.zip$', ''
        $seqText = $seqText -replace '^[._-]', ''
        $version = '{0}-{1}{2}' -f $version, $kind, $(if ($seqText) { '.' + $seqText } else { '' })
    }
    return $version
}

# 校验用版本规范化：保留数字与预发布后缀，供 Compare-AppVersion 完整比较
function Format-CompareVersion {
    param([string]$Version)
    if (-not $Version) { return '' }
    $m = [regex]::Match($Version, '\d+(?:\.\d+)*', 'IgnoreCase')
    if (-not $m.Success) { return '' }
    $digits = $m.Value

    $tail = $Version.Substring($m.Index + $m.Length)
    $tm = [regex]::Match($tail, '([A-Za-z]+)[._-]?([0-9._-]+)?', 'IgnoreCase')
    if (-not $tm.Success) { return $digits }

    $kind = $tm.Groups[1].Value.ToLowerInvariant()
    $seq = ''
    if ($tm.Groups[2].Success) {
        $seq = $tm.Groups[2].Value -replace '[^0-9.]', '.'
        $seq = $seq.Trim('.')
    }
    return '{0}-{1}{2}' -f $digits, $kind, $(if ($seq) { '.' + $seq } else { '' })
}

# 包完整性检查：包名 / 包内 / 远程 tag 三方版本全等，且包内必须存在 lib 目录
function Test-PackageIntegrity {
    param(
        [string]$PackageName,
        [string]$TargetVersion,
        [string]$ExpectedVersion,
        [string]$ContentRoot
    )

    # kernel 版本可读性：包内读不出版本号视为包损坏（原 zip 预检并入此处）
    if (-not $TargetVersion) {
        Write-Line (Get-T 'NoKernelInPackage') 'Red'
        return $false
    }

    # 三方版本全等（无任何绕过路径）
    if ($TargetVersion) {
        $fileName = Split-Path -Leaf $PackageName
        $normalizedTarget = Format-CompareVersion $TargetVersion

        $nameVersion = Get-VersionFromPackageName -PackageName $PackageName
        if (-not $nameVersion) {
            Write-Line ((Get-T 'VersionMismatch') -f $fileName, $TargetVersion) 'Red'
            return $false
        }

        if ((Compare-AppVersion -Left $nameVersion -Right $normalizedTarget) -ne 0) {
            Write-Line ((Get-T 'VersionMismatch') -f $nameVersion, $TargetVersion) 'Red'
            return $false
        }

        if ($ExpectedVersion) {
            $normalizedExpected = Format-CompareVersion $ExpectedVersion
            if ($normalizedExpected -and (Compare-AppVersion -Left $normalizedExpected -Right $nameVersion) -ne 0) {
                Write-Line ((Get-T 'VersionMismatch') -f $nameVersion, $ExpectedVersion) 'Red'
                return $false
            }
        }
    }

    # 结构完整性：根目录必须有 kernel.ps1，且 lib 目录必须存在
    if (-not (Test-Path -LiteralPath (Join-Path $ContentRoot 'kernel.ps1') -PathType Leaf)) {
        Write-Line (Get-T 'PackageIncomplete') 'Red'
        return $false
    }
    if (-not (Test-Path -LiteralPath (Join-Path $ContentRoot 'lib') -PathType Container)) {
        Write-Line (Get-T 'PackageIncomplete') 'Red'
        return $false
    }

    return $true
}

# ---------- 读取本地版本号：从 kernel.ps1 里抓 $Script:AppVersion ----------

function Get-AppVersionFromFile {
    param([string]$ScriptPath)
    if (-not (Test-Path -LiteralPath $ScriptPath -PathType Leaf)) {
        return ''
    }
    try {
        $text = [System.IO.File]::ReadAllText($ScriptPath)
        return (Read-AppVersionFromText -Text $text)
    }
    catch {
    }
    return ''
}

function Get-LocalAppVersion {
    param([string]$ScriptPath)
    return (Get-AppVersionFromFile -ScriptPath $ScriptPath)
}

# ---------- 远程仓库 API 请求：显式构造 HttpWebRequest，5.1 与 7 行为一致 ----------

# 从异常里取 HTTP 状态码：兼容 5.1 把 WebException 包进 MethodInvocationException 的情况
function Get-HttpStatusCode {
    param($ErrorRecord)
    if ($null -eq $ErrorRecord) { return 0 }
    $exception = $ErrorRecord.Exception
    for ($i = 0; $i -lt 3 -and $null -ne $exception; $i++) {
        if ($exception -is [System.Net.WebException] -and $null -ne $exception.Response) {
            return [int]$exception.Response.StatusCode
        }
        $exception = $exception.InnerException
    }
    return 0
}

# 统一诊断查询失败：403/429 归为限流，并附上令牌与网络提示
function Write-QueryFailure {
    param($ErrorRecord, [switch]$IncludeNoTokenHint)
    $statusCode = Get-HttpStatusCode $ErrorRecord
    if ($statusCode -eq 403 -or $statusCode -eq 429) {
        Write-Line ((Get-T 'QueryFailed') + ': ' + (Get-T 'RateLimited')) 'Red'
        if ($IncludeNoTokenHint -and -not $env:GITHUB_TOKEN) {
            Write-Line (Get-T 'RateLimitNoToken') 'Yellow'
        }
        return
    }
    if ($statusCode -eq 0) {
        Write-Line ((Get-T 'QueryFailed') + ': ' + $ErrorRecord.Exception.Message) 'Red'
        Write-Line (Get-T 'CheckNetwork') 'Yellow'
        return
    }
    Write-Line ((Get-T 'QueryFailed') + ': HTTP ' + $statusCode + ' - ' + $ErrorRecord.Exception.Message) 'Red'
}

function Invoke-GitHubApi {
    param([string]$Uri)

    $request = [System.Net.HttpWebRequest]::Create($Uri)
    $request.Method = 'GET'
    $request.Accept = 'application/vnd.github+json'
    $request.UserAgent = 'PostEase-Updater'
    $request.Timeout = 30000
    $request.ReadWriteTimeout = 30000
    $request.Headers.Add('X-GitHub-Api-Version', '2022-11-28')
    if ($env:GITHUB_TOKEN) {
        $request.Headers.Add('Authorization', 'Bearer ' + $env:GITHUB_TOKEN)
    }

    $response = $null
    $reader = $null
    try {
        $response = $request.GetResponse()
        $stream = $response.GetResponseStream()
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
        $json = $reader.ReadToEnd()
        return ($json | ConvertFrom-Json)
    }
    catch {
        throw
    }
    finally {
        if ($reader) { $reader.Dispose() }
        if ($response) { $response.Close() }
    }
}

# ---------- 请求远程仓库 Release：按通道取最新版，正式版无 release 时回退到 tags ----------

# 把 API 的 release 对象转成内部统一结构
function ConvertTo-ReleaseInfo {
    param($Resp, [string]$Source)

    $assets = @()
    if ($Resp.assets) {
        foreach ($a in $Resp.assets) {
            $assets += [pscustomobject]@{
                Name    = $a.name
                SizeKb  = [Math]::Round([double]$a.size / 1KB, 1)
                Url     = $a.browser_download_url
            }
        }
    }
    return [pscustomobject]@{
        Source      = $Source
        TagName     = $Resp.tag_name
        Name        = $Resp.name
        PublishedAt = $Resp.published_at
        Url         = $Resp.html_url
        Body        = $Resp.body
        Prerelease  = [bool]$Resp.prerelease
        Assets      = $assets
    }
}

function Get-GitHubLatestRelease {
    param([string]$OwnerName, [string]$RepoName, [string]$Channel = 'stable')

    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    }
    catch {
    }
    $releaseUrl = '{0}/repos/{1}/{2}/releases/latest' -f $Script:GitHubApiBase, $OwnerName, $RepoName
    $listUrl = '{0}/repos/{1}/{2}/releases' -f $Script:GitHubApiBase, $OwnerName, $RepoName
    $tagUrl = '{0}/repos/{1}/{2}/tags' -f $Script:GitHubApiBase, $OwnerName, $RepoName

    if ($Channel -eq 'prerelease') {
        # 预发布通道：只接受标记为预发布（prerelease = true）且非草稿的 Release
        try {
            $list = Invoke-GitHubApi -Uri $listUrl
            foreach ($item in $list) {
                if ($item.draft) { continue }
                if (-not $item.prerelease) { continue }
                return (ConvertTo-ReleaseInfo $item 'release')
            }
            return $null
        }
        catch {
            $statusCode = Get-HttpStatusCode $_
            if ($statusCode -eq 403 -or $statusCode -eq 429) { throw }
            return $null
        }
    }

    try {
        $resp = Invoke-GitHubApi -Uri $releaseUrl
        return (ConvertTo-ReleaseInfo $resp 'release')
    }
    catch {
        $statusCode = Get-HttpStatusCode $_
        if ($statusCode -eq 404) {
            try {
                $tags = Invoke-GitHubApi -Uri $tagUrl
                if ($tags -and $tags.Count -gt 0) {
                    $latest = $tags[0]
                    return [pscustomobject]@{
                        Source      = 'tag'
                        TagName     = $latest.name
                        Name        = $latest.name
                        PublishedAt = $null
                        Url         = '{0}/{1}/{2}/releases/tag/{3}' -f $Script:GitHubWebBase, $OwnerName, $RepoName, $latest.name
                        Body        = ''
                        Prerelease  = $false
                        Assets      = @()
                    }
                }
                return $null
            }
            catch {
                # tags 也取不到时，只有 403/429 限流值得上报，其余（如空仓库 409）视为无版本
                $tagStatusCode = Get-HttpStatusCode $_
                if ($tagStatusCode -eq 403 -or $tagStatusCode -eq 429) { throw }
                return $null
            }
        }
        throw
    }
}

# ---------- 更新引擎：备份 / 解压 / 黑名单升级 ----------

# 枚举需要纳入备份的文件（相对于项目根）：根目录文件 + 除黑名单外所有目录内容
function Get-BackupFileList {
    $list = @()
    $root = $Script:RootDir

    Get-ChildItem -LiteralPath $root -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
        $list += $_.Name
    }

    Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction SilentlyContinue | ForEach-Object {
        if ($Script:BackupExcludeDirs -contains $_.Name) { continue }
        Get-ChildItem -LiteralPath $_.FullName -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
            $rel = $_.FullName.Substring($root.Length).TrimStart('\', '/')
            $list += $rel
        }
    }

    return $list
}

# 判断某个相对路径是否属于受保护区域（不得升级写入）
function Test-ProtectedRelativePath {
    param([string]$RelativePath)
    $parts = $RelativePath -split '[\\/]'
    foreach ($p in $parts) {
        if ($Script:ProtectedNames -contains $p) { return $true }
    }
    return $false
}

# 备份版本号规范化：去掉 v/V 前缀与 Alpha/Beta 等词头，仅保留数字与点
function Format-BackupVersion {
    param([string]$Version)
    if (-not $Version) { return 'unknown' }
    $m = [regex]::Match($Version, '(\d+(?:\.\d+)*)')
    if ($m.Success) { return $m.Groups[1].Value }
    $clean = ($Version.Trim() -replace '^[vV]', '') -replace '[\\/:*?"<>| ]', '_'
    if (-not $clean) { return 'unknown' }
    return $clean
}

# 全量快照备份：打包为 backup\PostEase_backup_v<版本>.zip（同版本已存在则替换）
function New-BackupArchive {
    param([string[]]$RelativePaths, [string]$Version)

    if (-not (Test-Path -LiteralPath $Script:BackupDir -PathType Container)) {
        New-Item -ItemType Directory -Path $Script:BackupDir -Force -ErrorAction Stop | Out-Null
    }

    $verText = Format-BackupVersion $Version
    $zipPath = Join-Path $Script:BackupDir ('PostEase_backup_v{0}.zip' -f $verText)
    if (Test-Path -LiteralPath $zipPath -PathType Leaf) {
        Remove-Item -LiteralPath $zipPath -Force -ErrorAction SilentlyContinue
    }

    $sources = @()
    if ($RelativePaths) {
        $sources = $RelativePaths
    }
    else {
        $sources = Get-BackupFileList
    }

    $existing = @()
    foreach ($rel in $sources) {
        $full = Join-Path $Script:RootDir $rel
        if (Test-Path -LiteralPath $full -PathType Leaf) { $existing += $rel }
    }

    if ($existing.Count -eq 0) {
        Write-Row (Get-T 'BackupTitle') (Get-T 'NothingToBackup') 'DarkGray'
        return $null
    }

    Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $archive = $null
    try {
        $archive = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($rel in $existing) {
            $full = Join-Path $Script:RootDir $rel
            $entryName = $rel -replace '[\\/]', '/'
            [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                $archive, $full, $entryName,
                [System.IO.Compression.CompressionLevel]::Optimal
            ) | Out-Null
        }
    }
    catch {
        if ($archive) { try { $archive.Dispose() } catch { } $archive = $null }
        Remove-Item -LiteralPath $zipPath -Force -ErrorAction SilentlyContinue
        Write-Line ((Get-T 'BackupFailed') -f $_.Exception.Message) 'Red'
        return $null
    }
    finally {
        if ($archive) { try { $archive.Dispose() } catch { } }
    }

    $sizeKb = [Math]::Round((Get-Item -LiteralPath $zipPath).Length / 1KB, 1)
    Write-Row (Get-T 'BackupTitle') ('{0} ({1}, {2} KB)' -f $zipPath, $existing.Count, $sizeKb) 'Green'
    Remove-OldBackups
    return $zipPath
}

# 只保留最近 N 份备份
function Remove-OldBackups {
    if (-not (Test-Path -LiteralPath $Script:BackupDir -PathType Container)) { return }
    $old = Get-ChildItem -LiteralPath $Script:BackupDir -Filter 'PostEase_backup_v*.zip' -File -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending |
        Select-Object -Skip $Script:BackupKeep
    foreach ($f in $old) {
        Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue
    }
}

# 列出 backup\ 下可用的备份包（按修改时间从新到旧）
function Get-BackupArchives {
    if (-not (Test-Path -LiteralPath $Script:BackupDir -PathType Container)) { return @() }
    return @(Get-ChildItem -LiteralPath $Script:BackupDir -Filter 'PostEase_backup_v*.zip' -File -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending)
}

# 收集备份包内的全部文件：不做保护名单/黑名单过滤，包内有什么就还原什么
function Get-RestoreFileList {
    param([string]$ContentRoot)
    $list = @()
    Get-ChildItem -LiteralPath $ContentRoot -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
        $rel = $_.FullName.Substring($ContentRoot.Length).TrimStart('\', '/')
        if ($rel) { $list += $rel }
    }
    return $list
}

# 还原备份：无视升级保护名单与备份黑名单，按包内结构全量写回
function Invoke-RestoreBackup {
    param([string]$BackupPath)

    Write-Host ''
    Write-Line (Get-T 'RestoreHint') 'Yellow'

    $expanded = Expand-UpdatePackage -ZipPath $BackupPath
    if (-not $expanded) { return $Script:ExitCode.RestoreFail }

    try {
        $fileList = Get-RestoreFileList -ContentRoot $expanded.ContentRoot
        if ($fileList.Count -eq 0) {
            Write-Line (Get-T 'PackageNotFound') 'Red'
            return $Script:ExitCode.NoSource
        }

        Write-Host ''
        Write-Line ((Get-T 'RestoreCount') -f $fileList.Count) 'White'
        foreach ($rel in $fileList) {
            Write-Line ('  - ' + $rel) 'Gray'
        }

        $failed = $false
        foreach ($rel in $fileList) {
            $src = Join-Path $expanded.ContentRoot $rel
            $dst = Join-Path $Script:RootDir $rel
            $dstDir = Split-Path -Parent $dst
            if ($dstDir -and -not (Test-Path -LiteralPath $dstDir -PathType Container)) {
                New-Item -ItemType Directory -Path $dstDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
            try {
                Copy-Item -LiteralPath $src -Destination $dst -Force -ErrorAction Stop
            }
            catch {
                Write-Line ((Get-T 'OverwriteFailed') -f $rel, $_.Exception.Message) 'Red'
                $failed = $true
            }
        }

        if ($failed) { return $Script:ExitCode.RestoreFail }
        return $Script:ExitCode.Restored
    }
    finally {
        if ($expanded -and (Test-Path -LiteralPath $expanded.TempRoot)) {
            Remove-Item -LiteralPath $expanded.TempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

# 交互式选择备份包并还原，返回更新器退出码
function Invoke-RestoreBackupMenu {
    $archives = Get-BackupArchives
    if ($archives.Count -eq 0) {
        Write-Host ''
        Write-Line (Get-T 'RestoreNoBackup') 'Yellow'
        Write-Line ((Get-T 'BackupDirTitle') + ': ' + $Script:BackupDir) 'DarkGray'
        return $Script:ExitCode.NoSource
    }

    $backupPath = $null
    if ($NonInteractive -or -not (Test-InteractiveConsole)) {
        $backupPath = $archives[0].FullName
        Write-Line ((Get-T 'AutoSelectBackup') + ': ' + $archives[0].Name) 'Gray'
    }
    else {
        $items = @()
        foreach ($a in $archives) {
            $sizeKb = [Math]::Round($a.Length / 1KB, 1)
            $items += ('{0}  ({1:yyyy-MM-dd HH:mm}, {2} KB)' -f $a.Name, $a.LastWriteTime, $sizeKb)
        }
        $items += (Get-T 'Cancel')

        $index = Show-ArrowMenu -Title (Get-T 'RestoreChoose') -Items $items -SelectedIndex 0
        if ($index -lt 0 -or $index -eq $archives.Count) {
            Write-Host ''
            Write-Line (Get-T 'Cancelled') 'Yellow'
            return $Script:ExitCode.Failed
        }
        $backupPath = $archives[$index].FullName
    }

    $result = Invoke-RestoreBackup -BackupPath $backupPath
    return $result
}

# 解压 zip 到临时目录（自动处理单层根目录包裹的情况）
# 修复 zip 条目名编码：部分压缩工具用 GBK 写入文件名，.NET 按 UTF-8 解码会得到乱码
function Get-LegacyEncoding {
    try {
        return [System.Text.Encoding]::GetEncoding(936)
    }
    catch {
        try {
            [System.Text.Encoding]::RegisterProvider([System.Text.CodePagesEncodingProvider]::Instance)
            return [System.Text.Encoding]::GetEncoding(936)
        }
        catch {
            return $null
        }
    }
}

function Repair-ZipEntryName {
    param([string]$Name)
    if ([string]::IsNullOrEmpty($Name)) { return $Name }
    if ($Name -match '[\u4E00-\u9FFF]') { return $Name }
    if ($Name -notmatch '[\u0080-\u00FF]') { return $Name }

    $gbk = Get-LegacyEncoding
    if ($null -eq $gbk) { return $Name }

    try {
        $fixed = $gbk.GetString([System.Text.Encoding]::UTF8.GetBytes($Name))
        if ([string]::IsNullOrEmpty($fixed)) { return $Name }
        if ($fixed.IndexOf([char]0xFFFD) -ge 0) { return $Name }
        if ($fixed -notmatch '[\u4E00-\u9FFF]') { return $Name }
        return $fixed
    }
    catch {
        return $Name
    }
}

# 按中央目录顺序读取 zip 内的原始文件名（不依赖 .NET 的条目名解码）
function Read-ZipEntryNames {
    param([string]$ZipPath)

    $names = New-Object System.Collections.Generic.List[string]
    $gbk = Get-LegacyEncoding
    $utf8 = [System.Text.UTF8Encoding]::new($false)

    $bytes = [System.IO.File]::ReadAllBytes($ZipPath)
    $len = $bytes.Length
    $eocd = -1
    for ($i = $len - 22; $i -ge 0 -and $i -ge $len - 22 - 65536; $i--) {
        if ($bytes[$i] -eq 0x50 -and $bytes[$i + 1] -eq 0x4B -and $bytes[$i + 2] -eq 0x05 -and $bytes[$i + 3] -eq 0x06) {
            $eocd = $i
            break
        }
    }
    if ($eocd -lt 0) { return $names }

    $entryCount = [System.BitConverter]::ToUInt16($bytes, $eocd + 10)
    $cdOffset = [System.BitConverter]::ToUInt32($bytes, $eocd + 16)
    $pos = [int]$cdOffset

    for ($n = 0; $n -lt $entryCount; $n++) {
        if ($pos + 46 -gt $len) { break }
        if ($bytes[$pos] -ne 0x50 -or $bytes[$pos + 1] -ne 0x4B -or $bytes[$pos + 2] -ne 0x01 -or $bytes[$pos + 3] -ne 0x02) { break }

        $flags = [System.BitConverter]::ToUInt16($bytes, $pos + 8)
        $nameLen = [System.BitConverter]::ToUInt16($bytes, $pos + 28)
        $extraLen = [System.BitConverter]::ToUInt16($bytes, $pos + 30)
        $commentLen = [System.BitConverter]::ToUInt16($bytes, $pos + 32)
        $nameStart = $pos + 46

        if ($nameStart + $nameLen -gt $len) { break }
        $nameBytes = New-Object byte[] $nameLen
        [System.Array]::Copy($bytes, $nameStart, $nameBytes, 0, $nameLen)

        $isUtf8Flag = ($flags -band 0x0800) -ne 0
        $hasNonAscii = $false
        foreach ($b in $nameBytes) {
            if ($b -gt 0x7F) { $hasNonAscii = $true; break }
        }

        if (-not $hasNonAscii) {
            $decoded = [System.Text.Encoding]::ASCII.GetString($nameBytes)
        }
        elseif ($isUtf8Flag) {
            $decoded = $utf8.GetString($nameBytes)
        }
        elseif ($null -ne $gbk) {
            $decoded = $gbk.GetString($nameBytes)
            if ($decoded.IndexOf([char]0xFFFD) -ge 0) {
                $decoded = $utf8.GetString($nameBytes)
            }
        }
        else {
            $decoded = $utf8.GetString($nameBytes)
        }

        $names.Add($decoded)
        $pos = $nameStart + $nameLen + $extraLen + $commentLen
    }

    return $names
}

function Expand-UpdatePackage {
    param([string]$ZipPath)

    if (-not (Test-Path -LiteralPath $ZipPath -PathType Leaf)) {
        Write-Line ((Get-T 'PackageNotFound') + ': ' + $ZipPath) 'Red'
        return $null
    }

    if (-not ('System.IO.Compression.ZipFile' -as [type])) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    }

    $tempDir = Join-Path ([System.IO.Path]::GetTempPath()) ('postease_update_' + [Guid]::NewGuid().ToString('N'))
    try {
        $rawNames = @(Read-ZipEntryNames $ZipPath)
        $archive = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
        try {
            $entryIndex = 0
            foreach ($entry in $archive.Entries) {
                $relName = $null
                if ($entryIndex -lt $rawNames.Count) {
                    $relName = $rawNames[$entryIndex]
                }
                if ([string]::IsNullOrEmpty($relName) -or $relName.IndexOf([char]0xFFFD) -ge 0) {
                    $relName = Repair-ZipEntryName $entry.FullName
                }
                $entryIndex++
                $relName = $relName -replace '[\\/]', [System.IO.Path]::DirectorySeparatorChar
                $relName = $relName.TrimStart([System.IO.Path]::DirectorySeparatorChar)
                if ([string]::IsNullOrWhiteSpace($relName)) { continue }
                if ($relName.IndexOf([char]0xFFFD) -ge 0) { continue }
                if ($relName -match '\.\.') { continue }

                $destPath = Join-Path $tempDir $relName
                if ([string]::IsNullOrEmpty($entry.Name)) {
                    if (-not (Test-Path -LiteralPath $destPath -PathType Container)) {
                        New-Item -ItemType Directory -Path $destPath -Force -ErrorAction Stop | Out-Null
                    }
                    continue
                }

                $destDir = Split-Path -Parent $destPath
                if ($destDir -and -not (Test-Path -LiteralPath $destDir -PathType Container)) {
                    New-Item -ItemType Directory -Path $destDir -Force -ErrorAction Stop | Out-Null
                }
                [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $destPath, $true)
            }
        }
        finally {
            $archive.Dispose()
        }
    }
    catch {
        Write-Line ((Get-T 'ExtractFailed') + ': ' + $_.Exception.Message) 'Red'
        if (Test-Path -LiteralPath $tempDir) { Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
        return $null
    }

    $inner = Get-ChildItem -LiteralPath $tempDir -Force
    if ($inner.Count -eq 1 -and $inner[0].PSIsContainer) {
        return [pscustomobject]@{ TempRoot = $tempDir; ContentRoot = $inner[0].FullName }
    }
    return [pscustomobject]@{ TempRoot = $tempDir; ContentRoot = $tempDir }
}

# 收集包内所有可升级文件的相对路径
function Get-PackageFileList {
    param([string]$ContentRoot)
    $list = @()
    Get-ChildItem -LiteralPath $ContentRoot -Recurse -File -Force | ForEach-Object {
        $rel = $_.FullName.Substring($ContentRoot.Length).TrimStart('\', '/')
        if (-not (Test-ProtectedRelativePath $rel)) { $list += $rel }
    }
    return $list
}

# 收集本地多余文件（本地有、包内没有），用于升级时与上游同步删除
# 与升级逻辑共用保护名单：受保护路径永不删除
function Get-ObsoleteLocalFileList {
    param(
        [string]$ContentRoot,
        [string[]]$PackageFiles
    )
    $packageSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($rel in $PackageFiles) { [void]$packageSet.Add(($rel -replace '[\\/]', '/')) }

    $list = @()
    $root = $Script:RootDir
    Get-ChildItem -LiteralPath $root -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object {
        $rel = $_.FullName.Substring($root.Length).TrimStart('\', '/')
        if (-not $rel) { return }
        if (Test-ProtectedRelativePath $rel) { return }
        $norm = $rel -replace '[\\/]', '/'
        if ($packageSet.Contains($norm)) { return }
        $list += $rel
    }
    return $list
}

# 从包内读取版本号：优先 kernel.ps1，其次任何含 AppVersion 的 .ps1
function Get-PackageVersion {
    param([string]$ContentRoot)
    $kernel = Get-ChildItem -LiteralPath $ContentRoot -Recurse -File -Filter 'kernel.ps1' -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($kernel) {
        $v = Get-AppVersionFromFile -ScriptPath $kernel.FullName
        if ($v) { return $v }
    }
    $anyPs = Get-ChildItem -LiteralPath $ContentRoot -Recurse -File -Filter '*.ps1' -ErrorAction SilentlyContinue
    foreach ($f in $anyPs) {
        $v = Get-AppVersionFromFile -ScriptPath $f.FullName
        if ($v) { return $v }
    }
    return ''
}

# 不落盘读取包内版本：直接从 zip 条目中读取第一个含 AppVersion 的 ps1
function Get-PackageVersionFromZip {
    param([string]$ZipPath)
    try {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $archive = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    }
    catch {
        return ''
    }
    try {
        $entries = @($archive.Entries | Where-Object { $_.Name -match '\.ps1$' })
        $entries = @($entries | Sort-Object { if ($_.Name -ieq 'kernel.ps1') { 0 } else { 1 } })
        foreach ($entry in $entries) {
            $version = Read-AppVersionFromText -Text (Read-ZipEntryText -Archive $archive -EntrySelector { param($a) $entry })
            if ($version) { return $version }
        }
    }
    catch {
        return ''
    }
    finally {
        $archive.Dispose()
    }
    return ''
}

# 执行升级：备份 -> 逐文件复制（保留受保护目录）-> 更新版本下限
function Install-Package {
    param(
        [string]$ContentRoot,
        [string]$TargetVersion,
        [string]$BackupVersion
    )

    $fileList = Get-PackageFileList -ContentRoot $ContentRoot

    Write-Host ''
    Write-Line ((Get-T 'OverwriteCount') -f $fileList.Count) 'White'
    foreach ($rel in $fileList) {
        Write-Line ('  - ' + $rel) 'Gray'
    }

    $deleteList = Get-ObsoleteLocalFileList -ContentRoot $ContentRoot -PackageFiles $fileList
    if ($deleteList.Count -gt 0) {
        Write-Host ''
        Write-Line ((Get-T 'DeleteCount') -f $deleteList.Count) 'White'
        foreach ($rel in $deleteList) {
            Write-Line ('  - ' + $rel) 'Gray'
        }
    }

    $onDiskVer = Get-LocalAppVersion -ScriptPath $Script:KernelFile
    $backupVer = if ($onDiskVer) { $onDiskVer } elseif ($BackupVersion) { $BackupVersion } else { $TargetVersion }
    $backupPaths = @($fileList) + @($deleteList)
    $zipPath = New-BackupArchive -RelativePaths $backupPaths -Version $backupVer
    if (-not $zipPath) {
        Write-Line (Get-T 'BackupAbort') 'Red'
        return $false
    }

    foreach ($rel in $fileList) {
        $src = Join-Path $ContentRoot $rel
        $dst = Join-Path $Script:RootDir $rel
        $dstDir = Split-Path -Parent $dst
        if (-not (Test-Path -LiteralPath $dstDir -PathType Container)) {
            New-Item -ItemType Directory -Path $dstDir -Force -ErrorAction SilentlyContinue | Out-Null
        }
        try {
            Copy-Item -LiteralPath $src -Destination $dst -Force -ErrorAction Stop
        }
        catch {
            Write-Line ((Get-T 'OverwriteFailed') -f $rel, $_.Exception.Message) 'Red'
            if ($zipPath) {
                Write-Line ((Get-T 'RestoreFromBackup') + ': ' + $zipPath) 'Yellow'
            }
            return $false
        }
    }

    foreach ($rel in $deleteList) {
        $dst = Join-Path $Script:RootDir $rel
        if (Test-Path -LiteralPath $dst -PathType Leaf) {
            Remove-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue
        }
    }

    if ($zipPath) {
        Write-Line ((Get-T 'BackedUpHint') + ': ' + $zipPath) 'DarkGray'
    }
    return $true
}

# 统一入口：校验收包 -> 防回滚 -> 升级
function Update-FromPackage {
    param(
        [string]$ZipPath,
        [string]$InstalledVersion,
        [string]$ExpectedVersion,
        [string]$PackageName
    )

    if (-not $PackageName) { $PackageName = Split-Path -Leaf $ZipPath }

    Write-Host ''

    Write-Row (Get-T 'Extracting') $ZipPath 'Gray'

    $expanded = Expand-UpdatePackage -ZipPath $ZipPath
    if (-not $expanded) { return $Script:ExitCode.Failed }

    try {
        $targetVersion = Get-PackageVersion -ContentRoot $expanded.ContentRoot
        if ($targetVersion) {
            Write-Row (Get-T 'PackageVersion') $targetVersion 'Gray'
        }
        else {
            Write-Row (Get-T 'PackageVersion') ('(' + (Get-T 'NotDetected') + ')') 'DarkGray'
        }

        if ($InstalledVersion -and $targetVersion) {
            $cmp = Compare-AppVersion -Left $InstalledVersion -Right $targetVersion
            if ($cmp -ge 0) {
                return $Script:ExitCode.UpToDate
            }
        }

        if (-not (Test-PackageIntegrity -PackageName $PackageName -TargetVersion $targetVersion -ExpectedVersion $ExpectedVersion -ContentRoot $expanded.ContentRoot)) {
            return $Script:ExitCode.Blocked
        }

        if (Install-Package -ContentRoot $expanded.ContentRoot -TargetVersion $targetVersion -BackupVersion $InstalledVersion) {
            if (Test-Path -LiteralPath $Script:UpdateDir -PathType Container) {
                Get-ChildItem -LiteralPath $Script:UpdateDir -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.Extension -ne '.txt' } |
                    Remove-Item -Force -ErrorAction SilentlyContinue
            }
            return $Script:ExitCode.Success
        }
        return $Script:ExitCode.Failed
    }
    catch {
        Write-Line ((Get-T 'UpdateError') -f $_.Exception.Message) 'Red'
        return $Script:ExitCode.Failed
    }
    finally {
        if ($expanded -and (Test-Path -LiteralPath $expanded.TempRoot)) {
            Remove-Item -LiteralPath $expanded.TempRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

# 在线更新：下载 Release 资产中的 zip / ps1
function Invoke-OnlineUpdate {
    param(
        [string]$InstalledVersion,
        [string]$Channel = 'stable',
        [switch]$ConfirmBeforeInstall
    )

    Write-Host ''
    Write-ProgressLine ((Get-T 'CheckingUpdate') + ' ...') 'Gray'

    $release = $null
    try {
        $release = Get-GitHubLatestRelease -OwnerName $Owner -RepoName $Repo -Channel $Channel
        Complete-ProgressLine '' 'DarkGray'
    }
    catch {
        Complete-ProgressLine '' 'Red'
        Write-QueryFailure $_
        return $Script:ExitCode.Failed
    }

    if (-not $release) {
        Write-Line (Get-T 'NoRelease') 'Yellow'
        return $Script:ExitCode.NoSource
    }

    if ($InstalledVersion) {
        $cmp = Compare-AppVersion -Left $InstalledVersion -Right $release.TagName
        if ($cmp -eq 0) {
            return $Script:ExitCode.UpToDate
        }
        if ($cmp -gt 0) {
            $baseline = Get-ProgressFloor -InstalledVersion $InstalledVersion
            Write-Line ('  ' + ((Get-T 'RejectedDowngrade') -f $release.TagName, $baseline)) 'Red'
            return $Script:ExitCode.Blocked
        }
    }

    $asset = $null
    if ($release.Assets -and $release.Assets.Count -gt 0) {
        $asset = $release.Assets | Where-Object { $_.Name -match $Script:PackageNamePattern } | Select-Object -First 1
    }

    if (-not $asset) {
        Write-Line (Get-T 'OnlineNoAsset') 'Yellow'
        return $Script:ExitCode.NoSource
    }

    # 下载前防回滚预检：以 Release tag 为准，低于或等于本地版本则不下载
    if ($InstalledVersion) {
        $tagVersion = Format-CompareVersion $release.TagName
        if ($tagVersion) {
            $cmp = Compare-AppVersion -Left $InstalledVersion -Right $tagVersion
            if ($cmp -eq 0) {
                return $Script:ExitCode.UpToDate
            }
            if ($cmp -gt 0) {
                $baseline = Get-ProgressFloor -InstalledVersion $InstalledVersion
                Write-Line (((Get-T 'RejectedDowngrade') -f $tagVersion, $baseline)) 'Red'
                return $Script:ExitCode.Blocked
            }
        }
    }

    # 被原地清除的进度行残留一个空行，回退一行光标让确认菜单前只保留一个空行（与其他菜单一致）
    try {
        $row = [Console]::CursorTop
        if ($row -ge 1) {
            [Console]::SetCursorPosition(0, $row - 1)
        }
    }
    catch {
    }

    if ($ConfirmBeforeInstall) {
        $confirm = Read-UpdateConfirmChoice -Release $release -Channel $Channel
        if ($confirm -ne 0) {
            return $Script:ExitCode.Skipped
        }
    }

    Write-Host ''
    Write-Row (Get-T 'Downloading') ('{0} ({1} KB)' -f $asset.Name, $asset.SizeKb) 'Gray'

    $tempZip = Join-Path ([System.IO.Path]::GetTempPath()) ('postease_dl_' + $asset.Name)
    try {
        $request = [System.Net.HttpWebRequest]::Create($asset.Url)
        $request.UserAgent = 'PostEase-Updater'
        $request.Timeout = 60000
        if ($env:GITHUB_TOKEN) {
            $request.Headers.Add('Authorization', 'Bearer ' + $env:GITHUB_TOKEN)
        }
        $response = $request.GetResponse()
        try {
            $inStream = $response.GetResponseStream()
            $outStream = [System.IO.File]::Create($tempZip)
            try {
                $inStream.CopyTo($outStream)
            }
            finally {
                $outStream.Dispose()
                $inStream.Dispose()
            }
        }
        finally {
            $response.Close()
        }
    }
    catch {
        Write-Line ((Get-T 'DownloadFailed') + ': ' + $_.Exception.Message) 'Red'
        if (Test-Path -LiteralPath $tempZip) { Remove-Item -LiteralPath $tempZip -Force -ErrorAction SilentlyContinue }
        return $Script:ExitCode.Failed
    }

    try {
        return (Update-FromPackage -ZipPath $tempZip -InstalledVersion $InstalledVersion -ExpectedVersion $release.TagName -PackageName $asset.Name)
    }
    finally {
        if (Test-Path -LiteralPath $tempZip) { Remove-Item -LiteralPath $tempZip -Force -ErrorAction SilentlyContinue }
    }
}

# 扫描 update\ 目录下的离线包：文件名规范 PostEase_v<版本>.zip
function Get-LocalPackages {
    if (-not (Test-Path -LiteralPath $Script:UpdateDir -PathType Container)) { return @() }

    $list = @()
    Get-ChildItem -LiteralPath $Script:UpdateDir -Filter '*.zip' -File -ErrorAction SilentlyContinue | ForEach-Object {
        $name = $_.Name
        $m = [regex]::Match($name, $Script:PackageNamePattern, 'IgnoreCase')
        $rawVersion = ''
        $normalized = ''
        if ($m.Success) {
            $rawVersion = Get-VersionFromPackageName -PackageName $name
            $normalized = $m.Value
        }
        $list += [pscustomobject]@{
            Path            = $_.FullName
            Name            = $name
            Version         = $rawVersion
            VersionNormalized = $normalized
            SizeKb          = [Math]::Round($_.Length / 1KB, 1)
            VersionKey      = $(if ($rawVersion) { Format-CompareVersion $rawVersion } else { '' })
            IsValid         = [bool]$m.Success
        }
    }
    return $list
}

# 确保 update\ 目录存在（首次使用本地更新时自动创建）
function Initialize-UpdateDir {
    if (Test-Path -LiteralPath $Script:UpdateDir -PathType Container) { return }
    try {
        New-Item -ItemType Directory -Path $Script:UpdateDir -Force -ErrorAction Stop | Out-Null
        Write-Host ''
        Write-Line ((Get-T 'CreateDir') + ': ' + $Script:UpdateDir) 'DarkGray'
    }
    catch {
        Write-Line ((Get-T 'CreateDirFailed') + ': ' + $_.Exception.Message) 'Red'
    }
}

# 本地更新：扫描 update\ 目录中的规范命名离线包
function Invoke-LocalUpdate {
    param([string]$InstalledVersion, [string]$GivenPath, [switch]$ConfirmBeforeInstall)

    $zipPath = $GivenPath

    if (-not $zipPath) {
        Initialize-UpdateDir

        $packages = Get-LocalPackages
        $packages = @($packages | Where-Object { $_.IsValid })

        if ($packages.Count -eq 0) {
            Write-Host ''
            Write-Line (Get-T 'NoValidPackage') 'Yellow'
            Write-Line ((Get-T 'DirPromptTitle') + ': ' + $Script:UpdateDir) 'DarkGray'
            return $Script:ExitCode.NoSource
        }

        $sorted = @($packages)
        if ($sorted.Count -gt 1) {
            $sorted = @($sorted | Sort-Object -Property @{ Expression = { [string]$_.VersionKey } } -Descending)
        }
        $packages = @($sorted)

        if ($NonInteractive) {
            $zipPath = $packages[0].Path
            Write-Line ((Get-T 'AutoSelectPackage') + ': ' + $packages[0].Name) 'Gray'
        }
        else {
            Write-Host ''
            Write-Line ((Get-T 'FoundPackages') -f $packages.Count) 'White'
            $items = @()
            foreach ($p in $packages) {
                $items += ('{0}  (v{1}, {2} KB)' -f $p.Name, $p.Version, $p.SizeKb)
            }
            $items += (Get-T 'Cancel')

            $index = Show-ArrowMenu -Items $items -SelectedIndex 0

            if ($index -lt 0 -or $index -eq $packages.Count) {
                Write-Host ''
                Write-Line (Get-T 'Cancelled') 'Yellow'
                return $Script:ExitCode.Failed
            }

            $zipPath = $packages[$index].Path
        }
    }

    if (-not $zipPath) {
        Write-Host ''
        Write-Line (Get-T 'Cancelled') 'Yellow'
        return $Script:ExitCode.Failed
    }
    if (-not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        Write-Line ((Get-T 'PackageNotFound') + ': ' + $zipPath) 'Red'
        return $Script:ExitCode.Failed
    }

    if ($InstalledVersion) {
        $peekVersion = Get-PackageVersionFromZip -ZipPath $zipPath
        if ($peekVersion) {
            $cmp = Compare-AppVersion -Left $InstalledVersion -Right $peekVersion
            if ($cmp -eq 0) {
                return $Script:ExitCode.UpToDate
            }
            if ($cmp -gt 0) {
                $baseline = Get-ProgressFloor -InstalledVersion $InstalledVersion
                Write-Line (((Get-T 'RejectedDowngrade') -f $peekVersion, $baseline)) 'Red'
                return $Script:ExitCode.Blocked
            }
        }
    }

    if ($ConfirmBeforeInstall) {
        $confirm = Read-UpdateConfirmChoice
        if ($confirm -ne 0) {
            return $Script:ExitCode.Skipped
        }
    }

    return (Update-FromPackage -ZipPath $zipPath -InstalledVersion $InstalledVersion)
}

# ---------- 主流程 ----------

function Invoke-Updater {
    param([string]$Channel = 'stable')

    if (-not $CurrentVersion) {
        $CurrentVersion = Get-LocalAppVersion -ScriptPath $Script:KernelFile
    }

    Write-ProgressLine ((Get-T 'CheckingUpdate') + ' ...') 'Gray'

    $release = $null
    try {
        $release = Get-GitHubLatestRelease -OwnerName $Owner -RepoName $Repo -Channel $Channel
        Complete-ProgressLine '' 'DarkGray'
    }
    catch {
        Complete-ProgressLine '' 'Red'
        Write-QueryFailure $_ -IncludeNoTokenHint
        return $Script:ExitCode.Failed
    }

    if (-not $release) {
        Write-Host ''
        Write-Line (Get-T 'NoRelease') 'Yellow'
        return $Script:ExitCode.NoSource
    }

    $latestVersion = $release.TagName

    Write-Host ''
    Write-Row (Get-T 'LatestVersion') $latestVersion 'Green'
    Show-ReleaseDetails -Release $release -Channel $Channel

    $cmp = 0
    if ($CurrentVersion) {
        $cmp = Compare-AppVersion -Left $CurrentVersion -Right $latestVersion
        if ($cmp -lt 0) {
            Write-Row (Get-T 'StatusLabel') (Get-T 'StatusUpdate') 'Yellow'
        }
        else {
            Write-Row (Get-T 'StatusLabel') (Get-T 'StatusUpToDate') 'Green'
        }
    }

    if ($CheckAssets -and $release.Assets.Count -gt 0) {
        Write-Host ''
        Write-Line (Get-T 'AssetsTitle') 'White'
        foreach ($a in $release.Assets) {
            Write-Line ('  - {0} ({1} KB)' -f $a.Name, $a.SizeKb) 'Gray'
            Write-Line ('    ' + $a.Url) 'DarkGray'
        }
    }
    elseif ($CheckAssets) {
        Write-Host ''
        Write-Line (Get-T 'AssetsEmpty') 'DarkGray'
    }

    return $Script:ExitCode.Success
}

# ---------- 模式分发 ----------

function Resolve-InstalledVersion {
    if ($CurrentVersion) { return $CurrentVersion }
    return (Get-LocalAppVersion -ScriptPath $Script:KernelFile)
}

function Write-Rule {
    param([string]$Char = '-', [int]$Length = 64)
    if ($Script:LegacyConsole -and -not [Console]::IsOutputRedirected) {
        try {
            $Length = [Math]::Min($Length, [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 1))
        }
        catch {
        }
    }
    Write-Host ([string]::new($Char, $Length)) -ForegroundColor DarkGray
}

function Show-VersionHeader {
    param([string]$InstalledVersion)
    $ruleLength = 64
    if ($Script:LegacyConsole -or [Console]::IsOutputRedirected) {
        $ruleLength = [Math]::Min($Script:WindowWidth, 64)
    }
    else {
        try {
            $ruleLength = [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 3
            $ruleLength = [Math]::Min($ruleLength, 64)
        }
        catch {
            $ruleLength = [Math]::Min($Script:WindowWidth, 64)
        }
    }
    $ruleLength = [Math]::Max(1, $ruleLength)
    Write-Rule '=' $ruleLength
    Write-Host ('  ' + (Get-T 'Title')) -ForegroundColor Cyan
    Write-Host ('  ' + ((Get-T 'Copyright') -f (Get-Date).Year)) -ForegroundColor DarkGray
    if ($InstalledVersion) {
        Write-Row (Get-T 'LocalVersion') $InstalledVersion 'Gray'
    }
    else {
        Write-Row (Get-T 'LocalVersion') ('(' + (Get-T 'NotDetected') + ')') 'DarkGray'
    }
    Write-Rule '=' $ruleLength
}

function Read-MenuChoice {
    $items = @(
        (Get-T 'MenuOnline'),
        (Get-T 'MenuLocal'),
        (Get-T 'MenuRestore'),
        (Get-T 'MenuExit')
    )
    return (Show-ArrowMenu -Title (Get-T 'MenuTitle') -Items $items -SelectedIndex 0)
}

function Read-ChannelChoice {
    $items = @(
        (Get-T 'MenuOnlineStable'),
        (Get-T 'MenuOnlinePre')
    )
    return (Show-ArrowMenu -Title (Get-T 'ChannelTitle') -Items $items -SelectedIndex 0 -HintKey 'ChannelHint')
}

# 更新日志子窗口进程句柄：启动后需等待其关闭，期间父窗口保持不可操作
$Script:ReleaseLogProcess = $null

# 阻塞父窗口：更新日志子窗口关闭前，父进程既不继续渲染菜单也不读取键盘，保证父窗口暂时不可操作
function Wait-ReleaseLogWindow {
    $proc = $script:ReleaseLogProcess
    $script:ReleaseLogProcess = $null
    if ($null -eq $proc) { return }
    try {
        $proc.WaitForInputIdle(500) | Out-Null
    }
    catch {
    }
    while ($true) {
        try {
            $proc.Refresh()
            if ($proc.HasExited) { break }
        }
        catch {
            break
        }
        Start-Sleep -Milliseconds 100
    }
    try { $proc.Dispose() } catch { }
}

# 在新命令行窗口中查看更新日志：头部信息（分隔线/版本/通道/来源等）带颜色内嵌到子进程脚本，正文写临时文件（UTF-8 BOM），以 EncodedCommand 启动避免引号转义问题
function Show-ReleaseLogWindow {
    param($Release, [string]$Channel = 'stable', [string]$Version = '')
    if ($null -eq $Release -or [string]::IsNullOrWhiteSpace([string]$Release.Body)) { return }
    $logPath = Join-Path ([System.IO.Path]::GetTempPath()) ('PostEase_ReleaseLog_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.txt')
    [System.IO.File]::WriteAllText($logPath, [string]$Release.Body, [System.Text.UTF8Encoding]::new($true))
    $rule = [string]::new('=', 64)
    $headerLines = @(
        ('D|' + $rule),
        ('G|  ' + (Get-T 'LatestVersion') + ': ' + $Version),
        ('D|  ' + (Get-T 'ChannelTitleShort') + ': ' + (Get-T ($(if ($Channel -eq 'prerelease') { 'MenuOnlinePre' } else { 'MenuOnlineStable' })))),
        ('D|  ' + (Get-T 'Source') + ': ' + $Release.Source)
    )
    if ($Release.Prerelease) {
        $headerLines += ('M|  ' + (Get-T 'StatusLabel') + ': ' + (Get-T 'PreTag'))
    }
    if ($Release.Name) {
        $headerLines += ('D|  ' + (Get-T 'ReleaseTitle') + ': ' + $Release.Name)
    }
    if ($Release.PublishedAt) {
        $headerLines += ('D|  ' + (Get-T 'PublishedAt') + ': ' + $Release.PublishedAt)
    }
    $headerLines += ('D|  ' + (Get-T 'Page') + ': ' + $Release.Url)
    $headerLines += 'W|'
    $headerLines += ('W|  ' + (Get-T 'NotesTitle'))
    $headerB64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes(($headerLines -join "`n")))
    $escTitle = (Get-T 'NotesTitle').Replace("'", "''")
    $escPath = $logPath.Replace("'", "''")
    $escWait = (Get-T 'PressAnyKey').Replace("'", "''")
    $child = @'
$Host.UI.RawUI.WindowTitle = '{0}'
try {{ [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 }} catch {{ }}
$colorMap = @{{ D = 'DarkGray'; G = 'Green'; M = 'Magenta'; W = 'White'; S = 'Gray' }}
$hdr = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{3}')) -split "`n"
foreach ($l in $hdr) {{
    $p = $l.IndexOf('|')
    if ($p -gt 0 -and $colorMap.ContainsKey($l.Substring(0, $p))) {{
        Write-Host $l.Substring($p + 1) -ForegroundColor $colorMap[$l.Substring(0, $p)]
    }}
    else {{
        Write-Host $l
    }}
}}
Get-Content -LiteralPath '{1}' -Encoding UTF8 | ForEach-Object {{ Write-Host ('  ' + $_) -ForegroundColor Gray }}
Write-Host ('=' * 64) -ForegroundColor DarkGray
Write-Host ''
Write-Host ('  ' + '{2}') -ForegroundColor DarkGray
try {{ [void][Console]::ReadKey($true) }} catch {{ }}
Remove-Item -LiteralPath '{1}' -Force -ErrorAction SilentlyContinue
'@
    $child = $child -f $escTitle, $escPath, $escWait, $headerB64
    $encoded = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($child))
    $psExe = $null
    try {
        $psExe = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    }
    catch {
    }
    if (-not $psExe) { $psExe = 'powershell.exe' }
    try {
        $script:ReleaseLogProcess = Start-Process -FilePath $psExe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $encoded) -PassThru
        Wait-ReleaseLogWindow
    }
    catch {
        # 新窗口打不开时就地显示日志，保证功能可用
        Write-Host ''
        foreach ($l in $headerLines) {
            $p = $l.IndexOf('|')
            Write-Host $l.Substring($p + 1)
        }
        Write-Host ''
        foreach ($line in ([string]$Release.Body -split "`r?`n")) {
            Write-Line ('  ' + $line) 'Gray'
        }
        Write-Rule '=' 64
        Write-Host ''
        Write-Line (Get-T 'PressAnyKey') 'DarkGray'
        try { [void][Console]::ReadKey($true) } catch { }
        Remove-Item -LiteralPath $logPath -Force -ErrorAction SilentlyContinue
    }
}

function Read-UpdateConfirmChoice {
    param($Release = $null, [string]$Channel = 'stable')
    $items = @(
        (Get-T 'ConfirmUpdateYes'),
        (Get-T 'ConfirmUpdateNo')
    )
    $hasLog = ($null -ne $Release -and -not [string]::IsNullOrWhiteSpace([string]$Release.Body))
    if ($hasLog) {
        $items += (Get-T 'ConfirmUpdateLog')
    }
    while ($true) {
        # 记录菜单绘制前的光标位置：查看日志返回后需要整块擦除旧菜单再重新询问，否则会在下方叠加出重复询问
        $beforeTop = 0
        try { $beforeTop = [Console]::CursorTop } catch { $beforeTop = 0 }
        $confirm = (Show-ArrowMenu -Title (Get-T 'ConfirmUpdateTitle') -Items $items -SelectedIndex 0)
        if ($hasLog -and $confirm -eq 2) {
            Show-ReleaseLogWindow -Release $Release -Channel $Channel -Version $Release.TagName
            # 菜单占用的区域：空行 + 标题 + 空行 + 选项 + 空行 + 提示，全部原地清空后光标回到起始行重绘
            try {
                $width = [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 1)
                $lastRow = $beforeTop + 5 + $items.Count
                for ($row = $beforeTop; $row -le $lastRow; $row++) {
                    [Console]::SetCursorPosition(0, $row)
                    Write-Host (' ' * $width) -NoNewline
                }
                [Console]::SetCursorPosition(0, $beforeTop)
            }
            catch {
            }
            continue
        }
        return $confirm
    }
}

function Test-ResultNeedsExit {
    param([int]$Result)
    $c = $Script:ExitCode
    return (@($c.Success, $c.Failed, $c.Blocked, $c.Restored, $c.RestoreFail) -contains $Result)
}

function Invoke-Interactive {
    if ($NonInteractive) {
        return (Invoke-Updater -Channel $Channel)
    }

    Set-UpdaterTitle
    Reset-ConsoleWindowFrame

    if (-not (Show-LanguageMenu)) {
        return $Script:ExitCode.Success
    }
    Set-UpdaterTitle

    while ($true) {
        if (Test-InteractiveConsole) {
            Reset-ConsoleWindowFrame
            Clear-ScreenSafely
        }
        $installed = Resolve-InstalledVersion
        Show-VersionHeader -InstalledVersion $installed

        $index = Read-MenuChoice
        switch ($index) {
            0 {
                $channelIndex = Read-ChannelChoice
                if ($channelIndex -lt 0) {
                    if (Test-InteractiveConsole) {
                        Reset-ConsoleWindowFrame
                        Clear-ScreenSafely
                    }
                    continue
                }
                $channel = if ($channelIndex -eq 1) { 'prerelease' } else { 'stable' }
                $result = Invoke-OnlineUpdate -InstalledVersion $installed -Channel $channel -ConfirmBeforeInstall
                Show-FinalHint -Result $result -Kind 'online'
                if (Test-ResultNeedsExit -Result $result) {
                    Wait-BeforeClose
                    return $result
                }
                Wait-BeforeReturn
            }
            1 {
                $result = Invoke-LocalUpdate -InstalledVersion $installed -GivenPath $PackagePath -ConfirmBeforeInstall
                Show-FinalHint -Result $result -Kind 'local'
                if (Test-ResultNeedsExit -Result $result) {
                    Wait-BeforeClose
                    return $result
                }
                Wait-BeforeReturn
            }
            2 {
                $result = Invoke-RestoreBackupMenu
                Show-FinalHint -Result $result -Kind 'restore'
                if (Test-ResultNeedsExit -Result $result) {
                    Wait-BeforeClose
                    return $result
                }
                Wait-BeforeReturn
            }
            3 {
                return $Script:ExitCode.Success
            }
            default {
                return $Script:ExitCode.Success
            }
        }
    }
}

function Wait-BeforeReturn {
    if (-not (Test-InteractiveConsole)) { return }
    Write-Line (Get-T 'PressToReturn') 'DarkGray'
    try { [Console]::CursorVisible = $true } catch { }
    try { [void][Console]::ReadKey($true) } catch { }
}

function Wait-BeforeClose {
    if (-not (Test-InteractiveConsole)) { return }
    Write-Line (Get-T 'PressAnyKey') 'DarkGray'
    try { [Console]::CursorVisible = $true } catch { }
    try { [void][Console]::ReadKey($true) } catch { }
}

function Show-FinalHint {
    param([int]$Result, [string]$Kind)
    $c = $Script:ExitCode
    Write-Host ''
    if ($Result -eq $c.Success) { Write-Line (Get-T 'FinalDone') 'Green' }
    elseif ($Result -eq $c.Failed) { Write-Line (Get-T 'FinalFailedHint') 'Yellow' }
    elseif ($Result -eq $c.NoSource) { Write-Line (Get-T 'FinalNoSource') 'Yellow' }
    elseif ($Result -eq $c.Blocked) { Write-Line (Get-T 'FinalBlockedHint') 'Yellow' }
    elseif ($Result -eq $c.Restored) { Write-Line (Get-T 'RestoreDone') 'Green' }
    elseif ($Result -eq $c.RestoreFail) { Write-Line (Get-T 'RestoreFailed') 'Red' }
    elseif ($Result -eq $c.UpToDate) { Write-Line (Get-T 'StatusUpToDate') 'Green' }
    elseif ($Result -eq $c.Skipped) { Write-Line (Get-T 'UpdateSkipped') 'Yellow' }
}

# 顶层入口：错误写日志式提示后返回退出码
try {
    Disable-ConsoleQuickEdit
    Set-LegacyConsoleCompat
    $installed = Resolve-InstalledVersion
    if ($Mode -ne 'interactive') { Reset-ConsoleWindowFrame }
    switch ($Mode) {
        'check' {
            Set-UpdaterTitle
            Show-VersionHeader -InstalledVersion $installed
            exit (Invoke-Updater -Channel $Channel)
        }
        'online' {
            Set-UpdaterTitle
            Show-VersionHeader -InstalledVersion $installed
            $r = Invoke-OnlineUpdate -InstalledVersion $installed -Channel $Channel -ConfirmBeforeInstall
            Show-FinalHint -Result $r -Kind 'online'
            exit $r
        }
        'local' {
            Set-UpdaterTitle
            Show-VersionHeader -InstalledVersion $installed
            $r = Invoke-LocalUpdate -InstalledVersion $installed -GivenPath $PackagePath -ConfirmBeforeInstall
            Show-FinalHint -Result $r -Kind 'local'
            exit $r
        }
        'restore' {
            Set-UpdaterTitle
            Show-VersionHeader -InstalledVersion $installed
            $r = Invoke-RestoreBackupMenu
            Show-FinalHint -Result $r -Kind 'restore'
            exit $r
        }
        default {
            exit (Invoke-Interactive)
        }
    }
}
catch {
    Write-Host ''
    Write-Line ((Get-T 'UpdaterError') + ': ' + $_.Exception.Message) 'Red'
    exit $Script:ExitCode.Blocked
}