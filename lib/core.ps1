# PostEase - core: dirs/log/console/keyhook/send primitives
# ---------- 目录与日志路径：由脚本位置推导；report 存日志，result 存导出 ----------
if ([string]::IsNullOrWhiteSpace($Script:RootDir)) {
    $Script:RootDir = $PSScriptRoot
    if ([string]::IsNullOrWhiteSpace($Script:RootDir)) { $Script:RootDir = (Get-Location).Path }
}
$Script:ReportDir = Join-Path $Script:RootDir 'report'
$Script:LogPath = Join-Path $Script:ReportDir 'execution_log.log'
$Script:LogReady = $false              # 日志就绪标志，未就绪时 Write-Log 自动跳过

# 按当前语言取文案；未选语言返回空串，键不存在返回 $null
function Get-T {
    param([string]$Key)
    if ($null -eq $Script:UiLang) { return '' }
    return $Script:Strings[$Script:UiLang][$Key]
}

# 取当前 PowerShell 可执行文件路径（进程优先，失败按 PSHOME 猜测）
function Get-PowerShellExecutable {
    try {
        $process = Get-Process -Id $PID -ErrorAction Stop
        if ($process.Path) { return $process.Path }
    }
    catch {
    }
    try {
        $name = 'pwsh.exe'
        if ($PSVersionTable.PSEdition -eq 'Desktop') { $name = 'powershell.exe' }
        $candidate = Join-Path $PSHOME $name
        if (Test-Path -LiteralPath $candidate) { return $candidate }
    }
    catch {
    }
    return '(unknown)'
}

function Format-LogValue {
    param($Value)
    if ($null -eq $Value) { return '(null)' }
    $text = [string]$Value
    if ($text -eq '') { return '(empty)' }
    return $text
}

# 追加一行时间戳日志；不可写时静默停用，不影响主流程
function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')

    if (-not $Script:LogReady) { return }
    try {
        $stamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff')
        $line = '[{0}] [{1}] {2}' -f $stamp, $Level.PadRight(5), $Message
        Add-Content -LiteralPath $Script:LogPath -Value $line -Encoding UTF8 -ErrorAction Stop
    }
    catch {
        $Script:LogReady = $false
    }
}

# 错误日志：额外记录异常类型、内部异常、HResult、行号与堆栈
function Write-LogError {
    param([string]$Message, $ErrorRecord)

    Write-Log $Message 'ERROR'
    if ($null -eq $ErrorRecord) { return }
    try {
        $exception = $ErrorRecord.Exception
        $typeName = $exception.GetType().FullName
        Write-Log ('  ExceptionType: {0}' -f $typeName) 'ERROR'
        Write-Log ('  ExceptionMessage: {0}' -f (Format-LogValue $exception.Message)) 'ERROR'
        if ($null -ne $exception.InnerException) {
            Write-Log ('  InnerException: {0}' -f (Format-LogValue $exception.InnerException.Message)) 'ERROR'
        }
        if ($null -ne $exception.HResult) {
            Write-Log ('  HResult: 0x{0:X8}' -f $exception.HResult) 'ERROR'
        }
        $line = 0
        $invocation = $ErrorRecord.InvocationInfo
        if ($null -ne $invocation) {
            $line = $invocation.ScriptLineNumber
            Write-Log ('  Location: line {0}' -f $line) 'ERROR'
            Write-Log ('  Statement: {0}' -f (Format-LogValue $invocation.Line.Trim())) 'ERROR'
        }
        $position = $ErrorRecord.ScriptStackTrace
        if ($position) {
            Write-Log ('  StackTrace: {0}' -f ($position -replace "`r?`n", ' | ')) 'ERROR'
        }
    }
    catch {
    }
}

# 初始化日志：清空旧日志重建，并写入运行环境快照
function Initialize-Log {
    $Script:LogReady = $false
    try {
        if (-not (Test-Path -LiteralPath $Script:ReportDir -PathType Container)) {
            New-Item -ItemType Directory -Path $Script:ReportDir -Force -ErrorAction Stop | Out-Null
        }
        if (Test-Path -LiteralPath $Script:LogPath -PathType Leaf) {
            Remove-Item -LiteralPath $Script:LogPath -Force -ErrorAction Stop
        }
        $Script:LogReady = $true
    }
    catch {
        $Script:LogReady = $false
        return
    }

    Write-Log ('========== Session start ==========')
    Write-Log ('Version: {0}' -f $Script:AppVersion)
    Write-Log ('Report directory: {0}' -f $Script:ReportDir)
    Write-Log ('Log file: {0}' -f $Script:LogPath)
    Write-Log ('Process ID: {0}' -f $PID)
    Write-Log ('PowerShell: {0} ({1})' -f $PSVersionTable.PSVersion, $PSVersionTable.PSEdition)
    Write-Log ('PowerShell executable: {0}' -f (Get-PowerShellExecutable))
    Write-Log ('OS: {0}' -f [System.Environment]::OSVersion.VersionString)
    Write-Log ('Script root: {0}' -f (Format-LogValue $Script:RootDir))
    Write-Log ('Current directory: {0}' -f (Get-Location).Path)
    Write-Log ('Computer: {0} / User: {1}' -f $env:COMPUTERNAME, $env:USERNAME)
    Write-Log ('Parameters: Lang={0}, SourceFile={1}, DispatchedFile={2}, TrackingColumn={3}, DispatchFile={4}, Interval={5}, NoPause={6}' -f (Format-LogValue $Lang), (Format-LogValue $SourceFile), (Format-LogValue $DispatchedFile), (Format-LogValue $TrackingColumn), (Format-LogValue $DispatchFile), (Format-LogValue $Interval), $NoPause)
    Write-Log ('Console interactive: {0}, input redirected: {1}, output redirected: {2}' -f (Test-InteractiveConsole), [Console]::IsInputRedirected, [Console]::IsOutputRedirected)
    Write-Log ('Console encoding: {0}' -f [Console]::OutputEncoding.WebName)
}

function Write-Rule {
    param([string]$Char = '-', [int]$Length = 64)
    Write-Host ([string]::new($Char, $Length)) -ForegroundColor DarkGray
}

# 清洗字符串：0xA0/全角空格转普通空格并去首尾空白
function Get-CleanString {
    param($Value)
    if ($null -eq $Value) { return '' }
    $text = [string]$Value
    $text = $text.Replace([string][char]0xA0, ' ')
    $text = $text.Replace([string][char]0x3000, ' ')
    return $text.Trim()
}

function Write-Line {
    param([string]$Text = '', [ConsoleColor]$Color = [ConsoleColor]::Gray)
    Write-Host $Text -ForegroundColor $Color
}

# 读一行输入：重定向时走标准输入，否则 Read-Host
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

# 设置控制台标题：文案随界面语言切换
$Script:LastConsoleTitle = $null
function Set-ConsoleWindowTitle {
    if ([Console]::IsOutputRedirected) { return }
    $title = (Get-T 'WindowTitle') -f $Script:AppVersion
    try {
        $Host.UI.RawUI.WindowTitle = $title
    }
    catch {
        try { [Console]::Title = $title }
        catch { Write-Log ('Failed to set the console window title: {0}' -f $_.Exception.Message) 'WARN'; return }
    }
    # 标题未变化时不重复记录，避免日志刷屏
    if ($Host.UI.RawUI.WindowTitle -ne $Script:LastConsoleTitle) {
        $Script:LastConsoleTitle = $title
        Write-Log ('Console title: {0}' -f $title)
    }
}

# 设置控制台图标：内嵌 C# 调 Win32，把 icon\32x32.ico 应用到标题栏与任务栏
function Set-ConsoleWindowIcon {
    if ([Console]::IsOutputRedirected) { return }
    $iconPath = Join-Path (Join-Path $Script:RootDir 'icon') '32x32.ico'
    if (-not (Test-Path -LiteralPath $iconPath)) {
        Write-Log ('Console icon skipped: icon file not found: {0}' -f $iconPath) 'WARN'
        return
    }
    try {
        if (-not ('ChinaPostWindowIcon' -as [type])) {
            $src = @(
                'using System;',
                'using System.Runtime.InteropServices;',
                'public static class ChinaPostWindowIcon {',
                '    private const int GWL_HWNDPARENT = -8;',
                '    private const int WM_SETICON = 0x0080;',
                '    private const int ICON_SMALL = 0;',
                '    private const int ICON_BIG = 1;',
                '    [DllImport("kernel32.dll")] private static extern IntPtr GetConsoleWindow();',
                '    [DllImport("user32.dll", SetLastError = true)] private static extern IntPtr GetWindowLongPtr(IntPtr hWnd, int nIndex);',
                '    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr LoadImage(IntPtr hInst, string name, uint type, int cx, int cy, uint flags);',
                '    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);',
                '    public static bool Apply(string path) {',
                '        IntPtr hWnd = GetConsoleWindow();',
                '        if (hWnd == IntPtr.Zero) { return false; }',
                '        IntPtr root = GetWindowLongPtr(hWnd, GWL_HWNDPARENT);',
                '        if (root != IntPtr.Zero) { hWnd = root; }',
                '        IntPtr hIcon = LoadImage(IntPtr.Zero, path, 1, 0, 0, 0x00000010);',
                '        if (hIcon == IntPtr.Zero) { return false; }',
                '        SendMessage(hWnd, WM_SETICON, (IntPtr)ICON_BIG, hIcon);',
                '        SendMessage(hWnd, WM_SETICON, (IntPtr)ICON_SMALL, hIcon);',
                '        return true;',
                '    }',
                '}'
            ) -join "`n"
            Add-Type -TypeDefinition $src
        }
        # 向上找真正的顶层窗口（Windows Terminal/conhost 包裹情形）
        $applied = [ChinaPostWindowIcon]::Apply($iconPath)
        if (-not $applied) {
            Write-Log 'Console icon could not be applied to the console window' 'WARN'
        }
    }
    catch {
        Write-Log ('Failed to set the console window icon: {0}' -f $_.Exception.Message) 'WARN'
    }
}

# 编译控制台窗口辅助类型（置顶 + 焦点归还共用），只编译一次
function Initialize-ConsoleWindowHelper {
    if ('ChinaPostWindowHelper' -as [type]) { return $true }
    try {
        $src = @(
            'using System;',
            'using System.Runtime.InteropServices;',
            'public static class ChinaPostWindowHelper {',
            '    private const int GWL_HWNDPARENT = -8;',
            '    [DllImport("kernel32.dll")] private static extern IntPtr GetConsoleWindow();',
            '    [DllImport("kernel32.dll")] private static extern IntPtr GetStdHandle(int nStdHandle);',
            '    [DllImport("kernel32.dll")] private static extern bool GetConsoleMode(IntPtr hConsoleHandle, out int lpMode);',
            '    [DllImport("kernel32.dll")] private static extern bool SetConsoleMode(IntPtr hConsoleHandle, int dwMode);',
            '    [DllImport("user32.dll", SetLastError = true)] private static extern IntPtr GetWindowLongPtr(IntPtr hWnd, int nIndex);',
            '    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);',
            '    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);',
            '    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);',
            '    [DllImport("user32.dll")] private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);',
            '    public static IntPtr Host() {',
            '        IntPtr hWnd = GetConsoleWindow();',
            '        if (hWnd == IntPtr.Zero) { return IntPtr.Zero; }',
            '        IntPtr root = GetWindowLongPtr(hWnd, GWL_HWNDPARENT);',
            '        return root == IntPtr.Zero ? hWnd : root;',
            '    }',
            '    public static bool PinToTop() {',
            '        IntPtr hWnd = Host();',
            '        if (hWnd == IntPtr.Zero) { return false; }',
            '        return SetWindowPos(hWnd, new IntPtr(-1), 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010);',
            '    }',
            '    public static bool RestoreFocus() {',
            '        IntPtr hWnd = Host();',
            '        if (hWnd == IntPtr.Zero) { return false; }',
            '        ShowWindow(hWnd, 9);',
            '        // 先敲一下 Alt，绕过 Windows 对非前台进程调用 SetForegroundWindow 的限制',
            '        keybd_event(0x12, 0, 0, UIntPtr.Zero);',
            '        bool ok = SetForegroundWindow(hWnd);',
            '        keybd_event(0x12, 0, 2, UIntPtr.Zero);',
            '        return ok;',
            '    }',
            '    public static bool DisableQuickEdit() {',
            '        IntPtr h = GetStdHandle(-10);',
            '        if (h == IntPtr.Zero || h == (IntPtr)(-1)) { return false; }',
            '        int mode;',
            '        if (!GetConsoleMode(h, out mode)) { return false; }',
            '        // ENABLE_QUICK_EDIT_MODE=0x0040, ENABLE_EXTENDED_FLAGS=0x0080',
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
        Write-Log ('Failed to compile the console window helper: {0}' -f $_.Exception.Message) 'WARN'
        return $false
    }
}

# 置顶控制台窗口（内嵌 C# 调 Win32 SetWindowPos），避免配发时被网页遮挡抢焦点
function Set-ConsoleWindowTopMost {
    if (-not $Script:PinToTop) { return }
    if ([Console]::IsOutputRedirected) { return }
    if (-not (Initialize-ConsoleWindowHelper)) { return }
    try {
        [void][ChinaPostWindowHelper]::PinToTop()
    }
    catch {
        Write-Log ('Failed to pin the console window on top: {0}' -f $_.Exception.Message) 'WARN'
    }
}

# 按设置调整启动时的控制台窗口大小（0 表示不改；失败仅警告不中断）
function Set-ConsoleWindowSize {
    if ([Console]::IsOutputRedirected) { return }
    $w = [int]$Script:WindowWidth
    $h = [int]$Script:WindowHeight
    if ($w -le 0 -and $h -le 0) { return }
    try {
        # 先保证屏幕缓冲区不小于目标窗口，否则 SetWindowSize 会抛异常
        if ($w -gt 0 -and [Console]::BufferWidth -lt $w) { [Console]::BufferWidth = $w }
        if ($h -gt 0 -and [Console]::BufferHeight -lt $h) { [Console]::BufferHeight = $h }
        $curW = [Console]::WindowWidth
        $curH = [Console]::WindowHeight
        $newW = if ($w -gt 0) { $w } else { $curW }
        $newH = if ($h -gt 0) { $h } else { $curH }
        if ($newW -ne $curW -or $newH -ne $curH) {
            [Console]::SetWindowSize($newW, $newH)
        }
        # 缓冲区宽度收回与窗口一致，避免底部出现横向滚动条（缓冲区比可视区宽时才出现）
        if ([Console]::BufferWidth -gt $newW) { [Console]::BufferWidth = $newW }
    }
    catch {
        # Windows Terminal 等宿主可能不支持程序化调整，忽略即可
        Write-Log ('Failed to resize the console window: {0}' -f $_.Exception.Message) 'WARN'
    }
}

# 关闭控制台快速编辑模式（QuickEdit），避免误点窗口时进入"选择"状态、暂停输出
function Disable-ConsoleQuickEdit {
    if ([Console]::IsOutputRedirected) { return }
    if (-not (Initialize-ConsoleWindowHelper)) { return }
    try {
        if (-not [ChinaPostWindowHelper]::DisableQuickEdit()) {
            Write-Log 'Failed to disable console QuickEdit mode' 'WARN'
        }
    }
    catch {
        Write-Log ('Failed to disable console QuickEdit mode: {0}' -f $_.Exception.Message) 'WARN'
    }
}

$Script:LegacyConsoleCompatDone = $false
# 修复 Windows 7 控制台编码不兼容问题：UTF-8（65001）回退为 GBK（936）
function Set-LegacyConsoleCompat {
    if ([Console]::IsOutputRedirected) { return }
    if ($Script:LegacyConsoleCompatDone) { return }
    $v = [Environment]::OSVersion.Version
    if ($v.Major -ge 10) { return }   # Win10 / Win11 only; Win7/Win8/Win8.1 fall back to GBK (0x1F also occurs on Win8.x)
    $Script:LegacyConsoleCompatDone = $true
    try {
        if ([Console]::OutputEncoding.CodePage -eq 65001) {
            [Console]::OutputEncoding = [System.Text.Encoding]::GetEncoding(936)
            Write-Log 'Legacy console: UTF-8 (65001) switched to GBK (936)'
        }
    }
    catch {
        Write-Log ('Legacy console: failed to switch UTF-8 (65001) to GBK (936): {0}' -f $_.Exception.Message) 'WARN'
    }
    if (Initialize-ConsoleWindowHelper) {
        try {
            if ([ChinaPostWindowHelper]::SetTruetypeFont('新宋体', 16)) {
                Write-Log 'Legacy console: TrueType font NSimSun applied'
            }
            else {
                Write-Log 'Legacy console: TrueType font not applied (SetCurrentConsoleFontEx failed)' 'WARN'
            }
        }
        catch {
            Write-Log ('Legacy console: failed to set TrueType font: {0}' -f $_.Exception.Message) 'WARN'
        }
    }
}


# 文件对话框关闭后把焦点还给控制台，免去手动点击回命令行
function Restore-ConsoleFocus {
    if ([Console]::IsOutputRedirected) { return }
    if (-not (Initialize-ConsoleWindowHelper)) { return }
    try {
        [void][ChinaPostWindowHelper]::RestoreFocus()
    }
    catch {
        Write-Log ('Failed to restore the console focus: {0}' -f $_.Exception.Message) 'WARN'
    }
}

# 检测是否交互式控制台；非交互时菜单与按键暂停退化为文本输入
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

# 等待按任意键（非交互时仅提示即返回）
function Wait-AnyKey {
    $hint = "`n  " + (Get-T 'PressAnyKeyToContinue')
    if (-not (Test-InteractiveConsole)) {
        Write-Line $hint 'DarkGray'
        return
    }
    Write-Line $hint 'DarkGray'
    # 先清掉上层流程残留的缓冲按键，避免残留 Esc/Enter 把"按任意键继续"跳过
    Clear-BufferedKeys
    try {
        [void][Console]::ReadKey($true)
    }
    catch {
        [void](Read-InputLine)
    }
}

# 等待按 Enter 进入下一页（非交互时仅提示即返回）
function Wait-EnterKey {
    $hint = "`n  " + (Get-T 'PressEnterToContinue')
    if (-not (Test-InteractiveConsole)) {
        Write-Line $hint 'DarkGray'
        return
    }
    Write-Line $hint 'DarkGray'
    Clear-BufferedKeys
    try {
        while ($true) {
            $key = [Console]::ReadKey($true)
            if ($key.Key -eq [ConsoleKey]::Enter) { break }
        }
    }
    catch {
        [void](Read-InputLine)
    }
}

# 键盘监听运行时状态
$Script:KeyMap = @{}
$Script:KeyState = @{}
$Script:KeyMonitorReady = $false       # 钩子是否安装成功（启动时安装并常驻）
$Script:KeyIntercept = $false          # 按键抢占中：空格/Esc 不传给前台窗口
$Script:SpacePressed = $false          # 本次检测到空格（暂停/继续）
$Script:EscapePressed = $false         # 本次检测到 Esc（中止）

# 安装全局低级键盘钩子（WH_KEYBOARD_LL，独立线程泵消息）：焦点在网页上也能捕获空格/Esc
# 程序启动时安装并常驻，所有业务模块共用
function Initialize-KeyMonitor {
    if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) { return $true }

    if (-not ('System.Collections.Concurrent.ConcurrentQueue[int]' -as [type])) {
        Add-Type -AssemblyName System.Collections
    }

    if (-not ('ChinaPostGlobalKeyHook' -as [type])) {
        $source = @'
using System;
using System.Collections.Concurrent;
using System.Runtime.InteropServices;

public static class ChinaPostGlobalKeyHook
{
    private const int WH_KEYBOARD_LL = 13;
    private const int WM_KEYDOWN = 0x0100;
    private const int WM_SYSKEYDOWN = 0x0104;
    private const int WM_QUIT = 0x0012;

    private const int VK_SPACE = 0x20;
    private const int VK_EscAPE = 0x1B;

    [StructLayout(LayoutKind.Sequential)]
    private struct KBDLLHOOKSTRUCT
    {
        public uint vkCode;
        public uint scanCode;
        public uint flags;
        public uint time;
        public IntPtr dwExtraInfo;
    }

    private delegate int LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool UnhookWindowsHookEx(IntPtr hhk);

    [DllImport("user32.dll")]
    private static extern int CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GetModuleHandle(string lpModuleName);

    [DllImport("user32.dll")]
    private static extern int GetMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax);

    [DllImport("user32.dll")]
    private static extern bool TranslateMessage(ref MSG lpMsg);

    [DllImport("user32.dll")]
    private static extern IntPtr DispatchMessage(ref MSG lpMsg);

    [DllImport("user32.dll")]
    private static extern bool PostThreadMessage(uint idThread, uint msg, IntPtr wParam, IntPtr lParam);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [StructLayout(LayoutKind.Sequential)]
    private struct MSG
    {
        public IntPtr hwnd;
        public uint message;
        public IntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public int ptX;
        public int ptY;
        public uint lPrivate;
    }

    private static readonly ConcurrentQueue<int> pressedKeys = new ConcurrentQueue<int>();
    private static LowLevelKeyboardProc hookProc;
    private static IntPtr hookId = IntPtr.Zero;
    private static uint hookThreadId = 0;

    // 抢占标志：业务逻辑开始运行后置 true，此时空格 / Esc 不再传给前台窗口，
    // 避免空格被输入到网页的输入框、Esc 被网页当成它自己的取消操作
    private static volatile bool interceptEnabled = false;

    // 转发标志：交互菜单运行期间置 true，钩子只旁观入队、仍让按键继续传递，
    // 保证 Console.ReadKey 与钩子队列不会因为抢占而互相吞掉同一个按键
    private static volatile bool forwardEnabled = false;

    public static bool IsActive { get { return hookId != IntPtr.Zero; } }

    public static bool InterceptEnabled
    {
        get { return interceptEnabled; }
        set { interceptEnabled = value; }
    }

    public static bool ForwardEnabled
    {
        get { return forwardEnabled; }
        set { forwardEnabled = value; }
    }

    private static int HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
    {
        if (nCode >= 0)
        {
            int message = (int)wParam;
            if ((message == WM_KEYDOWN || message == WM_SYSKEYDOWN) && !forwardEnabled)
            {
                KBDLLHOOKSTRUCT data = (KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(KBDLLHOOKSTRUCT));
                int vk = (int)data.vkCode;
                if (vk == VK_SPACE || vk == VK_EscAPE)
                {
                    pressedKeys.Enqueue(vk);
                    if (interceptEnabled)
                    {
                        return 1;
                    }
                }
            }
        }
        return CallNextHookEx(hookId, nCode, wParam, lParam);
    }

    public static bool Start()
    {
        if (hookId != IntPtr.Zero) { return true; }

        hookProc = new LowLevelKeyboardProc(HookCallback);
        System.Threading.Thread thread = new System.Threading.Thread(PumpMessages);
        thread.IsBackground = true;
        thread.Start();

        for (int i = 0; i < 100; i++)
        {
            if (hookId != IntPtr.Zero) { return true; }
            System.Threading.Thread.Sleep(10);
        }
        return false;
    }

    private static void PumpMessages()
    {
        hookThreadId = GetCurrentThreadId();
        IntPtr moduleHandle = GetModuleHandle(null);
        hookId = SetWindowsHookEx(WH_KEYBOARD_LL, hookProc, moduleHandle, 0);
        if (hookId == IntPtr.Zero) { return; }

        MSG msg;
        while (GetMessage(out msg, IntPtr.Zero, 0, 0) != 0)
        {
            TranslateMessage(ref msg);
            DispatchMessage(ref msg);
        }
        UnhookWindowsHookEx(hookId);
        hookId = IntPtr.Zero;
    }

    public static void Stop()
    {
        if (hookThreadId != 0)
        {
            PostThreadMessage(hookThreadId, WM_QUIT, IntPtr.Zero, IntPtr.Zero);
        }
        if (hookId != IntPtr.Zero)
        {
            UnhookWindowsHookEx(hookId);
            hookId = IntPtr.Zero;
        }
        hookThreadId = 0;
    }

    public static void DrainQueue()
    {
        int vk;
        while (pressedKeys.TryDequeue(out vk)) { }
    }

    public static void Reset()
    {
        interceptEnabled = false;
        forwardEnabled = false;
        DrainQueue();
    }

    public static bool TryTake(out int vk)
    {
        return pressedKeys.TryDequeue(out vk);
    }
}
'@
        Add-Type -TypeDefinition $source -Language CSharp -ErrorAction Stop
    }

    $Script:KeyMap = @{
        Space  = 0x20
        Escape = 0x1B
    }

    try {
        if (-not [ChinaPostGlobalKeyHook]::Start()) {
            Write-Log 'Global keyboard hook could not be installed' 'WARN'
            $Script:KeyMonitorReady = $false
            return $false
        }
    }
    catch {
        Write-Log ('Failed to start the global keyboard hook: {0}' -f $_.Exception.Message) 'WARN'
        $Script:KeyMonitorReady = $false
        return $false
    }

    [ChinaPostGlobalKeyHook]::DrainQueue()
    $Script:KeyMonitorReady = $true
    Write-Log 'Global keyboard hook installed (Space / Escape monitored system-wide)'
    return $true
}

# 卸载全局键盘钩子并重置就绪标志
function Stop-KeyMonitor {
    if ($null -eq $Script:KeyMonitorReady -or -not $Script:KeyMonitorReady) { return }
    try {
        [ChinaPostGlobalKeyHook]::Stop()
        Write-Log 'Global keyboard hook removed'
    }
    catch {
        Write-Log ('Failed to remove the global keyboard hook: {0}' -f $_.Exception.Message) 'WARN'
    }
    $Script:KeyMonitorReady = $false
}

# 开启按键抢占（清残留按键）；流程结束须配对调用 Exit-KeyIntercept
function Enter-KeyIntercept {
    Reset-KeyFlags
    if ($null -eq $Script:KeyMonitorReady -or -not $Script:KeyMonitorReady) { return $false }
    try {
        [ChinaPostGlobalKeyHook]::InterceptEnabled = $true
        $Script:KeyIntercept = $true
        return $true
    }
    catch {
        return $false
    }
}

# 结束按键抢占：恢复按键传递并丢弃堆积按键
function Exit-KeyIntercept {
    if ($null -eq $Script:KeyMonitorReady -or -not $Script:KeyMonitorReady) { return }
    if ($null -eq $Script:KeyIntercept -or -not $Script:KeyIntercept) { return }
    try {
        [ChinaPostGlobalKeyHook]::Reset()
    }
    catch {
    }
    $Script:KeyIntercept = $false
}

# 暂停监听：菜单期间钩子只旁观不吞键，否则菜单里的 Esc 会被吃掉（"按 Esc 没反应"）
function Suspend-KeyCapture {
    if ($null -eq $Script:KeyMonitorReady -or -not $Script:KeyMonitorReady) { return }
    try {
        [ChinaPostGlobalKeyHook]::ForwardEnabled = $true
        [ChinaPostGlobalKeyHook]::DrainQueue()
    }
    catch {
    }
}

# 暂停全局按键抢占（Console ReadKey 类交互专用）：关闭 Intercept 并让钩子把按键转回控制台
# 返回调用方原本的 Intercept 状态，供 Resume-KeyIntercept 精确还原
function Suspend-KeyIntercept {
    $wasIntercepted = $false
    if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) {
        try {
            $wasIntercepted = [ChinaPostGlobalKeyHook]::InterceptEnabled
            [ChinaPostGlobalKeyHook]::InterceptEnabled = $false
            Suspend-KeyCapture
        }
        catch {
        }
    }
    return $wasIntercepted
}

# 恢复按键抢占：无条件 Resume，否则 ForwardEnabled 残留 true，配发期间空格/Esc 不再入队（"按了没反应"）
# Intercept 只在调用方原本开启时才打开，避免把本应关闭的状态误打开
function Resume-KeyIntercept {
    param([bool]$WasIntercepted = $true)

    if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) {
        try {
            [ChinaPostGlobalKeyHook]::DrainQueue()
            if ($WasIntercepted) {
                [ChinaPostGlobalKeyHook]::InterceptEnabled = $true
            }
            Resume-KeyCapture
        }
        catch {
        }
    }
}

# 恢复全局按键监听
function Resume-KeyCapture {
    if ($null -eq $Script:KeyMonitorReady -or -not $Script:KeyMonitorReady) { return }
    try {
        [ChinaPostGlobalKeyHook]::ForwardEnabled = $false
        [ChinaPostGlobalKeyHook]::DrainQueue()
    }
    catch {
    }
}

# 从钩子队列取按键，更新 SpacePressed / EscapePressed 标志
function Get-KeyDownFlags {
    if ($null -eq $Script:KeyMonitorReady -or -not $Script:KeyMonitorReady) { return }
    try {
        $vk = 0
        while ([ChinaPostGlobalKeyHook]::TryTake([ref]$vk)) {
            if ($vk -eq 0x20) { $Script:SpacePressed = $true }
            elseif ($vk -eq 0x1B) { $Script:EscapePressed = $true }
        }
    }
    catch {
    }
}

# 清空控制台输入缓冲：菜单/确认用 [Console]::ReadKey 读物理按键，缓冲里的残留按键会被下一级菜单当成指令
function Clear-BufferedKeys {
    try {
        while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) }
    }
    catch {
    }
}

# 清空按键标志与钩子队列，避免残留按键误触发；Enter-KeyIntercept 内部会调用
function Reset-KeyFlags {
    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) {
        try { [ChinaPostGlobalKeyHook]::DrainQueue() } catch { }
    }
    # 同时清空控制台输入缓冲：缓冲里残留的 Esc 会被主菜单当成"退出程序"
    Clear-BufferedKeys
}

# 等 Esc 物理松开并清缓冲：Esc 按住时系统会持续产生重复按键，清完立刻返回仍会漏进后续菜单；连续 QuietMs 无新 Esc 才算干净
function Wait-EscReleased {
    param([int]$QuietMs = 300)

    $quietStart = $null
    $deadline = (Get-Date).AddSeconds(3)
    while ((Get-Date) -lt $deadline) {
        $sawEsc = $false
        try {
            while ([Console]::KeyAvailable) {
                $k = [Console]::ReadKey($true)
                if ($k.Key -eq [ConsoleKey]::Escape) { $sawEsc = $true }
            }
        }
        catch {
        }
        if ($sawEsc) {
            $quietStart = $null
            $Script:EscapePressed = $false
        }
        else {
            if ($null -eq $quietStart) { $quietStart = Get-Date }
            elseif (((Get-Date) - $quietStart).TotalMilliseconds -ge $QuietMs) { break }
        }
        Start-Sleep -Milliseconds 25
    }
    Reset-KeyFlags
}

# 配发运行时状态
$Script:DispatchAborted = $false       # 配发是否已被中止
$Script:WshShell = $null               # WScript.Shell 实例，用于 SendKeys

function Wait-DispatchInterval {
    param(
        [double]$Seconds,
        [switch]$AllowAnyExit
    )

    $deadline = (Get-Date).AddMilliseconds([Math]::Round($Seconds * 1000))
    while ($true) {
        try { Get-KeyDownFlags } catch { }
        if ($Script:EscapePressed) {
            $Script:EscapePressed = $false
            $Script:DispatchAborted = $true
            return
        }
        if ($Script:SpacePressed) {
            $Script:SpacePressed = $false
            return
        }
        if ((Get-Date) -ge $deadline) { return }
        $remain = ($deadline - (Get-Date)).TotalMilliseconds
        Start-Sleep -Milliseconds ([Math]::Min(50, [Math]::Max(10, [int]$remain)))
    }
}

# 写入剪贴板：优先 Set-Clipboard，失败退回 WinForms
function Set-SystemClipboard {
    param([string]$Text)
    try {
        Set-Clipboard -Value $Text -ErrorAction Stop
        return $true
    }
    catch {
    }
    try {
        Add-Type -AssemblyName System.Windows.Forms
        [System.Windows.Forms.Clipboard]::SetText($Text)
        return $true
    }
    catch {
        Write-Log ('Failed to set clipboard: {0}' -f $_.Exception.Message) 'ERROR'
        return $false
    }
}

# 通过 WScript.Shell 向前台窗口发模拟按键（延迟创建并缓存实例）
function Send-KeysToTarget {
    param([string]$Keys)

    try {
        if ($null -eq $Script:WshShell -or -not $Script:WshShell) {
            $Script:WshShell = New-Object -ComObject WScript.Shell
        }
        $Script:WshShell.SendKeys($Keys, $true)
        return $true
    }
    catch {
        Write-Log ('SendKeys failed: {0}' -f $_.Exception.Message) 'ERROR'
        return $false
    }
}

# 粘贴一个邮件号并提交：剪贴板 ->（可先全选）-> Ctrl+V -> Enter，步骤间留小延时
function Paste-TrackingNumber {
    param([string]$Value, [switch]$SelectFirst)

    if (-not (Set-SystemClipboard -Text $Value)) { return $false }
    Start-Sleep -Milliseconds 60
    if ($SelectFirst) {
        if (-not (Send-KeysToTarget -Keys '^a')) { return $false }
        Start-Sleep -Milliseconds 40
    }
    if (-not (Send-KeysToTarget -Keys '^v')) { return $false }
    Start-Sleep -Milliseconds 150
    return (Send-KeysToTarget -Keys '{ENTER}')
}

# 中止时把未配发条目导出为 result 下 CSV
function Export-DispatchRemaining {
    param([object[]]$Items, [string]$SourcePath)

    try {
        $resultDir = Join-Path $Script:RootDir 'result'
        if (-not (Test-Path -LiteralPath $resultDir -PathType Container)) {
            New-Item -ItemType Directory -Path $resultDir -Force | Out-Null
            Write-Log ('Result directory created: {0}' -f $resultDir)
        }

        $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
        $outFile = Join-Path $resultDir ("DispatchRemaining_$stamp.csv")

        $lines = New-Object System.Collections.ArrayList
        [void]$lines.Add(('"{0}","{1}","{2}","{3}"' -f (Get-T 'CsvHeaderIndex'), (Get-T 'CsvHeaderTracking'), (Get-T 'CsvHeaderSourceRow'), (Get-T 'CsvHeaderFile')))
        $i = 0
        foreach ($item in $Items) {
            $i++
            [void]$lines.Add(('{0},"=""{1}""",{2},"{3}"' -f $i, $item.Tracking, $item.Row, (Split-Path -Leaf $SourcePath)))
        }
        # UTF-8 必须 带 BOM，否则 Excel 按 ANSI 解码导致中文乱码
        [System.IO.File]::WriteAllLines($outFile, $lines, [System.Text.UTF8Encoding]::new($true))
        Write-Log ('Remaining dispatch items exported: {0} ({1} rows)' -f $outFile, $Items.Count)
        return $outFile
    }
    catch {
        Write-LogError 'Failed to export the remaining dispatch items' $_
        return $null
    }
}