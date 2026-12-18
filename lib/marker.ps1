# PostEase - mail marker assist
# ========== 标识邮件辅助（假指针）：WinForms 画假指针轮流飞到目标模拟点击；坐标逐个点击采集（限 20 秒），Esc 返回主页 ==========

# Win32 封装（鼠标移动/点击、光标位置、窗口标题），供假指针模块使用
function Initialize-PointerNative {
    if ('ChinaPostMarkerNative' -as [type]) { return }

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $source = @'
using System;
using System.Runtime.InteropServices;

public static class ChinaPostMarkerNative
{
    [StructLayout(LayoutKind.Sequential)]
    public struct POINT { public int X; public int Y; }

    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool GetCursorPos(out POINT point);

    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool SetCursorPos(int x, int y);

    [DllImport("user32.dll", SetLastError = true)]
    public static extern void mouse_event(uint flags, int dx, int dy, uint data, IntPtr extraInfo);

    [DllImport("user32.dll", SetLastError = true)]
    public static extern IntPtr WindowFromPoint(POINT point);

    [DllImport("user32.dll", SetLastError = true)]
    public static extern IntPtr GetAncestor(IntPtr hWnd, uint flags);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern int GetWindowTextLengthW(IntPtr hWnd);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern int GetWindowTextW(IntPtr hWnd, System.Text.StringBuilder text, int maxCount);

    [DllImport("user32.dll")]
    public static extern short GetAsyncKeyState(int vKey);

    public const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
    public const uint MOUSEEVENTF_LEFTUP = 0x0004;

    public static POINT Cursor()
    {
        POINT point;
        GetCursorPos(out point);
        return point;
    }

    public static void LeftClick()
    {
        mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, IntPtr.Zero);
        mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, IntPtr.Zero);
    }

    public static bool LeftButtonDown()
    {
        return (GetAsyncKeyState(0x01) & 0x8000) != 0;
    }

    public static string TitleAt(int x, int y)
    {
        POINT point;
        point.X = x;
        point.Y = y;
        IntPtr hWnd = WindowFromPoint(point);
        if (hWnd == IntPtr.Zero) { return ""; }
        IntPtr root = GetAncestor(hWnd, 2);
        if (root == IntPtr.Zero) { root = hWnd; }
        int length = GetWindowTextLengthW(root);
        if (length <= 0) { return ""; }
        System.Text.StringBuilder text = new System.Text.StringBuilder(length + 1);
        GetWindowTextW(root, text, text.Capacity);
        return text.ToString();
    }

    [DllImport("kernel32.dll")]
    public static extern IntPtr GetConsoleWindow();

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder text, int maxCount);

    public static bool IsConsoleAt(int x, int y, string expectedTitle)
    {
        POINT point;
        point.X = x;
        point.Y = y;
        IntPtr hWnd = WindowFromPoint(point);
        if (hWnd == IntPtr.Zero) { return false; }
        IntPtr root = GetAncestor(hWnd, 2);
        if (root == IntPtr.Zero) { root = hWnd; }
        IntPtr console = GetConsoleWindow();
        if (console != IntPtr.Zero && root == console) { return true; }
        // Windows Terminal 下 GetConsoleWindow 返回的是隐藏的伪控制台窗口，
        // 屏幕上点到的可见窗口属于 WindowsTerminal.exe，需按窗口类名识别后再比对标题
        System.Text.StringBuilder cls = new System.Text.StringBuilder(256);
        GetClassName(root, cls, 256);
        if (cls.ToString() == "CASCADIA_HOSTING_WINDOW_CLASS")
        {
            if (string.IsNullOrEmpty(expectedTitle)) { return true; }
            int length = GetWindowTextLengthW(root);
            if (length <= 0) { return false; }
            System.Text.StringBuilder text = new System.Text.StringBuilder(length + 1);
            GetWindowTextW(root, text, text.Capacity);
            // 包含比对：终端可能给标题附加管理员等前后缀
            string title = text.ToString().Trim();
            string expected = expectedTitle.Trim();
            return title.IndexOf(expected, System.StringComparison.OrdinalIgnoreCase) >= 0
                || expected.IndexOf(title, System.StringComparison.OrdinalIgnoreCase) >= 0;
        }
        return false;
    }
}
'@
    Add-Type -TypeDefinition $source -Language CSharp -ErrorAction Stop
}

# 手绘箭头光标位图；AddPolygon 必须传 PointF[]，传 Object[] 会抛异常
function New-PointerSprite {
    param([int]$Scale = 1, [System.Drawing.Color]$Body, [System.Drawing.Color]$Edge)

    $w = 20 * $Scale
    $h = 27 * $Scale
    $bmp = New-Object System.Drawing.Bitmap $w, $h
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.Clear([System.Drawing.Color]::Transparent)

    $coords = @(
        @(0, 0), @(0, 22), @(5.5, 16.5), @(9, 25), @(12.5, 23.5), @(9, 15), @(15.5, 15)
    )
    $points = New-Object 'System.Drawing.PointF[]' $coords.Count
    for ($i = 0; $i -lt $coords.Count; $i++) {
        $points[$i] = New-Object System.Drawing.PointF ([float]($coords[$i][0] * $Scale)), ([float]($coords[$i][1] * $Scale))
    }

    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $path.AddPolygon($points)
    $shadow = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(60, 0, 0, 0))
    $g.TranslateTransform([float](1 * $Scale), [float](1 * $Scale))
    $g.FillPath($shadow, $path)
    $g.ResetTransform()

    $fill = New-Object System.Drawing.SolidBrush $Body
    $pen = New-Object System.Drawing.Pen $Edge, ([float]$Scale)
    $g.FillPath($fill, $path)
    $g.DrawPath($pen, $path)

    $shadow.Dispose(); $fill.Dispose(); $pen.Dispose(); $path.Dispose(); $g.Dispose()
    return $bmp
}

# 隐藏宿主窗体：假指针作为其 owned form 才能正常 Show()
function New-PointerHost {
    $ownerForm = New-Object System.Windows.Forms.Form
    $ownerForm.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
    $ownerForm.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $ownerForm.ShowInTaskbar = $false
    $ownerForm.TopMost = $true
    $ownerForm.Size = New-Object System.Drawing.Size 1, 1
    $ownerForm.Location = New-Object System.Drawing.Point -32000, -32000
    $ownerForm.Opacity = 0
    $ownerForm.Show()
    return $ownerForm
}

# 假指针窗体：无边框置顶，TransparencyKey 透明
function New-PointerWindow {
    param($OwnerForm, [System.Drawing.Bitmap]$Sprite, [string]$Label, [System.Drawing.Color]$LabelColor)

    $tag = New-Object System.Windows.Forms.Label
    $tag.AutoSize = $true
    $tag.BackColor = $LabelColor
    $tag.ForeColor = [System.Drawing.Color]::White
    $tag.Font = New-Object System.Drawing.Font 'Microsoft YaHei', 8, ([System.Drawing.FontStyle]::Bold)
    $tag.Text = $Label
    $tag.Padding = New-Object System.Windows.Forms.Padding 2, 0, 2, 0
    $tagLocation = New-Object System.Drawing.Point ($Sprite.Width - 3), 1

    $form = New-Object System.Windows.Forms.Form
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $form.ShowInTaskbar = $false
    $form.TopMost = $true
    $form.BackColor = [System.Drawing.Color]::Magenta
    $form.TransparencyKey = [System.Drawing.Color]::Magenta
    $form.Controls.Add($tag)

    if ($OwnerForm) { $OwnerForm.AddOwnedForm($form) }
    $form.Show()

    $width = $Sprite.Width + $tag.PreferredWidth + 6
    $height = [Math]::Max($Sprite.Height, $tag.PreferredHeight + 4)
    $form.ClientSize = New-Object System.Drawing.Size $width, $height
    $form.MinimumSize = New-Object System.Drawing.Size $width, $height
    $tag.Location = $tagLocation

    return [pscustomobject]@{
        Form   = $form
        Label  = $Label
        X      = 0
        Y      = 0
        Active = $false
    }
}

function Set-PointerPosition {
    param($Pointer, [int]$X, [int]$Y)
    $Pointer.X = $X
    $Pointer.Y = $Y
    $Pointer.Form.Location = New-Object System.Drawing.Point $X, $Y
}

function Set-PointerActive {
    param($Pointer, [bool]$Active)
    if ($Pointer.Active -eq $Active) { return }
    $Pointer.Active = $Active
    if ($Active) {
        try { $Pointer.Form.BringToFront() } catch { }
        $Pointer.Form.Controls[0].BackColor = [System.Drawing.Color]::FromArgb(235, 205, 45, 30)
    }
    else {
        $Pointer.Form.Controls[0].BackColor = [System.Drawing.Color]::FromArgb(220, 70, 85, 105)
    }
}

# 缓动曲线插值移动，便于看清是哪个指针在动
function Invoke-PointerFly {
    param($Pointer, [int]$ToX, [int]$ToY, [int]$Steps = 10, [int]$StepDelay = 12)
    $fromX = $Pointer.X
    $fromY = $Pointer.Y
    for ($s = 1; $s -le $Steps; $s++) {
        $t = $s / [double]$Steps
        $ease = 1 - [Math]::Pow(1 - $t, 3)
        $x = [int]($fromX + ($ToX - $fromX) * $ease)
        $y = [int]($fromY + ($ToY - $fromY) * $ease)
        Set-PointerPosition -Pointer $Pointer -X $x -Y $y
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds $StepDelay
    }
    Set-PointerPosition -Pointer $Pointer -X $ToX -Y $ToY
}

# 假指针飞到位 -> 真实光标瞬移点击 -> 送回原位
function Invoke-PointerFakeClick {
    param($Pointer, [int]$TargetX, [int]$TargetY, [int]$HomeX, [int]$HomeY, [int]$DelayMs = 120)

    Set-PointerActive -Pointer $Pointer -Active $true
    Invoke-PointerFly -Pointer $Pointer -ToX $TargetX -ToY $TargetY
    Start-Sleep -Milliseconds $DelayMs

    [void][ChinaPostMarkerNative]::SetCursorPos($TargetX, $TargetY)
    Start-Sleep -Milliseconds 25
    [ChinaPostMarkerNative]::LeftClick()
    Start-Sleep -Milliseconds 60
    [void][ChinaPostMarkerNative]::SetCursorPos($HomeX, $HomeY)

    Start-Sleep -Milliseconds 80
    Set-PointerActive -Pointer $Pointer -Active $false
    [System.Windows.Forms.Application]::DoEvents()
}

# 释放全部假指针与宿主窗体
function Close-Pointers {
    param($HostForm, $Pointers)
    if ($Pointers) {
        foreach ($pointer in $Pointers) {
            try { $pointer.Form.Close() } catch { }
            try { $pointer.Form.Dispose() } catch { }
        }
    }
    if ($HostForm) {
        try { $HostForm.Close() } catch { }
        try { $HostForm.Dispose() } catch { }
    }
}

# 限时等待一次点击：返回 @{X;Y}，超时 $null，Esc 返回 'Esc'；进入前先等残留左键松开，避免同次按压记两次
function Get-PointerClickPoint {
    param([int]$TimeoutSeconds = 20, [string]$Prompt = '')

    if ($Prompt) {
        Write-Log ('Pointer recording prompt: {0}' -f $Prompt)
    }

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)

    if ([ChinaPostMarkerNative]::LeftButtonDown()) {
        while ([ChinaPostMarkerNative]::LeftButtonDown() -and (Get-Date) -lt $deadline) {
            Start-Sleep -Milliseconds 25
        }
    }

    $wasDown = $false
    $warnTop = -1
    while ((Get-Date) -lt $deadline) {
        try { Get-KeyDownFlags } catch { }
        if ($Script:EscapePressed) {
            $Script:EscapePressed = $false
            return 'Esc'
        }

        $down = [ChinaPostMarkerNative]::LeftButtonDown()
        if ($down -and -not $wasDown) {
            $point = [ChinaPostMarkerNative]::Cursor()
            if ([ChinaPostMarkerNative]::IsConsoleAt($point.X, $point.Y, $Host.UI.RawUI.WindowTitle)) {
                while ([ChinaPostMarkerNative]::LeftButtonDown() -and (Get-Date) -lt $deadline.AddSeconds(3)) {
                    Start-Sleep -Milliseconds 25
                }
                Write-Log 'Pointer recording: click on console window ignored'
                try {
                    $warnText = '  ' + (Get-T 'PointerConsoleWarn')
                    if ($warnTop -lt 0) { $warnTop = [Console]::CursorTop }
                    [Console]::SetCursorPosition(0, $warnTop)
                    Write-Host $warnText -ForegroundColor Yellow -NoNewline
                } catch { }
                $wasDown = $false
                continue
            }
            while ([ChinaPostMarkerNative]::LeftButtonDown() -and (Get-Date) -lt $deadline.AddSeconds(3)) {
                Start-Sleep -Milliseconds 25
            }
            return @{ X = $point.X; Y = $point.Y }
        }
        $wasDown = $down
        Start-Sleep -Milliseconds 25
    }
    return $null
}

# 记录坐标统一界面：标题 + 步骤说明 + 倒计时 + 提示，Esc 可退出
function Read-PointerClickCoordinate {
    param([string]$Title = '', [string]$StepTitle, [string]$StepColor = 'DarkCyan', [string]$Prompt)

    Show-Header
    if (-not [string]::IsNullOrWhiteSpace($Title)) {
        Write-Host ('  ' + $Title)
        Write-Host ''
    }
    if ([string]::IsNullOrWhiteSpace($StepColor)) {
        Write-Host ('  ' + $StepTitle)
    } else {
        Write-Host ('  ' + $StepTitle) -ForegroundColor $StepColor
    }
    Write-Host ''
    Write-Host ('  ' + $Prompt) -ForegroundColor Cyan
    Write-Host ('  ' + ((Get-T 'PointerCountdown') -f $Script:PointerRecordSeconds))
    Write-Host ''

    $result = Get-PointerClickPoint -TimeoutSeconds $Script:PointerRecordSeconds -Prompt $Prompt
    # 录制点击落在外部窗口后焦点留在那边，这里把控制台抢回来，下一步操作不用再点回命令行
    if ($result -is [hashtable]) { Restore-ConsoleFocus }
    return $result
}

# 方向键选择增减指针：返回 1 增、-1 减、0 已够；标题由调用方按所在功能传入
function Read-PointerCountPrompt {
    param([int]$Current, [string]$Title)

    Show-Header
    Write-Host ('  ' + $Title) -ForegroundColor White
    Write-Host ('  ' + ((Get-T 'PointerCountNow') -f $Current)) -ForegroundColor DarkGray
    Write-Host ''
    Write-Host ('  ' + (Get-T 'PointerAskMore')) -ForegroundColor White

    $items = @((Get-T 'PointerMoreYes'), (Get-T 'PointerLessYes'), (Get-T 'PointerMoreNo'))
    $index = Show-ArrowMenu -Title $null -Items $items -SelectedIndex 2
    Write-Log ('Mail marker pointer adjust selection: {0} (current {1})' -f $index, $Current)
    switch ($index) {
        0 { return 1 }
        1 { return -1 }
        default { return 0 }
    }
}

# 指针数量设置：越界按边界修正；$StartCount 必须传当前值，否则重进会被打回最小值；标题由调用方按所在功能传入
function Read-PointerCount {
    param([int]$StartCount = -1, [string]$Title)

    # 初始值：沿用当前值（最低 1 个），无有效值时用 PointerMinCount 默认
    $count = if ($StartCount -ge 1) { $StartCount } else { $Script:PointerMinCount }
    if ($count -gt $Script:PointerMaxCount) { $count = $Script:PointerMaxCount }

    while ($true) {
        $delta = Read-PointerCountPrompt -Current $count -Title $Title
        if ($delta -eq 0) {
            return $count
        }
        if ($delta -gt 0) {
            if ($count -ge $Script:PointerMaxCount) {
                Show-Header
                Write-Host ('  ' + $Title) -ForegroundColor White
                Write-Host ''
                Write-Host ('  ' + ((Get-T 'PointerMaxReached') -f $Script:PointerMaxCount)) -ForegroundColor Yellow
                Wait-AnyKey
                continue
            }
            $count++
            Write-Log ('Marker pointer count increased to {0}' -f $count)
        }
        else {
            # 下限固定为 1 个：不可减到 0；PointerMinCount 仅作为初始默认值
            if ($count -le 1) {
                Show-Header
                Write-Host ('  ' + $Title) -ForegroundColor White
                Write-Host ''
                Write-Host ('  ' + ((Get-T 'PointerMinReached') -f 1)) -ForegroundColor Yellow
                Wait-AnyKey
                continue
            }
            $count--
            Write-Log ('Marker pointer count decreased to {0}' -f $count)
        }
    }
}

# 标识邮件设置菜单：指针数量/开始执行/返回主页
function Show-MailMarkerMenu {
    param([ref]$PointerCount, [bool]$HasPreset)

    $lastIndex = 0
    while ($true) {
        Show-Header
        Write-Host ('  ' + (Get-T 'MailMarkerMenuTitle')) -ForegroundColor White

        $items = New-Object System.Collections.ArrayList
        $actions = New-Object System.Collections.ArrayList # 0=指针数量 1=开始标识 2=返回主页
        if (-not $HasPreset) {
            [void]$items.Add(((Get-T 'MailMarkerMenuItemCount') -f $PointerCount.Value))
            [void]$actions.Add(0)
        }
        [void]$items.Add((Get-T 'MailMarkerMenuItemStart'))
        [void]$actions.Add(1)
        [void]$items.Add((Get-T 'MailMarkerMenuItemBack'))
        [void]$actions.Add(2)

        if ($lastIndex -ge $items.Count) { $lastIndex = $items.Count - 1 }
        $index = Show-ArrowMenu -Title $null -Items $items.ToArray() -SelectedIndex $lastIndex
        Write-Log ('Mail marker menu selection: {0}' -f $index)
        $lastIndex = [Math]::Max($index, 0)

        switch ($actions[$index]) {
            0 {
                $PointerCount.Value = Read-PointerCount -StartCount $PointerCount.Value -Title (Get-T 'MailMarkerMenuTitle')
            }
            1 {
                return $true
            }
            default {
                Write-Log 'Mail marker menu exited'
                return $false
            }
        }
    }
}

# 标识邮件主流程：确认指针数（默认 2，可增减）-> 按序逐个采集坐标（限 20 秒，Esc 返回主页）-> 建假指针自检 -> 轮流点击交接
function Invoke-MailMarker {
    Write-Log 'Mail marker started'

    Initialize-PointerNative
    if (-not $Script:KeyMonitorReady) {
        Write-Log 'Mail marker cannot start: global keyboard hook is unavailable' 'WARN'
        Show-Header
        Write-Line ('  ' + (Get-T 'DispatchNonInteractive')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        return
    }
    [void](Enter-KeyIntercept)

    $pointerCount = $Script:PointerMinCount

    # 解析 settings 预设坐标（MarkerPresetCoordinates，格式：(999,999),(999,999)...）；非空则跳过手动录制，指针数 = 坐标组数，且菜单隐藏指针数量项
    $presetTargets = @()
    if (-not [string]::IsNullOrWhiteSpace($Script:MarkerPresetCoordinates)) {
        foreach ($pm in [regex]::Matches($Script:MarkerPresetCoordinates, '\(\s*(\d+)\s*,\s*(\d+)\s*\)')) {
            $presetTargets += @{ X = [int]$pm.Groups[1].Value; Y = [int]$pm.Groups[2].Value }
        }
        if ($presetTargets.Count -gt $Script:PointerMaxCount) {
            Show-Header
            Write-Line ('  ' + ((Get-T 'PointerPresetTooMany') -f $presetTargets.Count, $Script:PointerMaxCount)) 'Yellow'
            Write-Log ('Marker preset coordinates {0} exceed max pointers {1}, truncated' -f $presetTargets.Count, $Script:PointerMaxCount) 'WARN'
            $presetTargets = @($presetTargets | Select-Object -First $Script:PointerMaxCount)
            Write-Host ''
            Wait-AnyKey
        }
    }

    $menuResult = Show-MailMarkerMenu -PointerCount ([ref]$pointerCount) -HasPreset ($presetTargets.Count -gt 0)
    if (-not $menuResult) {
        Exit-KeyIntercept
        return
    }

    if ($pointerCount -lt 1) {
        $pointerCount = 1
    }
    if ($pointerCount -gt $Script:PointerMaxCount) {
        $pointerCount = $Script:PointerMaxCount
    }

    if ($presetTargets.Count -gt 0) {
        # 预设坐标生效：指针数 = 坐标组数，跳过手动录制
        $targets = $presetTargets
        $pointerCount = $targets.Count
        Write-Log ('Marker preset coordinates applied: {0} pointers, manual recording skipped' -f $pointerCount)
        $manualRecorded = $false
        Show-Header
        Write-Line ('  ' + ((Get-T 'PointerPresetUsing') -f $pointerCount)) 'Cyan'
        Write-Host ''
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $t = $targets[$i]
            Write-Line ('  ' + ((Get-T 'PointerPresetPoint') -f ($i + 1), $t.X, $t.Y)) 'Green'
        }
        Write-Host ''
        Wait-AnyKey
    }
    else {
        # 预设坐标为空或无有效坐标组：按序逐个手动采集坐标（限 20 秒，Esc 返回主页）
        $targets = @()
        for ($i = 0; $i -lt $pointerCount; $i++) {
            $pointerNo = $i + 1

            $point = Read-PointerClickCoordinate -Title (Get-T 'PointerRecordTitle') -StepTitle ((Get-T 'PointerRecordStep') -f $pointerNo, $pointerCount) -Prompt (Get-T 'PointerPromptFirst')
            if ($point -eq 'Esc') {
                Write-Log ('Mail marker cancelled by Esc while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                # 退出按键抢占，并等 Esc 松开、清空钩子/控制台残留，否则主菜单把它当"退出程序"
                Exit-KeyIntercept
                Wait-EscReleased
                return
            }
            if ($null -eq $point) {
                Show-Header
                Write-Line ('  ' + (Get-T 'PointerTimeoutOut')) 'Yellow'
                Write-Log ('Mail marker timed out while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                Wait-AnyKey
                Exit-KeyIntercept
                Reset-KeyFlags
                return
            }
            Write-Log ('Marker pointer {0} coordinate: {1},{2}' -f $pointerNo, $point.X, $point.Y)

            $targets += @{
                X = $point.X
                Y = $point.Y
            }

            Show-Header
            Write-Line ('  ' + ((Get-T 'PointerRecorded') -f $pointerNo, $point.X, $point.Y)) 'Green'
            Write-Host ''
            if ($pointerNo -lt $pointerCount) {
                Write-Line ('  ' + (Get-T 'PointerNextHint')) 'DarkGray'
            }
            else {
                Write-Line ('  ' + (Get-T 'PointerAllRecorded')) 'DarkGray'
            }
            # 确认提示要按 Enter，先把焦点从目标窗口抢回来
            Restore-ConsoleFocus
            if (Test-InteractiveConsole) {
                try { [void][Console]::ReadKey($true) } catch { [void](Read-InputLine) }
            }
        }
        $manualRecorded = $true
    }

    # 录制完成后清掉残留按键（Esc/空格），避免污染随后的间隔选择与运行循环
    Reset-KeyFlags

    # 询问页：先问是否保存坐标（仅手动录制），再问操作间隔
    Show-Header
    if ($manualRecorded) {
        Read-SaveCoordinatesChoice -Targets $targets -SettingKey 'MarkerPresetCoordinates' -LogLabel 'MailMarker'
    }
    $intervalSeconds = Read-PointerIntervalSeconds -DefaultSeconds $Script:MarkerDefaultIntervalSeconds -LogLabel 'MailMarker'
    if (Test-InteractiveConsole) {
        Wait-EnterKey
    }
    # 点击前等待毫秒数取全局 settings 的 PointerClickDelayMs（不再每次询问）
    $delayMs = $Script:PointerClickDelayMs

    $cursor = [ChinaPostMarkerNative]::Cursor()
    $homeX = $cursor.X
    $homeY = $cursor.Y

    $scale = Get-PointerDpiScale

    $hostForm = $null
    $pointers = @()
    $abortedByEsc = $false
    try {
        $palette = @(
            @(40, 110, 235),
            @(25, 160, 110),
            @(235, 140, 40),
            @(170, 70, 200),
            @(220, 60, 60),
            @(30, 160, 200)
        )

        Show-Header
        Write-Log ('Marker pointers ready: {0} pointers' -f $pointerCount)
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $t = $targets[$i]
            $pointerNo = $i + 1
            Write-Line ('  ' + ((Get-T 'PointerRecordStep') -f $pointerNo, $targets.Count) + '  ' + ('({0}, {1})' -f $t.X, $t.Y)) 'Green'
        }
        Write-Host ''
        Write-Line ('  ' + (Get-T 'PointerHomeHint')) 'DarkGray'
        Write-Line ('  ' + (Get-T 'PointerRunHint')) 'DarkGray'
        Write-Host ''

        # 先把假指针建好并隐藏，等到倒数开始时再显示
        $hostForm = New-PointerHost
        for ($i = 0; $i -lt $pointerCount; $i++) {
            $rgb = $palette[($i % $palette.Count)]
            $body = [System.Drawing.Color]::FromArgb(255, $rgb[0], $rgb[1], $rgb[2])
            $edge = [System.Drawing.Color]::FromArgb(200, [Math]::Floor($rgb[0] * 0.3), [Math]::Floor($rgb[1] * 0.3), [Math]::Floor($rgb[2] * 0.3))
            $sprite = New-PointerSprite -Scale $scale -Body $body -Edge $edge
            $label = [string]($i + 1)
            $tagColor = [System.Drawing.Color]::FromArgb(215, $rgb[0], $rgb[1], $rgb[2])
            $pointer = New-PointerWindow -OwnerForm $hostForm -Sprite $sprite -Label $label -LabelColor $tagColor
            $pointers += $pointer
            Set-PointerPosition -Pointer $pointer -X ($homeX + 30 + 40 * $i) -Y ($homeY + 36)
            try { $pointer.Form.Visible = $false } catch { }
        }

        [System.Windows.Forms.Application]::DoEvents()

        if (Test-InteractiveConsole) {
            Write-Line ('  ' + (Get-T 'MailMarkerCountdownStart')) 'DarkYellow'
            # 按 Enter 后再倒数 3 秒开始标识，留出切换到目标页面的时间；倒计时中按 Esc 取消
            Clear-BufferedKeys
            try {
                while ($true) {
                    $startKey = [Console]::ReadKey($true)
                    if ($startKey.Key -eq [ConsoleKey]::Enter) { break }
                }
            }
            catch {
                [void](Read-InputLine)
            }

            # 按下 Enter 后、倒数开始的同一刻显示假指针，让它停在起始位置待命
            foreach ($pointer in $pointers) {
                try { $pointer.Form.Visible = $true } catch { }
            }
            [System.Windows.Forms.Application]::DoEvents()

            $invisible = @()
            foreach ($pointer in $pointers) {
                $form = $pointer.Form
                Write-Log ((Get-T 'PointerSelfCheck') -f $pointer.Label, $form.Visible, $form.Width, $form.Height, $form.Left, $form.Top)
                if (-not $form.Visible -or $form.Width -le 1 -or $form.Height -le 1) {
                    $invisible += $pointer.Label
                }
            }

            if ($invisible.Count -gt 0) {
                Write-Line ('  ' + (Get-T 'PointerNotVisible')) 'Red'
                Write-Log ('Marker pointer windows invisible: {0}' -f ($invisible -join ', ')) 'ERROR'
                Wait-AnyKey
                Exit-KeyIntercept
                return
            }

            $countdownEsc = $false
            for ($left = 3; $left -gt 0; $left--) {
                Write-Line ('  ' + ((Get-T 'MailMarkerCountdownTick') -f $left)) 'DarkGray'
                $sliceDeadline = (Get-Date).AddSeconds(1)
                while ((Get-Date) -lt $sliceDeadline) {
                    try { Get-KeyDownFlags } catch { }
                    if ($Script:EscapePressed) {
                        $Script:EscapePressed = $false
                        $countdownEsc = $true
                        break
                    }
                    [System.Windows.Forms.Application]::DoEvents()
                    Start-Sleep -Milliseconds 50
                }
                if ($countdownEsc) { break }
            }
            if ($countdownEsc) {
                Write-Host ''
                Write-Log 'Mail marker cancelled during start countdown' 'WARN'
                Exit-KeyIntercept
                return
            }
            Reset-KeyFlags
            Write-Host ''
        }

        $round = 1
        $activeIndex = 0
        while ($true) {
            $active = $pointers[$activeIndex]
            $target = $targets[$activeIndex]

            Write-Line ('  ' + ((Get-T 'MailMarkerRunning') -f $round, $pointerCount, $active.Label, ('({0}, {1})' -f $target.X, $target.Y))) 'Gray'
            Invoke-PointerFakeClick -Pointer $active -TargetX $target.X -TargetY $target.Y -HomeX $homeX -HomeY $homeY -DelayMs $delayMs

            $nextIndex = ($activeIndex + 1) % $pointers.Count
            $nextLabel = $pointers[$nextIndex].Label
            Write-Log ('Marker round {0}: pointer {1} -> pointer {2}' -f $round, $active.Label, $nextLabel)

            if ($pointers.Count -gt 1) {
                Write-Line ('  ' + ((Get-T 'MailMarkerHandoff') -f $active.Label, $nextLabel, $intervalSeconds)) 'DarkGray'
            }

            $waitDeadline = (Get-Date).AddMilliseconds([int]($intervalSeconds * 1000))
            $EscDown = $false
            while ((Get-Date) -lt $waitDeadline) {
                try { Get-KeyDownFlags } catch { }
                if ($Script:EscapePressed) {
                    $Script:EscapePressed = $false
                    $EscDown = $true
                    break
                }
                if ($Script:SpacePressed) {
                    $Script:SpacePressed = $false
                    Write-Line ('  ' + ((Get-T 'MailMarkerPaused') -f $round, $pointerCount)) 'DarkYellow'
                    Write-Log ('Mail marker paused at round {0}' -f $round)
                    $pausedAt = Get-Date
                    $EscDown = $false
                    while ($true) {
                        try { Get-KeyDownFlags } catch { }
                        if ($Script:EscapePressed) {
                            $Script:EscapePressed = $false
                            $EscDown = $true
                            break
                        }
                        if ($Script:SpacePressed) {
                            $Script:SpacePressed = $false
                            break
                        }
                        [System.Windows.Forms.Application]::DoEvents()
                        Start-Sleep -Milliseconds 50
                    }
                    $waitDeadline = $waitDeadline.Add(((Get-Date) - $pausedAt))
                    if ($EscDown) { break }
                    Write-Line ('  ' + ((Get-T 'MailMarkerResume') -f $round, $pointerCount)) 'DarkGreen'
                    Write-Log ('Mail marker resumed at round {0}' -f $round)
                }
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 40
            }
            if ($EscDown) { $abortedByEsc = $true; break }

            $activeIndex = $nextIndex
            $round++

            if (-not (Test-InteractiveConsole)) { break }
            if ($round -gt 500) { break }
        }

        Write-Host ''
        Write-Rule '=' 64
        Write-Line ('  ' + ((Get-T 'MailMarkerDone') -f ($round - 1))) 'Green'
        Write-Log ('Mail marker finished after {0} rounds' -f ($round - 1))
        Write-Rule '-' 64
    }
    finally {
        Close-Pointers -HostForm $hostForm -Pointers $pointers
        Exit-KeyIntercept
        if ($abortedByEsc -and (Test-InteractiveConsole)) {
            while ([Console]::KeyAvailable) {
                try { [void][Console]::ReadKey($true) } catch { break }
            }
        }
        Wait-AnyKey
    }
}

# 通用操作间隔询问（标识/配发/下段/修改共用）：settings 值为默认，直接 Enter 采用；范围 0.1～60 秒，非法输入提示后重问
# 调用方先 Show-Header
function Read-PointerIntervalSeconds {
    param(
        [double]$DefaultSeconds,
        [string]$LogLabel = ''
    )

    $prompt = '  ' + ((Get-T 'OperationIntervalPrompt') -f $DefaultSeconds)
    while ($true) {
        $input = Read-InputLine $prompt
        if ($null -eq $input -or [string]::IsNullOrWhiteSpace($input)) {
            Write-Line ('  ' + ((Get-T 'PointerIntervalSet') -f $DefaultSeconds)) 'Green'
            return $DefaultSeconds
        }
        $value = 0.0
        if ([double]::TryParse($input.Trim(), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$value) -and $value -ge 0.1 -and $value -le 60) {
            Write-Log ('{0} pointer interval set by user: {1}s' -f $LogLabel, $value)
            Write-Line ('  ' + ((Get-T 'PointerIntervalSet') -f $value)) 'Green'
            return $value
        }
        Write-Log ('Invalid {0} pointer interval input: {1}' -f $LogLabel, $input) 'WARN'
        Write-Line ('  ' + ((Get-T 'IntervalInputInvalid') -f $input.Trim())) 'Red'
    }
}

