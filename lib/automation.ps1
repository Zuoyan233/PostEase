# PostEase - automation: shared core, dispatch run, confirm/interval
# 解析 settings 预设坐标（DispatchPresetCoordinates，格式：(999,999),(999,999)...），返回 @{X,Y} 数组；超上限截断并 WARN
function Read-DispatchPresetTargets {
    $targets = @()
    if ([string]::IsNullOrWhiteSpace($Script:DispatchPresetCoordinates)) { return $targets }
    foreach ($pm in [regex]::Matches($Script:DispatchPresetCoordinates, '\(\s*(\d+)\s*,\s*(\d+)\s*\)')) {
        $targets += @{ X = [int]$pm.Groups[1].Value; Y = [int]$pm.Groups[2].Value }
    }
    if ($targets.Count -gt $Script:PointerMaxCount) {
        Show-Header
        Write-Line ('  ' + ((Get-T 'PointerPresetTooMany') -f $targets.Count, $Script:PointerMaxCount)) 'Yellow'
        Write-Log ('Dispatch preset coordinates {0} exceed max pointers {1}, truncated' -f $targets.Count, $Script:PointerMaxCount) 'WARN'
        $targets = @($targets | Select-Object -First $Script:PointerMaxCount)
        Write-Host ''
        Wait-AnyKey
    }
    return , $targets
}

# 通用预设坐标解析（格式 (999,999),(999,999)...）：解析为 @{X,Y} 数组，超出上限截断并提示
function ConvertFrom-PresetCoordinatePairs {
    param([string]$Value, [string]$LogLabel, [string]$TooManyKey = 'PointerPresetTooMany', [switch]$Quiet, [switch]$WithValue)

    $targets = @()
    if ([string]::IsNullOrWhiteSpace($Value)) { return $targets }
    if ($WithValue) {
        foreach ($pm in [regex]::Matches($Value, '\(\s*(\d+)\s*,\s*(\d+)\s*,\s*([^(),]*)\s*,\s*([01])\s*\)')) {
            $targets += @{
                X = [int]$pm.Groups[1].Value
                Y = [int]$pm.Groups[2].Value
                Value = $pm.Groups[3].Value.Trim()
                EnterAfter = ($pm.Groups[4].Value -eq '1')
            }
        }
    }
    else {
        foreach ($pm in [regex]::Matches($Value, '\(\s*(\d+)\s*,\s*(\d+)\s*\)')) {
            $targets += @{ X = [int]$pm.Groups[1].Value; Y = [int]$pm.Groups[2].Value }
        }
    }
    if ($targets.Count -gt $Script:PointerMaxCount) {
        if (-not $Quiet) {
            Show-Header
            Write-Line ('  ' + ((Get-T $TooManyKey) -f $targets.Count, $Script:PointerMaxCount)) 'Yellow'
            Write-Log ('{0} preset coordinates {1} exceed max pointers {2}, truncated' -f $LogLabel, $targets.Count, $Script:PointerMaxCount) 'WARN'
            Write-Host ''
            Wait-AnyKey
        }
        $targets = @($targets | Select-Object -First $Script:PointerMaxCount)
    }
    return , $targets
}

# 假指针点击后按指针配置粘贴内容并按需补回车（修改辅助专用）；$Target 无 Value/EnterAfter 时为空操作
function Invoke-PointerValuePaste {
    param($Target, $Pointer, [int]$Index, [string]$LogLabel)

    if ($null -eq $Target -or [string]::IsNullOrEmpty($Target.Value)) { return }
    if (-not (Set-SystemClipboard -Text $Target.Value)) { return }
    Start-Sleep -Milliseconds 60
    if (-not (Send-KeysToTarget -Keys '^v')) { return }
    Start-Sleep -Milliseconds 150
    Write-Log ('{0} pointer paste: index={1}, pointer={2}, value={3}' -f $LogLabel, $Index, $Pointer.Label, $Target.Value)
    if ($Target.EnterAfter) {
        if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
            Write-Log ('{0} pointer enter failed: index={1}, pointer={2}' -f $LogLabel, $Index, $Pointer.Label) 'ERROR'
        }
    }
}

# 按屏幕 DPI 计算假指针缩放（>=125% 时取整数倍）
function Get-PointerDpiScale {
    $scale = 1
    try {
        $graphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
        $dpiScale = $graphics.DpiX / 96.0
        $graphics.Dispose()
        if ($dpiScale -ge 1.25) { $scale = [int][Math]::Round($dpiScale) }
    }
    catch {
    }
    return $scale
}

# 按目标数量创建并显示假指针（含自检）；返回 @{ HostForm; Pointers; Invisible }
function New-PointerSet {
    param([object[]]$Targets, [int]$Scale, [int]$HomeX, [int]$HomeY, [string]$LogLabel)

    $hostForm = New-PointerHost
    $pointers = @()
    $palette = @(
        @(40, 110, 235),
        @(25, 160, 110),
        @(235, 140, 40),
        @(170, 70, 200),
        @(220, 60, 60),
        @(30, 160, 200)
    )

    for ($i = 0; $i -lt $Targets.Count; $i++) {
        $rgb = $palette[($i % $palette.Count)]
        $body = [System.Drawing.Color]::FromArgb(255, $rgb[0], $rgb[1], $rgb[2])
        $edge = [System.Drawing.Color]::FromArgb(200, [Math]::Floor($rgb[0] * 0.3), [Math]::Floor($rgb[1] * 0.3), [Math]::Floor($rgb[2] * 0.3))
        $sprite = New-PointerSprite -Scale $Scale -Body $body -Edge $edge
        $label = [string]($i + 1)
        $tagColor = [System.Drawing.Color]::FromArgb(215, $rgb[0], $rgb[1], $rgb[2])
        $pointer = New-PointerWindow -OwnerForm $hostForm -Sprite $sprite -Label $label -LabelColor $tagColor
        $pointers += $pointer
        Set-PointerPosition -Pointer $pointer -X ($HomeX + 30 + 40 * $i) -Y ($HomeY + 36)
    }

    [System.Windows.Forms.Application]::DoEvents()
    Start-Sleep -Milliseconds 300

    $invisible = @()
    foreach ($pointer in $pointers) {
        $form = $pointer.Form
        Write-Log ((Get-T 'PointerSelfCheck') -f $pointer.Label, $form.Visible, $form.Width, $form.Height, $form.Left, $form.Top)
        if (-not $form.Visible -or $form.Width -le 1 -or $form.Height -le 1) {
            $invisible += $pointer.Label
        }
    }
    if ($invisible.Count -gt 0) {
        Write-Log ('{0} pointer windows invisible: {1}' -f $LogLabel, ($invisible -join ', ')) 'ERROR'
    }
    return @{ HostForm = $hostForm; Pointers = $pointers; Invisible = $invisible }
}

# 统一确认页：提示行 + 确认行，确认期间暂停按键抢占避免 Esc 被钩子吞掉；取消由调用方处理
function Confirm-AutomationRun {
    param([int]$ItemCount, [string]$PauseHintKey = 'DispatchPauseHint', [string]$PauseHintColor = 'DarkGray', [string]$ConfirmKey, [string]$LogLabel)

    Write-Host ''
    Write-Line ('  ' + (Get-T $PauseHintKey)) $PauseHintColor
    Write-Host ''
    Write-Line ('  ' + ((Get-T $ConfirmKey) -f $ItemCount)) 'Yellow'
    Write-Host ''
    if ($Script:KeyMonitorReady) {
        try { [ChinaPostGlobalKeyHook]::InterceptEnabled = $false } catch { }
        Suspend-KeyCapture
    }
    $confirmed = Wait-DispatchConfirm
    Resume-KeyIntercept -WasIntercepted $true
    if ($Script:KeyMonitorReady) {
        Reset-KeyFlags
    }
    if (-not $confirmed) {
        Write-Log ('{0} cancelled at the confirmation prompt' -f $LogLabel)
        Wait-EscReleased
    }
    return $confirmed
}

# 倒计时并重置运行标志；返回 $false 表示倒计时期间被 Esc 中止
function Start-AutomationCountdown {
    param([string]$CountdownKey = 'DispatchCountdown')

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false

    Write-Line ('  ' + (Get-T 'DispatchFocusHint')) 'Cyan'
    for ($c = 3; $c -ge 1; $c--) {
        Write-Line ('  ' + ((Get-T $CountdownKey) -f $c)) 'Yellow'
        Wait-DispatchInterval -Seconds 1
        if ($Script:DispatchAborted) { return $false }
    }
    return $true
}

# 逐条自动化主循环：粘贴邮件号 -> 间隔 -> 回车 -> 指针依次点击（可选指针后动作）-> 条间间隔；返回 @{ Pasted; Paused; NextIndex }
function Invoke-AutomationRun {
    param(
        [object[]]$Items,
        [int]$StartIndex = 0,
        [object[]]$Pointers = @(),
        [object[]]$Targets = @(),
        [object]$MailBox,
        [int]$HomeX,
        [int]$HomeY,
        [double]$GapSeconds,
        [int]$DelayMs,
        [string]$LogLabel,
        [string]$RunningKey,
        [string]$ClickingKey = 'SegmentClicking',
        [string]$PausedKey = 'DispatchPaused',
        [string]$ResumeKey = 'DispatchResume',
        [switch]$SkipPasteEnterGap,
        [scriptblock]$AfterClick,
        [scriptblock]$AfterItem
    )

    $pasted = 0
    $paused = 0
    $index = $StartIndex
    $total = $Items.Count

    Write-Host ''
    while ($index -lt $total) {
        if ($Script:DispatchAborted) { break }

        $entry = $Items[$index]
        $index++
        Write-Line ('  ' + ((Get-T $RunningKey) -f $index, $total, $entry.Tracking)) 'Gray'
        Write-Log ('{0} paste: index={1}/{2}, tracking={3}, row={4}' -f $LogLabel, $index, $total, $entry.Tracking, $entry.Row)

        Invoke-MailBoxFocusClick -MailBox $MailBox -HomeX $HomeX -HomeY $HomeY -DelayMs $DelayMs -LogLabel $LogLabel -Index $index

        $pasteOk = $false
        if (Set-SystemClipboard -Text $entry.Tracking) {
            Start-Sleep -Milliseconds 60
            if (Send-KeysToTarget -Keys '^v') { $pasteOk = $true }
        }
        if ($pasteOk) { $pasted++ }
        else { Write-Log ('{0} paste failed for {1}' -f $LogLabel, $entry.Tracking) 'ERROR' }

        if ($Script:DispatchAborted) { break }

        $waitResult = Wait-PauseAwareInterval -Seconds $GapSeconds -Index $index -Total $total -PausedKey $PausedKey -ResumeKey $ResumeKey
        if ($waitResult -eq 'abort') { break }
        if ($waitResult -eq 'paused') { $paused++ }

        if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
            Write-Log ('{0} enter failed for {1}' -f $LogLabel, $entry.Tracking) 'ERROR'
        }

        if ($Pointers.Count -gt 0) {
            $waitResult = Wait-PauseAwareInterval -Seconds $GapSeconds -Index $index -Total $total -PausedKey $PausedKey -ResumeKey $ResumeKey
            if ($waitResult -eq 'abort') { break }
            if ($waitResult -eq 'paused') { $paused++ }
            for ($p = 0; $p -lt $Pointers.Count; $p++) {
                if ($p -gt 0) {
                    $waitResult = Wait-PauseAwareInterval -Seconds $GapSeconds -Index $index -Total $total -PausedKey $PausedKey -ResumeKey $ResumeKey
                    if ($waitResult -eq 'abort') { break }
                    if ($waitResult -eq 'paused') { $paused++ }
                }
                $target = if ($p -lt $Targets.Count) { $Targets[$p] } else { $null }
                Write-Line ('  ' + ((Get-T $ClickingKey) -f $Pointers[$p].Label, $GapSeconds)) 'DarkGray'
                Invoke-PointerFakeClick -Pointer $Pointers[$p] -TargetX $target.X -TargetY $target.Y -HomeX $HomeX -HomeY $HomeY -DelayMs $DelayMs
                Write-Log ('{0} pointer click: index={1}, pointer={2}, target=({3},{4})' -f $LogLabel, $index, $Pointers[$p].Label, $target.X, $target.Y)
                if ($AfterClick) { & $AfterClick $target $Pointers[$p] $index }
            }
            if ($Script:DispatchAborted) { break }
        }

        if ($AfterItem) {
            if ($Script:DispatchAborted) { break }
            & $AfterItem $entry $index $GapSeconds $total
            if ($Script:DispatchAborted) { break }
        }

        if ($index -lt $total) {
            $waitResult = Wait-PauseAwareInterval -Seconds $GapSeconds -Index $index -Total $total -PausedKey $PausedKey -ResumeKey $ResumeKey
            if ($waitResult -eq 'abort') { break }
            if ($waitResult -eq 'paused') { $paused++ }
        }
    }

    return @{ Pasted = $pasted; Paused = $paused; NextIndex = $index }
}

# 主循环收尾：统计耗时、中止导出剩余、完成提示、跳过统计；返回 $null
function Write-AutomationSummary {
    param(
        [int]$Pasted,
        [int]$Total,
        [int]$NextIndex,
        [object[]]$Items,
        [string]$SourcePath,
        [System.Collections.ArrayList]$Skipped,
        [datetime]$StartTime,
        [string]$LogLabel,
        [string]$StoppedKey,
        [string]$DoneKey,
        [string]$RemainingKey = 'DispatchRemaining',
        [string]$SkippedKey = 'DispatchSkipped'
    )

    Write-Host ''
    Write-Rule '=' 64
    $elapsed = ((Get-Date) - $StartTime).TotalSeconds
    Write-Log ('{0} finished: pasted={1}, total={2}, aborted={3}, elapsed={4:n1}s' -f $LogLabel, $Pasted, $Total, $Script:DispatchAborted, $elapsed)

    if ($Script:DispatchAborted) {
        Write-Line ('  ' + ((Get-T $StoppedKey) -f $Pasted, $Total)) 'Yellow'
        Write-Log ('{0} aborted by the user' -f $LogLabel)
        $remain = @()
        for ($k = $NextIndex; $k -lt $Total; $k++) { $remain += $Items[$k] }
        if ($remain.Count -gt 0) {
            $outFile = Export-DispatchRemaining -Items $remain -SourcePath $SourcePath
            if ($outFile) {
                Write-Line ('  ' + ((Get-T $RemainingKey) -f $remain.Count, $outFile)) 'Cyan'
            }
        }
    }
    else {
        Write-Line ('  ' + ((Get-T $DoneKey) -f $Pasted)) 'Green'
    }

    if ($Skipped -and $Skipped.Count -gt 0) {
        Write-Line ('  ' + ((Get-T $SkippedKey) -f $Skipped.Count)) 'DarkYellow'
    }
    Write-Rule '-' 64
}

# 配发主流程：定文件（指针数量/预设坐标）-> 读号清洗去重 -> 预览确认 -> 录制指针坐标 -> 倒数后逐条
# 粘贴邮件号 -> 统一操作间隔后第一次回车 -> 假指针按统一间隔依次点击 -> 条与条之间也按统一间隔；空格暂停/Esc 中止，剩余导出 CSV
function Invoke-Dispatch {
    $file = $DispatchFile
    $pointerCount = $Script:PointerMinCount

    Write-Log 'Dispatch started'

    Initialize-PointerNative

    # 解析 settings 预设坐标；非空且假指针开关开启则指针数 = 坐标组数，菜单隐藏指针数量项
    $presetTargets = @()
    if ($Script:DispatchEnablePointers) { $presetTargets = @(Read-DispatchPresetTargets) }

    if ([string]::IsNullOrWhiteSpace($file)) {
        Write-Log 'Dispatch parameters incomplete, entering interactive file selection' 'WARN'
        $fileRef = [ref]$file
        $pointerRef = [ref]$pointerCount
        if (-not (Show-DispatchFileMenu -DispatchPath $fileRef -PointerCount $pointerRef)) {
            Write-Log 'Dispatch cancelled at the file selection menu'
            return
        }
        $file = $fileRef.Value
    }

    # 菜单里可能刚切换了假指针开关：关闭则丢弃预设坐标走纯键盘配发；刚开启则按 settings 重新解析预设坐标
    if (-not $Script:DispatchEnablePointers) {
        $presetTargets = @()
    }
    elseif ($presetTargets.Count -eq 0) {
        $presetTargets = @(Read-DispatchPresetTargets)
    }

    if ($pointerCount -lt 1) { $pointerCount = 1 }
    if ($pointerCount -gt $Script:PointerMaxCount) { $pointerCount = $Script:PointerMaxCount }

    # 邮件号输入框坐标（DispatchMailBoxCoordinates）：仅在假指针开启时采集/使用（预设无则手动录，仅交互模式）；每条开始前点击恢复焦点
    $mailBox = $null
    if ($Script:DispatchEnablePointers) {
        $mailBox = Get-MailBoxCoordinateFromSettings -Value $Script:DispatchMailBoxCoordinates
        if ($mailBox) {
            Write-Log ('Dispatch mail input box coordinate loaded from settings: {0},{1}' -f $mailBox.X, $mailBox.Y)
            # 预设坐标同时存在时，邮件号提示并入后面指针预设页一起显示，避免连续两屏各按一次 Enter
            if ($presetTargets.Count -eq 0) {
                Show-Header
                Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green'
                Write-Host ''
                Write-Line ('  ' + (Get-T 'PointerMailBoxRecordedHint')) 'DarkGray'
                Restore-ConsoleFocus
                if (Test-InteractiveConsole) {
                    try { [void][Console]::ReadKey($true) } catch { [void](Read-InputLine) }
                }
            }
        }
        if (-not $mailBox -and (Test-InteractiveConsole)) {
            $mbPoint = Read-MailBoxCoordinateStep -LogLabel 'Dispatch'
            if ($mbPoint -eq 'Esc') {
                Write-Log 'Dispatch cancelled by Esc while recording the mail input box coordinate' 'WARN'
                Wait-EscReleased
                return
            }
            if ($null -eq $mbPoint) {
                Show-Header
                Write-Line ('  ' + (Get-T 'PointerTimeoutOut')) 'Yellow'
                Write-Log 'Dispatch timed out while recording the mail input box coordinate' 'WARN'
                Wait-AnyKey
                Reset-KeyFlags
                return
            }
            $mailBox = @{ X = $mbPoint.X; Y = $mbPoint.Y }
            Write-Log ('Dispatch mail input box coordinate: {0},{1}' -f $mailBox.X, $mailBox.Y)

            # 与指针录制一致：显示记录成功提示并等待确认后再进入指针录制
            Show-Header
            Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green'
            Write-Host ''
            Write-Line ('  ' + (Get-T 'PointerMailBoxRecordedHint')) 'DarkGray'
            Restore-ConsoleFocus
            if (Test-InteractiveConsole) {
                try { [void][Console]::ReadKey($true) } catch { [void](Read-InputLine) }
            }
        }
    }

    if (-not $Script:KeyMonitorReady) {
        # 钩子装不上则无法暂停/中止，为避免不可控批量粘贴直接退出
        Write-Host ''
        Write-Line ('  ' + (Get-T 'DispatchNonInteractive')) 'Yellow'
        Write-Host ''
        if (-not $NoPause) { Wait-AnyKey }
        return
    }

    # 先录制指针：假指针关闭则直接跳过；预设坐标优先；交互环境手动逐个录制；非交互且无预设则不使用指针
    $targets = @()
    $manualRecorded = $false
    if ($presetTargets.Count -gt 0) {
        $targets = $presetTargets
        $pointerCount = $targets.Count
        Write-Log ('Dispatch preset coordinates applied: {0} pointers, manual recording skipped' -f $pointerCount)
        Show-Header
        if ($mailBox) {
            Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green'
            Write-Host ''
        }
        Write-Line ('  ' + ((Get-T 'PointerPresetUsing') -f $pointerCount)) 'Cyan'
        Write-Host ''
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $t = $targets[$i]
            Write-Line ('  ' + ((Get-T 'PointerPresetPoint') -f ($i + 1), $t.X, $t.Y)) 'Green'
        }
        Write-Host ''
        Wait-AnyKey
    }
    elseif ($Script:DispatchEnablePointers -and (Test-InteractiveConsole)) {
        # 按序逐个手动采集坐标（限 20 秒，Esc 取消整个配发）
        for ($i = 0; $i -lt $pointerCount; $i++) {
            $pointerNo = $i + 1
            $point = Read-PointerClickCoordinate -Title (Get-T 'PointerRecordTitle') -StepTitle ((Get-T 'PointerRecordStep') -f $pointerNo, $pointerCount) -Prompt (Get-T 'PointerPromptFirst')
            if ($point -eq 'Esc') {
                Write-Log ('Dispatch cancelled by Esc while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                # 等 Esc 松开并清空钩子/控制台残留，否则主菜单读到残留 Esc 直接退出程序
                Wait-EscReleased
                return
            }
            if ($null -eq $point) {
                Show-Header
                Write-Line ('  ' + (Get-T 'PointerTimeoutOut')) 'Yellow'
                Write-Log ('Dispatch timed out while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                Wait-AnyKey
                Reset-KeyFlags
                return
            }
            Write-Log ('Dispatch pointer {0} coordinate: {1},{2}' -f $pointerNo, $point.X, $point.Y)
            $targets += @{ X = $point.X; Y = $point.Y }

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
    else {
        Write-Log 'Dispatch runs without pointers: switch off, or non-interactive console and no preset coordinates'
        $manualRecorded = $false
    }

    # 录制完成后清掉残留按键（Esc/空格），避免污染后续的确认等待
    Reset-KeyFlags

    # 询问页：先问是否保存坐标（仅手动录制），再问指针点击间隔，之后才读取表格
    Show-Header
    if ($manualRecorded) {
        Read-SaveCoordinatesChoice -Targets $targets -SettingKey 'DispatchPresetCoordinates' -LogLabel 'Dispatch' -MailBox $mailBox -MailBoxSettingKey 'DispatchMailBoxCoordinates'
    }
    # 统一操作间隔仅本次运行生效：输入值存局部变量，不覆盖 settings 默认值，重进功能仍显示 settings 默认
    $dispatchGapSeconds = $Script:DispatchClickGapSeconds
    if (Test-InteractiveConsole) {
        $dispatchGapSeconds = Read-PointerIntervalSeconds -DefaultSeconds $Script:DispatchClickGapSeconds -LogLabel 'Dispatch'
        Wait-EnterKey
    }

    if (-not (Test-Path -LiteralPath $file -PathType Leaf)) {
        Show-Header
        Write-Line ('  ' + ((Get-T 'FileNotFound') -f $file)) 'Red'
        Write-Log ('Dispatch file not found: {0}' -f $file) 'ERROR'
        Wait-AnyKey
        return
    }

    Write-Log ('Dispatch file: {0}' -f $file)

    # 询问页结束后清屏开新页：已选择 → 读表 → 去重/跳过统计 → 清单 → 确认行，本页内连续显示
    Show-Header
    Write-Line ('  ' + ((Get-T 'QuerySelected') -f (Split-Path -Leaf $file))) 'Cyan'
    Write-Host ''

    try {
        $data = Get-TrackingNumbersFromFile -Path $file
    }
    catch {
        Write-Host ''
        Write-Line ('  ' + $_.Exception.Message) 'Red'
        Write-Host ''
        Write-LogError 'Dispatch aborted while reading the workbook' $_
        Wait-AnyKey
        return
    }

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $valid = New-Object System.Collections.ArrayList
    $skipped = New-Object System.Collections.ArrayList
    $dupCount = 0
    # 构建队列：异常进 skipped，正常去重进 valid
    foreach ($entry in $data.Entries) {
        if ($entry.Invalid) {
            [void]$skipped.Add($entry)
            continue
        }
        if ($seen.Add($entry.Tracking)) {
            [void]$valid.Add($entry)
        }
        else {
            $dupCount++
        }
    }

    Write-Line ('  ' + ((Get-T 'DuplicateSelf') -f $dupCount)) 'Gray'
    if ($skipped.Count -gt 0) {
        Write-Line (((Get-T 'DispatchSkipped') -f $skipped.Count)) 'Yellow'
        Write-Log ('Dispatch skipped abnormal entries: {0}' -f $skipped.Count) 'WARN'
    }
    Write-Log ('Dispatch queue: source entries={0}, valid unique={1}, duplicates removed={2}, skipped={3}' -f $data.Entries.Count, $valid.Count, $dupCount, $skipped.Count)

    if ($valid.Count -eq 0) {
        Write-Host ''
        Write-Line ('  ' + (Get-T 'DispatchNoItems')) 'Yellow'
        Write-Host ''
        if (-not $NoPause) { Wait-AnyKey }
        return
    }

    # 读表 → 去重/跳过统计 → 待配发清单 → 确认行，始终同页续显，不清屏
    Write-Host ''
    Write-Line ('  ' + ((Get-T 'DispatchPreviewHead') -f ([Math]::Min($valid.Count, 10)))) 'White'
    $previewCount = [Math]::Min($valid.Count, 10)
    for ($i = 0; $i -lt $previewCount; $i++) {
        Write-Host ('  {0,-6} {1}' -f ($i + 1), $valid[$i].Tracking) -ForegroundColor Gray
    }
    if ($valid.Count -gt $previewCount) {
        Write-Line ('  ' + ((Get-T 'DispatchMoreItems') -f ($valid.Count - $previewCount))) 'DarkGray'
    }

    # 统一操作间隔：命令行 -Interval 优先，其次本次询问值（settings 的 DispatchClickGapSeconds 为默认）；粘贴/回车/指针/条间全部使用
    $interval = if ($null -eq $Interval) { $dispatchGapSeconds } else { [double]$Interval }
    if ($interval -le 0 -or $interval -gt 60) { $interval = $Script:DispatchClickGapSeconds }
    Write-Host ''
    Write-Line ('  ' + ((Get-T 'DispatchInterval') -f $interval)) 'DarkGray'

    if ($NoPause) {
        Write-Log 'Dispatch running without confirmation because NoPause was supplied'
        Write-Host ''
    }
    else {
        if (-not (Confirm-AutomationRun -ItemCount $valid.Count -ConfirmKey 'DispatchConfirm' -LogLabel 'Dispatch')) {
            # 等 Esc 物理松开并清空钩子队列/控制台缓冲：长按 Esc 的重复键若漏进主菜单，会造成重绘错乱、旧提示残留
            return
        }
    }

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false
    [void](Enter-KeyIntercept)

    $startTime = Get-Date

    # 统一操作间隔：与条间节奏同一个值（-Interval 参数或本次询问值）
    $clickGapSeconds = $interval
    $delayMs = $Script:PointerClickDelayMs

    $cursor = [ChinaPostMarkerNative]::Cursor()
    $homeX = $cursor.X
    $homeY = $cursor.Y

    $scale = Get-PointerDpiScale

    $hostForm = $null
    $pointers = @()

    try {
        if ($targets.Count -gt 0) {
            $set = New-PointerSet -Targets $targets -Scale $scale -HomeX $homeX -HomeY $homeY -LogLabel 'Dispatch'
            $hostForm = $set.HostForm
            $pointers = $set.Pointers
            $invisible = $set.Invisible

            Show-Header
            if ($invisible.Count -gt 0) {
                Write-Line ('  ' + (Get-T 'PointerNotVisible')) 'Red'
                Wait-AnyKey
                return
            }

            Write-Log ('Dispatch pointers ready: {0} pointers' -f $pointers.Count)
            for ($i = 0; $i -lt $targets.Count; $i++) {
                $t = $targets[$i]
                Write-Line ('  ' + ((Get-T 'PointerRecordStep') -f ($i + 1), $targets.Count) + '  ' + ('({0}, {1})' -f $t.X, $t.Y)) 'Green'
            }
            if ($mailBox) { Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green' }
            Write-Host ''
            Write-Line ('  ' + (Get-T 'PointerHomeHint')) 'DarkGray'
            Write-Line ('  ' + (Get-T 'PointerRunHint')) 'DarkGray'
            Write-Host ''
        }

        if (-not (Start-AutomationCountdown -CountdownKey 'DispatchCountdown')) {
            return
        }

        # 主循环：逐条 粘贴邮件号 -> 统一间隔后回车 -> 假指针按统一间隔依次点击 -> 条与条之间按统一间隔
        $run = Invoke-AutomationRun -Items @($valid) -Pointers $pointers -Targets $targets -MailBox $mailBox -HomeX $homeX -HomeY $homeY -GapSeconds $clickGapSeconds -DelayMs $delayMs -LogLabel 'Dispatch' -RunningKey 'DispatchRunning'

        Write-AutomationSummary -Pasted $run.Pasted -Total $valid.Count -NextIndex $run.NextIndex -Items @($valid) -SourcePath $file -Skipped $skipped -StartTime $startTime -LogLabel 'Dispatch' -StoppedKey 'DispatchStopped' -DoneKey 'DispatchDone' -RemainingKey 'DispatchRemaining' -SkippedKey 'DispatchSkipped'
    }
    finally {
        Close-Pointers -HostForm $hostForm -Pointers $pointers
        Exit-KeyIntercept
    }

    Write-Host ''
    if (-not $NoPause) {
        Write-Line ('  ' + (Get-T 'PressEnter')) 'DarkGray'
        [void](Read-InputLine)
    }
    Write-Log 'Dispatch flow finished'
}

# 等待配发确认：Enter 确认 / Esc 取消 / 30 秒超时取消；非交互读一行即确认
function Wait-DispatchConfirm {
    if (-not (Test-InteractiveConsole)) {
        $line = Read-InputLine
        return $true
    }
    $deadline = (Get-Date).AddSeconds(30)
    # 清掉上层流程残留的缓冲按键，避免误把残留 Esc 当成"取消确认"
    Clear-BufferedKeys
    while ($true) {
        if ([Console]::KeyAvailable) {
            $key = [Console]::ReadKey($true)
            if ($key.Key -eq [ConsoleKey]::Enter) { return $true }
            if ($key.Key -eq [ConsoleKey]::Escape) { return $false }
        }
        if ((Get-Date) -ge $deadline) { return $false }
        Start-Sleep -Milliseconds 50
    }
}

# 间隔等待：到时 'done'，空格暂停 'paused'，Esc 'abort'；暂停时间不计入间隔；暂停/继续文案键可由调用方按功能传入（默认配发文案）
function Wait-PauseAwareInterval {
    param([double]$Seconds, [int]$Index, [int]$Total, [string]$PausedKey = 'DispatchPaused', [string]$ResumeKey = 'DispatchResume')

    $start = Get-Date
    while ($true) {
        try { Get-KeyDownFlags } catch { }
        if ($Script:EscapePressed) {
            $Script:EscapePressed = $false
            $Script:DispatchAborted = $true
            return 'abort'
        }
        if ($Script:SpacePressed) {
            $Script:SpacePressed = $false
            Write-Line ('  ' + ((Get-T $PausedKey) -f $Index, $Total)) 'DarkYellow'
            Write-Log ('Dispatch paused at {0}/{1}' -f $Index, $Total)
            $pausedAt = Get-Date
            while ($true) {
                try { Get-KeyDownFlags } catch { }
                if ($Script:EscapePressed) {
                    $Script:EscapePressed = $false
                    $Script:DispatchAborted = $true
                    return 'abort'
                }
                if ($Script:SpacePressed) {
                    $Script:SpacePressed = $false
                    break
                }
                Start-Sleep -Milliseconds 50
            }
            $start = $start.Add(((Get-Date) - $pausedAt))
            Write-Line ('  ' + ((Get-T $ResumeKey) -f $Index, $Total)) 'DarkGreen'
            Write-Log ('Dispatch resumed at {0}/{1}' -f $Index, $Total)
            return 'paused'
        }
        if (((Get-Date) - $start).TotalMilliseconds -ge ($Seconds * 1000)) { return 'done' }
        Start-Sleep -Milliseconds 40
    }
}
