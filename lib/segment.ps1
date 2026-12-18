# PostEase - mailbox coord and segment assist
# ---------- 邮件号输入框坐标：配发/下段/修改各自独立 settings 键，共用解析/采集/聚焦点击辅助 ----------

# 解析 settings 值中的邮件号输入框坐标 (999,999)；无有效组返回 $null
function Get-MailBoxCoordinateFromSettings {
    param([string]$Value)

    if (-not [string]::IsNullOrWhiteSpace($Value)) {
        $mm = [regex]::Match($Value, '\(\s*(\d+)\s*,\s*(\d+)\s*\)')
        if ($mm.Success) {
            return @{ X = [int]$mm.Groups[1].Value; Y = [int]$mm.Groups[2].Value }
        }
    }
    return $null
}

# 采集邮件号输入框坐标（20 秒内点击）；返回 hashtable / 'Esc' / $null(超时)，退出处理由调用方按各自流程负责
function Read-MailBoxCoordinateStep {
    param([string]$LogLabel)

    $point = Read-PointerClickCoordinate -StepTitle (Get-T 'ModifyMailBoxTitle') -StepColor '' -Prompt (Get-T 'ModifyMailBoxPrompt')
    if ($point -is [hashtable]) {
        Write-Log ('{0} mail input box coordinate: {1},{2}' -f $LogLabel, $point.X, $point.Y)
    }
    return $point
}

# 邮件号输入框聚焦点击：光标瞬移→单击→飞回原位；$MailBox 为 $null 时不执行
function Invoke-MailBoxFocusClick {
    param([object]$MailBox, [int]$HomeX, [int]$HomeY, [int]$DelayMs, [string]$LogLabel, [int]$Index)

    if (-not $MailBox) { return }
    Write-Line ('  ' + (Get-T 'ModifyFocusing')) 'DarkGray'
    [void][ChinaPostMarkerNative]::SetCursorPos($MailBox.X, $MailBox.Y)
    if ($DelayMs -gt 0) { Start-Sleep -Milliseconds $DelayMs }
    [ChinaPostMarkerNative]::LeftClick()
    Start-Sleep -Milliseconds 60
    [void][ChinaPostMarkerNative]::SetCursorPos($HomeX, $HomeY)
    Write-Log ('{0} focus click: index={1}, mailbox=({2},{3})' -f $LogLabel, $Index, $MailBox.X, $MailBox.Y)
}

# 手动录制完成后询问是否把坐标写入 settings（y 保存 / 其它仅本次生效）；仅手动录制路径调用；应由调用方先 Show-Header，把本问与间隔问放在同一页
function Read-SaveCoordinatesChoice {
    param([object[]]$Targets, [string]$SettingKey, [string]$LogLabel, [object]$MailBox = $null, [string]$MailBoxSettingKey = '')

    $savePrompt = '  ' + (Get-T 'SaveCoordinatesPrompt')
    $saved = $false
    while ($true) {
        $answer = Read-InputLine $savePrompt
        if ($null -eq $answer) {
            Write-Line ('  ' + (Get-T 'CoordinatesNotSaved')) 'DarkGray'
            Write-Log ('{0} pointer coordinates not saved (no input)' -f $LogLabel)
            break
        }
        $answer = $answer.Trim()
        if ($answer -match '^[yY]$') {
            $saved = $true
            break
        }
        if ($answer -match '^[nN]$' -or [string]::IsNullOrWhiteSpace($answer)) {
            Write-Line ('  ' + (Get-T 'CoordinatesNotSaved')) 'DarkGray'
            Write-Log ('{0} pointer coordinates not saved (user choice)' -f $LogLabel)
            break
        }
        Write-Log ('Invalid {0} save choice input: {1}' -f $LogLabel, $answer) 'WARN'
        Write-Line ('  ' + ((Get-T 'SaveChoiceInvalid') -f $answer)) 'Red'
    }
    if ($saved) {
        $pairs = ($Targets | ForEach-Object { '({0},{1})' -f [int]$_.X, [int]$_.Y }) -join ','
        Update-SettingValue -Key $SettingKey -Value $pairs
        # 同步当前会话内存变量：不重启脚本，下次进入该功能即按预设坐标生效
        Set-Variable -Name $SettingKey -Value $pairs -Scope Script
        $mailBoxSaved = $false
        if ($MailBox -and $MailBoxSettingKey) {
            $mbPair = '({0},{1})' -f [int]$MailBox.X, [int]$MailBox.Y
            Update-SettingValue -Key $MailBoxSettingKey -Value $mbPair
            Set-Variable -Name $MailBoxSettingKey -Value $mbPair -Scope Script
            Write-Log ('{0} mail input box coordinate saved to settings ({1}): {2}' -f $LogLabel, $MailBoxSettingKey, $mbPair)
            $mailBoxSaved = $true
        }
        # 同时保存了邮件号输入框坐标时明确说明，避免误以为只保存了指针坐标
        if ($mailBoxSaved) {
            Write-Line ('  ' + ((Get-T 'CoordinatesAndMailBoxSaved') -f $Targets.Count)) 'Green'
        }
        else {
            Write-Line ('  ' + ((Get-T 'CoordinatesSaved') -f $Targets.Count)) 'Green'
        }
        Write-Log ('{0} pointer coordinates saved to settings ({1}): {2}' -f $LogLabel, $SettingKey, $pairs)
    }
    # 与下一个询问（指针间隔）之间空两行，避免两问贴在一起
    Write-Host ''
}

# ---------- 下段辅助：复用标识邮件假指针与自动配发邮件粘贴/按键原语 ----------

# 下段辅助准备菜单：假指针开关实时读取 $Script:SegmentEnablePointers（菜单内切换立即生效）；开关关闭或预设坐标存在时隐藏指针数量项；其余：选择表格 / 开始下段 / 返回主页
function Show-SegmentMenu {
    param([ref]$PointerCount, [ref]$SegmentFile, [bool]$HasPreset)

    $lastIndex = 0
    while ($true) {
        Show-Header
        Write-Host ('  ' + (Get-T 'SegmentMenuTitle')) -ForegroundColor White

        $items = New-Object System.Collections.ArrayList
        $actions = New-Object System.Collections.ArrayList # 0=假指针开关 1=指针数量 2=选择表格 3=开始下段 4=返回主页
        $toggleLabel = (Get-T 'SwitchOn')
        if (-not $Script:SegmentEnablePointers) { $toggleLabel = (Get-T 'SwitchOff') }
        [void]$items.Add(((Get-T 'SegmentMenuItemPointerToggle') -f $toggleLabel))
        [void]$actions.Add(0)
        if ($Script:SegmentEnablePointers -and -not $HasPreset) {
            [void]$items.Add(((Get-T 'MailMarkerMenuItemCount') -f $PointerCount.Value))
            [void]$actions.Add(1)
        }
        [void]$items.Add(((Get-T 'DispatchMenuItemSource') + '  ->  ' + (Get-FileDisplayName $SegmentFile.Value)))
        [void]$actions.Add(2)
        $ready = -not [string]::IsNullOrWhiteSpace($SegmentFile.Value)
        $startLabel = (Get-T 'SegmentMenuItemStart')
        if (-not $ready) { $startLabel += '  [' + (Get-T 'QueryFileUnset') + ']' }
        [void]$items.Add($startLabel)
        [void]$actions.Add(3)
        [void]$items.Add((Get-T 'DispatchMenuItemBack'))
        [void]$actions.Add(4)

        if ($lastIndex -ge $items.Count) { $lastIndex = $items.Count - 1 }
        $index = Show-ArrowMenu -Title $null -Items $items.ToArray() -SelectedIndex $lastIndex
        Write-Log ('Segment menu selection: {0}' -f $index)
        $lastIndex = [Math]::Max($index, 0)

        switch ($actions[$index]) {
            0 {
                $Script:SegmentEnablePointers = -not $Script:SegmentEnablePointers
                $settingValue = 'false'
                if ($Script:SegmentEnablePointers) { $settingValue = 'true' }
                Update-SettingValue -Key 'SegmentEnablePointers' -Value $settingValue
                Write-Log ('Segment pointer switch toggled: {0}' -f $settingValue)
            }
            1 {
                $PointerCount.Value = Read-PointerCount -StartCount $PointerCount.Value -Title (Get-T 'SegmentMenuTitle')
            }
            2 {
                $picked = Get-ExcelFileFromDialog -Title (Get-T 'DispatchMenuItemSource')
                if ([string]::IsNullOrWhiteSpace($picked)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
                    Write-Log 'Segment file selection cancelled' 'WARN'
                    Wait-AnyKey
                }
                elseif (-not (Test-Path -LiteralPath $picked -PathType Leaf)) {
                    Write-Host ''
                    Write-Line ('  ' + ((Get-T 'FileNotFound') -f $picked)) 'Red'
                    Write-Log ('Segment file not found: {0}' -f $picked) 'ERROR'
                    Wait-AnyKey
                }
                else {
                    $SegmentFile.Value = $picked
                    Write-Log ('Segment file set: {0}' -f $picked)
                }
            }
            3 {
                if ([string]::IsNullOrWhiteSpace($SegmentFile.Value)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'SegmentFileRequired')) 'Red'
                    Write-Log 'Segment start blocked: no workbook selected' 'WARN'
                    Wait-AnyKey
                }
                else {
                    return $true
                }
            }
            default {
                Write-Log 'Segment menu exited'
                return $false
            }
        }
    }
}

# 下段辅助主流程：准备菜单（含假指针开关）-> 开关开启时逐个记录指针坐标（关闭则只做粘贴与回车）-> 读表格邮件号
# -> 预览确认（即将配发 X 条有效邮件号，Enter 开始）-> 3 秒倒数（期间点击目标网页邮件号输入框）
# -> 逐条：粘贴邮件号 -> 第一次回车 -> 1 秒后假指针按 1 秒间隔依次点击（条末无回车）
function Invoke-SegmentAssist {
    Write-Log 'Segment assist started'

    Initialize-PointerNative
    if (-not $Script:KeyMonitorReady) {
        Write-Log 'Segment assist cannot start: global keyboard hook is unavailable' 'WARN'
        Show-Header
        Write-Line ('  ' + (Get-T 'DispatchNonInteractive')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        return
    }

    [void](Enter-KeyIntercept)

    $pointerCount = $Script:PointerMinCount
    $file = ''
    # 指针坐标列表：必须显式初始化为空数组，否则 @($null) 会得到 1 个元素、让"无指针"分支误创建指针
    $targets = @()

    # 解析 settings 预设坐标（SegmentPresetCoordinates，格式：(999,999),(999,999)...）；仅在假指针开关开启时生效，
    # 非空则跳过手动录制，指针数 = 坐标组数，且菜单隐藏指针数量项
    $presetTargets = @()
    if ($Script:SegmentEnablePointers -and -not [string]::IsNullOrWhiteSpace($Script:SegmentPresetCoordinates)) {
        $presetTargets = @(ConvertFrom-PresetCoordinatePairs -Value $Script:SegmentPresetCoordinates -LogLabel 'Segment' -TooManyKey 'SegmentPresetTooMany')
    }

    $menuResult = Show-SegmentMenu -PointerCount ([ref]$pointerCount) -SegmentFile ([ref]$file) -HasPreset ($presetTargets.Count -gt 0)
    if (-not $menuResult) {
        Exit-KeyIntercept
        return
    }

    # 菜单里可能刚切换了假指针开关：关闭则丢弃预设坐标走纯键盘下段；刚开启则按 settings 重新解析预设坐标
    if (-not $Script:SegmentEnablePointers) {
        $presetTargets = @()
    }
    elseif ($presetTargets.Count -eq 0 -and -not [string]::IsNullOrWhiteSpace($Script:SegmentPresetCoordinates)) {
        $presetTargets = @(ConvertFrom-PresetCoordinatePairs -Value $Script:SegmentPresetCoordinates -LogLabel 'Segment' -TooManyKey 'SegmentPresetTooMany' -Quiet)
    }

    if ($pointerCount -lt 1) { $pointerCount = 1 }
    if ($pointerCount -gt $Script:PointerMaxCount) { $pointerCount = $Script:PointerMaxCount }

    # 邮件号输入框坐标（SegmentMailBoxCoordinates）：仅在假指针开启时采集/使用（预设无则手动录）；每条开始前点击恢复焦点
    $mailBox = $null
    if ($Script:SegmentEnablePointers) {
        $mailBox = Get-MailBoxCoordinateFromSettings -Value $Script:SegmentMailBoxCoordinates
        if ($mailBox) {
            Write-Log ('Segment mail input box coordinate loaded from settings: {0},{1}' -f $mailBox.X, $mailBox.Y)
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
        if (-not $mailBox) {
            $mbPoint = Read-MailBoxCoordinateStep -LogLabel 'Segment'
            if ($mbPoint -eq 'Esc') {
                Write-Log 'Segment assist cancelled by Esc while recording the mail input box coordinate' 'WARN'
                Exit-KeyIntercept
                Wait-EscReleased
                return
            }
            if ($null -eq $mbPoint) {
                Show-Header
                Write-Line ('  ' + (Get-T 'PointerTimeoutOut')) 'Yellow'
                Write-Log 'Segment assist timed out while recording the mail input box coordinate' 'WARN'
                Wait-AnyKey
                Exit-KeyIntercept
                Reset-KeyFlags
                return
            }
            $mailBox = @{ X = $mbPoint.X; Y = $mbPoint.Y }
            Write-Log ('Segment mail input box coordinate: {0},{1}' -f $mailBox.X, $mailBox.Y)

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

    if ($presetTargets.Count -gt 0) {
        # 预设坐标生效：指针数 = 坐标组数，跳过手动录制
        $targets = $presetTargets
        $pointerCount = $targets.Count
        Write-Log ('Segment preset coordinates applied: {0} pointers, manual recording skipped' -f $pointerCount)
        Show-Header
        if ($mailBox) {
            Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green'
            Write-Host ''
        }
        Write-Line ('  ' + ((Get-T 'SegmentPresetUsing') -f $pointerCount)) 'Cyan'
        Write-Host ''
        $manualRecorded = $false
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $t = $targets[$i]
            Write-Line ('  ' + ((Get-T 'SegmentPresetPoint') -f ($i + 1), $t.X, $t.Y)) 'Green'
        }
        Write-Host ''
        Wait-AnyKey
    }
    elseif ($Script:SegmentEnablePointers -and (Test-InteractiveConsole)) {
        # 假指针开启且预设坐标为空：按序逐个手动采集坐标（限 20 秒，Esc 返回主页）
        $targets = @()
        for ($i = 0; $i -lt $pointerCount; $i++) {
            $pointerNo = $i + 1
            $point = Read-PointerClickCoordinate -Title (Get-T 'PointerRecordTitle') -StepTitle ((Get-T 'PointerRecordStep') -f $pointerNo, $pointerCount) -Prompt (Get-T 'PointerPromptFirst')
            if ($point -eq 'Esc') {
                Write-Log ('Segment assist cancelled by Esc while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                # 退出按键抢占，并等 Esc 松开、清空钩子/控制台残留，否则主菜单把它当"退出程序"
                Exit-KeyIntercept
                Wait-EscReleased
                return
            }
            if ($null -eq $point) {
                Show-Header
                Write-Line ('  ' + (Get-T 'PointerTimeoutOut')) 'Yellow'
                Write-Log ('Segment assist timed out while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                Wait-AnyKey
                Exit-KeyIntercept
                Reset-KeyFlags
                return
            }
            Write-Log ('Segment pointer {0} coordinate: {1},{2}' -f $pointerNo, $point.X, $point.Y)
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
        # 假指针关闭，或非交互环境且无预设坐标：不录制指针，只做粘贴与回车
        Write-Log 'Segment runs without pointers: switch off, or non-interactive console and no preset coordinates'
        $manualRecorded = $false
    }

    # 询问页：先问是否保存坐标（仅手动录制），再问操作间隔（与配发一致：交互环境无条件询问），之后才读取表格
    Show-Header
    if ($manualRecorded) {
        Read-SaveCoordinatesChoice -Targets $targets -SettingKey 'SegmentPresetCoordinates' -LogLabel 'Segment' -MailBox $mailBox -MailBoxSettingKey 'SegmentMailBoxCoordinates'
    }
    # 操作间隔仅本次运行生效：输入值存局部变量，不覆盖 settings 默认值，重进功能仍显示 settings 默认
    $segmentGapSeconds = $Script:SegmentClickGapSeconds
    if (Test-InteractiveConsole) {
        $segmentGapSeconds = Read-PointerIntervalSeconds -DefaultSeconds $Script:SegmentClickGapSeconds -LogLabel 'Segment'
        Wait-EnterKey
    }

    # 表格：菜单里没选则现在选，再读取邮件号
    if ([string]::IsNullOrWhiteSpace($file)) {
        $picked = Get-ExcelFileFromDialog -Title (Get-T 'DispatchMenuItemSource')
        if ([string]::IsNullOrWhiteSpace($picked)) {
            Write-Host ''
            Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
            Write-Log 'Segment assist cancelled: no workbook chosen' 'WARN'
            Wait-AnyKey
            Exit-KeyIntercept
            return
        }
        $file = $picked
    }

    # 询问页结束后清屏开新页：已选择 → 读表 → 统计 → 清单 → 确认行，本页内连续显示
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
        Write-LogError 'Segment assist aborted while reading the workbook' $_
        Wait-AnyKey
        Exit-KeyIntercept
        return
    }

    # 构建队列：与自动配发邮件一致（异常进 skipped，正常去重进 valid）
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $valid = New-Object System.Collections.ArrayList
    $skipped = New-Object System.Collections.ArrayList
    $dupCount = 0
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
        Write-Log ('Segment assist skipped abnormal entries: {0}' -f $skipped.Count) 'WARN'
    }
    Write-Log ('Segment queue: source entries={0}, valid unique={1}, duplicates removed={2}, skipped={3}' -f $data.Entries.Count, $valid.Count, $dupCount, $skipped.Count)

    if ($valid.Count -eq 0) {
        Write-Host ''
        Write-Line ('  ' + (Get-T 'DispatchNoItems')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        Exit-KeyIntercept
        return
    }

    # 预览接在询问页下方同页显示：下段在预览前必有"保存坐标 + 间隔询问"页，无需再清屏
    Write-Host ''
    Write-Line ('  ' + ((Get-T 'SegmentPreviewHead') -f ([Math]::Min($valid.Count, 10)))) 'White'
    $previewCount = [Math]::Min($valid.Count, 10)
    for ($i = 0; $i -lt $previewCount; $i++) {
        Write-Host ('  {0,-6} {1}' -f ($i + 1), $valid[$i].Tracking) -ForegroundColor Gray
    }
    if ($valid.Count -gt $previewCount) {
        Write-Line ('  ' + ((Get-T 'DispatchMoreItems') -f ($valid.Count - $previewCount))) 'DarkGray'
    }

    if (-not (Confirm-AutomationRun -ItemCount $valid.Count -PauseHintKey 'DispatchPauseHint' -ConfirmKey 'SegmentConfirm' -LogLabel 'Segment assist')) {
        Exit-KeyIntercept
        return
    }

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false

    # 指针点击间隔使用本次运行输入值（默认 1 秒：粘贴/回车/指针/条间全部使用统一间隔）；条末无第二次回车
    $clickGapSeconds = $segmentGapSeconds
    if ($clickGapSeconds -lt 0.1 -or $clickGapSeconds -gt 60) { $clickGapSeconds = 1 }
    $delayMs = $Script:PointerClickDelayMs

    $cursor = [ChinaPostMarkerNative]::Cursor()
    $homeX = $cursor.X
    $homeY = $cursor.Y

    $scale = Get-PointerDpiScale

    $hostForm = $null
    $pointers = @()
    $startTime = Get-Date

    try {
        if ($targets.Count -gt 0) {
            $set = New-PointerSet -Targets $targets -Scale $scale -HomeX $homeX -HomeY $homeY -LogLabel 'Segment'
            $hostForm = $set.HostForm
            $pointers = $set.Pointers
            $invisible = $set.Invisible

            Show-Header
            if ($invisible.Count -gt 0) {
                Write-Line ('  ' + (Get-T 'PointerNotVisible')) 'Red'
                Wait-AnyKey
                return
            }

            Write-Log ('Segment pointers ready: {0} pointers' -f $pointers.Count)
            for ($i = 0; $i -lt $targets.Count; $i++) {
                $t = $targets[$i]
                Write-Line ('  ' + ((Get-T 'PointerRecordStep') -f ($i + 1), $targets.Count) + '  ' + ('({0}, {1})' -f $t.X, $t.Y)) 'Green'
            }
            if ($mailBox) { Write-Host ''; Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green' }
            Write-Host ''
            Write-Line ('  ' + (Get-T 'PointerHomeHint')) 'DarkGray'
            Write-Line ('  ' + (Get-T 'PointerRunHint')) 'DarkGray'
            Write-Host ''
        }

        if (-not (Start-AutomationCountdown -CountdownKey 'DispatchCountdown')) {
            return
        }

        # 主循环：逐条 粘贴邮件号 -> 统一间隔 -> 回车 -> 假指针按统一间隔依次点击 -> 条间统一间隔（条末无第二次回车）
        $run = Invoke-AutomationRun -Items @($valid) -Pointers $pointers -Targets $targets -MailBox $mailBox -HomeX $homeX -HomeY $homeY -GapSeconds $clickGapSeconds -DelayMs $delayMs -LogLabel 'Segment' -RunningKey 'SegmentRunning'

        Write-AutomationSummary -Pasted $run.Pasted -Total $valid.Count -NextIndex $run.NextIndex -Items @($valid) -SourcePath $file -Skipped $skipped -StartTime $startTime -LogLabel 'Segment assist' -StoppedKey 'SegmentStopped' -DoneKey 'SegmentDone' -RemainingKey 'DispatchRemaining' -SkippedKey 'DispatchSkipped'
        Write-Host ''
    }
    finally {
        Close-Pointers -HostForm $hostForm -Pointers $pointers
        Exit-KeyIntercept
        if ($Script:DispatchAborted -and (Test-InteractiveConsole)) {
            while ([Console]::KeyAvailable) {
                try { [void][Console]::ReadKey($true) } catch { break }
            }
        }
        Wait-AnyKey
        Write-Log 'Segment assist flow finished'
    }
}

