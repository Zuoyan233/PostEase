# PostEase - mail modify assist
# ========== 邮件修改辅助：复用下段辅助框架；每个指针额外记录"命中后粘贴内容"与"粘贴后是否补回车"，每条末尾发送 Alt+S 保存 ==========

# 手动录制完成后询问是否把指针预设（坐标+粘贴值+回车标志）与邮件号输入框坐标写入 settings（y 保存 / 其它仅本次生效）；调用方先 Show-Header
function Read-SaveModifyPreset {
    param([object[]]$Targets, [object]$MailBox = $null, [string]$LogLabel)

    $savePrompt = '  ' + (Get-T 'SaveCoordinatesPrompt')
    $saved = $false
    while ($true) {
        $answer = Read-InputLine $savePrompt
        if ($null -eq $answer) {
            Write-Line ('  ' + (Get-T 'CoordinatesNotSaved')) 'DarkGray'
            Write-Log ('{0} pointer presets not saved (no input)' -f $LogLabel)
            break
        }
        $answer = $answer.Trim()
        if ($answer -match '^[yY]$') {
            $saved = $true
            break
        }
        if ($answer -match '^[nN]$' -or [string]::IsNullOrWhiteSpace($answer)) {
            Write-Line ('  ' + (Get-T 'CoordinatesNotSaved')) 'DarkGray'
            Write-Log ('{0} pointer presets not saved (user choice)' -f $LogLabel)
            break
        }
        Write-Log ('Invalid {0} save choice input: {1}' -f $LogLabel, $answer) 'WARN'
        Write-Line ('  ' + ((Get-T 'SaveChoiceInvalid') -f $answer)) 'Red'
    }
    if ($saved) {
        $pairs = ($Targets | ForEach-Object {
            $safeValue = ([string]$_.Value) -replace '[(),]', ''
            '({0},{1},{2},{3})' -f [int]$_.X, [int]$_.Y, $safeValue, ($(if ($_.EnterAfter) { 1 } else { 0 }))
        }) -join ','
        Update-SettingValue -Key 'ModifyPresetCoordinates' -Value $pairs
        # 同步当前会话内存变量：不重启脚本，下次进入该功能即按预设生效
        $Script:ModifyPresetCoordinates = $pairs
        Write-Log ('{0} pointer presets saved to settings (ModifyPresetCoordinates): {1}' -f $LogLabel, $pairs)
        $mailBoxSaved = $false
        if ($MailBox) {
            $mbPair = '({0},{1})' -f [int]$MailBox.X, [int]$MailBox.Y
            Update-SettingValue -Key 'ModifyMailBoxCoordinates' -Value $mbPair
            $Script:ModifyMailBoxCoordinates = $mbPair
            Write-Log ('{0} mail input box coordinate saved to settings (ModifyMailBoxCoordinates): {1}' -f $LogLabel, $mbPair)
            $mailBoxSaved = $true
        }
        # 同时保存了邮件号输入框坐标时明确说明，避免误以为只保存了指针坐标
        if ($mailBoxSaved) {
            Write-Line ('  ' + ((Get-T 'CoordinatesAndMailBoxSaved') -f $Targets.Count)) 'Green'
        }
        else {
            Write-Line ('  ' + ((Get-T 'CoordinatesSaved') -f $Targets.Count)) 'Green'
        }
    }
    Write-Host ''
}

# 邮件修改辅助准备菜单：有预设指针时隐藏指针数量项，否则显示：指针数量（借标识邮件）/ 选择表格 / 开始修改 / 返回主页
function Show-ModifyMenu {
    param([ref]$PointerCount, [ref]$ModifyFile, [bool]$HasPreset)

    $lastIndex = 0
    while ($true) {
        Show-Header
        Write-Host ('  ' + (Get-T 'ModifyMenuTitle')) -ForegroundColor White

        $items = New-Object System.Collections.ArrayList
        $actions = New-Object System.Collections.ArrayList # 0=指针数量 1=选择表格 2=开始修改 3=返回主页
        if (-not $HasPreset) {
            [void]$items.Add(((Get-T 'MailMarkerMenuItemCount') -f $PointerCount.Value))
            [void]$actions.Add(0)
        }
        [void]$items.Add(((Get-T 'DispatchMenuItemSource') + '  ->  ' + (Get-FileDisplayName $ModifyFile.Value)))
        [void]$actions.Add(1)
        $ready = -not [string]::IsNullOrWhiteSpace($ModifyFile.Value)
        $startLabel = (Get-T 'ModifyMenuItemStart')
        if (-not $ready) { $startLabel += '  [' + (Get-T 'QueryFileUnset') + ']' }
        [void]$items.Add($startLabel)
        [void]$actions.Add(2)
        [void]$items.Add((Get-T 'DispatchMenuItemBack'))
        [void]$actions.Add(3)

        if ($lastIndex -ge $items.Count) { $lastIndex = $items.Count - 1 }
        $index = Show-ArrowMenu -Title $null -Items $items.ToArray() -SelectedIndex $lastIndex
        Write-Log ('Modify menu selection: {0}' -f $index)
        $lastIndex = [Math]::Max($index, 0)

        switch ($actions[$index]) {
            0 {
                $PointerCount.Value = Read-PointerCount -StartCount $PointerCount.Value -Title (Get-T 'ModifyMenuTitle')
            }
            1 {
                $picked = Get-ExcelFileFromDialog -Title (Get-T 'DispatchMenuItemSource')
                if ([string]::IsNullOrWhiteSpace($picked)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
                    Write-Log 'Modify file selection cancelled' 'WARN'
                    Wait-AnyKey
                }
                elseif (-not (Test-Path -LiteralPath $picked -PathType Leaf)) {
                    Write-Host ''
                    Write-Line ('  ' + ((Get-T 'FileNotFound') -f $picked)) 'Red'
                    Write-Log ('Modify file not found: {0}' -f $picked) 'ERROR'
                    Wait-AnyKey
                }
                else {
                    $ModifyFile.Value = $picked
                    Write-Log ('Modify file set: {0}' -f $picked)
                }
            }
            2 {
                if ([string]::IsNullOrWhiteSpace($ModifyFile.Value)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'ModifyFileRequired')) 'Red'
                    Write-Log 'Modify start blocked: no workbook selected' 'WARN'
                    Wait-AnyKey
                }
                else {
                    return $true
                }
            }
            default {
                Write-Log 'Modify menu exited'
                return $false
            }
        }
    }
}

# 邮件修改辅助主流程：准备菜单 -> 逐个录制指针（坐标 -> 命中后粘贴内容 -> 是否补回车） -> 操作间隔询问
# -> 读表格邮件号 -> 预览确认 -> 3 秒倒数 -> 逐条：粘贴邮件号 -> 回车 -> 指针依次点击并粘贴各自内容（按需补回车） -> Alt+S 保存 -> 下一条
function Invoke-ModifyAssist {
    Write-Log 'Modify assist started'

    Initialize-PointerNative
    if (-not $Script:KeyMonitorReady) {
        Write-Log 'Modify assist cannot start: global keyboard hook is unavailable' 'WARN'
        Show-Header
        Write-Line ('  ' + (Get-T 'DispatchNonInteractive')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        return
    }

    [void](Enter-KeyIntercept)

    $pointerCount = $Script:PointerMinCount
    $file = ''

    # 解析 settings 预设指针（ModifyPresetCoordinates，格式：(999,999,粘贴值,回车1或0)...）；非空则跳过手动录制，指针数 = 组数，且菜单隐藏指针数量项
    $presetTargets = @()
    if (-not [string]::IsNullOrWhiteSpace($Script:ModifyPresetCoordinates)) {
        $presetTargets = @(ConvertFrom-PresetCoordinatePairs -Value $Script:ModifyPresetCoordinates -LogLabel 'Modify' -TooManyKey 'SegmentPresetTooMany' -WithValue)
    }

    $menuResult = Show-ModifyMenu -PointerCount ([ref]$pointerCount) -ModifyFile ([ref]$file) -HasPreset ($presetTargets.Count -gt 0)
    if (-not $menuResult) {
        Exit-KeyIntercept
        return
    }

    if ($pointerCount -lt 1) { $pointerCount = 1 }
    if ($pointerCount -gt $Script:PointerMaxCount) { $pointerCount = $Script:PointerMaxCount }

    # 邮件号输入框坐标：先于指针设置采集（预设无则手动录）；每条开始前点击这里恢复焦点，避免上一条 Alt+S/回车后焦点丢失
    $mailBox = Get-MailBoxCoordinateFromSettings -Value $Script:ModifyMailBoxCoordinates
    if ($mailBox) {
        Write-Log ('Modify mail input box coordinate loaded from settings: {0},{1}' -f $mailBox.X, $mailBox.Y)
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
        $mbPoint = Read-MailBoxCoordinateStep -LogLabel 'Modify'
        if ($mbPoint -eq 'Esc') {
            Write-Log 'Modify assist cancelled by Esc while recording the mail input box coordinate' 'WARN'
            Exit-KeyIntercept
            Wait-EscReleased
            return
        }
        if ($null -eq $mbPoint) {
            Show-Header
            Write-Line ('  ' + (Get-T 'PointerTimeoutOut')) 'Yellow'
            Write-Log 'Modify assist timed out while recording the mail input box coordinate' 'WARN'
            Wait-AnyKey
            Exit-KeyIntercept
            Reset-KeyFlags
            return
        }
        $mailBox = @{ X = $mbPoint.X; Y = $mbPoint.Y }
        Write-Log ('Modify mail input box coordinate: {0},{1}' -f $mailBox.X, $mailBox.Y)

        # 与指针录制一致：显示记录成功提示并等待确认，随后进入指针录制
        Show-Header
        Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green'
        Write-Host ''
        Write-Line ('  ' + (Get-T 'PointerMailBoxRecordedHint')) 'DarkGray'
        Restore-ConsoleFocus
        if (Test-InteractiveConsole) {
            try { [void][Console]::ReadKey($true) } catch { [void](Read-InputLine) }
        }
    }

    if ($presetTargets.Count -gt 0) {
        # 预设指针生效：指针数 = 组数，跳过手动录制
        $targets = $presetTargets
        $pointerCount = $targets.Count
        Write-Log ('Modify preset pointers applied: {0} pointers, manual recording skipped' -f $pointerCount)
        Show-Header
        if ($mailBox) {
            Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green'
            Write-Host ''
        }
        Write-Line ('  ' + ((Get-T 'ModifyPresetUsing') -f $pointerCount)) 'Cyan'
        Write-Host ''
        $manualRecorded = $false
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $t = $targets[$i]
            $enterText = Get-T 'ModifyEnterNo'
            if ($t.EnterAfter) { $enterText = Get-T 'ModifyEnterYes' }
            Write-Line ('  ' + ((Get-T 'ModifyPresetPoint') -f ($i + 1), $t.X, $t.Y, $t.Value, $enterText)) 'Green'
        }
        Write-Host ''
        Wait-AnyKey
    }
    else {
        # 预设指针为空或无有效组：按序逐个手动采集（坐标 20 秒内点击，随后输入粘贴内容与回车标志，Esc 返回主页）
        $targets = @()
        for ($i = 0; $i -lt $pointerCount; $i++) {
            $pointerNo = $i + 1
            $point = Read-PointerClickCoordinate -Title (Get-T 'PointerRecordTitle') -StepTitle ((Get-T 'PointerRecordStep') -f $pointerNo, $pointerCount) -Prompt (Get-T 'PointerPromptFirst')
            if ($point -eq 'Esc') {
                Write-Log ('Modify assist cancelled by Esc while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                Exit-KeyIntercept
                Wait-EscReleased
                return
            }
            if ($null -eq $point) {
                Show-Header
                Write-Line ('  ' + (Get-T 'PointerTimeoutOut')) 'Yellow'
                Write-Log ('Modify assist timed out while recording coordinate for pointer {0}' -f $pointerNo) 'WARN'
                Wait-AnyKey
                Exit-KeyIntercept
                Reset-KeyFlags
                return
            }
            Write-Log ('Modify pointer {0} coordinate: {1},{2}' -f $pointerNo, $point.X, $point.Y)

            # 命中后要粘贴的内容（可留空 = 仅点击）与是否补按回车；录制坐标后焦点已被抢回控制台
            Show-Header
            Write-Line ('  ' + ((Get-T 'PointerRecorded') -f $pointerNo, $point.X, $point.Y)) 'Green'
            Write-Host ''
            $pointerValue = Read-InputLine ('  ' + ((Get-T 'ModifyValuePrompt') -f $pointerNo))
            if ($null -eq $pointerValue) { $pointerValue = '' }
            $pointerValue = $pointerValue.Trim()
            # 第一问回答后立即反馈：留空 = 仅点击不粘贴，直接进入下一问，避免用户不知是否生效
            if ([string]::IsNullOrEmpty($pointerValue)) {
                Write-Line ('  ' + (Get-T 'ModifyPasteEmpty')) 'DarkGray'
            }
            else {
                Write-Line ('  ' + ((Get-T 'ModifyPasteSet') -f $pointerValue)) 'DarkGray'
            }
            $enterAfter = $false
            Write-Host ''
            $enterAnswer = Read-InputLine ('  ' + ((Get-T 'ModifyEnterPrompt') -f $pointerNo))
            if ($enterAnswer -match '^[yY]$') { $enterAfter = $true }
            # 第二问回答后立即反馈：非 y 一律视为不需要补回车；留在本页，不翻页
            $enterText = Get-T 'ModifyEnterNo'
            if ($enterAfter) { $enterText = Get-T 'ModifyEnterYes' }
            Write-Line ('  ' + ((Get-T 'ModifyEnterSet') -f $enterText)) 'DarkGray'
            Write-Log ('Modify pointer {0} config: paste="{1}", enterAfter={2}' -f $pointerNo, $pointerValue, $enterAfter)

            $targets += @{ X = $point.X; Y = $point.Y; Value = $pointerValue; EnterAfter = $enterAfter }

            Write-Host ''
            if ($pointerNo -lt $pointerCount) {
                Write-Line ('  ' + (Get-T 'PointerNextHint')) 'DarkGray'
            }
            else {
                Write-Line ('  ' + (Get-T 'PointerAllRecorded')) 'DarkGray'
            }
            Restore-ConsoleFocus
            if (Test-InteractiveConsole) {
                try { [void][Console]::ReadKey($true) } catch { [void](Read-InputLine) }
            }
        }
        $manualRecorded = $true
    }

    # 询问页：先问是否保存指针预设（仅手动录制），再问指针操作间隔，之后才读取表格
    Show-Header
    if ($manualRecorded) {
        Read-SaveModifyPreset -Targets $targets -MailBox $mailBox -LogLabel 'Modify'
    }
    # 操作间隔仅本次运行生效：输入值存局部变量，不覆盖 settings 默认值，重进功能仍显示 settings 默认
    $modifyGapSeconds = $Script:ModifyClickGapSeconds
    if (Test-InteractiveConsole) {
        $modifyGapSeconds = Read-PointerIntervalSeconds -DefaultSeconds $Script:ModifyClickGapSeconds -LogLabel 'Modify'
        Wait-EnterKey
    }

    # 表格：菜单里没选则现在选，再读取邮件号
    if ([string]::IsNullOrWhiteSpace($file)) {
        $picked = Get-ExcelFileFromDialog -Title (Get-T 'DispatchMenuItemSource')
        if ([string]::IsNullOrWhiteSpace($picked)) {
            Write-Host ''
            Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
            Write-Log 'Modify assist cancelled: no workbook chosen' 'WARN'
            Wait-AnyKey
            Exit-KeyIntercept
            return
        }
        $file = $picked
    }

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
        Write-LogError 'Modify assist aborted while reading the workbook' $_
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
        Write-Line ((Get-T 'ModifySkipped') -f $skipped.Count) 'Yellow'
        Write-Log ('Modify assist skipped abnormal entries: {0}' -f $skipped.Count) 'WARN'
    }
    Write-Log ('Modify queue: source entries={0}, valid unique={1}, duplicates removed={2}, skipped={3}' -f $data.Entries.Count, $valid.Count, $dupCount, $skipped.Count)

    if ($valid.Count -eq 0) {
        Write-Host ''
        Write-Line ('  ' + (Get-T 'ModifyNoItems')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        Exit-KeyIntercept
        return
    }

    Write-Host ''
    Write-Line ('  ' + ((Get-T 'ModifyPreviewHead') -f ([Math]::Min($valid.Count, 10)))) 'White'
    $previewCount = [Math]::Min($valid.Count, 10)
    for ($i = 0; $i -lt $previewCount; $i++) {
        Write-Host ('  {0,-6} {1}' -f ($i + 1), $valid[$i].Tracking) -ForegroundColor Gray
    }
    if ($valid.Count -gt $previewCount) {
        Write-Line ('  ' + ((Get-T 'DispatchMoreItems') -f ($valid.Count - $previewCount))) 'DarkGray'
    }

    if (-not (Confirm-AutomationRun -ItemCount $valid.Count -PauseHintKey 'DispatchPauseHint' -ConfirmKey 'ModifyConfirm' -LogLabel 'Modify assist')) {
        Exit-KeyIntercept
        return
    }

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false

    # 指针操作间隔使用本次运行输入值（默认 1.2 秒：回车后 1.2 秒首个指针，之后每间隔一个指针）
    $clickGapSeconds = $modifyGapSeconds
    if ($clickGapSeconds -lt 0.1 -or $clickGapSeconds -gt 60) { $clickGapSeconds = 1.2 }
    $delayMs = $Script:PointerClickDelayMs

    $cursor = [ChinaPostMarkerNative]::Cursor()
    $homeX = $cursor.X
    $homeY = $cursor.Y

    $scale = Get-PointerDpiScale

    $hostForm = $null
    $pointers = @()
    $startTime = Get-Date

    try {
        $set = New-PointerSet -Targets $targets -Scale $scale -HomeX $homeX -HomeY $homeY -LogLabel 'Modify'
        $hostForm = $set.HostForm
        $pointers = $set.Pointers
        $invisible = $set.Invisible

        Show-Header
        if ($invisible.Count -gt 0) {
            Write-Line ('  ' + (Get-T 'PointerNotVisible')) 'Red'
            Wait-AnyKey
            return
        }

        Write-Log ('Modify pointers ready: {0} pointers' -f $pointerCount)
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $t = $targets[$i]
            $enterText = Get-T 'ModifyEnterNo'
            if ($t.EnterAfter) { $enterText = Get-T 'ModifyEnterYes' }
            Write-Line ('  ' + ((Get-T 'ModifyPresetPoint') -f ($i + 1), $t.X, $t.Y, $t.Value, $enterText)) 'Green'
        }
        if ($mailBox) { Write-Host ''; Write-Line ('  ' + ((Get-T 'ModifyMailBoxOk') -f $mailBox.X, $mailBox.Y)) 'Green' }
        Write-Host ''
        Write-Line ('  ' + (Get-T 'PointerHomeHint')) 'DarkGray'
        Write-Line ('  ' + (Get-T 'PointerRunHint')) 'DarkGray'
        Write-Host ''

        if (-not (Start-AutomationCountdown -CountdownKey 'ModifyCountdown')) {
            return
        }

        # 主循环：逐条 粘贴邮件号 -> 回车 -> 指针依次点击并粘贴各自内容（按需补回车）-> Alt+S 保存（条末动作）
        $run = Invoke-AutomationRun `
            -Items @($valid) -Pointers $pointers -Targets $targets -MailBox $mailBox `
            -HomeX $homeX -HomeY $homeY -GapSeconds $clickGapSeconds -DelayMs $delayMs `
            -LogLabel 'Modify' -RunningKey 'ModifyRunning' `
            -PausedKey 'ModifyPaused' -ResumeKey 'ModifyResume' `
            -AfterClick { param($Target, $Pointer, $Index) Invoke-PointerValuePaste -Target $Target -Pointer $Pointer -Index $Index -LogLabel 'Modify' } `
            -AfterItem {
                param($Entry, $Index, $GapSeconds, $Total)
                Write-Line ('  ' + (Get-T 'ModifySaving')) 'DarkGray'
                if (-not (Send-KeysToTarget -Keys '%s')) {
                    Write-Log ('Modify Alt+S failed for {0}' -f $Entry.Tracking) 'ERROR'
                }
                else {
                    Write-Log ('Modify Alt+S sent: index={0}, tracking={1}' -f $Index, $Entry.Tracking)
                    for ($e = 1; $e -le 2; $e++) {
                        $waitResult = Wait-PauseAwareInterval -Seconds $GapSeconds -Index $Index -Total $Total -PausedKey 'ModifyPaused' -ResumeKey 'ModifyResume'
                        if ($waitResult -eq 'abort') { return }
                        if ($Script:DispatchAborted) { return }
                        if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
                            Write-Log ('Modify save enter {0} failed for {1}' -f $e, $Entry.Tracking) 'ERROR'
                        }
                        else {
                            Write-Log ('Modify save enter {0} sent: index={1}' -f $e, $Index)
                        }
                    }
                }
            }

        Write-AutomationSummary -Pasted $run.Pasted -Total $valid.Count -NextIndex $run.NextIndex -Items @($valid) -SourcePath $file -Skipped $skipped -StartTime $startTime -LogLabel 'Modify assist' -StoppedKey 'ModifyStopped' -DoneKey 'ModifyDone' -RemainingKey 'ModifyRemaining' -SkippedKey 'ModifySkipped'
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
        Write-Log 'Modify assist flow finished'
    }
}

