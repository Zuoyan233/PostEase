# PostEase - lookup: export, lookup flow, dispatch file menu, region filter
# 导出遗漏清单为 result 下 CSV（UTF-8：序号/邮件号/源表行号/文件名）；失败抛错
function Export-Result {
    param([object[]]$Items, [string]$SourcePath)

    try {
        $resultDir = Join-Path $Script:RootDir 'result'
        if (-not (Test-Path -LiteralPath $resultDir -PathType Container)) {
            New-Item -ItemType Directory -Path $resultDir -Force | Out-Null
            Write-Log ('Result directory created: {0}' -f $resultDir)
        }

        $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
        $outFile = Join-Path $resultDir ("MissingTracking_$stamp.csv")

        $lines = New-Object System.Collections.ArrayList
        [void]$lines.Add(('"{0}","{1}","{2}","{3}"' -f (Get-T 'CsvHeaderIndex'), (Get-T 'CsvHeaderTracking'), (Get-T 'CsvHeaderSourceRow'), (Get-T 'CsvHeaderFile')))
        $i = 0
        foreach ($item in $Items) {
            $i++
            [void]$lines.Add(('{0},"=""{1}""",{2},"{3}"' -f $i, $item.Tracking, $item.Row, (Split-Path -Leaf $SourcePath)))
        }
        # UTF-8 必须 带 BOM，否则 Excel 按 ANSI 解码导致中文乱码
        [System.IO.File]::WriteAllLines($outFile, $lines, [System.Text.UTF8Encoding]::new($true))
        Write-Log ('Result exported: {0} ({1} rows)' -f $outFile, $Items.Count)
        return $outFile
    }
    catch {
        Write-LogError 'Failed to export the result file' $_
        throw
    }
}

# 路径转显示名：空显示"未选择"，否则只取文件名
function Get-FileDisplayName {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return (Get-T 'QueryFileUnset') }
    return (Split-Path -Leaf $Path)
}

# 查询文件选择界面：[ref] 回写两路径，两侧都选好后"开始对比"返回 $true
function Show-QueryFileMenu {
    param([ref]$SourcePath, [ref]$DispatchedPath)

    $lastIndex = 0
    while ($true) {
        Show-Header
        Write-Host ('  ' + (Get-T 'QueryMenuTitle')) -ForegroundColor White

        $sourceLabel = (Get-T 'QueryMenuItemSource') + '  ->  ' + (Get-FileDisplayName $SourcePath.Value)
        $dispatchedLabel = (Get-T 'QueryMenuItemDispatched') + '  ->  ' + (Get-FileDisplayName $DispatchedPath.Value)

        $bothReady = (-not [string]::IsNullOrWhiteSpace($SourcePath.Value)) -and (-not [string]::IsNullOrWhiteSpace($DispatchedPath.Value))
        $startLabel = (Get-T 'QueryMenuItemStart')
        if (-not $bothReady) { $startLabel += '  [' + (Get-T 'QueryFileUnset') + ']' }
        $backLabel = (Get-T 'QueryMenuItemBack')

        $items = @($sourceLabel, $dispatchedLabel, $startLabel, $backLabel)
        $index = Show-ArrowMenu -Title $null -Items $items -SelectedIndex $lastIndex
        Write-Log ('Query file menu selection: {0}' -f $index)
        $lastIndex = [Math]::Max($index, 0)

        switch ($index) {
            0 {
                $picked = Get-ExcelFileFromDialog -Title (Get-T 'DialogSource')
                if ([string]::IsNullOrWhiteSpace($picked)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
                    Write-Log 'Source file selection cancelled' 'WARN'
                    Wait-AnyKey
                }
                else {
                    $SourcePath.Value = $picked
                    Write-Log ('Source file set: {0}' -f $picked)
                }
            }
            1 {
                $picked = Get-ExcelFileFromDialog -Title (Get-T 'DialogDispatched')
                if ([string]::IsNullOrWhiteSpace($picked)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
                    Write-Log 'Dispatched file selection cancelled' 'WARN'
                    Wait-AnyKey
                }
                else {
                    $DispatchedPath.Value = $picked
                    Write-Log ('Dispatched file set: {0}' -f $picked)
                }
            }
            2 {
                $missing = @()
                if ([string]::IsNullOrWhiteSpace($SourcePath.Value)) { $missing += (Get-T 'QueryMissingFieldSource') }
                if ([string]::IsNullOrWhiteSpace($DispatchedPath.Value)) { $missing += (Get-T 'QueryMissingFieldDispatched') }

                if ($missing.Count -gt 0) {
                    Write-Host ''
                    Write-Line ('  ' + ((Get-T 'QueryStartBlocked') -f ($missing -join '、'))) 'Red'
                    Write-Line ('  ' + (Get-T 'QueryNeedBothFiles')) 'Yellow'
                    Write-Log 'Lookup start blocked, missing: source workbook, dispatched workbook' 'WARN'
                    Wait-AnyKey
                }
                else {
                    return $true
                }
            }
            default {
                Write-Log 'Query file menu exited'
                return $false
            }
        }
    }
}

# 查询主流程：定文件 -> 读号（源先去重、异常保留）-> HashSet 差集 -> 列明细并导出 CSV，结果存 $Script:LastResult
function Invoke-Lookup {
    $source = $SourceFile
    $dispatched = $DispatchedFile

    Write-Log 'Lookup started'

    if ([string]::IsNullOrWhiteSpace($source) -or [string]::IsNullOrWhiteSpace($dispatched)) {
        Write-Log 'Parameters incomplete, entering interactive file selection' 'WARN'
        $sourceRef = [ref]$source
        $dispatchedRef = [ref]$dispatched
        if (-not (Show-QueryFileMenu -SourcePath $sourceRef -DispatchedPath $dispatchedRef)) {
            Write-Log 'Lookup cancelled at the file selection menu'
            return
        }
        $source = $sourceRef.Value
        $dispatched = $dispatchedRef.Value
    }

    Write-Log ('Source file: {0}' -f $source)
    Write-Log ('Dispatched file: {0}' -f $dispatched)

    Show-Header
    Write-Line ('  ' + ((Get-T 'QuerySelected') -f (Split-Path -Leaf $source))) 'Cyan'
    Write-Line ('  ' + ((Get-T 'QuerySelected') -f (Split-Path -Leaf $dispatched))) 'Cyan'
    Write-Host ''
    try {
        $sourceData = Get-TrackingNumbersFromFile -Path $source
        $dispatchedData = Get-TrackingNumbersFromFile -Path $dispatched
    }
    catch {
        Write-Host ''
        Write-Line ('  ' + $_.Exception.Message) 'Red'
        Write-Host ''
        Write-LogError 'Lookup aborted while reading the workbooks' $_
        Wait-AnyKey
        return
    }

    Write-Line ('  ' + (Get-T 'Comparing')) 'Gray'

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $unique = New-Object System.Collections.ArrayList
    $dupCount = 0
    # 源文件内部去重：异常不进集合，正常按 HashSet 判重（忽略大小写）
    foreach ($entry in $sourceData.Entries) {
        if (-not $entry.Invalid -and $seen.Add($entry.Tracking)) {
            [void]$unique.Add($entry)
        }
        elseif (-not $entry.Invalid) {
            $dupCount++
        }
    }

    Write-Line ('  ' + ((Get-T 'DuplicateSelf') -f $dupCount)) 'Gray'
    Write-Line ('  ' + ((Get-T 'DispatchedCount') -f $dispatchedData.Entries.Count)) 'Gray'
    Write-Host ''
    Write-Log ('Comparison: source entries={0}, source unique={1}, duplicates removed={2}, dispatched entries={3}' -f $sourceData.Entries.Count, $unique.Count, $dupCount, $dispatchedData.Entries.Count)

    $dispatchedSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $dispatchedData.Entries) {
        [void]$dispatchedSet.Add($entry.Tracking)
    }

    $missing = New-Object System.Collections.ArrayList
    foreach ($entry in $unique) {
        if (-not $dispatchedSet.Contains($entry.Tracking)) {
            [void]$missing.Add($entry)
        }
        elseif ($seen.Contains($entry.Tracking)) {
            [void]$seen.Remove($entry.Tracking)
        }
    }

    # 异常号不参与匹配，仍进结果并标记供人工核对
    $invalidEntries = @()
    foreach ($entry in $sourceData.Entries) {
        if ($entry.Invalid) {
            $key = $entry.Raw
            if (-not ($missing | Where-Object { $_.Raw -eq $key })) {
                [void]$missing.Add($entry)
                $invalidEntries += $entry
            }
        }
    }

    $Script:LastResult = [pscustomobject]@{
        Source     = $source
        Dispatched = $dispatched
        Missing    = $missing
        Duplicates = $dupCount
    }

    Write-Rule '=' 64
    if ($missing.Count -gt 0) {
        Write-Line ('  ' + ((Get-T 'Found') -f $missing.Count)) 'Green'
        Write-Log ('Missing tracking numbers found: {0}' -f $missing.Count)
    }
    else {
        Write-Line ('  ' + (Get-T 'NoMissing')) 'Yellow'
        Write-Log 'No missing tracking number found'
    }
    Write-Rule '-' 64

    if ($missing.Count -gt 0) {
        # 屏幕最多列 200 条，完整结果仍全部导出 CSV
        Write-Line ('  ' + (Get-T 'DetailList')) 'White'
        $index = 0
        $shown = 0
        $displayLimit = 200
        foreach ($item in $missing) {
            $index++
            $flag = ''
            if ($item.Invalid) { $flag = '  [' + (Get-T 'InvalidShort') + ']' }
            $line = ('  {0,-6} {1,-20} row {2,-6}{3}' -f $index, $item.Tracking, $item.Row, $flag)
            if ($index -le $displayLimit) {
                Write-Host $line -ForegroundColor $(if ($item.Invalid) { 'DarkYellow' } else { 'Gray' })
            }
            $shown++
        }
        if ($shown -gt $displayLimit) {
            Write-Line ('  ... (' + $shown + ')') 'DarkGray'
        }
        Write-Rule '-' 64

        Write-Line ('  ' + (Get-T 'Saving')) 'Gray'
        try {
            $outFile = Export-Result -Items $missing -SourcePath $source
            Write-Line ('  ' + ((Get-T 'Saved') -f $outFile)) 'Cyan'
        }
        catch {
            Write-Line ('  ' + ((Get-T 'SaveFailed') -f $_.Exception.Message)) 'Red'
            Write-LogError 'Failed to export the result file' $_
        }
    }

    Write-Host ''
    if (-not $NoPause) {
        Write-Line ('  ' + (Get-T 'PressEnter')) 'DarkGray'
        [void](Read-InputLine)
    }
    Write-Log 'Lookup finished'
}

# 配发文件选择界面：假指针开关实时读取 $Script:DispatchEnablePointers（菜单内切换立即生效）；开关关闭或预设坐标存在时隐藏指针数量项；选好返回 $true，路径不存在提示错误
function Show-DispatchFileMenu {
    param([ref]$DispatchPath, [ref]$PointerCount)

    $lastIndex = 0
    while ($true) {
        Show-Header
        Write-Host ('  ' + (Get-T 'DispatchMenuTitle')) -ForegroundColor White

        $items = New-Object System.Collections.ArrayList
        $actions = New-Object System.Collections.ArrayList # 0=假指针开关 1=指针数量 2=选择表格 3=开始自动配发 4=返回主页
        $hasPreset = -not [string]::IsNullOrWhiteSpace($Script:DispatchPresetCoordinates)
        $toggleLabel = (Get-T 'SwitchOn')
        if (-not $Script:DispatchEnablePointers) { $toggleLabel = (Get-T 'SwitchOff') }
        [void]$items.Add(((Get-T 'DispatchMenuItemPointerToggle') -f $toggleLabel))
        [void]$actions.Add(0)
        if ($Script:DispatchEnablePointers -and -not $hasPreset) {
            [void]$items.Add(((Get-T 'MailMarkerMenuItemCount') -f $PointerCount.Value))
            [void]$actions.Add(1)
        }
        [void]$items.Add(((Get-T 'DispatchMenuItemSource') + '  ->  ' + (Get-FileDisplayName $DispatchPath.Value)))
        [void]$actions.Add(2)
        $ready = -not [string]::IsNullOrWhiteSpace($DispatchPath.Value)
        $startLabel = (Get-T 'DispatchMenuItemStart')
        if (-not $ready) { $startLabel += '  [' + (Get-T 'QueryFileUnset') + ']' }
        [void]$items.Add($startLabel)
        [void]$actions.Add(3)
        [void]$items.Add((Get-T 'DispatchMenuItemBack'))
        [void]$actions.Add(4)

        if ($lastIndex -ge $items.Count) { $lastIndex = $items.Count - 1 }
        $index = Show-ArrowMenu -Title $null -Items $items.ToArray() -SelectedIndex $lastIndex
        Write-Log ('Dispatch file menu selection: {0}' -f $index)
        $lastIndex = [Math]::Max($index, 0)

        switch ($actions[$index]) {
            0 {
                $Script:DispatchEnablePointers = -not $Script:DispatchEnablePointers
                $settingValue = 'false'
                if ($Script:DispatchEnablePointers) { $settingValue = 'true' }
                Update-SettingValue -Key 'DispatchEnablePointers' -Value $settingValue
                Write-Log ('Dispatch pointer switch toggled: {0}' -f $settingValue)
            }
            1 {
                $PointerCount.Value = Read-PointerCount -StartCount $PointerCount.Value -Title (Get-T 'DispatchMenuTitle')
            }
            2 {
                $picked = Get-ExcelFileFromDialog -Title (Get-T 'DispatchMenuItemSource')
                if ([string]::IsNullOrWhiteSpace($picked)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
                    Write-Log 'Dispatch file selection cancelled' 'WARN'
                    Wait-AnyKey
                }
                elseif (-not (Test-Path -LiteralPath $picked -PathType Leaf)) {
                    Write-Host ''
                    Write-Line ('  ' + ((Get-T 'FileNotFound') -f $picked)) 'Red'
                    Write-Log ('Dispatch file not found: {0}' -f $picked) 'ERROR'
                    Wait-AnyKey
                }
                else {
                    $DispatchPath.Value = $picked
                    Write-Log ('Dispatch file set: {0}' -f $picked)
                }
            }
            3 {
                if ([string]::IsNullOrWhiteSpace($DispatchPath.Value)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'DispatchNeedFile')) 'Red'
                    Write-Log 'Dispatch start blocked, missing: workbook' 'WARN'
                    Wait-AnyKey
                }
                else {
                    return $true
                }
            }
            default {
                Write-Log 'Dispatch file menu exited'
                return $false
            }
        }
    }
}

# 省市区邮件筛选：导出最终筛选结果为 result 下 CSV（序号/邮件号/源表行号/省/市/区县/文件名）；失败抛错
function Export-RegionResult {
    param([object[]]$Items, [string]$SourcePath, [string]$NameSuffix)

    try {
        $resultDir = Join-Path $Script:RootDir 'result'
        if (-not (Test-Path -LiteralPath $resultDir -PathType Container)) {
            New-Item -ItemType Directory -Path $resultDir -Force | Out-Null
            Write-Log ('Result directory created: {0}' -f $resultDir)
        }

        $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
        if ([string]::IsNullOrWhiteSpace($NameSuffix)) { $NameSuffix = 'Result' }
        $outFile = Join-Path $resultDir ("RegionFilter_{0}_{1}.csv" -f $NameSuffix, $stamp)

        $lines = New-Object System.Collections.ArrayList
        [void]$lines.Add(('"{0}","{1}","{2}","{3}","{4}","{5}","{6}"' -f (Get-T 'CsvHeaderIndex'), (Get-T 'CsvHeaderTracking'), (Get-T 'CsvHeaderSourceRow'), (Get-T 'CsvHeaderProvince'), (Get-T 'CsvHeaderCity'), (Get-T 'CsvHeaderDistrict'), (Get-T 'CsvHeaderFile')))
        $i = 0
        foreach ($item in $Items) {
            $i++
            [void]$lines.Add(('{0},"=""{1}""",{2},"{3}","{4}","{5}","{6}"' -f $i, $item.Tracking, $item.Row, $item.Province, $item.City, $item.District, (Split-Path -Leaf $SourcePath)))
        }
        # UTF-8 必须 带 BOM，否则 Excel 按 ANSI 解码导致中文乱码
        [System.IO.File]::WriteAllLines($outFile, $lines, [System.Text.UTF8Encoding]::new($true))
        Write-Log ('Region filter result exported: {0} ({1} rows)' -f $outFile, $Items.Count)
        return $outFile
    }
    catch {
        Write-LogError 'Failed to export the region filter result file' $_
        throw
    }
}

# 省市区邮件筛选文件选择界面：选好返回 $true
function Show-RegionFileMenu {
    param([ref]$FilePath)

    $lastIndex = 0
    while ($true) {
        Show-Header
        Write-Host ('  ' + (Get-T 'RegionMenuTitle')) -ForegroundColor White

        $sourceLabel = (Get-T 'RegionMenuItemSource') + '  ->  ' + (Get-FileDisplayName $FilePath.Value)
        $ready = -not [string]::IsNullOrWhiteSpace($FilePath.Value)
        $startLabel = (Get-T 'RegionMenuItemStart')
        if (-not $ready) { $startLabel += '  [' + (Get-T 'QueryFileUnset') + ']' }
        $backLabel = (Get-T 'RegionMenuItemBack')

        $items = @($sourceLabel, $startLabel, $backLabel)
        $index = Show-ArrowMenu -Title $null -Items $items -SelectedIndex $lastIndex
        Write-Log ('Region file menu selection: {0}' -f $index)
        $lastIndex = [Math]::Max($index, 0)

        switch ($index) {
            0 {
                $picked = Get-ExcelFileFromDialog -Title (Get-T 'RegionMenuItemSource')
                if ([string]::IsNullOrWhiteSpace($picked)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
                    Write-Log 'Region file selection cancelled' 'WARN'
                    Wait-AnyKey
                }
                elseif (-not (Test-Path -LiteralPath $picked -PathType Leaf)) {
                    Write-Host ''
                    Write-Line ('  ' + ((Get-T 'FileNotFound') -f $picked)) 'Red'
                    Write-Log ('Region file not found: {0}' -f $picked) 'ERROR'
                    Wait-AnyKey
                }
                else {
                    $FilePath.Value = $picked
                    Write-Log ('Region file selected: {0}' -f $picked)
                }
            }
            1 {
                if ($ready) {
                    Write-Log 'Region file menu confirmed'
                    return $true
                }
                Write-Host ''
                Write-Line ('  ' + (Get-T 'RegionChooseFirst')) 'Red'
                Write-Log 'Region start blocked, missing: workbook' 'WARN'
                Wait-AnyKey
            }
            default {
                Write-Log 'Region file menu exited'
                return $false
            }
        }
    }
}

# 省市区邮件筛选主流程：选表 -> 读表 -> 省/市/区县逐级多选筛选，每级结果单独导出 result CSV
function Invoke-RegionFilter {
    Write-Log 'Region filter started'

    $file = ''
    $fileRef = [ref]$file
    if (-not (Show-RegionFileMenu -FilePath $fileRef)) {
        Write-Log 'Region filter cancelled at the file selection menu'
        return
    }
    $file = $fileRef.Value

    if (-not (Test-Path -LiteralPath $file -PathType Leaf)) {
        Show-Header
        Write-Line ('  ' + ((Get-T 'FileNotFound') -f $file)) 'Red'
        Write-Log ('Region filter file not found: {0}' -f $file) 'ERROR'
        Wait-AnyKey
        return
    }

    Write-Log ('Region filter file: {0}' -f $file)

    Show-Header
    try {
        $table = Read-RegionTable -Path $file
    }
    catch {
        Write-Host ''
        Write-Line ('  ' + $_.Exception.Message) 'Red'
        Write-Host ''
        Write-LogError 'Region filter aborted while reading the workbook' $_
        Wait-AnyKey
        return
    }

    $remaining = @($table.Entries)
    $levels = @(
        @{ TitleKey = 'RegionLevelProvince'; Col = 'Province'; Tag = 'Province' },
        @{ TitleKey = 'RegionLevelCity'; Col = 'City'; Tag = 'City' },
        @{ TitleKey = 'RegionLevelDistrict'; Col = 'District'; Tag = 'District' }
    )
    # 每级只记录选择不导出，最后统一导出一份
    $nameParts = New-Object System.Collections.ArrayList

    foreach ($level in $levels) {
        if ($remaining.Count -eq 0) {
            Write-Host ''
            Write-Line ('  ' + (Get-T 'RegionNoRows')) 'Yellow'
            Write-Log 'Region filter: no remaining rows, stopping early'
            break
        }

        $values = @($remaining | ForEach-Object { $_.($level.Col) } | Where-Object { $_ -ne '' } | Select-Object -Unique)
        if ($values.Count -eq 0) {
            Write-Host ''
            Write-Line ('  ' + (Get-T 'RegionNoValue')) 'Yellow'
            Write-Log ('Region filter: no values at level {0}, stopping early' -f $level.Tag)
            break
        }

        $picked = Show-ArrowMultiSelectMenu -Title (Get-T $level.TitleKey) -Values $values
        if ($null -eq $picked) {
            Write-Host ''
            Write-Line ('  ' + (Get-T 'RegionCancelled')) 'Yellow'
            Write-Log ('Region filter cancelled at level {0}' -f $level.Tag)
            return
        }

        $pickedValues = @($picked | ForEach-Object { $values[$_] })
        $match = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($v in $pickedValues) { [void]$match.Add($v) }

        $kept = New-Object System.Collections.ArrayList
        foreach ($e in $remaining) {
            if ($match.Contains($e.($level.Col))) { [void]$kept.Add($e) }
        }
        $remaining = @($kept)

        # 记录本层选择，供最终文件名与日志使用（文件名中替换非法字符）
        $safeValues = @($pickedValues | ForEach-Object { ($_ -replace '[\\/:*?"<>|]', '_') })
        [void]$nameParts.Add(($safeValues -join '_'))
        Write-Line ('  ' + ((Get-T 'RegionFilteredCount') -f ($pickedValues -join ', '), $kept.Count)) 'Gray'
        Write-Log ('Region level {0}: picked=[{1}], kept={2}' -f $level.Tag, ($pickedValues -join ', '), $kept.Count)
    }

    # 最后一步完成后统一导出：筛中的与未筛中的各一份
    $outFile = ''
    $restFile = ''
    if ($remaining.Count -gt 0) {
        Write-Host ''
        Write-Line ('  ' + (Get-T 'Saving')) 'Gray'
        try {
            $outFile = Export-RegionResult -Items $remaining -SourcePath $file -NameSuffix ($nameParts -join '_')
            Write-Line ('  ' + ((Get-T 'Saved') -f $outFile)) 'Cyan'
        }
        catch {
            Write-Line ('  ' + ((Get-T 'SaveFailed') -f $_.Exception.Message)) 'Red'
            Write-LogError 'Failed to export the region filter result' $_
        }
    }

    # 未筛选的（没被任何层级勾选中的行）单独导出一份
    $keptRows = New-Object 'System.Collections.Generic.HashSet[int]'
    foreach ($e in $remaining) { [void]$keptRows.Add($e.Row) }
    $unfiltered = @($table.Entries | Where-Object { -not $keptRows.Contains($_.Row) })
    if ($unfiltered.Count -gt 0) {
        if ($remaining.Count -eq 0) { Write-Line ('  ' + (Get-T 'Saving')) 'Gray' }
        try {
            $restFile = Export-RegionResult -Items $unfiltered -SourcePath $file -NameSuffix (Get-T 'RegionUnfilteredTag')
            Write-Line ('  ' + ((Get-T 'Saved') -f $restFile)) 'Cyan'
        }
        catch {
            Write-Line ('  ' + ((Get-T 'SaveFailed') -f $_.Exception.Message)) 'Red'
            Write-LogError 'Failed to export the unfiltered region result' $_
        }
    }

    Write-Rule '-' 64
    Write-Line ('  ' + ((Get-T 'RegionDone') -f $remaining.Count, $unfiltered.Count)) 'Green'
    Write-Rule '=' 64
    Write-Log ('Region filter finished: kept={0}, unfiltered={1}, exported={2}, rest={3}' -f $remaining.Count, $unfiltered.Count, $outFile, $restFile)

    Write-Host ''
    if (-not $NoPause) {
        Write-Line ('  ' + (Get-T 'PressEnter')) 'DarkGray'
        [void](Read-InputLine)
    }
}

