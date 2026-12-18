# PostEase - mail barcode generation
# ========== 邮件条码生成：读取表格邮件号，弹窗逐条实时展示 Code128 条码（空格暂停/恢复，Esc 中止并导出剩余） ==========

# Code128 码表：0-105 号符号的条/空宽度（6 位交替，首条尾空，共 11 模块）；Stop '2331112' 单独处理
$Script:Code128Patterns = @(
    '212222','222122','222221','121223','121322','131222','122213','122312','132212','221213',
    '221312','231212','112232','122132','122231','113222','123122','123221','223211','221132',
    '221231','213212','223112','312131','311222','321122','321221','312212','322112','322211',
    '212123','212321','232121','111323','131123','131321','112313','132113','132311','211313',
    '231113','231311','112133','112331','132131','113123','113321','133121','313121','211331',
    '231131','213113','213311','213131','311123','311321','331121','312113','312311','332111',
    '314111','221411','431111','111224','111422','121124','121421','141122','141221','112214',
    '112412','122114','122411','142112','142211','241211','221114','413111','241112','134111',
    '111242','121142','121241','114212','124112','124211','411212','421112','421211','212141',
    '214121','412121','111143','111341','131141','114113','114311','411113','411311','113141',
    '114131','311141','411131','211412','211214','211232'
)

# 把文本编码成 Code128 值序列（纯数字偶数位走 Code C 高密度；纯数字奇数位首字符走 Code B 后切 C；其余全 Code B），末尾含校验位
function ConvertTo-Code128Values {
    param([string]$Text)
    $values = @()
    $isAllDigits = ($Text -match '^\d+$')
    if ($isAllDigits -and ($Text.Length % 2 -eq 0)) {
        $values += 105
        for ($i = 0; $i -lt $Text.Length; $i += 2) { $values += [int]$Text.Substring($i, 2) }
    }
    elseif ($isAllDigits -and $Text.Length -ge 3) {
        $values += 104
        $values += ([int][char]$Text[0] - 32)
        $values += 99
        for ($i = 1; $i -lt $Text.Length; $i += 2) { $values += [int]$Text.Substring($i, 2) }
    }
    else {
        $values += 104
        foreach ($ch in $Text.ToCharArray()) { $values += ([int][char]$ch - 32) }
    }
    $sum = $values[0]
    for ($i = 1; $i -lt $values.Count; $i++) { $sum += $values[$i] * $i }
    $values += ($sum % 103)
    return $values
}

# 把一条邮件号画成 Code128 位图（内存绘制，静区 10 模块，底部印号码文本）
function New-BarcodeBitmap {
    param(
        [string]$Text,
        [int]$ModulePx = 2,
        [int]$BarHeight = 60
    )
    Add-Type -AssemblyName System.Drawing
    $values = ConvertTo-Code128Values -Text $Text

    $widths = @()
    foreach ($v in $values) {
        $widths += $Script:Code128Patterns[$v].ToCharArray() | ForEach-Object { [int][string]$_ }
    }
    $widths += '2331112'.ToCharArray() | ForEach-Object { [int][string]$_ }

    $totalModules = 10 * 2 + ($widths | Measure-Object -Sum).Sum

    $imgW = [int]($totalModules * $ModulePx)
    $imgH = [int]($BarHeight + 26)
    $bmp = New-Object System.Drawing.Bitmap($imgW, $imgH)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.Clear([System.Drawing.Color]::White)
        $g.SmoothingMode = 'None'

        $x = 10 * $ModulePx
        for ($i = 0; $i -lt $widths.Count; $i++) {
            $w = $widths[$i] * $ModulePx
            if ($i % 2 -eq 0) {
                $g.FillRectangle([System.Drawing.Brushes]::Black, $x, 0, $w, $BarHeight)
            }
            $x += $w
        }

        $font = New-Object System.Drawing.Font('Consolas', 12)
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = 'Center'
        $g.DrawString($Text, $font, [System.Drawing.Brushes]::Black,
            [System.Drawing.RectangleF]::new(0, $BarHeight + 2, $imgW, 24), $sf)
        $font.Dispose()
        $sf.Dispose()
    }
    finally { $g.Dispose() }
    return $bmp
}

# 邮件条码生成准备菜单：选择表格 / 开始条码生成 / 返回主页；返回是否已确认开始
function Show-BarcodeMenu {
    param([ref]$FilePath)

    $lastIndex = 0
    while ($true) {
        Show-Header
        Write-Host ('  ' + (Get-T 'BarcodeMenuTitle')) -ForegroundColor White

        $sourceLabel = (Get-T 'BarcodeMenuItemSource') + '  ->  ' + (Get-FileDisplayName $FilePath.Value)
        $ready = -not [string]::IsNullOrWhiteSpace($FilePath.Value)
        $startLabel = (Get-T 'BarcodeMenuItemStart')
        if (-not $ready) { $startLabel += '  [' + (Get-T 'QueryFileUnset') + ']' }
        $backLabel = (Get-T 'BarcodeMenuItemBack')

        $items = @($sourceLabel, $startLabel, $backLabel)
        $index = Show-ArrowMenu -Title $null -Items $items -SelectedIndex $lastIndex
        Write-Log ('Barcode file menu selection: {0}' -f $index)
        $lastIndex = [Math]::Max($index, 0)

        switch ($index) {
            0 {
                $picked = Get-ExcelFileFromDialog -Title (Get-T 'BarcodeDialog')
                if ([string]::IsNullOrWhiteSpace($picked)) {
                    Write-Host ''
                    Write-Line ('  ' + (Get-T 'NoFileChosen')) 'Yellow'
                    Write-Log 'Barcode file selection cancelled' 'WARN'
                    Wait-AnyKey
                }
                elseif (-not (Test-Path -LiteralPath $picked -PathType Leaf)) {
                    Write-Host ''
                    Write-Line ('  ' + ((Get-T 'FileNotFound') -f $picked)) 'Red'
                    Write-Log ('Barcode file not found: {0}' -f $picked) 'ERROR'
                    Wait-AnyKey
                }
                else {
                    $FilePath.Value = $picked
                    Write-Log ('Barcode file selected: {0}' -f $picked)
                }
            }
            1 {
                if ($ready) {
                    Write-Log 'Barcode file menu confirmed'
                    return $true
                }
                Write-Host ''
                Write-Line ('  ' + (Get-T 'BarcodeChooseFirst')) 'Red'
                Write-Log 'Barcode start blocked, missing: workbook' 'WARN'
                Wait-AnyKey
            }
            default {
                Write-Log 'Barcode file menu exited'
                return $false
            }
        }
    }
}

# 邮件条码生成主流程：准备菜单选表 -> 读表 -> Enter 确认 -> 3 秒倒数 -> 逐条展示（空格暂停/恢复，Esc 中止导出剩余）
function Invoke-BarcodeShow {
    Write-Log 'Barcode display started'

    if (-not (Test-InteractiveConsole)) {
        Write-Log 'Barcode display unavailable: non-interactive console' 'WARN'
        Show-Header
        Write-Line ('  ' + (Get-T 'DispatchNonInteractive')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        return
    }

    if (-not $Script:KeyMonitorReady) {
        Write-Log 'Barcode display cannot start: global keyboard hook is unavailable' 'WARN'
        Show-Header
        Write-Line ('  ' + (Get-T 'DispatchNonInteractive')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        return
    }

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    # 准备菜单：先选表格，确认后才开始
    $file = ''
    $fileRef = [ref]$file
    if (-not (Show-BarcodeMenu -FilePath $fileRef)) {
        Write-Log 'Barcode display cancelled at the file selection menu'
        return
    }
    $file = $fileRef.Value

    # 读取表格前先询问每条条码的展示间隔（settings 值为默认，直接 Enter 采用；范围 0.1～60 秒）
    $interval = $Script:BarcodeIntervalSeconds
    if ($interval -lt 0.1 -or $interval -gt 60) { $interval = 1 }
    Show-Header
    $intervalInput = Read-InputLine ('  ' + ((Get-T 'OperationIntervalPrompt') -f $interval))
    if (-not [string]::IsNullOrWhiteSpace($intervalInput)) {
        $num = 0.0
        if ([double]::TryParse($intervalInput.Trim(), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num) -and $num -ge 0.1 -and $num -le 60) {
            $interval = $num
            Write-Log ('Barcode interval from user input: {0}s' -f $interval)
        }
        else {
            Write-Line ('  ' + ((Get-T 'IntervalInputInvalid') -f $intervalInput.Trim())) 'Red'
            Write-Log ('Barcode interval input invalid: {0}, default {1}s used' -f $intervalInput, $interval) 'WARN'
            Start-Sleep -Milliseconds 800
        }
    }

    # 间隔问结束后清屏开新页：已选择 → 读表 → 统计 → 清单 → 确认行，本页内连续显示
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
        Write-LogError 'Barcode display aborted while reading the workbook' $_
        Wait-AnyKey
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
        Write-Log ('Barcode display skipped abnormal entries: {0}' -f $skipped.Count) 'WARN'
    }
    Write-Log ('Barcode queue: source entries={0}, valid unique={1}, duplicates removed={2}, skipped={3}' -f $data.Entries.Count, $valid.Count, $dupCount, $skipped.Count)

    if ($valid.Count -eq 0) {
        Write-Host ''
        Write-Line ('  ' + (Get-T 'DispatchNoItems')) 'Yellow'
        Write-Host ''
        Wait-AnyKey
        return
    }

    # 预览接在间隔问页下方同页显示，不再清屏
    Write-Host ''
    Write-Line ('  ' + ((Get-T 'BarcodePreviewHead') -f ([Math]::Min($valid.Count, 10)))) 'White'
    $previewCount = [Math]::Min($valid.Count, 10)
    for ($i = 0; $i -lt $previewCount; $i++) {
        Write-Host ('  {0,-6} {1}' -f ($i + 1), $valid[$i].Tracking) -ForegroundColor Gray
    }
    if ($valid.Count -gt $previewCount) {
        Write-Line ('  ' + ((Get-T 'DispatchMoreItems') -f ($valid.Count - $previewCount))) 'DarkGray'
    }

    if (-not (Confirm-AutomationRun -ItemCount $valid.Count -PauseHintKey 'BarcodePauseHint' -ConfirmKey 'BarcodeConfirm' -LogLabel 'Barcode display')) {
        return
    }

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false

    # 3 秒倒数后开始，倒数期间 Esc 可中止
    [void](Enter-KeyIntercept)
    $countdownAborted = $false
    for ($c = 3; $c -ge 1; $c--) {
        Write-Line ('  ' + ((Get-T 'BarcodeCountdown') -f $c)) 'Yellow'
        Wait-DispatchInterval -Seconds 1 -AllowAnyExit
        if ($Script:DispatchAborted) { $countdownAborted = $true; break }
    }

    if (-not $countdownAborted) {
        Write-Host ''
        $total = $valid.Count
        $shown = 0
        $index = 0
        $script:BarcodeWindowClosed = $false

        $form = New-Object System.Windows.Forms.Form
        $form.Text = (Get-T 'BarcodeFormTitle')
        $form.TopMost = $true
        $form.StartPosition = 'CenterScreen'
        $form.FormBorderStyle = 'FixedSingle'
        $form.MinimizeBox = $false
        $form.MaximizeBox = $true

        $label = New-Object System.Windows.Forms.Label
        $label.TextAlign = 'MiddleCenter'
        $label.Dock = 'Top'
        $label.Height = 28

        $pic = New-Object System.Windows.Forms.PictureBox
        # Zoom：等比缩放并居中，最大化窗口后条码放大且不变形
        $pic.SizeMode = 'Zoom'
        $pic.Dock = 'Fill'

        $form.Controls.Add($pic)
        $form.Controls.Add($label)
        $form.Add_FormClosed({ $script:BarcodeWindowClosed = $true })

        try {
            $form.Show()
            [System.Windows.Forms.Application]::DoEvents()
            Write-Log ('Barcode display loop started: total={0}' -f $total)

            while ($index -lt $total) {
                if ($script:BarcodeWindowClosed -or $Script:DispatchAborted) { break }

                $entry = $valid[$index]
                $index++

                $bmp = New-BarcodeBitmap -Text $entry.Tracking
                if ($pic.Image) { $pic.Image.Dispose() }
                $pic.Image = $bmp
                $label.Text = (Get-T 'BarcodeProgress') -f $index, $total, $entry.Tracking
                # 仅普通状态下按位图尺寸设窗体；最大化后由 Dock+Zoom 自行等比铺满居中
                if ($form.WindowState -eq 'Normal') {
                    $form.ClientSize = [System.Drawing.Size]::new($bmp.Width * 2, $bmp.Height * 2 + 28)
                }
                Write-Line ('  ' + ((Get-T 'BarcodeProgress') -f $index, $total, $entry.Tracking)) 'Gray'
                Write-Log ('Barcode shown: index={0}/{1}, tracking={2}, row={3}' -f $index, $total, $entry.Tracking, $entry.Row)

                # 每条停留间隔用开始前询问得到的 $interval（50ms 一档轮询按键）；空格暂停/恢复，Esc 中止
                $paused = $false
                $remainingMs = [int]($interval * 1000)
                while ($remainingMs -gt 0) {
                    [System.Windows.Forms.Application]::DoEvents()
                    if ($script:BarcodeWindowClosed) { break }
                    try { Get-KeyDownFlags } catch { }
                    if ($Script:EscapePressed) {
                        $Script:EscapePressed = $false
                        $Script:DispatchAborted = $true
                        break
                    }
                    if ($Script:SpacePressed) {
                        $Script:SpacePressed = $false
                        $paused = -not $paused
                        if ($paused) {
                            $label.Text = (Get-T 'BarcodePaused')
                            Write-Line ('  ' + ((Get-T 'BarcodePaused'))) 'DarkYellow'
                            Write-Log ('Barcode display paused at {0}/{1}' -f $index, $total)
                        }
                        else {
                            $label.Text = (Get-T 'BarcodeProgress') -f $index, $total, $entry.Tracking
                            Write-Line ('  ' + ((Get-T 'BarcodeResume'))) 'DarkGreen'
                            Write-Log ('Barcode display resumed at {0}/{1}' -f $index, $total)
                        }
                    }
                    if ($paused) {
                        Start-Sleep -Milliseconds 50
                        continue
                    }
                    Start-Sleep -Milliseconds 50
                    $remainingMs -= 50
                }
                if (-not $Script:DispatchAborted -and -not $script:BarcodeWindowClosed) { $shown++ }
            }

            Write-Host ''
            Write-Rule '=' 64
            Write-Log ('Barcode display finished: shown={0}, total={1}, aborted={2}' -f $shown, $total, $Script:DispatchAborted)
        }
        finally {
            if (-not $form.IsDisposed) { $form.Close() }
            $pic.Dispose()
            $label.Dispose()
            $form.Dispose()
            Exit-KeyIntercept
            Write-Log 'Barcode display flow finished'
        }

        # 只有没显示完才算中止：全部条目已展示时，最后一条间隔里按的 Esc 不应把结果误报为中止
        if ($shown -lt $total -and ($Script:DispatchAborted -or $script:BarcodeWindowClosed)) {
            Write-Line ('  ' + ((Get-T 'BarcodeAborted') -f $shown, $total)) 'Yellow'
            Write-Log 'Barcode display aborted by the user'
            $remain = @()
            for ($k = $index; $k -lt $total; $k++) { $remain += $valid[$k] }
            if ($remain.Count -gt 0) {
                $outFile = Export-DispatchRemaining -Items $remain -SourcePath $file
                if ($outFile) {
                    Write-Line ('  ' + ((Get-T 'BarcodeRemaining') -f $remain.Count, $outFile)) 'Cyan'
                }
            }
        }
        else {
            Write-Line ('  ' + ((Get-T 'BarcodeDone') -f $shown)) 'Green'
        }
    }
    else {
        Write-Log 'Barcode display aborted during the countdown'
        Write-Host ''
        Write-Line ('  ' + ((Get-T 'BarcodeAborted') -f 0, $valid.Count)) 'Yellow'
    }

    if ($skipped.Count -gt 0) {
        Write-Line ('  ' + ((Get-T 'DispatchSkipped') -f $skipped.Count)) 'DarkYellow'
    }
    Write-Rule '-' 64
    Write-Host ''
    # 中止路径消费过 Esc：等 Esc 物理松开并清残留，避免按键漏进主菜单
    if ($Script:DispatchAborted) { Wait-EscReleased }
    Wait-AnyKey
}

