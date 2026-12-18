# PostEase - table: Excel + CSV reading and data helpers
# 表格软件 COM ProgID：Excel 在前，其余为 WPS 的多种注册名
$Script:OfficeProgIds = @(
    'Excel.Application',
    'Ket.Application',
    'KET.Application',
    'ET.Application',
    'Kingsoft.Application'
)

# 依次尝试创建 COM 实例（Excel/WPS），全部失败抛错并附修复建议
function Get-OfficeComApp {
    $failDetail = @()
    foreach ($progId in $Script:OfficeProgIds) {
        try {
            $app = New-Object -ComObject $progId
            Write-Log ('Spreadsheet COM created: {0}' -f $progId)
            return $app
        }
        catch {
            $failDetail += ('  {0}' -f $progId)
            Write-Log ('Spreadsheet COM unavailable: {0} -> {1}' -f $progId, $_.Exception.Message) 'WARN'
        }
    }
    Write-Log 'No spreadsheet COM engine could be created' 'ERROR'
    throw ((Get-T 'OfficeMissing') + "`n" + (Get-T 'OfficeMissingHint') + "`n" + ($failDetail -join "`n"))
}

# COM 读取第一个工作表 UsedRange 为二维数组；finally 逐级释放并 GC，防 Excel 进程残留
function Read-ExcelRows {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Write-Log ('File not found: {0}' -f $Path) 'ERROR'
        throw ((Get-T 'FileNotFound') -f $Path)
    }

    $excel = $null
    $workbook = $null
    $sheet = $null
    try {
        Write-Log ('Opening workbook: {0}' -f $Path)
        $excel = Get-OfficeComApp
        try { $excel.Visible = $false } catch { Write-Log ('COM property Visible unsupported: {0}' -f $_.Exception.Message) 'WARN' }
        try { $excel.DisplayAlerts = $false } catch { Write-Log ('COM property DisplayAlerts unsupported: {0}' -f $_.Exception.Message) 'WARN' }
        try { $excel.AskToUpdateLinks = $false } catch { Write-Log ('COM property AskToUpdateLinks unsupported: {0}' -f $_.Exception.Message) 'WARN' }
        try { $excel.EnableEvents = $false } catch { Write-Log ('COM property EnableEvents unsupported: {0}' -f $_.Exception.Message) 'WARN' }

        $workbook = $excel.Workbooks.Open($Path, 0, $true, [Type]::Missing, [Type]::Missing, [Type]::Missing, $true)
        $sheet = $workbook.Worksheets.Item(1)
        $usedRange = $sheet.UsedRange
        # 一次取整个区域 Value2，比逐格访问快
        $rowCount = [int]$usedRange.Rows.Count
        $colCount = [int]$usedRange.Columns.Count
        $startRow = [int]$usedRange.Row
        $startCol = [int]$usedRange.Column
        Write-Log ('Worksheet read: {0} rows x {1} columns (from row {2}, column {3})' -f $rowCount, $colCount, $startRow, $startCol)

        if ($rowCount -le 0 -or $colCount -le 0) {
            Write-Log 'The worksheet has no used range, treated as empty' 'WARN'
            return , @()
        }

        $range = $sheet.Range($sheet.Cells.Item($startRow, $startCol), $sheet.Cells.Item($startRow + $rowCount - 1, $startCol + $colCount - 1))
        $values = $range.Value2

        $rows = New-Object 'object[,]' $rowCount, $colCount
        if ($rowCount -eq 1 -and $colCount -eq 1) {
            # 单格区域时 Value2 是标量而非数组
            $rows[0, 0] = $values
        }
        else {
            # COM 数组下标从 1 开始，重排为 0 基
            for ($r = 0; $r -lt $rowCount; $r++) {
                for ($c = 0; $c -lt $colCount; $c++) {
                    $rows[$r, $c] = $values.GetValue($r + 1, $c + 1)
                }
            }
        }
        Write-Log ('Workbook read completed: {0}' -f $Path)
        return , $rows
    }
    catch {
        Write-Log ('  Path: {0}' -f $Path) 'ERROR'
        Write-LogError ('Failed to read workbook: {0}' -f $Path) $_
        throw
    }
    finally {
        if ($null -ne $sheet) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) }
        if ($null -ne $workbook) {
            try { $workbook.Close($false) } catch { Write-Log ('Workbook close failed: {0}' -f $_.Exception.Message) 'WARN' }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
        }
        if ($null -ne $excel) {
            try { $excel.Quit() } catch { Write-Log ('Spreadsheet Quit failed: {0}' -f $_.Exception.Message) 'WARN' }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

# 启动时探测表格软件 COM 可用性（仅建/退一次实例）；输入全为 CSV 时才跳过
function Test-ExcelComAvailable {
    try {
        $excel = Get-OfficeComApp
        try { $excel.Quit() } catch { Write-Log ('Spreadsheet Quit failed: {0}' -f $_.Exception.Message) 'WARN' }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        Write-Log 'Spreadsheet COM availability check: passed'
        return $true
    }
    catch {
        Write-Log ('Spreadsheet COM availability check: failed -> {0}' -f $_.Exception.Message) 'ERROR'
        return $false
    }
}

# CSV 编码判断：BOM（UTF-8/16/32）优先，其次严格 UTF-8 解码，失败退 GBK(936)，最后系统默认
function Get-CsvEncoding {
    param([byte[]]$Bytes)

    if ($null -eq $Bytes -or $Bytes.Length -eq 0) { return (New-Object System.Text.UTF8Encoding($false)) }
    if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) {
        Write-Log 'CSV encoding: UTF-8 with BOM'
        return (New-Object System.Text.UTF8Encoding($true))
    }
    if ($Bytes.Length -ge 4 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE -and $Bytes[2] -eq 0x00 -and $Bytes[3] -eq 0x00) {
        Write-Log 'CSV encoding: UTF-32 LE'
        return [System.Text.Encoding]::GetEncoding(12000)
    }
    if ($Bytes.Length -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) {
        Write-Log 'CSV encoding: UTF-16 LE'
        return [System.Text.Encoding]::GetEncoding(1200)
    }
    if ($Bytes.Length -ge 2 -and $Bytes[0] -eq 0xFE -and $Bytes[1] -eq 0xFF) {
        Write-Log 'CSV encoding: UTF-16 BE'
        return [System.Text.Encoding]::GetEncoding(1201)
    }

    try {
        $strictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
        [void]$strictUtf8.GetString($Bytes)
        Write-Log 'CSV encoding: UTF-8 (no BOM, validated)'
        return (New-Object System.Text.UTF8Encoding($false))
    }
    catch {
    }

    try {
        $gb = [System.Text.Encoding]::GetEncoding(936)
        Write-Log 'CSV encoding: GB18030/GBK (fallback)'
        return $gb
    }
    catch {
        Write-Log ('GBK code page unavailable, falling back to system default: {0}' -f $_.Exception.Message) 'WARN'
    }
    return [System.Text.Encoding]::Default
}

# CSV 分隔符识别：取前 5 行按"出现总数 + 行列数一致×10 + 含该符行数×2"打分取最高
function Get-CsvDelimiter {
    param([string]$Text)

    $sampleLines = @()
    foreach ($line in ($Text -split "`r?`n")) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $sampleLines += $line
        if ($sampleLines.Count -ge 5) { break }
    }
    if ($sampleLines.Count -eq 0) { return ',' }

    $best = ','
    $bestScore = -1
    foreach ($candidate in @(',', "`t", ';', '|')) {
        $score = 0
        $consistent = 0
        $counts = @()
        foreach ($line in $sampleLines) {
            $count = 0
            $inQuotes = $false
            for ($i = 0; $i -lt $line.Length; $i++) {
                $ch = $line[$i]
                if ($ch -eq '"') {
                    if ($inQuotes -and ($i + 1) -lt $line.Length -and $line[$i + 1] -eq '"') { $i++ }
                    else { $inQuotes = -not $inQuotes }
                    continue
                }
                if (-not $inQuotes -and [string]$ch -eq $candidate) { $count++ }
            }
            $counts += $count
            $score += $count
            if ($count -gt 0) { $consistent++ }
        }
        if ($counts.Count -gt 0) {
            $first = $counts[0]
            $same = 0
            foreach ($n in $counts) { if ($n -eq $first -and $n -gt 0) { $same++ } }
            $score = $score + ($same * 10) + ($consistent * 2)
        }
        if ($score -gt $bestScore) { $bestScore = $score; $best = $candidate }
    }
    return $best
}

# 按 RFC4180 拆分一行：支持引号包裹与 "" 转义，引号内分隔符不切分
function Split-CsvLine {
    param([string]$Line, [string]$Delimiter)

    $fields = New-Object System.Collections.ArrayList
    $current = New-Object System.Text.StringBuilder
    $inQuotes = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($inQuotes) {
            if ($ch -eq '"') {
                if (($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq '"') {
                    [void]$current.Append('"')
                    $i++
                }
                else {
                    $inQuotes = $false
                }
            }
            else {
                [void]$current.Append($ch)
            }
            continue
        }
        if ($ch -eq '"') {
            $inQuotes = $true
            continue
        }
        if ([string]$ch -eq $Delimiter) {
            [void]$fields.Add($current.ToString())
            [void]$current.Clear()
            continue
        }
        [void]$current.Append($ch)
    }
    [void]$fields.Add($current.ToString())
    return $fields
}

# 读 CSV 并补齐为规整二维数组（短行填空串），与 Excel 读取结果一致
function Read-CsvRows {
    param([string]$Path)

    try {
        Write-Log ('Opening CSV file: {0}' -f $Path)
        $bytes = [System.IO.File]::ReadAllBytes($Path)
        $encoding = Get-CsvEncoding -Bytes $bytes
        $text = $encoding.GetString($bytes)
        if ($text.Length -gt 0 -and $text[0] -eq [char]0xFEFF) { $text = $text.Substring(1) }
        $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")

        $delimiter = Get-CsvDelimiter -Text $text
        $delimiterName = switch ($delimiter) {
            "`t" { '\t' }
            default { $delimiter }
        }
        Write-Log ('CSV delimiter detected: {0}' -f $delimiterName)

        $allFields = New-Object System.Collections.ArrayList
        $maxCols = 0
        foreach ($line in ($text -split "`n")) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            $parts = Split-CsvLine -Line $line -Delimiter $delimiter
            [void]$allFields.Add($parts)
            if ($parts.Count -gt $maxCols) { $maxCols = $parts.Count }
        }

        $rowCount = $allFields.Count
        if ($rowCount -eq 0 -or $maxCols -eq 0) {
            Write-Log 'The CSV file has no usable rows, treated as empty' 'WARN'
            return , @()
        }

        $rows = New-Object 'object[,]' $rowCount, $maxCols
        for ($r = 0; $r -lt $rowCount; $r++) {
            $parts = $allFields[$r]
            for ($c = 0; $c -lt $maxCols; $c++) {
                if ($c -lt $parts.Count) { $rows[$r, $c] = $parts[$c] }
                else { $rows[$r, $c] = '' }
            }
        }
        Write-Log ('CSV read completed: {0} rows x {1} columns' -f $rowCount, $maxCols)
        return , $rows
    }
    catch {
        Write-Log ('  Path: {0}' -f $Path) 'ERROR'
        Write-LogError ('Failed to read CSV file: {0}' -f $Path) $_
        throw
    }
}

# 按扩展名分派：.csv 原生解析，其余走 Excel COM
function Read-TableRows {
    param([string]$Path)

    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($ext -eq '.csv') {
        return , (Read-CsvRows -Path $Path)
    }
    return , (Read-ExcelRows -Path $Path)
}


# 抽取邮件号：取 8 位以上数字/数字结尾片段转大写，取不到原样返回
function Get-TrackingNumber {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $candidates = [regex]::Matches($Text, '[A-Za-z0-9]{8,}')
    for ($i = $candidates.Count - 1; $i -ge 0; $i--) {
        $token = $candidates[$i].Value
        if ([regex]::IsMatch($token, '(^\d{10,}|\d{8,}$)')) {
            return $token.ToUpper()
        }
    }
    return $Text
}

# 单元格转文本：数值不带科学计数法，并做空格清洗
function Convert-CellToText {
    param($Value)
    if ($null -eq $Value) { return '' }
    $text = ''
    if ($Value -is [double]) {
        $text = [string]([decimal]$Value).ToString('0.#######')
    }
    else {
        $text = [string]$Value
    }
    if ($text -match '^(\d+)[,]\d*[.]?\d*E[+-]\d+$') {
        $text = [string]([decimal]$Value).ToString('0.#######')
    }
    return (Get-CleanString $text)
}

# 统计各列"像邮件号"程度（非空数、8 位以上字母数字数及占比），供无表头时选列
function Get-ColumnCandidates {
    param([object[,]]$Rows, [int]$HeaderRow)

    $rowCount = $Rows.GetLength(0)
    $colCount = $Rows.GetLength(1)
    $candidates = New-Object System.Collections.ArrayList

    for ($c = 0; $c -lt $colCount; $c++) {
        $nonEmpty = 0
        $trackingLike = 0
        for ($r = 0; $r -lt $rowCount; $r++) {
            if ($r -eq $HeaderRow) { continue }
            $text = Convert-CellToText $Rows[$r, $c]
            if ($text -eq '') { continue }
            $nonEmpty++
            if ([regex]::IsMatch($text, '^[A-Za-z0-9]{8,}$')) { $trackingLike++ }
        }
        if ($nonEmpty -eq 0) { continue }
        $ratio = [double]$trackingLike / [double]$nonEmpty
        [void]$candidates.Add([pscustomobject]@{
                Column          = $c
                NonEmpty        = $nonEmpty
                TrackingLike    = $trackingLike
                Ratio           = $ratio
                HeaderContains  = $false
            })
    }
    return $candidates
}

# 定位邮件号列：表头关键字（前 5 行）-> trackingLike 最高列 -> 非空最多列；返回 Column/HeaderRow/NonEmpty/Ratio，失败 $null
function Find-TrackingColumn {
    param([object[,]]$Rows)

    $rowCount = $Rows.GetLength(0)
    $colCount = $Rows.GetLength(1)
    if ($rowCount -le 0 -or $colCount -le 0) { return $null }

    # 关键字统一小写（InvariantCulture），与下方表头 ToLower() 两侧一致，settings.txt 里写大写也能匹配
    $headerKeywords = @($Script:HeaderKeywords | ForEach-Object { $_.ToLowerInvariant() })

    $maxHeaderRow = [Math]::Min(5, $rowCount)
    for ($r = 0; $r -lt $maxHeaderRow; $r++) {
        $headerCells = @()
        for ($c = 0; $c -lt $colCount; $c++) {
            $headerCells += (Convert-CellToText $Rows[$r, $c]).ToLower()
        }
        $matched = @()
        for ($c = 0; $c -lt $colCount; $c++) {
            foreach ($kw in $headerKeywords) {
                if ($headerCells[$c] -and $headerCells[$c].Contains($kw)) {
                    $matched += $c
                    break
                }
            }
        }
        if ($matched.Count -gt 0) {
            $candidates = Get-ColumnCandidates -Rows $Rows -HeaderRow $r
            $best = $null
            foreach ($col in $matched) {
                $candidate = $candidates | Where-Object { $_.Column -eq $col } | Select-Object -First 1
                if ($null -ne $candidate) {
                    if ($null -eq $best -or $candidate.Ratio -gt $best.Ratio) {
                        $best = $candidate
                    }
                }
            }
            if ($null -ne $best -and $best.NonEmpty -gt 0) {
                return [pscustomobject]@{
                    Column    = $best.Column
                    HeaderRow = $r
                    NonEmpty  = $best.NonEmpty
                    Ratio     = $best.Ratio
                }
            }
        }
    }

    $allCandidates = @(Get-ColumnCandidates -Rows $Rows -HeaderRow -1 | Where-Object { $_.NonEmpty -ge 2 })
    $dataBest = $allCandidates | Sort-Object -Property @{ Expression = 'TrackingLike'; DEscending = $true }, @{ Expression = 'Ratio'; DEscending = $true }, @{ Expression = 'Column'; DEscending = $false } | Select-Object -First 1
    if ($null -ne $dataBest -and $dataBest.TrackingLike -gt 0) {
        return [pscustomobject]@{
            Column    = $dataBest.Column
            HeaderRow = -1
            NonEmpty  = $dataBest.NonEmpty
            Ratio     = $dataBest.Ratio
        }
    }

    $fallback = $allCandidates | Sort-Object -Property NonEmpty -DEscending | Select-Object -First 1
    if ($null -ne $fallback) {
        return [pscustomobject]@{
            Column    = $fallback.Column
            HeaderRow = -1
            NonEmpty  = $fallback.NonEmpty
            Ratio     = $fallback.Ratio
        }
    }
    return $null
}

# 读表格并抽取邮件号，返回 Path/Entries/Column/HeaderRow/Invalid；有效性：8 位以上数字或字母开头 8 位以上
function Get-TrackingNumbersFromFile {
    param([string]$Path)

    Write-Line ('  ' + ((Get-T 'Reading') -f $Path)) 'Gray'
    $rows = Read-TableRows -Path $Path
    if ($rows.Count -eq 0) {
        return [pscustomobject]@{
            Path     = $Path
            Entries  = @()
            Column   = $null
            HeaderRow = -1
            Invalid  = @()
        }
    }

    $column = Find-TrackingColumn -Rows $rows
    if ($null -eq $column) {
        Write-Log ('Tracking column not found in file: {0}' -f $Path) 'ERROR'
        throw (Get-T 'NoColumnFound')
    }
    Write-Log ('Tracking column resolved: file={0}, column={1}, headerRow={2}, ratio={3}' -f $Path, ($column.Column + 1), $column.HeaderRow, $column.Ratio)

    $rowCount = $rows.GetLength(0)
    $entries = New-Object System.Collections.ArrayList
    $invalid = New-Object System.Collections.ArrayList
    $textCol = $column.Column

    for ($r = ($column.HeaderRow + 1); $r -lt $rowCount; $r++) {
        $raw = Convert-CellToText $rows[$r, $textCol]
        if ($raw -eq '') { continue }
        $tracking = Get-TrackingNumber -Text $raw
        if ($tracking -eq '') { continue }

        $isValid = [regex]::IsMatch($tracking, '^\d{8,}$')
        if (-not $isValid) {
            if ([regex]::IsMatch($tracking, '^(\d{9,}|[A-Za-z][A-Za-z0-9]{7,})$')) { $isValid = $true }
        }

        [void]$entries.Add([pscustomobject]@{
                Tracking = $tracking
                Raw      = $raw
                Row      = $r + 1
                Invalid  = (-not $isValid)
            })
        if (-not $isValid) { [void]$invalid.Add($tracking) }
    }

    Write-Line ('  ' + ((Get-T 'FoundColumn') -f ($textCol + 1), $entries.Count)) 'Gray'
    if ($invalid.Count -gt 0) {
        Write-Line (((Get-T 'ResultInvalid') -f $invalid.Count, (Get-T 'InvalidPrefix'))) 'Yellow'
    }
    Write-Log ('Tracking numbers collected: file={0}, valid rows={1}, entries={2}, abnormal={3}' -f $Path, $entries.Count, $entries.Count, $invalid.Count)
    if ($invalid.Count -gt 0) {
        Write-Log ('Abnormal tracking numbers: {0}' -f ($invalid -join ', ')) 'WARN'
    }

    return [pscustomobject]@{
        Path      = $Path
        Entries   = $entries
        Column    = ($textCol + 1)
        HeaderRow = $column.HeaderRow
        Invalid   = $invalid
    }
}

# 按表头关键词定位地区列（前 5 行 contains 匹配，忽略大小写）；找不到返回 -1
function Find-RegionColumn {
    param([object]$Rows, [string[]]$Keywords)

    $rowCount = $Rows.GetLength(0)
    $colCount = $Rows.GetLength(1)
    if ($rowCount -le 0 -or $colCount -le 0) { return -1 }

    $lowerKeywords = @($Keywords | ForEach-Object { $_.ToLowerInvariant() })
    $maxHeaderRow = [Math]::Min(5, $rowCount)
    for ($r = 0; $r -lt $maxHeaderRow; $r++) {
        for ($c = 0; $c -lt $colCount; $c++) {
            $cell = (Convert-CellToText $Rows[$r, $c]).ToLower()
            if (-not $cell) { continue }
            foreach ($kw in $lowerKeywords) {
                if ($cell.Contains($kw)) { return $c }
            }
        }
    }
    return -1
}

# 读省市区邮件筛选表格：定位邮件号列与省/市/区县列，抽取每行记录；找不到必需列时抛错
function Read-RegionTable {
    param([string]$Path)

    Write-Line ('  ' + ((Get-T 'Reading') -f $Path)) 'Gray'
    $rows = Read-TableRows -Path $Path
    if ($rows.Count -eq 0) {
        throw (Get-T 'NoColumnFound')
    }

    $trackingCol = Find-TrackingColumn -Rows $rows
    if ($null -eq $trackingCol) {
        Write-Log ('Tracking column not found in region file: {0}' -f $Path) 'ERROR'
        throw (Get-T 'NoColumnFound')
    }

    $provinceCol = Find-RegionColumn -Rows $rows -Keywords $Script:RegionProvinceKeywords
    $cityCol = Find-RegionColumn -Rows $rows -Keywords $Script:RegionCityKeywords
    $districtCol = Find-RegionColumn -Rows $rows -Keywords $Script:RegionDistrictKeywords

    $rowCount = $rows.GetLength(0)
    $colCount = $rows.GetLength(1)
    $headers = @()
    for ($c = 0; $c -lt $colCount; $c++) { $headers += (Convert-CellToText $rows[$trackingCol.HeaderRow, $c]) }

    $missing = @()
    if ($provinceCol -lt 0) { $missing += 'province' }
    if ($cityCol -lt 0) { $missing += 'city' }
    if ($districtCol -lt 0) { $missing += 'district' }
    if ($missing.Count -gt 0) {
        Write-Log ('Region columns not found in file: {0}, missing={1}' -f $Path, ($missing -join ',')) 'ERROR'
        throw ((Get-T 'RegionNoColumn') -f ($Script:RegionProvinceKeywords -join '/'), ($Script:RegionCityKeywords -join '/'), ($Script:RegionDistrictKeywords -join '/'), ($headers -join ' | '))
    }

    Write-Log ('Region columns resolved: file={0}, tracking={1}, province={2}, city={3}, district={4}, headerRow={5}' -f $Path, ($trackingCol.Column + 1), ($provinceCol + 1), ($cityCol + 1), ($districtCol + 1), $trackingCol.HeaderRow)

    $entries = New-Object System.Collections.ArrayList
    for ($r = ($trackingCol.HeaderRow + 1); $r -lt $rowCount; $r++) {
        $raw = Convert-CellToText $rows[$r, $trackingCol.Column]
        if ($raw -eq '') { continue }
        $tracking = Get-TrackingNumber -Text $raw
        if ($tracking -eq '') { continue }

        $isValid = [regex]::IsMatch($tracking, '^\d{8,}$')
        if (-not $isValid) {
            if ([regex]::IsMatch($tracking, '^(\d{9,}|[A-Za-z][A-Za-z0-9]{7,})$')) { $isValid = $true }
        }

        [void]$entries.Add([pscustomobject]@{
                Tracking = $tracking
                Raw      = $raw
                Row      = $r + 1
                Invalid  = (-not $isValid)
                Province = (Convert-CellToText $rows[$r, $provinceCol])
                City     = (Convert-CellToText $rows[$r, $cityCol])
                District = (Convert-CellToText $rows[$r, $districtCol])
            })
    }

    Write-Line ('  ' + ((Get-T 'FoundColumn') -f ($trackingCol.Column + 1), $entries.Count)) 'Gray'
    Write-Log ('Region table collected: file={0}, entries={1}' -f $Path, $entries.Count)

    return [pscustomobject]@{
        Path     = $Path
        Entries  = $entries
        Province = $provinceCol
        City     = $cityCol
        District = $districtCol
    }
}

