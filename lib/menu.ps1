# PostEase - menu: arrow menus, clear screen, header, home menu, help
# 通用方向键菜单（所有菜单的渲染核心）：支持按项覆盖标题/提示、分组标题与空行，高亮变化回调；返回选中下标，Esc 返回 -1
function Show-ArrowMenu {
    param(
        [string]$Title,
        [string[]]$Items,
        [int]$SelectedIndex = 0,
        [hashtable]$TitleByIndex = $null,
        [hashtable]$HintByIndex = $null,
        [string]$Hint2 = $null,
        [int]$BlankBeforeIndex = -1,
        [hashtable]$GroupHeaderByIndex = $null,
        [switch]$BlankAfterGroupHeader,
        [scriptblock]$OnSelectionChanged = $null
    )

    if ($null -eq $Items -or $Items.Count -eq 0) { return -1 }

    $groupHeaderRows = @{}
    $rowOfItem = {
        param([int]$index)
        $offset = if ($BlankBeforeIndex -ge 0 -and $index -gt $BlankBeforeIndex) { 1 } else { 0 }
        if ($GroupHeaderByIndex) {
            for ($j = 0; $j -le $index; $j++) {
                if ($GroupHeaderByIndex.ContainsKey($j)) {
                    $offset += 1
                    if ($BlankAfterGroupHeader) { $offset += 1 }
                }
            }
        }
        return $itemsTop + $index + $offset
    }

    $resolveTitle = {
        param([int]$index)
        if ($TitleByIndex -and $TitleByIndex.ContainsKey($index)) { return [string]$TitleByIndex[$index] }
        return $Title
    }

    $resolveHint = {
        param([int]$index)
        if ($HintByIndex -and $HintByIndex.ContainsKey($index)) { return [string]$HintByIndex[$index] }
        return ('  ' + (Get-T 'ArrowHint'))
    }

    if (-not (Test-InteractiveConsole)) {
        # 非交互退化为数字选择：打印列表，输入序号确认
        Write-Host ''
        $fallbackTitle = & $resolveTitle $SelectedIndex
        if ($fallbackTitle) {
            Write-Line $fallbackTitle 'Cyan'
            Write-Host ''
        }
        for ($i = 0; $i -lt $Items.Count; $i++) {
            if ($BlankBeforeIndex -ge 0 -and $i -eq $BlankBeforeIndex + 1) { Write-Host '' }
            if ($GroupHeaderByIndex -and $GroupHeaderByIndex.ContainsKey($i)) {
                Write-Line ('  ' + [string]$GroupHeaderByIndex[$i]) 'White'
                if ($BlankAfterGroupHeader) { Write-Host '' }
            }
            $marker = if ($i -eq $SelectedIndex) { '*' } else { ' ' }
            Write-Line ('  {0} {1}' -f $marker, $Items[$i]) 'White'
        }
        Write-Host ''
        Write-Line (& $resolveHint $SelectedIndex) 'DarkGray'
        if ($Hint2) {
            Write-Host ''
            Write-Line $Hint2 'DarkYellow'
        }
        $fallback = Read-InputLine ''
        if ($null -eq $fallback -or $fallback.Trim() -eq '') { return -1 }
        $parsed = 0
        if ([int]::TryParse($fallback.Trim(), [ref]$parsed)) {
            if ($parsed -ge 1 -and $parsed -le $Items.Count) { return $parsed - 1 }
        }
        return -1
    }

    Write-Host ''
    # 预留菜单区域并记录顶部行号，供原地重绘
    $menuTop = [Console]::CursorTop
    $hasTitle = [bool](& $resolveTitle $SelectedIndex)

    $itemsTop = if ($hasTitle) { $menuTop + 2 } else { $menuTop }
    $extraRows = if ($BlankBeforeIndex -ge 0) { 1 } else { 0 }
    $headerRows = if ($GroupHeaderByIndex) { $GroupHeaderByIndex.Count } else { 0 }
    $headerBlankRows = if ($BlankAfterGroupHeader -and $headerRows -gt 0) { $headerRows } else { 0 }
    $itemCount = $Items.Count + $extraRows + $headerRows + $headerBlankRows
    $hintTop = $itemsTop + $itemCount

    # 按显示宽度补空格防残留（CJK 字符按 2 列）
    $paddedWidth = {
        param([string]$text)
        # Win7 老 conhost 在缓冲区/窗口宽度不一致时写满宽行会抛 0x1F，取两者较小值并留 1 列余量
        $limit = [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 3)
        $displayWidth = 0
        foreach ($ch in $text.ToCharArray()) {
            if ([int]$ch -ge 0x1100 -and (
                    ([int]$ch -le 0x115F) -or
                    ([int]$ch -ge 0x2E80 -and [int]$ch -le 0xA4CF) -or
                    ([int]$ch -ge 0xAC00 -and [int]$ch -le 0xD7A3) -or
                    ([int]$ch -ge 0xF900 -and [int]$ch -le 0xFAFF) -or
                    ([int]$ch -ge 0xFE30 -and [int]$ch -le 0xFE6F) -or
                    ([int]$ch -ge 0xFF00 -and [int]$ch -le 0xFF60) -or
                    ([int]$ch -ge 0xFFE0 -and [int]$ch -le 0xFFE6)
                )) {
                $displayWidth += 2
            }
            else {
                $displayWidth += 1
            }
        }
        $padCount = [Math]::Max(0, $limit - $displayWidth)
        return ($text + (' ' * $padCount))
    }

    $clearLine = {
        param([int]$row)
        try {
            $width = [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 3)
            [Console]::SetCursorPosition(0, $row)
            Write-Host (' ' * $width) -NoNewline
            [Console]::SetCursorPosition(0, $row)
        }
        catch {
        }
    }

    # 在指定行写文本（背景色用于高亮）
    $writeRow = {
        param([int]$row, [string]$text, [ConsoleColor]$fg, $bg = $null)
        try {
            [Console]::SetCursorPosition(0, $row)
        }
        catch {
            return
        }
        $padText = & $paddedWidth $text
        try {
            if ($null -ne $bg) {
                Write-Host $padText -ForegroundColor $fg -BackgroundColor $bg -NoNewline
            }
            else {
                Write-Host $padText -ForegroundColor $fg -NoNewline
            }
        }
        catch {
            # Win7 老 conhost 偶发 0x1F：降级为不带补齐的原文（带换行）重试一次，再失败则放弃该行
            try {
                Write-Host $text -ForegroundColor $fg
            }
            catch {
            }
        }
    }

    # 整体重绘：标题/分组标题/各项（选中反色）/提示
    $renderAll = {
        param([int]$index)
        if ($hasTitle) {
            & $writeRow $menuTop ('  ' + (& $resolveTitle $index)) 'Cyan'
            & $clearLine ($menuTop + 1)
        }
        for ($i = 0; $i -lt $Items.Count; $i++) {
            $row = & $rowOfItem $i
            if ($BlankBeforeIndex -ge 0 -and $i -eq $BlankBeforeIndex + 1) {
                & $clearLine ($row - 1)
            }
            if ($GroupHeaderByIndex -and $GroupHeaderByIndex.ContainsKey($i)) {
                $headerRow = $row - 1
                if ($BlankAfterGroupHeader) { $headerRow = $row - 2 }
                $groupHeaderRows[$i] = $headerRow
                & $clearLine $headerRow
                & $writeRow $headerRow ('  ' + [string]$GroupHeaderByIndex[$i]) 'White'
                if ($BlankAfterGroupHeader) { & $clearLine ($headerRow + 1) }
            }
            if ($i -eq $index) {
                & $writeRow $row ('  > ' + $Items[$i]) 'Black' 'Cyan'
            }
            else {
                & $writeRow $row ('    ' + $Items[$i]) 'Gray'
            }
        }
        & $clearLine $hintTop
        & $writeRow ($hintTop + 1) ((& $resolveHint $index)) 'DarkGray'
        if ($Hint2) {
            & $clearLine ($hintTop + 2)
            & $clearLine ($hintTop + 3)
            & $writeRow ($hintTop + 3) $Hint2 'DarkYellow'
        }
        try {
            [Console]::SetCursorPosition(0, $hintTop + 1)
        }
        catch {
        }
    }

    & $renderAll $SelectedIndex
    if ($OnSelectionChanged) { & $OnSelectionChanged $SelectedIndex }

    try {
        [Console]::CursorVisible = $false
    }
    catch {
    }

    # 菜单期间暂停全局监听，Esc/方向键交由 ReadKey 正常接收
    $captureWasIntercepted = Suspend-KeyIntercept

    # 交互循环：↑↓ 移动，Enter 确认，Esc 返回 -1；先清掉上层流程残留的缓冲按键（如双击 Esc），避免菜单刚打开就被"返回"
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
                    return $SelectedIndex
                }
                ([ConsoleKey]::Escape) {
                    return -1
                }
            }
        }
    }
    finally {
        # 恢复调用方原本的监听状态：必须无条件 Resume，否则 ForwardEnabled 残留 true，配发期间空格/Esc 不再入队（"按了没反应"）
        Resume-KeyIntercept -WasIntercepted $captureWasIntercepted
        # 恢复光标可见并移出菜单区域
        try {
            [Console]::CursorVisible = $true
        }
        catch {
        }
        try {
            [Console]::SetCursorPosition(0, $hintTop + 3)
        }
        catch {
        }
    }
}

# 省市区邮件筛选专用多选菜单：↑↓ 移动，空格/Enter 勾选，Enter确认项=完成，Esc 取消；返回勾选下标数组，取消返回 $null
function Show-ArrowMultiSelectMenu {
    param([string]$Title, [string[]]$Values)

    if ($null -eq $Values -or $Values.Count -eq 0) { return $null }

    $confirmLabel = Get-T 'RegionConfirmItem'
    $items = @($Values) + @($confirmLabel)
    $checked = New-Object bool[] $items.Count
    $confirmIndex = $items.Count - 1

    if (-not (Test-InteractiveConsole)) {
        # 非交互退化：编号列表 + 逗号分隔序号输入
        Write-Host ''
        if ($Title) {
            Write-Line ('  ' + $Title) 'Cyan'
            Write-Host ''
        }
        for ($i = 0; $i -lt $Values.Count; $i++) {
            Write-Line ('  {0}. {1}' -f ($i + 1), $Values[$i]) 'White'
        }
        Write-Host ''
        Write-Line ('  ' + (Get-T 'RegionSelectHint')) 'DarkGray'
        $fallback = Read-InputLine ''
        if ($null -eq $fallback -or $fallback.Trim() -eq '') { return $null }
        $picked = New-Object System.Collections.ArrayList
        foreach ($tok in $fallback.Split(',')) {
            $p = 0
            if ([int]::TryParse($tok.Trim(), [ref]$p)) {
                if ($p -ge 1 -and $p -le $Values.Count -and -not $picked.Contains($p - 1)) {
                    [void]$picked.Add($p - 1)
                }
            }
        }
        if ($picked.Count -eq 0) { return $null }
        return ,$picked.ToArray()
    }

    Write-Host ''
    $menuTop = [Console]::CursorTop
    $itemsTop = if ($Title) { $menuTop + 2 } else { $menuTop }
    $hintTop = $itemsTop + $items.Count
    $cursor = 0

    $clearRow = {
        param([int]$row)
        try {
            $width = [Math]::Max(1, [Math]::Min([Console]::WindowWidth, [Console]::BufferWidth) - 3)
            [Console]::SetCursorPosition(0, $row)
            Write-Host (' ' * $width) -NoNewline
        }
        catch {
        }
    }

    $writeItem = {
        param([int]$row, [int]$i)
        $box = if ($checked[$i]) { '[x]' } else { '[ ]' }
        $text = ('  {0} {1}' -f $box, $items[$i])
        try {
            [Console]::SetCursorPosition(0, $row)
        }
        catch {
            return
        }
        try {
            if ($i -eq $cursor) {
                Write-Host $text -ForegroundColor Black -BackgroundColor Cyan -NoNewline
            }
            else {
                Write-Host $text -ForegroundColor Gray -NoNewline
            }
        }
        catch {
            # Win7 老 conhost 偶发 0x1F：降级为不带背景色重试，再失败则放弃该行
            try {
                Write-Host $text -ForegroundColor Gray
            }
            catch {
            }
        }
    }

    $renderAll = {
        if ($Title) {
            & $clearRow $menuTop
            try {
                [Console]::SetCursorPosition(0, $menuTop)
                Write-Host ('  ' + $Title) -ForegroundColor Cyan -NoNewline
            }
            catch {
                try { Write-Host ('  ' + $Title) -ForegroundColor Cyan } catch { }
            }
            & $clearRow ($menuTop + 1)
        }
        for ($i = 0; $i -lt $items.Count; $i++) {
            & $clearRow ($itemsTop + $i)
            & $writeItem ($itemsTop + $i) $i
        }
        & $clearRow $hintTop
        try {
            [Console]::SetCursorPosition(0, $hintTop)
            Write-Host ('  ' + (Get-T 'RegionSelectHint')) -ForegroundColor DarkGray -NoNewline
        }
        catch {
            try { Write-Host ('  ' + (Get-T 'RegionSelectHint')) -ForegroundColor DarkGray } catch { }
        }
    }

    & $renderAll
    try {
        [Console]::CursorVisible = $false
    }
    catch {
    }

    # 菜单期间暂停全局监听（与 Show-ArrowMenu 相同的暂停/恢复约定）
    $captureWasIntercepted = Suspend-KeyIntercept

    # 先清掉上层流程残留的缓冲按键，避免多选菜单刚打开就被误操作
    Clear-BufferedKeys
    try {
        while ($true) {
            $key = [Console]::ReadKey($true)
            switch ($key.Key) {
                ([ConsoleKey]::UpArrow) {
                    $cursor--
                    if ($cursor -lt 0) { $cursor = $items.Count - 1 }
                    & $renderAll
                }
                ([ConsoleKey]::DownArrow) {
                    $cursor++
                    if ($cursor -ge $items.Count) { $cursor = 0 }
                    & $renderAll
                }
                ([ConsoleKey]::Spacebar) {
                    if ($cursor -lt $confirmIndex) { $checked[$cursor] = -not $checked[$cursor] }
                    & $renderAll
                }
                ([ConsoleKey]::Enter) {
                    if ($cursor -eq $confirmIndex) {
                        # 焦点在"完成选择"项上Enter = 结束本层选择
                        $picked = New-Object System.Collections.ArrayList
                        for ($i = 0; $i -lt $confirmIndex; $i++) {
                            if ($checked[$i]) { [void]$picked.Add($i) }
                        }
                        if ($picked.Count -gt 0) { return ,$picked.ToArray() }
                        & $renderAll
                    }
                    else {
                        # 焦点在取值行上Enter等同切换勾选
                        $checked[$cursor] = -not $checked[$cursor]
                        & $renderAll
                    }
                }
                ([ConsoleKey]::A) {
                    # 快捷键 A：有未勾选值则全选，否则全不选
                    $anyUnchecked = $false
                    for ($i = 0; $i -lt $confirmIndex; $i++) {
                        if (-not $checked[$i]) { $anyUnchecked = $true; break }
                    }
                    for ($i = 0; $i -lt $confirmIndex; $i++) { $checked[$i] = $anyUnchecked }
                    & $renderAll
                }
                ([ConsoleKey]::Escape) {
                    return $null
                }
            }
        }
    }
    finally {
        Resume-KeyIntercept -WasIntercepted $false
        try {
            [Console]::CursorVisible = $true
        }
        catch {
        }
        try {
            [Console]::SetCursorPosition(0, $hintTop + 2)
        }
        catch {
        }
    }
}

# 启动时语言选择菜单：结果写入 $Script:UiLang
function Show-LanguageMenu {
    $items = @($Script:Strings.zh.LangOptionZh, $Script:Strings.en.LangOptionEn)
    $titleMap = @{
        0 = ('  ' + $Script:Strings.zh.ChooseLanguage)
        1 = ('  ' + $Script:Strings.en.ChooseLanguage)
    }
    $hintMap = @{
        0 = ('  ' + $Script:Strings.zh.ArrowHint)
        1 = ('  ' + $Script:Strings.en.ArrowHint)
    }
    $onChanged = {
        param([int]$index)
        $Script:UiLang = if ($index -eq 0) { 'zh' } else { 'en' }
        Set-ConsoleWindowTitle
    }
    $index = Show-ArrowMenu -Items $items -SelectedIndex 0 -TitleByIndex $titleMap -HintByIndex $hintMap -OnSelectionChanged $onChanged
    if ($index -lt 0) {
        Write-Log 'Language menu cancelled by user'
        return $false
    }
    if ($index -eq 0) { $Script:UiLang = 'zh' } else { $Script:UiLang = 'en' }
    Write-Log ('Language selected: {0}' -f $Script:UiLang)
    Set-ConsoleWindowTitle
    return $true
}

# 可靠清屏：主用 [Console]::Clear（整屏+缓冲区确定清除），失败退 Clear-Host，再退 ANSI，最后强制光标归位。
# 目的：避免 Clear-Host 偶发失败或只清可视区时，旧内容残留到新页下方（如 Esc 取消后确认行留在主菜单底部）
function Clear-ScreenSafely {
    $ok = $false
    try {
        [Console]::Clear()
        $ok = $true
    }
    catch {
        Write-Log ('[Console]::Clear failed: {0}' -f $_.Exception.Message) 'WARN'
    }
    if (-not $ok) {
        try {
            Clear-Host
            $ok = $true
        }
        catch {
            Write-Log ('Clear-Host failed: {0}' -f $_.Exception.Message) 'WARN'
        }
    }
    if (-not $ok) {
        try {
            [Console]::Write(([string][char]27) + '[2J' + ([string][char]27) + '[H')
            $ok = $true
        }
        catch {
            Write-Log ('ANSI clear failed: {0}' -f $_.Exception.Message) 'WARN'
        }
    }
    if (-not $ok) {
        Write-Log 'All screen-clear methods failed; leftover content may remain on screen' 'WARN'
    }
    try {
        [Console]::SetCursorPosition(0, 0)
    }
    catch {
    }
}

# 清屏绘制页头：标题/版权/版本加分隔线；-ShowSponsor 时赞助语改由主菜单底部提示绘制
function Show-Header {
    param([switch]$ShowSponsor)
    if (-not [Console]::IsOutputRedirected) { Clear-ScreenSafely }
    Write-Rule '=' 64
    Write-Host ('  ' + (Get-T 'Title')) -ForegroundColor Cyan
    Write-Host ('  ' + ((Get-T 'Copyright') -f (Get-Date).Year)) -ForegroundColor DarkGray
    Write-Host ('  ' + ((Get-T 'Version') -f $Script:AppVersion)) -ForegroundColor DarkGray
    Write-Rule '=' 64
    Write-Host ''
    if ($ShowSponsor) { return }
}

# 主页菜单：四项功能 + "其它选项"分组（帮助/退出），返回选中下标
function Show-Menu {
    Show-Header -ShowSponsor
    Write-Host ('  ' + (Get-T 'Options')) -ForegroundColor White
    $items = @((Get-T 'OptionQuery'), (Get-T 'OptionDispatch'), (Get-T 'OptionMailMarker'), (Get-T 'OptionRegion'), (Get-T 'OptionSegment'), (Get-T 'OptionBarcode'), (Get-T 'OptionModify'), (Get-T 'OptionHelp'), (Get-T 'OptionExit'))
    $groupHeaders = @{ 7 = (Get-T 'OtherOptions') }
    $arrowHint = '  ' + (Get-T 'ArrowHint')
    $hintMap = @{}
    for ($i = 0; $i -lt $items.Count; $i++) { $hintMap[$i] = $arrowHint }
    $index = Show-ArrowMenu -Title $null -Items $items -SelectedIndex 0 -BlankBeforeIndex 6 -GroupHeaderByIndex $groupHeaders -HintByIndex $hintMap -Hint2 ('  ' + (Get-T 'SponsorHint')) -BlankAfterGroupHeader
    Write-Log ('Main menu selection: {0}' -f $index)
    return $index
}

# 弹"打开文件"对话框返回路径（取消返回空串）；用不可见置顶窗体做 owner，防对话框被压后
function Get-ExcelFileFromDialog {
    param([string]$Title)
    $result = ''

    Write-Log ('File dialog opened: {0}' -f $Title)

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true
    $owner.ShowInTaskbar = $false
    $owner.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
    $owner.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $owner.Size = New-Object System.Drawing.Size(1, 1)
    $owner.Opacity = 0
    $owner.Show()
    $owner.Activate()

    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = $Title
    $dialog.Filter = Get-T 'ExcelFilter'
    $dialog.Multiselect = $false
    $dialog.CheckFileExists = $true
    $dialog.RestoreDirectory = $true
    # 上次选过表格则直接定位到该目录，省去每次重新找文件
    if ($Script:LastFileDialogDir -and (Test-Path -LiteralPath $Script:LastFileDialogDir -PathType Container)) {
        $dialog.InitialDirectory = $Script:LastFileDialogDir
    }

    try {
        $dialogResult = $dialog.ShowDialog($owner)
        Write-Log ('File dialog result: {0}' -f $dialogResult)
        if ($dialogResult -eq [System.Windows.Forms.DialogResult]::OK) {
            $result = $dialog.FileName
            Write-Log ('File chosen: {0}' -f (Format-LogValue $result))
            $lastDir = Split-Path -Parent $result
            if ($lastDir -and $lastDir -ne $Script:LastFileDialogDir) {
                $Script:LastFileDialogDir = $lastDir
                Update-SettingValue -Key 'LastFileDialogDir' -Value $lastDir
            }
        }
    }
    catch {
        Write-LogError 'Failed to show the file dialog' $_
        throw
    }
    finally {
        $dialog.Dispose()
        $owner.Close()
        $owner.Dispose()
        Restore-ConsoleFocus
    }
    return $result
}

# 显示帮助详情页（标题+正文），Enter 返回（NoPause 不等待）
function Show-HelpDetail {
    param([string[]]$Lines, [string]$TitleKey)

    Show-Header
    Write-Host ('  ' + (Get-T $TitleKey)) -ForegroundColor Cyan
    Write-Host ''
    foreach ($line in $Lines) {
        Write-Host ('  ' + $line) -ForegroundColor Gray
    }
    Write-Host ''
    Write-Line ('  ' + (Get-T 'PressEnter')) 'DarkGray'
    if (-not $NoPause) { [void](Read-InputLine) }
}

# 使用说明菜单：查询/配发/标识/省市区/下段五页说明，或返回主页
function Show-Help {
    $lastIndex = 0
    Show-Header
    Write-Host ('  ' + (Get-T 'HelpMenuTitle')) -ForegroundColor White

    $items = @((Get-T 'HelpMenuItemQuery'), (Get-T 'HelpMenuItemDispatch'), (Get-T 'HelpMenuItemMailMarker'), (Get-T 'HelpMenuItemRegion'), (Get-T 'HelpMenuItemSegment'), (Get-T 'HelpMenuItemBarcode'), (Get-T 'HelpMenuItemModify'), (Get-T 'HelpMenuItemBack'))
    $index = Show-ArrowMenu -Title $null -Items $items -SelectedIndex $lastIndex
    Write-Log ('Help menu selection: {0}' -f $index)

    switch ($index) {
        0 {
            Show-HelpDetail -Lines (Get-T 'HelpQueryLines') -TitleKey 'HelpQueryTitle'
        }
        1 {
            Show-HelpDetail -Lines (Get-T 'HelpDispatchLines') -TitleKey 'HelpDispatchTitle'
        }
        2 {
            Show-HelpDetail -Lines (Get-T 'HelpMailMarkerLines') -TitleKey 'HelpMailMarkerTitle'
        }
        3 {
            Show-HelpDetail -Lines (Get-T 'HelpRegionLines') -TitleKey 'HelpRegionTitle'
        }
        4 {
            Show-HelpDetail -Lines (Get-T 'HelpSegmentLines') -TitleKey 'HelpSegmentTitle'
        }
        5 {
            Show-HelpDetail -Lines (Get-T 'HelpBarcodeLines') -TitleKey 'HelpBarcodeTitle'
        }
        6 {
            Show-HelpDetail -Lines (Get-T 'HelpModifyLines') -TitleKey 'HelpModifyTitle'
        }
        default {
            Write-Log 'Help menu exited'
        }
    }
    # 看完任一页说明按 Enter 后直接回到主页，与"按 Enter 返回主页..."提示一致
}