# PostEase - settings and strings
# ---------- 设置加载：settings\settings.txt 为唯一配置来源，缺失时按 $defaults 重新生成 ----------
function Initialize-AppSettings {
    # 缺省表：生成设置文件与补齐缺失键，别处不得硬编码
    $defaults = [ordered]@{
        UiLang                       = 'zh' # UI 语言
        PinToTop                     = 'true' # 是否置顶：启用 true，禁用 false
        WindowWidth                  = '90' # 启动时控制台窗口宽度：单位字符列
        WindowHeight                 = '28' # 启动时控制台窗口高度：单位字符行
        MailNumberKeywords           = '邮件号,邮件号码,运单号,快递单号,单号,包裹号,tracking,waybill,barcode,mailno,mail_no,mail number,number' # 邮件号码关键词
        PointerMinCount              = '2' # 最小指针数（全局生效）
        PointerMaxCount              = '20' # 最大指针数（全局生效）
        PointerRecordSeconds         = '20' # 假指针坐标录制等待时间（秒，全局生效：录制指针 / 邮件号输入框坐标时通用）
        PointerClickDelayMs          = '0' # 假指针每次点击前等待（毫秒，全局生效）
        DispatchEnablePointers       = 'false' # 自动配发邮件：是否启用假指针点击
        DispatchClickGapSeconds      = '0.5' # 自动配发邮件：统一操作间隔（秒）
        DispatchPresetCoordinates    = '' # 自动配发邮件：假指针预设坐标，格式 (999,999),(999,999)，留空则手动录制
        DispatchMailBoxCoordinates   = '' # 自动配发邮件：邮件号输入框坐标，格式 (999,999)，每条开始前点击恢复焦点，留空则手动录制
        MarkerDefaultIntervalSeconds = '2' # 标记默认间隔：单位秒
        MarkerPresetCoordinates      = '' # 标识邮件：假指针预设坐标，格式 (999,999),(999,999)，留空则手动录制
        SegmentEnablePointers        = 'false' # 下段辅助：是否启用假指针点击
        SegmentClickGapSeconds       = '1' # 下段辅助：统一操作间隔（秒）
        SegmentPresetCoordinates     = '' # 下段辅助：假指针预设坐标，格式 (999,999),(999,999)，留空则手动录制
        SegmentMailBoxCoordinates    = '' # 下段辅助：邮件号输入框坐标，格式 (999,999)，每条开始前点击恢复焦点，留空则手动录制
        ModifyClickGapSeconds        = '1.2' # 邮件修改辅助：统一操作间隔（秒）
        ModifyPresetCoordinates      = '' # 邮件修改辅助：假指针预设坐标，格式 (999,999,粘贴值,回车1或0)，留空则手动录制
        ModifyMailBoxCoordinates     = '' # 邮件修改辅助：邮件号输入框坐标，格式 (999,999)，每条开始前点击恢复焦点
        BarcodeIntervalSeconds       = '1' # 邮件条码生成：每条条码展示间隔：单位秒
        RegionProvinceKeywords       = '省份,省' # 省市区邮件筛选：省份列表头关键词
        RegionCityKeywords           = '市,城市,地级市' # 省市区邮件筛选：市列表头关键词
        RegionDistrictKeywords       = '区县,区,县' # 省市区邮件筛选：区县列表头关键词
        LastFileDialogDir            = '' # 最后文件对话框目录（自动记录，可手动修改）
    }
    # 先播种缺省值，保证键缺失时变量非 $null
    $Script:UiLang = $defaults['UiLang']
    $Script:PinToTop = $true
    $Script:WindowWidth = [int]$defaults['WindowWidth']
    $Script:WindowHeight = [int]$defaults['WindowHeight']
    $Script:DispatchEnablePointers = $true
    $Script:DispatchClickGapSeconds = [double]$defaults['DispatchClickGapSeconds']
    $Script:DispatchPresetCoordinates = $defaults['DispatchPresetCoordinates']
    $Script:DispatchMailBoxCoordinates = $defaults['DispatchMailBoxCoordinates']
    $Script:PointerMinCount = [int]$defaults['PointerMinCount']
    $Script:PointerMaxCount = [int]$defaults['PointerMaxCount']
    $Script:PointerRecordSeconds = [int]$defaults['PointerRecordSeconds']
    $Script:MarkerDefaultIntervalSeconds = [double]$defaults['MarkerDefaultIntervalSeconds']
    $Script:PointerClickDelayMs = [int]$defaults['PointerClickDelayMs']
    $Script:SegmentEnablePointers = $false
    $Script:SegmentClickGapSeconds = [double]$defaults['SegmentClickGapSeconds']
    $Script:SegmentPresetCoordinates = $defaults['SegmentPresetCoordinates']
    $Script:SegmentMailBoxCoordinates = $defaults['SegmentMailBoxCoordinates']
    $Script:ModifyClickGapSeconds = [double]$defaults['ModifyClickGapSeconds']
    $Script:ModifyPresetCoordinates = $defaults['ModifyPresetCoordinates']
    $Script:ModifyMailBoxCoordinates = $defaults['ModifyMailBoxCoordinates']
    $Script:BarcodeIntervalSeconds = [double]$defaults['BarcodeIntervalSeconds']
    $Script:MarkerPresetCoordinates = $defaults['MarkerPresetCoordinates']
    $Script:HeaderKeywords = @($defaults['MailNumberKeywords'].Split(','))
    $Script:RegionProvinceKeywords = @($defaults['RegionProvinceKeywords'].Split(','))
    $Script:RegionCityKeywords = @($defaults['RegionCityKeywords'].Split(','))
    $Script:RegionDistrictKeywords = @($defaults['RegionDistrictKeywords'].Split(','))
    $Script:LastFileDialogDir = $defaults['LastFileDialogDir']

    $settingsDir = Join-Path $Script:RootDir 'settings'
    $settingsPath = Join-Path $settingsDir 'settings.txt'

    # 缺键补齐时使用的注释（与整档模板保持一致，仅用于追加）
    $settingKeyComments = [ordered]@{
        UiLang                       = '界面默认语言 - Default Language：zh / en'
        PinToTop                     = '是否把控制台窗口置顶 - Pin Console Window to Top：true / false'
        WindowWidth                  = '启动时控制台窗口宽度（字符列，0 表示不改） - Console Window Width on Launch (columns, 0 = keep)'
        WindowHeight                 = '启动时控制台窗口高度（字符行，0 表示不改） - Console Window Height on Launch (rows, 0 = keep)'
        MailNumberKeywords           = '邮件号码表头关键字（英文逗号分隔，英语大小写匹配） - Mail Number Keywords'
        PointerMinCount              = '最小假指针数量（全局生效） - Minimum Number of Fake Pointers (Global)'
        PointerMaxCount              = '最大假指针数量（全局生效） - Maximum Number of Fake Pointers (Global)'
        PointerRecordSeconds         = '假指针坐标录制等待时间（秒，全局生效：录制指针 / 邮件号输入框坐标时通用） - Coordinate Record Time (Global)'
        PointerClickDelayMs          = '假指针每次点击前等待（毫秒，全局生效） - Pointer Click Delay Ms'
        DispatchEnablePointers       = '自动配发邮件：是否启用假指针点击 - Dispatch Enable Fake Pointers：true / false'
        DispatchClickGapSeconds      = '自动配发邮件：统一操作间隔（秒） - Dispatch Unified Operation Gap'
        DispatchPresetCoordinates    = '自动配发邮件：假指针预设坐标，格式 (999,999),(999,999)（留空则每次手动点击录制） - Dispatch Preset Pointer Coordinates'
        DispatchMailBoxCoordinates   = '自动配发邮件：邮件号输入框坐标，格式 (999,999)（每条开始前点击恢复焦点；留空则每次手动录制） - Dispatch Mail Input Box Coordinate'
        MarkerDefaultIntervalSeconds = '标识邮件默认指针交接间隔（秒） - Marker Default Interval'
        MarkerPresetCoordinates      = '标识邮件：假指针预设坐标，格式 (999,999),(999,999)（留空则每次手动点击录制） - Mail Marker Preset Pointer Coordinates'
        SegmentEnablePointers        = '下段辅助：是否启用假指针点击 - Segment Assist Enable Fake Pointers：true / false'
        SegmentClickGapSeconds       = '下段辅助：统一操作间隔（秒）- Segment Assist Click Gap'
        SegmentPresetCoordinates     = '下段辅助：假指针预设坐标，格式 (999,999),(999,999)（留空则每次手动点击录制） - Segment Assist Preset Pointer Coordinates'
        SegmentMailBoxCoordinates    = '下段辅助：邮件号输入框坐标，格式 (999,999)（每条开始前点击恢复焦点；留空则每次手动录制） - Segment Assist Mail Input Box Coordinate'
        ModifyClickGapSeconds        = '邮件修改辅助：统一操作间隔（秒） - Mail Modify Assist Operation Gap'
        ModifyPresetCoordinates      = '邮件修改辅助：假指针预设坐标，格式 (999,999,粘贴值,回车1或0)，如 (999,999,2000,1)（留空则每次手动录制） - Mail Modify Assist Preset Pointers'
        ModifyMailBoxCoordinates     = '邮件修改辅助：邮件号输入框坐标，格式 (999,999)（每条开始前点击恢复焦点；留空则每次手动录制） - Mail Modify Assist Mail Input Box Coordinate'
        BarcodeIntervalSeconds       = '邮件条码生成：每条条码展示间隔（秒） - Mail Barcode Generation Interval'
        RegionProvinceKeywords       = '省市区邮件筛选：省份列表头关键字（英文逗号分隔） - Region Filter: Province Column Keywords'
        RegionCityKeywords           = '省市区邮件筛选：市列表头关键字（英文逗号分隔） - Region Filter: City Column Keywords'
        RegionDistrictKeywords       = '省市区邮件筛选：区县列表头关键字（英文逗号分隔） - Region Filter: District Column Keywords'
        LastFileDialogDir            = '上次选择表格文件的目录（自动记录，可手动修改） - Last directory used in the file dialog'
    }

    if (-not (Test-Path $settingsPath)) {
        try {
            New-Item -ItemType Directory -Path $settingsDir -Force | Out-Null
            # 模板正文直接由上方 $settingKeyComments + $defaults 拼出，注释只维护这一处
            $lines = @(
                '# ============================================',
                '# 邮帮手设置文件',
                '# PostEase settings file',
                '#',
                '# 误删除本文件后，下次启动会按默认值重新生成',
                '# delete this file will cause the app to use default values next time',
                '# ============================================'
            )
            foreach ($tplKey in $settingKeyComments.Keys) {
                $lines += ''
                $lines += ('# {0}' -f $settingKeyComments[$tplKey])
                $lines += ('{0} = {1}' -f $tplKey, $defaults[$tplKey])
            }
            [System.IO.File]::WriteAllLines($settingsPath, $lines, [System.Text.UTF8Encoding]::new($true))
        }
        catch {
            # 写入失败不致命，继续用缺省值
            return
        }
    }
    try {
        $existingKeys = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($line in [System.IO.File]::ReadAllLines($settingsPath)) {
            $text = $line.Trim()
            if ($text.Length -eq 0 -or $text.StartsWith('#')) { continue }
            $idx = $text.IndexOf('=')
            if ($idx -lt 1) { continue }
            $key = $text.Substring(0, $idx).Trim()
            $value = $text.Substring($idx + 1).Trim()
            if ($key.Length -eq 0) { continue }
            # 值为空也计入已有键，避免补齐时误追加
            [void]$existingKeys.Add($key)
            if ($value.Length -eq 0) { continue }
            switch ($key) {
                'UiLang' {
                    if ($value -eq 'zh' -or $value -eq 'en') { $Script:UiLang = $value }
                }
                'PinToTop' {
                    $Script:PinToTop = ($value -match '^(true|1|yes|on)$')
                }
                'WindowWidth' {
                    $num = 0
                    if ([int]::TryParse($value, [ref]$num) -and $num -ge 0 -and $num -le 500) { $Script:WindowWidth = $num }
                }
                'WindowHeight' {
                    $num = 0
                    if ([int]::TryParse($value, [ref]$num) -and $num -ge 0 -and $num -le 300) { $Script:WindowHeight = $num }
                }
                'DispatchEnablePointers' {
                    $Script:DispatchEnablePointers = ($value -match '^(true|1|yes|on)$')
                }
                'DispatchClickGapSeconds' {
                    $num = 0.0
                    if ([double]::TryParse($value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num) -and $num -ge 0.1 -and $num -le 60) {
                        $Script:DispatchClickGapSeconds = $num
                    }
                }
                'DispatchPresetCoordinates' {
                    $Script:DispatchPresetCoordinates = $value
                }
                'DispatchMailBoxCoordinates' {
                    $Script:DispatchMailBoxCoordinates = $value
                }
                'PointerMinCount' {
                    $num = 0
                    if ([int]::TryParse($value, [ref]$num) -and $num -ge 1) { $Script:PointerMinCount = $num }
                }
                'PointerMaxCount' {
                    $num = 0
                    if ([int]::TryParse($value, [ref]$num) -and $num -ge 1) { $Script:PointerMaxCount = $num }
                }
                'PointerRecordSeconds' {
                    $num = 0
                    if ([int]::TryParse($value, [ref]$num) -and $num -gt 0) { $Script:PointerRecordSeconds = $num }
                }
                'MarkerDefaultIntervalSeconds' {
                    $num = 0.0
                    if ([double]::TryParse($value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num) -and $num -gt 0 -and $num -le 60) {
                        $Script:MarkerDefaultIntervalSeconds = $num
                    }
                }
                'PointerClickDelayMs' {
                    $num = 0
                    if ([int]::TryParse($value, [ref]$num) -and $num -ge 0 -and $num -le 2000) { $Script:PointerClickDelayMs = $num }
                }
                'SegmentEnablePointers' {
                    $Script:SegmentEnablePointers = ($value -match '^(true|1|yes|on)$')
                }
                'SegmentClickGapSeconds' {
                    $num = 0.0
                    if ([double]::TryParse($value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num) -and $num -ge 0.1 -and $num -le 60) {
                        $Script:SegmentClickGapSeconds = $num
                    }
                }
                'SegmentPresetCoordinates' {
                    $Script:SegmentPresetCoordinates = $value
                }
                'SegmentMailBoxCoordinates' {
                    $Script:SegmentMailBoxCoordinates = $value
                }
                'ModifyClickGapSeconds' {
                    $num = 0.0
                    if ([double]::TryParse($value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num) -and $num -ge 0.1 -and $num -le 60) {
                        $Script:ModifyClickGapSeconds = $num
                    }
                }
                'ModifyPresetCoordinates' {
                    $Script:ModifyPresetCoordinates = $value
                }
                'ModifyMailBoxCoordinates' {
                    $Script:ModifyMailBoxCoordinates = $value
                }
                'BarcodeIntervalSeconds' {
                    $num = 0.0
                    if ([double]::TryParse($value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$num) -and $num -ge 0.1 -and $num -le 60) {
                        $Script:BarcodeIntervalSeconds = $num
                    }
                }
                'MarkerPresetCoordinates' {
                    $Script:MarkerPresetCoordinates = $value
                }
                'MailNumberKeywords' {
                    $keywords = $value.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -gt 0 }
                    if ($keywords.Count -gt 0) { $Script:HeaderKeywords = @($keywords) }
                }
                'RegionProvinceKeywords' {
                    $keywords = $value.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -gt 0 }
                    if ($keywords.Count -gt 0) { $Script:RegionProvinceKeywords = @($keywords) }
                }
                'RegionCityKeywords' {
                    $keywords = $value.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -gt 0 }
                    if ($keywords.Count -gt 0) { $Script:RegionCityKeywords = @($keywords) }
                }
                'RegionDistrictKeywords' {
                    $keywords = $value.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -gt 0 }
                    if ($keywords.Count -gt 0) { $Script:RegionDistrictKeywords = @($keywords) }
                }
                'LastFileDialogDir' {
                    if (Test-Path -LiteralPath $value -PathType Container) { $Script:LastFileDialogDir = $value }
                }
            }
        }
    }
    catch {
        # 解析失败不致命，保留缺省值
    }

    # 死配置清理：$retiredKeys 登记的废弃键（曾存在于缺省表、后来移除）连同注释行与上方空行一起删除；用户手写的陌生键保留不动
    # 以后从 $defaults 移除键时，记得把键名加进 $retiredKeys
    $retiredKeys = @('AppVersion', 'MarkerDefaultDelayMs', 'HeaderKeywords', 'MarkerMinPointers', 'MarkerMaxPointers', 'MarkerRecordSeconds', 'DefaultInterval')
    if ((Test-Path $settingsPath) -and $retiredKeys.Count -gt 0) {
        try {
            $fileLines = New-Object 'System.Collections.Generic.List[string]'
            [void]$fileLines.AddRange([System.IO.File]::ReadAllLines($settingsPath))
            $removedKeys = @()
            for ($li = $fileLines.Count - 1; $li -ge 0; $li--) {
                $t = $fileLines[$li].Trim()
                $hit = $null
                foreach ($rk in $retiredKeys) {
                    if ($t -match ('^{0}\s*=' -f [regex]::Escape($rk))) { $hit = $rk; break }
                }
                if (-not $hit) { continue }
                $removedKeys += $hit
                $fileLines.RemoveAt($li) # 键行
                $c = $li - 1
                while ($c -ge 0 -and $fileLines[$c].TrimStart().StartsWith('#')) { $c-- } # 向上吞掉属于它的注释行
                if ($c -ge 0 -and $fileLines[$c].Trim().Length -eq 0) { $c-- }           # 再吞掉注释块上方一个空行
                $removeCount = $li - $c
                for ($r = 0; $r -lt $removeCount; $r++) { $fileLines.RemoveAt($c) }
                $li = $c + 1
            }
            if ($removedKeys.Count -gt 0) {
                [System.IO.File]::WriteAllLines($settingsPath, [string[]]$fileLines, [System.Text.UTF8Encoding]::new($true))
                Write-Log ('Settings file cleaned up retired keys: {0}' -f ($removedKeys -join ', '))
            }
        }
        catch {
            # 清理失败不致命，死键只是留在文件里被忽略
            Write-Log ('Failed to clean up retired settings keys: {0}' -f $_.Exception.Message) 'WARN'
        }
    }

    # 启动补键不覆盖：文件里缺少的键按缺省值插回模板顺序对应的原位（注释块位置），用户已配置的值零风险
    if ($existingKeys.Count -gt 0) {
        $missingKeys = @($defaults.Keys | Where-Object { -not $existingKeys.Contains($_) })
        if ($missingKeys.Count -gt 0) {
            try {
                $fileLines = New-Object 'System.Collections.Generic.List[string]'
                [void]$fileLines.AddRange([System.IO.File]::ReadAllLines($settingsPath))

                # 已存在的缺省键：键所在行号 + 注释块起始行号（键行向上连续的 # 注释行）
                $keysInOrder = @($defaults.Keys)
                $keyLine = @{}
                foreach ($ek in $keysInOrder) {
                    if (-not $existingKeys.Contains($ek)) { continue }
                    for ($li = 0; $li -lt $fileLines.Count; $li++) {
                        if ($fileLines[$li] -match ('^{0}\s*=' -f [regex]::Escape($ek))) { $keyLine[$ek] = $li; break }
                    }
                }
                $blockStart = @{}
                foreach ($ek in $keyLine.Keys) {
                    $c = $keyLine[$ek]
                    while ($c -gt 0 -and $fileLines[$c - 1].TrimStart().StartsWith('#')) { $c-- }
                    $blockStart[$ek] = $c
                }

                # 计划插入：锚点行号 -> 待插行；模板顺序之后没有任何已存在键的才放末尾
                $inserts = @{}
                $tailLines = @()
                foreach ($mk in $missingKeys) {
                    $mkLines = @()
                    if ($settingKeyComments.Contains($mk)) { $mkLines += ('# {0}' -f $settingKeyComments[$mk]) }
                    $mkLines += ('{0} = {1}' -f $mk, $defaults[$mk])
                    $mkLines += ''

                    $anchor = -1
                    $idx = [array]::IndexOf($keysInOrder, $mk)
                    for ($k = $idx + 1; $k -lt $keysInOrder.Count; $k++) {
                        if ($keyLine.ContainsKey($keysInOrder[$k])) { $anchor = $blockStart[$keysInOrder[$k]]; break }
                    }
                    if ($anchor -ge 0) {
                        if ($inserts.ContainsKey($anchor)) { $inserts[$anchor] = @($inserts[$anchor]) + $mkLines }
                        else { $inserts[$anchor] = $mkLines }
                    }
                    else {
                        if ($tailLines.Count -eq 0) { $tailLines += '' }
                        $tailLines += $mkLines
                    }
                }

                # 从后往前插入避免行号偏移，末尾组直接追加
                foreach ($a in @($inserts.Keys | Sort-Object -Descending)) {
                    $fileLines.InsertRange($a, [string[]]$inserts[$a])
                }
                foreach ($l in $tailLines) { [void]$fileLines.Add($l) }

                [System.IO.File]::WriteAllLines($settingsPath, [string[]]$fileLines, [System.Text.UTF8Encoding]::new($true))
                Write-Log ('Settings file backfilled with {0} missing keys at template positions: {1}' -f $missingKeys.Count, ($missingKeys -join ', '))
            }
            catch {
                # 补齐失败不致命，缺省值已在内存中生效
                Write-Log ('Failed to backfill missing settings keys: {0}' -f $_.Exception.Message) 'WARN'
            }
        }
    }
}

# 把单个键写回 settings\settings.txt（存在则替换该行，不存在则追加），失败仅记 WARN
function Update-SettingValue {
    param([string]$Key, [string]$Value)
    $settingsPath = Join-Path (Join-Path $Script:RootDir 'settings') 'settings.txt'
    if (-not (Test-Path -LiteralPath $settingsPath)) { return }
    try {
        $lines = [System.Collections.ArrayList][System.IO.File]::ReadAllLines($settingsPath)
        $found = $false
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match ('^\s*{0}\s*=' -f [regex]::Escape($Key))) {
                $lines[$i] = ('{0} = {1}' -f $Key, $Value)
                $found = $true
                break
            }
        }
        if (-not $found) { [void]$lines.Add(('{0} = {1}' -f $Key, $Value)) }
        [System.IO.File]::WriteAllLines($settingsPath, $lines, [System.Text.UTF8Encoding]::new($true))
    }
    catch {
        Write-Log ('Failed to save setting {0}: {1}' -f $Key, $_.Exception.Message) 'WARN'
    }
}

# ---------- 多语言文案表：zh/en 键名一一对应，界面输出经 Get-T 读取 ----------
$Script:Strings = @{
    zh = @{
        ChooseLanguage     = '请选择语言'
        LangOptionZh       = '简体中文'
        LangOptionEn       = 'English'
        Title              = '欢迎使用邮帮手'
        WindowTitle        = '邮帮手 {0}'
        Copyright          = 'Copyright (C) {0} Zuoyan233. All rights reserved.'
        Version            = '版本: {0}'
        Options            = '功能选项:'
        OtherOptions       = '其它选项:'
        OptionQuery        = '查询遗漏未封发邮件'
        OptionDispatch     = '自动配发邮件'
        OptionMailMarker   = '标识邮件辅助'
        OptionRegion       = '省市区邮件筛选'
        OptionSegment      = '下段辅助'
        OptionBarcode      = '邮件条码生成'
        OptionModify       = '邮件修改辅助'
        OptionHelp         = '使用说明'
        OptionExit         = '退出程序'
        OperationIntervalPrompt = '请输入操作间隔秒数（默认 {0} 秒，直接 Enter 使用默认值）: '
        PointerHomeHint    = '假指针会从当前鼠标位置附近出发。'
        PointerRunHint     = '按空格键暂停 / 继续，按 Esc 中止运行'
        PointerRecordTitle = '指针坐标 - 坐标采集'
        PointerRecordStep  = '第 {0} 步 / 共 {1} 步，记录第 {0} 个指针要点击的按钮坐标'
        PointerPromptFirst = '请点击该指针的要点击的按钮'
        PointerRecorded    = '已记录第 {0} 个指针的坐标: ({1}, {2})'
        PointerNextHint    = '按 Enter 继续下一个指针'
        PointerAllRecorded = '全部指针坐标已记录，按 Enter 继续'
        PointerCountdown   = '{0} 秒内请点击目标控件，未检测到点击自动返回主页，按 Esc 返回主页'
        PointerTimeoutOut  = '20 秒内未检测到点击，已返回主页。'
        PointerConsoleWarn = '该次点击落在本程序窗口上，坐标未记录，请点击目标页面上的控件'
        PointerSelfCheck   = '{0} 号假指针: Visible={1}, 尺寸={2}x{3}, 位置=({4}, {5})'
        PointerNotVisible  = '假指针窗体未能显示，请检查是否有其它置顶全屏窗口遮挡。'
        PointerAskMore     = '是否需要调整指针数量？'
        PointerMoreYes     = '增加一个指针'
        PointerMoreNo      = '不需要，数量已够'
        PointerLessYes     = '减少一个指针'
        PointerCountNow    = '当前指针数量: {0} 个'
        PointerMinReached  = '已达到指针数量下限（{0} 个），不能再减少。'
        PointerMaxReached  = '已达到指针数量上限（{0} 个），不能再增加。'
        PointerPresetUsing = '已从 settings 读取预设坐标，共 {0} 个指针，跳过手动录制。'
        PointerPresetTooMany = '预设坐标共 {0} 组，超过指针上限 {1}，只使用前 {1} 组。'
        PointerIntervalSet     = '已设为操作间隔：{0} 秒'
        IntervalInputInvalid   = '输入 {0} 秒无效，请输入 0.1～60 之间的秒数，或直接 Enter 使用默认值。'
        SaveChoiceInvalid      = '输入 {0} 无效，请输入 y 保存 / n 取消'
        PressEnterToContinue  = '按 Enter 进入下一页...'
        PointerPresetPoint = '{0} 号指针: ({1}, {2})'
        PointerMailBoxRecordedHint    = '邮件号输入框坐标已记录，按 Enter 继续后续指针设置'
        SaveCoordinatesPrompt = '是否将本次录制的指针坐标保存到 settings.txt，下次自动使用？（y 保存 / n 取消）: '
        CoordinatesSaved      = '已保存 {0} 组指针坐标到 settings.txt。'
        CoordinatesAndMailBoxSaved = '已保存 {0} 组指针坐标和邮件号输入框坐标到 settings.txt。'
        CoordinatesNotSaved   = '未保存，坐标仅本次有效。'
        MailMarkerMenuTitle    = '标识邮件辅助 - 指针设置'
        MailMarkerMenuItemCount = '指针数量: {0} 个'
        MailMarkerMenuItemStart = '开始标识邮件'
        MailMarkerMenuItemBack = '返回主页'
        MailMarkerRunning     = '[{0}/{1}] {2} 号指针 -> {3}'
        MailMarkerCountdownStart = '按 Enter 后倒数 3 秒后开始标识，请提前切换到目标页面'
        MailMarkerCountdownTick = '{0} 秒后开始标识...'
        MailMarkerPaused      = '已暂停（第 {0} 轮 / 共 {1} 个指针），按空格键继续。'
        MailMarkerResume      = '继续运行（第 {0} 轮 / 共 {1} 个指针）'
        MailMarkerDone        = '标识邮件流程结束，共点击 {0} 轮。'
        MailMarkerHandoff     = '{0} 号指针交给 {1} 号指针（间隔 {2} 秒）'
        DispatchMenuTitle  = '自动配发邮件 - 文件选择'
        DispatchMenuItemSource = '选择表格'
        DispatchMenuItemPointerToggle = '假指针开关: {0}'
        DispatchMenuItemStart = '开始自动配发'
        DispatchMenuItemBack = '返回主页'
        SwitchOn           = '开启'
        SwitchOff          = '关闭'
        DispatchFocusHint  = '请现在点击目标网页的邮件号输入框，随后保持窗口不要切换。'
        DispatchCountdown  = '{0} 秒后开始自动配发...'
        DispatchConfirm    = '即将配发 {0} 条有效邮件号，按 Enter 开始，按 Esc 取消'
        DispatchPreviewHead = '待配发清单（前 {0} 条）'
        DispatchMoreItems  = '... 另有 {0} 条未显示'
        DispatchRunning    = '正在配发 {0} / {1} : {2}'
        DispatchPaused     = '已暂停（进度 {0} / {1}），按空格键继续。'
        DispatchResume     = '继续配发（进度 {0} / {1}）'
        DispatchPauseHint  = '运行中按空格键暂停 / 继续，按 Esc 中止'
        DispatchStopped    = '已中止配发，完成 {0} / {1} 条。'
        DispatchDone       = '配发完成，共粘贴 {0} 条邮件号。'
        DispatchSkipped    = '已跳过格式异常的邮件号 {0} 个，未参与配发。'
        DispatchRemaining  = '剩余 {0} 条未配发，已导出到: {1}'
        DispatchNeedFile   = '请先选择表格，才能开始自动配发。'
        DispatchNoItems    = '表格中没有可配发的有效邮件号。'
        DispatchInterval   = '间隔: {0} 秒'
        DispatchNonInteractive = '全局键盘监听未能安装，无法使用空格暂停与 Esc 中止。请在正常终端窗口中运行。'
        SegmentMenuTitle   = '下段辅助 - 文件选择'
        SegmentMenuItemPointerToggle = '假指针开关: {0}'
        SegmentMenuItemStart = '开始下段'
        SegmentMenuItemBack = '返回主页'
        SegmentFileRequired = '请先选择表格，才能开始下段。'
        SegmentPreviewHead  = '待下段清单（前 {0} 条）'
        SegmentConfirm     = '即将下段 {0} 条有效邮件号，按 Enter 开始，按 Esc 取消'
        SegmentRunning     = '正在下段 {0} / {1} : {2}'
        SegmentClicking    = '{0} 号假指针操作中...（间隔 {1} 秒）'
        SegmentDone        = '下段完成，共粘贴 {0} 条邮件号。'
        SegmentStopped     = '已中止下段，完成 {0} / {1} 条。'
        SegmentPresetUsing = '已从 settings 读取预设坐标，共 {0} 个指针，跳过手动录制。'
        SegmentPresetTooMany = '预设坐标共 {0} 组，超过指针上限 {1}，只使用前 {1} 组。'
        SegmentPresetPoint = '{0} 号指针: ({1}, {2})'
        ModifyMailBoxTitle = '邮件号输入框 - 坐标采集'
        ModifyMailBoxPrompt = '请在 20 秒内点击目标网页的邮件号输入框（脚本每条开始前会点击这里恢复焦点，按 Esc 返回主页）'
        ModifyMailBoxOk    = '邮件号输入框坐标已记录: ({0}, {1})，每条开始前将自动点击恢复焦点。'
        ModifyFocusing     = '假指针点击邮件号输入框恢复焦点...'
        ModifyMenuTitle    = '邮件修改辅助 - 文件选择'
        ModifyMenuItemStart = '开始修改'
        ModifyFileRequired = '请先选择表格，才能开始修改。'
        ModifyValuePrompt  = '请输入 {0} 号指针命中后要粘贴的内容（不需要请按 Enter 直接留空）: '
        ModifyEnterPrompt  = '{0} 号指针粘贴后是否需要补按一次回车？（y 需要 / n 不需要）: '
        ModifyEnterYes     = '需要'
        ModifyEnterNo      = '不需要'
        ModifyPasteSet     = '已设为粘贴「{0}」'
        ModifyPasteEmpty   = '已设为仅点击，不粘贴任何内容'
        ModifyEnterSet     = '已设为粘贴后补按回车：{0}'
        ModifyPreviewHead  = '待修改清单（前 {0} 条）'
        ModifyConfirm      = '即将修改 {0} 条有效邮件号，按 Enter 开始，按 Esc 取消'
        ModifyCountdown    = '{0} 秒后开始自动修改...'
        ModifyRunning      = '正在修改 {0} / {1} : {2}'
        ModifyPaused       = '已暂停（进度 {0} / {1}），按空格键继续。'
        ModifyResume       = '继续修改（进度 {0} / {1}）'
        ModifySaving       = '指针操作完毕，发送 Alt+S 保存...'
        ModifyDone         = '修改完成，共处理 {0} 条邮件号。'
        ModifyStopped      = '已中止修改，完成 {0} / {1} 条。'
        ModifySkipped      = '已跳过格式异常的邮件号 {0} 个，未参与修改。'
        ModifyRemaining    = '剩余 {0} 条未修改，已导出到: {1}'
        ModifyNoItems      = '表格中没有可修改的有效邮件号。'
        ModifyPresetUsing  = '已从 settings 读取预设指针配置，共 {0} 个指针，跳过手动录制。'
        ModifyPresetPoint  = '{0} 号指针: ({1}, {2})  粘贴「{3}」  粘贴后回车: {4}'
        BarcodePreviewHead  = '待生成清单（前 {0} 条）'
        BarcodeFormTitle   = '邮件条码生成'
        BarcodeMenuTitle   = '邮件条码生成 - 文件选择'
        BarcodeMenuItemSource = '选择表格'
        BarcodeMenuItemStart  = '开始条码生成'
        BarcodeMenuItemBack   = '返回主页'
        BarcodeChooseFirst = '请先选择表格，选好才能开始条码生成。'
        BarcodeDialog      = '选择表格'
        BarcodeConfirm     = '即将生成 {0} 条邮件号条码。按 Enter 开始，Esc 取消'
        BarcodeCountdown   = '{0} 秒后开始条码生成...'
        BarcodePauseHint   = '生成期间：按空格键暂停 / 继续，按 Esc 中止'
        BarcodePaused      = '已暂停，按空格键继续生成'
        BarcodeResume      = '继续生成'
        BarcodeProgress    = '正在生成 {0} / {1}：{2}'
        BarcodeDone        = '条码生成完毕，共生成 {0} 条。'
        BarcodeAborted     = '条码生成已中止，已生成 {0} / {1} 条。'
        BarcodeRemaining   = '剩余 {0} 条未生成，已导出到: {1}'
        ArrowHint          = '使用 ↑ ↓ 方向键选择，按 Enter 确认，按 Esc 返回主页'
        SponsorHint        = '如果您觉得工具好用，不妨考虑给开发作者赞助炸鸡腿和柠檬水，感谢支持开发！'
        QueryMenuTitle     = '查询遗漏未封发邮件 - 文件选择'
        QueryMenuItemSource = '选择源表格'
        QueryMenuItemDispatched = '选择已封发表格'
        QueryMenuItemStart = '开始对比查询'
        QueryMenuItemBack  = '返回主页'
        QueryFileUnset     = '未选择'
        QueryNeedBothFiles = '请先选择源表格与已封发表格，两边都选好才能开始查询。'
        QuerySelected      = '已选择: {0}'
        QueryStartBlocked  = '无法开始：还缺少{0}。'
        PressAnyKeyToContinue = '按任意键继续...'
        QueryMissingFieldSource = '源表格'
        QueryMissingFieldDispatched = '已封发表格'
        DialogSource       = '选择源表格'
        DialogDispatched   = '选择已封发表格'
        ExcelFilter        = '表格文件 (*.xlsx;*.xls;*.xlsm;*.csv)|*.xlsx;*.xls;*.xlsm;*.csv|Excel 文件 (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|CSV 文件 (*.csv)|*.csv|所有文件 (*.*)|*.*'
        NoFileChosen       = '未选择文件，操作已取消。'
        FileNotFound       = '文件不存在: {0}'
        Reading            = '正在读取文件: {0}'
        FoundColumn        = '自动识别邮件号所在列: 第 {0} 列（{1} 行有效数据）'
        NoColumnFound      = '未能在文件中找到邮件号，请确认表格内容。'
        Comparing          = '正在对比两个表格...'
        Found              = '已找到符合相关的邮件，一共有 {0} 个。'
        DuplicateSelf      = '源文件中剔除重复邮件号 {0} 个。'
        DispatchedCount    = '已封发表中共有邮件号 {0} 个。'
        NoMissing          = '没有找到遗漏未封发的邮件。'
        ResultInvalid      = '检测到 {0} 个格式异常的邮件号（{1}），已保留在结果中供人工核对。'
        DetailList         = '遗漏未封发邮件清单'
        PressEnter         = '按 Enter 返回主页...'
        Saving             = '正在导出结果文件...'
        Saved              = '结果已导出: {0}'
        SaveFailed         = '导出结果失败: {0}'
        InvalidPrefix      = '异常, 位数不足或含字母'
        InvalidShort       = '异常'
        OfficeMissing      = '未检测到可用的表格软件组件（Microsoft Excel 或 WPS）。读取 xlsx/xls 需要本机安装 Excel 或 WPS 表格。'
        OfficeMissingHint  = '解决建议：1) 安装 WPS Office 或 Microsoft Excel；2) 若已安装 WPS，请在 WPS 配置工具中勾选“兼容 Microsoft Office”相关组件。'
        CsvHeaderIndex     = '序号'
        CsvHeaderTracking  = '邮件号码'
        CsvHeaderSourceRow = '源表行号'
        CsvHeaderFile      = '文件名'
        CsvHeaderProvince  = '省份'
        CsvHeaderCity      = '市'
        CsvHeaderDistrict  = '区县'
        RegionMenuTitle    = '省市区邮件筛选 - 文件选择'
        RegionMenuItemSource = '选择表格'
        RegionMenuItemStart = '开始省市区邮件筛选'
        RegionMenuItemBack = '返回主页'
        RegionChooseFirst  = '请先选择表格文件。'
        RegionLevelProvince = '省份筛选（第 1/3 级）'
        RegionLevelCity    = '市筛选（第 2/3 级）'
        RegionLevelDistrict = '区县筛选（第 3/3 级）'
        RegionSelectHint   = '使用 ↑↓ 方向键选择，按空格键勾选/取消，按 A 全选/全不选，按 Enter 确认，按 Esc 返回主页'
        RegionConfirmItem  = '✓ 完成选择'
        RegionNoValue      = '当前层级没有可选的地区值。'
        RegionNoRows       = '筛选后没有剩余邮件。'
        RegionFilteredCount = '已选 {0}：筛选出 {1} 条邮件。'
        RegionDone         = '省市区邮件筛选完成：筛中 {0} 条，未筛选 {1} 条。'
        RegionUnfilteredTag = '未筛选'
        RegionCancelled    = '已取消，返回主页。'
        RegionNoColumn     = '表格中未找到所需的列。关键词 - 省份: {0}；市: {1}；区县: {2}。实际表头: {3}'
        HelpMenuTitle      = '使用说明 - 目录'
        HelpMenuItemBack   = '返回主页'
        HelpMenuItemQuery  = '查询遗漏未封发邮件使用说明'
        HelpMenuItemDispatch = '自动配发邮件使用说明'
        HelpMenuItemMailMarker = '标识邮件辅助使用说明'
        HelpMenuItemRegion = '省市区邮件筛选使用说明'
        HelpMenuItemSegment = '下段辅助使用说明'
        HelpMenuItemBarcode = '邮件条码生成使用说明'
        HelpMenuItemModify = '邮件修改辅助使用说明'
        HelpQueryTitle  = '查询遗漏未封发邮件 - 功能说明'
        HelpDispatchTitle  = '自动配发邮件 - 功能说明'
        HelpMailMarkerTitle    = '标识邮件辅助 - 功能说明'
        HelpRegionTitle    = '省市区邮件筛选 - 功能说明'
        HelpSegmentTitle    = '下段辅助 - 功能说明'
        HelpBarcodeTitle    = '邮件条码生成 - 功能说明'
        HelpModifyTitle    = '邮件修改辅助 - 功能说明'
        HelpQueryLines = @(
            '1. 准备两个表格文件：源文件（待查询）与已封发邮件（已封发的记录），均支持 xlsx / xls / xlsm / csv。',
            '2. 程序自动识别包含邮件号的列（优先识别表头含“邮件号/运单号/Tracking”的列，否则扫描数据列）。',
            '3. 源文件内部先去重，再与已封发表对比，找出仅存在于源文件中的邮件号。',
            '4. 结果会提示“已找到符合相关的邮件，一共有 xxx 个”，并导出到 result 目录下的 CSV 文件。',
            '',
            '本工具依赖: PowerShell 5.1+ 与表格软件（Microsoft Excel 或 WPS 表格）。读取 csv 不需要安装表格软件，读取 xlsx/xls/xlsm 需要本机安装 Excel 或 WPS。'
        )
        HelpDispatchLines  = @(
            '1. 先在浏览器中打开并登录目标系统页面，把光标点进要填写的邮件号输入框。',
            '2. 回到本工具选择“自动配发邮件”进入准备菜单：指针数量（未设置预设坐标时显示）/ 选择表格 / 开始自动配发 / 返回主页。',
            '3. 若 settings.txt 中 DispatchPresetCoordinates 已填坐标（格式 (999,999),(999,999)，多于 1 组用英文逗号分隔），指针数量项会隐藏，指针数等于坐标组数，无需手动录制；留空则进入后逐个手动点击录制（每个坐标在 PointerRecordSeconds 秒内完成，默认 20 秒，按 Esc 返回主页）。录制前还会先采集邮件号输入框坐标（可存 DispatchMailBoxCoordinates），每条开始前脚本会点击它恢复焦点。',
            '4. 选择一个包含邮件号的表格文件（支持 xlsx / xls / xlsm / csv）后点“开始自动配发”，程序自动识别邮件号所在列，剔除表内重复号码，并跳过格式异常（位数不足或含字母）的号码，随后显示待配发清单。',
            '5. 确认条数按 Enter 开始（按 Esc 取消），程序倒数 3 秒；倒数结束前请点击目标网页的邮件号输入框并保持窗口不要切换。',
            '6. 每条邮件号的动作：假指针先点击邮件号输入框恢复焦点 → 粘贴邮件号 → 统一操作间隔后回车 → 各假指针依次飞到各自坐标点击（每两步之间均为 DispatchClickGapSeconds 统一操作间隔，默认 0.5 秒）→ 条间同样按统一间隔进入下一条。未设置指针坐标时只做粘贴与回车。',
            '7. 运行期间保持目标网页窗口在前台；按空格键暂停 / 继续，按 Esc 立即中止。',
            '8. 中止或完成后显示已粘贴条数，未配发的号码会导出到 result 目录下的 CSV 文件备查。',
            '',
            '注意：本功能依靠模拟键盘与鼠标操作，请勿在配发过程中切换窗口或点击其它控件，以免粘贴到错误位置；建议先用 testdata\模拟测试内网页.html 演练再用于生产。'
        )
        HelpMailMarkerLines    = @(
            '1. 先在浏览器中打开并登录目标系统页面，保持窗口在前台。',
            '2. 回到本工具选择“标识邮件辅助”，进入后确认指针数量：默认第一指针与第二指针两个。',
            '3. 程序会询问是否需要调整指针数量，可增加（第三、第四……）也可减少，最多 6 个、最少 2 个。',
            '4. 每次记录坐标只有 20 秒时间，超时自动返回主页；记录过程中按 Esc 可立即返回主页。',
            '5. 第 1 步点一次要重复点击的按钮，第 2 步点一次弹窗里的“确 定”按钮，两个坐标都会被记住。',
            '6. 之后各个假指针轮流飞到按钮位置点击，再飞进弹窗点确定，按设定的间隔交接给下一个指针。',
            '7. 多指针时会按 第一 -> 第二 -> 第三 …… 的顺序循环，每次交接间隔默认 1.15 秒。',
            '',
            '注意：假指针使用模拟鼠标点击，运行期间请勿抢占鼠标或切换窗口。'
        )
        HelpRegionLines    = @(
            '1. 准备一个表格文件（支持 xlsx / xls / xlsm / csv），表中需同时包含邮件号列与省份、市、区县列。',
            '2. 选择“省市区邮件筛选”，先点“选择表格”选中文件，再点“开始省市区邮件筛选”进入筛选。',
            '3. 程序按表头关键词自动定位列：省份（省份/省）、市（市/城市/地级市）、区县（区县/区/县），默认取前 5 行内首个命中的表头；若表头命名不同，可修改 settings.txt 中 RegionProvinceKeywords / RegionCityKeywords / RegionDistrictKeywords。',
            '4. 筛选分三级依次进行：第 1 级选省份，第 2 级在市里选，第 3 级在区县里选；每一级的候选项只来自上一级已筛中的记录，因此逐级勾选即可缩小范围。',
            '5. 每级可多选：↑↓ 移动光标，空格切换勾选，A 键全选/全不选，将光标移到“✓ 完成选择”按 Enter 结束本级；焦点在地区行上按 Enter 等同勾选；按 Esc 取消并返回主页。',
            '6. 三级筛选结束后在 result 目录统一导出：筛中的记录一份 RegionFilter_所选地区_时间.csv（含序号/邮件号/源表行号/省/市/区县/文件名），未筛中的记录另存一份 RegionFilter_未筛选_时间.csv。',
            '7. 若某一级没有剩余邮件或没有可选地区，会提前结束并直接导出当前结果；表格缺少省份/市/区县列时会提示缺少的列与实际表头。',
            '',
            '注意：读取 xlsx/xls/xlsm 需要本机安装 Excel 或 WPS 表格；读取 csv 无需安装表格软件。'
        )
        HelpSegmentLines    = @(
            '1. 准备一个表格文件（支持 xlsx / xls / xlsm / csv），邮件号列按表头关键词自动识别。',
            '2. 选择“下段辅助”进入准备菜单：假指针开关（开启 / 关闭，切换后立即写入 settings 的 SegmentEnablePointers）/ 指针数量（未设置预设坐标时显示，最少 1 个）/ 选择表格 / 开始下段 / 返回主页。',
            '3. 若 settings.txt 中 SegmentPresetCoordinates 已填坐标（格式 (999,999),(999,999)，多于 1 组用英文逗号分隔），指针数量项会隐藏，指针数等于坐标组数，无需手动录制；留空则进入后逐个手动点击录制（每个坐标 20 秒内完成，按 Esc 返回主页）。点“开始下段”后还会先采集邮件号输入框坐标（可存 SegmentMailBoxCoordinates），每条开始前脚本会点击它恢复焦点。开关关闭时只做粘贴与回车，不采集坐标。',
            '4. 点“开始下段”后先读取表格并去重，提示“即将下段 X 条有效邮件号”，按 Enter 开始、按 Esc 取消；随后 3 秒倒数，请点击目标网页的邮件号输入框并保持窗口不要切换。',
            '5. 每条邮件号的动作：假指针先点击邮件号输入框恢复焦点 → 粘贴邮件号 → 统一操作间隔后回车 → 各假指针依次飞到各自坐标点击（每两步之间均为 SegmentClickGapSeconds 统一操作间隔，默认 1 秒）→ 条末不回车，条间同样按统一间隔进入下一条；假指针开关关闭时只做粘贴与回车。',
            '6. 运行中按空格键暂停 / 继续，按 Esc 中止；中止后剩余未处理的条目自动导出到 result 目录 CSV。',
            '',
            '注意：读取 xlsx/xls/xlsm 需要本机安装 Excel 或 WPS 表格；假指针点击与真实按键作用于当前前台窗口，请先用 testdata\模拟测试内网页.html 演练再用于生产。'
        )
        HelpBarcodeLines    = @(
            '1. 准备一个表格文件（支持 xlsx / xls / xlsm / csv），邮件号列按表头关键词自动识别。',
            '2. 主页选择“邮件条码生成”进入文件选择菜单：选择表格（显示当前所选文件）/ 开始条码生成 / 返回主页；开始前需先选好表格。',
            '3. 点“开始条码生成”先按提示输入每条条码的展示间隔秒数（直接 Enter 采用 settings 的 BarcodeIntervalSeconds 默认值 1 秒，范围 0.1～60），再按 Enter 确认（Esc 取消）进入 3 秒倒数，倒数结束逐条弹出条码窗口。',
            '4. 生成期间按空格键暂停 / 继续，按 Esc 中止；中止时剩余未生成的邮件号自动导出 CSV 到 result 目录。',
            '',
            '注意：条码为 Code128 格式，实时在内存中绘制、不生成图片文件；请保持条码弹窗在前台可见，最小化或遮挡后无法扫码。'
        )
        HelpModifyLines    = @(
            '1. 准备一个表格文件（支持 xlsx / xls / xlsm / csv），邮件号列按表头关键词自动识别。',
            '2. 选择“邮件修改辅助”进入准备菜单：指针数量（未设置预设指针时显示）/ 选择表格 / 开始修改 / 返回主页。',
            '3. 点“开始修改”后先采集邮件号输入框坐标（20 秒内点击目标网页的邮件号输入框，按 Esc 返回主页；每条开始前脚本会点击它恢复焦点，防止上一条保存后焦点丢失），再逐个录制指针：每个指针先点击记录坐标（20 秒内完成），再输入该指针命中后要粘贴的内容（如 2000，直接 Enter 留空表示仅点击），最后选择粘贴后是否补按一次回车；录制完成后可保存到 settings.txt 的 ModifyMailBoxCoordinates（格式 (999,999)）与 ModifyPresetCoordinates（格式 (999,999,粘贴值,回车1或0)），下次自动使用、跳过手动录制。',
            '4. 随后输入指针之间的操作间隔（直接 Enter 采用 settings 的 ModifyClickGapSeconds 默认值 1.2 秒，范围 0.1～60），再选择表格读取邮件号并去重，提示“即将修改 X 条有效邮件号”，按 Enter 开始、按 Esc 取消；随后 3 秒倒数，请点击目标网页的邮件号输入框并保持窗口不要切换。',
            '5. 每条邮件号的动作：假指针先点击邮件号输入框恢复焦点 → 粘贴邮件号 → 统一操作间隔后回车 → 各假指针依次飞到坐标点击并粘贴各自内容（需要时补按一次回车，每两个指针之间隔操作间隔）→ 发送 Alt+S 保存并补按两次回车（回车前与两次回车之间均为统一操作间隔）→ 统一操作间隔后进入下一条。',
            '6. 运行中按空格键暂停 / 继续，按 Esc 中止；中止后剩余未处理的条目自动导出到 result 目录 CSV。',
            '',
            '注意：读取 xlsx/xls/xlsm 需要本机安装 Excel 或 WPS 表格；假指针点击与真实按键（含 Alt+S）作用于当前前台窗口，请先用 testdata\模拟测试内网页.html 演练再用于生产。'
        )
    }
    en = @{
        ChooseLanguage     = 'Please select language'
        LangOptionZh       = '简体中文'
        LangOptionEn       = 'English'
        Title              = 'Welcome to PostEase'
        WindowTitle        = 'PostEase {0}'
        Copyright          = 'Copyright (C) {0} Zuoyan233. All rights reserved.'
        Version            = 'Version: {0}'
        Options            = 'Options:'
        OtherOptions       = 'Other options:'
        OptionQuery        = 'Look up tracking numbers not yet dispatched'
        OptionDispatch     = 'Auto email dispatch'
        OptionMailMarker       = 'Marker helper'
        OptionRegion       = 'Region mail filter'
        OptionSegment      = 'Segment Assist'
        OptionBarcode      = 'Mail Barcode Generation'
        OptionModify       = 'Mail Modify Assist'
        OptionHelp         = 'Help'
        OptionExit         = 'Exit'
        OperationIntervalPrompt = 'Enter the operation interval in seconds (default {0}s, press Enter to use the default): '
        PointerHomeHint    = 'The fake pointers start near the current mouse position.'
        PointerRunHint     = 'Press Space to pause / continue, Esc to abort running'
        PointerRecordTitle = 'Pointer Coordinate - Coordinate Capture'
        PointerRecordStep  = 'Step {0} of {1}: record the button coordinate for pointer #{0}'
        PointerPromptFirst = 'Click the button this pointer is to click'
        PointerRecorded    = 'Pointer #{0} coordinate recorded: ({1}, {2})'
        PointerNextHint    = 'Press Enter to continue to the next pointer'
        PointerAllRecorded = 'All pointer coordinates recorded. Press Enter to continue'
        PointerCountdown   = 'Click the target control within {0} seconds; if no click is detected, it will return to the main menu automatically, or press Esc to return to the main menu'
        PointerTimeoutOut  = 'No click detected within 20 seconds, returning to the main menu.'
        PointerConsoleWarn = 'That click landed on this program window and was not recorded. Click a control on the target page instead.'
        PointerSelfCheck   = 'Fake pointer {0}: Visible={1}, size={2}x{3}, location=({4}, {5})'
        PointerNotVisible  = 'The fake pointer windows could not be displayed. Check for an always-on-top fullscreen window covering them.'
        PointerAskMore     = 'Do you need to adjust the pointer count?'
        PointerMoreYes     = 'Add one pointer'
        PointerMoreNo      = 'No, enough pointers already'
        PointerLessYes     = 'Remove one pointer'
        PointerCountNow    = 'Current pointer count: {0}'
        PointerMinReached  = 'The minimum pointer count ({0}) has been reached and cannot be reduced further.'
        PointerMaxReached  = 'The pointer limit ({0}) has been reached and cannot be increased further.'
        PointerPresetUsing = 'Preset coordinates loaded from settings: {0} pointers, manual recording skipped.'
        PointerPresetTooMany = '{0} preset coordinate pairs exceed the pointer limit of {1}; only the first {1} will be used.'
        PointerIntervalSet     = 'Operation interval set to {0}s'
        IntervalInputInvalid   = 'The input "{0} seconds" is invalid; please enter a number of seconds between 0.1 and 60, or press Enter to use the default value.'
        SaveChoiceInvalid      = 'Input {0} is invalid; enter y to save or n to cancel.'
        PressEnterToContinue  = 'Press Enter to go to the next page...'
        PointerPresetPoint = 'Pointer {0}: ({1}, {2})'
        PointerMailBoxRecordedHint    = 'Mail input box coordinate recorded. Press Enter to continue with pointer setup'
        SaveCoordinatesPrompt = 'Save the recorded pointer coordinates to settings.txt so they are used automatically next time? (y = save / n = cancel): '
        CoordinatesSaved      = 'Saved {0} coordinate pair(s) to settings.txt.'
        CoordinatesAndMailBoxSaved = 'Saved {0} coordinate pair(s) and the mail input box coordinate to settings.txt.'
        CoordinatesNotSaved   = 'Not saved; the coordinates are only used for this run.'
        MailMarkerMenuTitle    = 'Marker Helper - Pointer Settings'
        MailMarkerMenuItemCount = 'Pointer count: {0}'
        MailMarkerMenuItemStart = 'Start marking mails'
        MailMarkerMenuItemBack = 'Back to main menu'
        MailMarkerRunning     = '[{0}/{1}] Pointer {2} -> {3}'
        MailMarkerCountdownStart = 'Press Enter to start a 3-second countdown; switch to the target page in advance. Press Esc to cancel during the countdown'
        MailMarkerCountdownTick = 'Starting tagging in {0} seconds...'
        MailMarkerPaused      = 'Paused (round {0} / {1} pointers), press Space to continue.'
        MailMarkerResume      = 'Resuming (round {0} / {1} pointers)'
        MailMarkerDone        = 'Marking finished, {0} rounds clicked.'
        MailMarkerHandoff     = 'Pointer {0} hands over to pointer {1} (interval {2}s)'
        DispatchMenuTitle  = 'Auto Email Dispatch - File Selection'
        DispatchMenuItemSource = 'Select table file'
        DispatchMenuItemPointerToggle = 'Fake pointer switch: {0}'
        DispatchMenuItemStart = 'Start automatic dispatch'
        DispatchMenuItemBack = 'Back to main menu'
        SwitchOn           = 'On'
        SwitchOff          = 'Off'
        DispatchFocusHint  = 'Please click the tracking number input box on the target web page now and keep that window focused.'
        DispatchCountdown  = 'Dispatching automatically in {0} seconds...'
        DispatchConfirm    = 'About to dispatch {0} valid tracking numbers. Press Enter to start, Esc to cancel'
        DispatchPreviewHead = 'Dispatch list (first {0} items)'
        DispatchMoreItems  = '... {0} more not shown'
        DispatchRunning    = 'Dispatching {0} / {1} : {2}'
        DispatchPaused     = 'Paused ({0} / {1}), press Space to continue.'
        DispatchResume     = 'Resuming ({0} / {1})'
        DispatchPauseHint  = 'Press Space to pause / continue, Esc to abort during dispatch'
        DispatchStopped    = 'Dispatch aborted, {0} / {1} done.'
        DispatchDone       = 'Dispatch finished, {0} tracking numbers pasted.'
        DispatchSkipped    = '{0} abnormal tracking numbers were skipped and not dispatched.'
        DispatchRemaining  = '{0} items not dispatched, exported to: {1}'
        DispatchNeedFile   = 'Please select a table first to start automatic dispatch.'
        DispatchNoItems    = 'No valid tracking numbers could be dispatched from the workbook.'
        DispatchInterval   = 'Interval: {0} seconds'
        DispatchNonInteractive = 'Keyboard monitoring is unavailable here, so Space pause and Esc abort cannot work. Please run in a normal terminal window.'
        SegmentMenuTitle   = 'Segment Assist - File Selection'
        SegmentMenuItemPointerToggle = 'Fake pointer switch: {0}'
        SegmentMenuItemStart = 'Start segment'
        SegmentMenuItemBack = 'Back to main menu'
        SegmentFileRequired = 'Please select a table file before starting.'
        SegmentPreviewHead  = 'Segment list (first {0} items)'
        SegmentConfirm     = 'About to process {0} valid tracking numbers. Press Enter to start, Esc to cancel'
        SegmentRunning     = 'Processing segment {0} / {1} : {2}'
        SegmentClicking    = 'Fake pointer {0} acting... (interval {1} s)'
        SegmentDone        = 'Segment finished, {0} tracking numbers pasted.'
        SegmentStopped     = 'Segment aborted, {0} / {1} completed.'
        SegmentPresetUsing = 'Preset coordinates loaded from settings: {0} pointers, manual recording skipped.'
        SegmentPresetTooMany = '{0} preset coordinate pairs exceed the pointer limit of {1}; only the first {1} will be used.'
        SegmentPresetPoint = 'Pointer {0}: ({1}, {2})'
        ModifyMailBoxTitle = 'Mail Input Box - Coordinate Capture'
        ModifyMailBoxPrompt = 'Click the tracking input box on the target page within 20 seconds (the script clicks here before each item to restore focus; Esc returns to the main menu)'
        ModifyMailBoxOk    = 'Mail input box coordinate recorded: ({0}, {1}); it will be clicked automatically before each item to restore focus.'
        ModifyFocusing     = 'Fake pointer clicking the mail input box to restore focus...'
        ModifyMenuTitle    = 'Mail Modify Assist - File Selection'
        ModifyMenuItemStart = 'Start modify'
        ModifyFileRequired = 'Please select a table file before starting.'
        ModifyValuePrompt  = 'Enter the text to paste after pointer {0} hits its target (press Enter to leave empty, click only): '
        ModifyEnterPrompt  = 'After pointer {0} pastes, should an extra Enter be sent? (y = yes / n = no): '
        ModifyEnterYes     = 'yes'
        ModifyEnterNo      = 'no'
        ModifyPasteSet     = 'Set to paste "{0}"'
        ModifyPasteEmpty   = 'Set to click only, no paste'
        ModifyEnterSet     = 'Extra Enter after paste: {0}'
        ModifyPreviewHead  = 'Modify list (first {0} items)'
        ModifyConfirm      = 'About to modify {0} valid tracking numbers. Press Enter to start, Esc to cancel'
        ModifyCountdown    = 'Modifying automatically in {0} seconds...'
        ModifyRunning      = 'Processing modify {0} / {1} : {2}'
        ModifyPaused       = 'Paused (progress {0} / {1}), press Space to continue.'
        ModifyResume       = 'Resuming modify (progress {0} / {1})'
        ModifySaving       = 'Pointers done, sending Alt+S to save...'
        ModifyDone         = 'Modify finished, {0} tracking numbers processed.'
        ModifyStopped      = 'Modify aborted, {0} / {1} completed.'
        ModifySkipped      = 'Skipped {0} abnormal tracking number(s); they did not participate in the modify run.'
        ModifyRemaining    = '{0} items not modified, exported to: {1}'
        ModifyNoItems      = 'No valid tracking numbers could be modified from the workbook.'
        ModifyPresetUsing  = 'Preset pointers loaded from settings: {0} pointers, manual recording skipped.'
        ModifyPresetPoint  = 'Pointer {0}: ({1}, {2})  paste "{3}"  Enter after paste: {4}'
        BarcodePreviewHead  = 'Barcode list (first {0} items)'
        BarcodeFormTitle   = 'Mail Barcode Generation'
        BarcodeMenuTitle   = 'Mail Barcode Generation - File Selection'
        BarcodeMenuItemSource = 'Select table file'
        BarcodeMenuItemStart  = 'Start barcode generation'
        BarcodeMenuItemBack   = 'Back to main menu'
        BarcodeChooseFirst = 'Please select the table file first; it is required before starting.'
        BarcodeDialog      = 'Select table file'
        BarcodeConfirm     = 'About to generate barcodes for {0} tracking numbers. Press Enter to start, Esc to cancel'
        BarcodeCountdown   = 'Barcode generation starts in {0} seconds...'
        BarcodePauseHint   = 'During the run: Space to pause/continue, Esc to abort'
        BarcodePaused      = 'Paused, press Space to continue the generation'
        BarcodeResume      = 'Generation resumed'
        BarcodeProgress    = 'Generating {0} / {1}: {2}'
        BarcodeDone        = 'Barcode generation finished, {0} generated in total.'
        BarcodeAborted     = 'Barcode generation aborted, {0} / {1} generated.'
        BarcodeRemaining   = '{0} items not generated, exported to: {1}'
        ArrowHint          = 'Use UP / DOWN arrow keys to select, Enter to confirm, Esc to go back to home menu'
        SponsorHint        = 'If you find this tool useful, consider sponsoring the developer with fried chicken and lemonade. Thanks for your support!'
        QueryMenuTitle     = 'Not Yet Dispatched Tracking Lookup - File Selection'
        QueryMenuItemSource = 'Select the Source table file'
        QueryMenuItemDispatched = 'Select the Dispatched table file'
        QueryMenuItemStart = 'Start comparison'
        QueryMenuItemBack  = 'Back to main menu'
        QueryFileUnset     = 'not selected'
        QueryNeedBothFiles = 'Please select both the Source table file and the Dispatched table file before starting.'
        QuerySelected      = 'Selected: {0}'
        QueryStartBlocked  = 'Cannot start: missing {0}.'
        PressAnyKeyToContinue = 'Press any key to continue...'
        QueryMissingFieldSource = 'the Source table file'
        QueryMissingFieldDispatched = 'the Dispatched table file'
        DialogSource       = 'Select the Source table'
        DialogDispatched   = 'Select the Dispatched table'
        ExcelFilter        = 'Table files (*.xlsx;*.xls;*.xlsm;*.csv)|*.xlsx;*.xls;*.xlsm;*.csv|Excel files (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|CSV files (*.csv)|*.csv|All files (*.*)|*.*'
        NoFileChosen       = 'No file selected, operation cancelled.'
        FileNotFound       = 'File not found: {0}'
        Reading            = 'Reading file: {0}'
        FoundColumn        = 'Auto-detected tracking column: column #{0} ({1} valid rows)'
        NoColumnFound      = 'No tracking numbers could be found in the file, please check the worksheet.'
        Comparing          = 'Comparing the two spreadsheets...'
        Found              = 'Matching tracking numbers found, {0} in total.'
        DuplicateSelf      = 'Removed {0} duplicate tracking number(s) inside the source file.'
        DispatchedCount    = 'The dispatched file contains {0} tracking number(s).'
        NoMissing          = 'No tracking numbers missing dispatch were found.'
        ResultInvalid      = 'Detected {0} abnormal tracking number(s) ({1}); they were kept in the result for manual review.'
        DetailList         = 'Tracking numbers missing dispatch'
        PressEnter         = 'Press Enter to return to the home menu...'
        Saving             = 'Exporting the result file...'
        Saved              = 'Result exported: {0}'
        SaveFailed         = 'Failed to export result: {0}'
        InvalidPrefix      = 'invalid, too short or contains letters'
        InvalidShort       = 'invalid'
        OfficeMissing      = 'No usable spreadsheet component (Microsoft Excel or WPS) was detected. Reading xlsx/xls requires Excel or WPS installed.'
        OfficeMissingHint  = 'How to fix: 1) Install WPS Office or Microsoft Excel; 2) If WPS is installed, enable the Microsoft Office compatibility component in the WPS configuration tool.'
        CsvHeaderIndex     = 'Index'
        CsvHeaderTracking  = 'TrackingNumber'
        CsvHeaderSourceRow = 'SourceRow'
        CsvHeaderFile      = 'File'
        CsvHeaderProvince  = 'Province'
        CsvHeaderCity      = 'City'
        CsvHeaderDistrict  = 'District'
        RegionMenuTitle    = 'Region mail filter - file selection'
        RegionMenuItemSource = 'Select workbook'
        RegionMenuItemStart = 'Start region mail filtering'
        RegionMenuItemBack = 'Back to main menu'
        RegionChooseFirst  = 'Please select a workbook first.'
        RegionLevelProvince = 'Province filter (level 1/3)'
        RegionLevelCity    = 'City filter (level 2/3)'
        RegionLevelDistrict = 'District filter (level 3/3)'
        RegionSelectHint   = 'Use the ↑↓ arrow keys to navigate, press Space to check/uncheck, press A to select all/deselect all, press Enter to confirm, press Esc to return to the home menu'
        RegionConfirmItem  = '✓ Finish selection'
        RegionNoValue      = 'No selectable region value at this level.'
        RegionNoRows       = 'No remaining mails after filtering.'
        RegionFilteredCount = 'Selected {0}: {1} mails matched.'
        RegionDone         = 'Region filtering finished: {0} matched, {1} unfiltered.'
        RegionUnfilteredTag = 'Unfiltered'
        RegionCancelled    = 'Cancelled, back to main menu.'
        RegionNoColumn     = 'Required columns not found. Keywords - province: {0}; city: {1}; district: {2}. Actual headers: {3}'
        HelpMenuTitle      = 'Help - Contents'
        HelpMenuItemBack   = 'Back to main menu'
        HelpMenuItemQuery  = 'Not Yet Dispatched Tracking Lookup - Guide'
        HelpMenuItemDispatch = 'Auto Email Dispatch - Guide'
        HelpMenuItemMailMarker = 'Marker Helper - Guide'
        HelpMenuItemRegion = 'Region Mail Filter - Guide'
        HelpMenuItemSegment = 'Segment Assist - Guide'
        HelpMenuItemBarcode = 'Mail Barcode Generation - Guide'
        HelpMenuItemModify = 'Mail Modify Assist - Guide'
        HelpQueryTitle     = 'Not Yet Dispatched Tracking Lookup - Feature Guide'
        HelpDispatchTitle  = 'Auto Email Dispatch - Feature Guide'
        HelpMailMarkerTitle    = 'Marker Helper - Feature Guide'
        HelpRegionTitle    = 'Region Mail Filter - Feature Guide'
        HelpSegmentTitle    = 'Segment Assist - Feature Guide'
        HelpBarcodeTitle    = 'Mail Barcode Generation - Feature Guide'
        HelpModifyTitle    = 'Mail Modify Assist - Feature Guide'
        HelpQueryLines     = @(
            '1. Prepare two table files: the source file (to be looked up) and the dispatched mail records; both accept xlsx / xls / xlsm / csv.',
            '2. The tool auto-detects the tracking column (header containing Tracking / Waybill / Number first, otherwise data columns are scanned).',
            '3. Duplicates inside the Source file are removed first, then it is compared with the Dispatched file.',
            '4. The result prints "Matching tracking numbers found, xxx in total" and is exported as CSV into the result folder.',
            '',
            'Dependency: PowerShell 5.1+ and a spreadsheet suite (Microsoft Excel or WPS Spreadsheets). Reading csv does not require any spreadsheet suite; reading xlsx/xls/xlsm requires Excel or WPS installed.'
        )
        HelpDispatchLines  = @(
            '1. Open and sign in to the target system in a browser first, then click into the tracking number input box.',
            '2. Return to this tool, choose "Auto email dispatch" and enter the prep menu: pointer count (shown only when no preset coordinates are set) / select workbook / start automatic dispatch / back to main menu.',
            '3. If DispatchPresetCoordinates in settings.txt is filled (format (999,999),(999,999), multiple pairs separated by commas), the pointer-count item is hidden and pointer count = coordinate-pair count, so manual recording is skipped; if empty, each pointer coordinate is recorded by clicking manually (within PointerRecordSeconds, default 20 seconds each, Esc returns to the main menu). Before pointer recording, the mail input box coordinate is captured (savable as DispatchMailBoxCoordinates); the script clicks it before each item to restore focus.',
            '4. Select a table file containing tracking numbers (xlsx / xls / xlsm / csv) and click "Start automatic dispatch"; the tool auto-detects the tracking column, removes duplicates inside the file, skips abnormal numbers (too short or containing letters) and shows the dispatch list.',
            '5. Press Enter to start (Esc to cancel); a 3-second countdown follows — click the tracking number input box on the target page and keep that window focused during the countdown.',
            '6. Per tracking number: a fake pointer first clicks the mail input box to restore focus → paste → Enter after the unified operation interval → each fake pointer flies and clicks its own coordinate in turn (every gap equals the unified DispatchClickGapSeconds, default 0.5 seconds) → the next item starts after the same unified gap. Without pointer coordinates only paste and Enter are sent.',
            '7. Keep the target web page focused during the run; press Space to pause/continue and Esc to abort immediately.',
            '8. When aborted or finished, the pasted count is shown and remaining numbers are exported as CSV into the result folder.',
            '',
            'Note: this feature relies on simulated keyboard and mouse input. Do not switch windows or click other controls during dispatch, or text may be pasted into the wrong place; rehearse with testdata\模拟测试内网页.html before production use.'
        )
        HelpMailMarkerLines    = @(
            '1. Open and sign in to the target system in a browser first and keep that window focused.',
            '2. Return to this tool, choose "Marker helper" and confirm the pointer count: two by default (first + second pointer).',
            '3. The tool asks whether you need to adjust the pointer count; you can add (third, fourth...) or remove pointers, with a maximum of 6 and a minimum of 2.',
            '4. Each coordinate recording gives you only 20 seconds; on timeout it returns to the main menu. Press Esc during recording to return immediately.',
            '5. Step 1: click once on the button to be clicked repeatedly. Step 2: click once on the "OK" button inside the dialog. Both coordinates are remembered.',
            '6. Afterwards the fake pointers take turns flying to the button, click it, fly into the dialog and click OK, then hand over after the configured interval.',
            '7. With more pointers they cycle first -> second -> third ... and the default handover interval is 1.15 seconds.',
            '',
            'Note: the fake pointers simulate mouse clicks. Do not grab the mouse or switch windows while it runs.'
        )
        HelpRegionLines    = @(
            '1. Prepare one workbook (xlsx / xls / xlsm / csv) that contains both a tracking number column and province, city and district columns.',
            '2. Choose "Region mail filter", click "Select workbook" to pick the file, then click "Start region mail filtering" to begin.',
            '3. Columns are auto-detected by header keywords: province (province / 省), city (市 / 城市 / 地级市), district (区县 / 区 / 县), using the first matching header within the first 5 rows. If your headers differ, edit RegionProvinceKeywords / RegionCityKeywords / RegionDistrictKeywords in settings.txt.',
            '4. Filtering runs in three levels: level 1 picks provinces, level 2 picks cities, level 3 picks districts. Each level only offers values from the rows kept by the previous level, so narrowing step by step is enough.',
            '5. Every level is multi-select: ↑↓ moves the cursor, Space toggles a check, A selects/deselects all, move to "✓ Finish selection" and press Enter to end the level; Enter on a value row toggles it as well; Esc cancels and returns to the home menu.',
            '6. After all three levels, two CSVs are exported into the result folder: RegionFilter_<picked regions>_<timestamp>.csv for the matched rows (index / tracking number / source row / province / city / district / file name), and RegionFilter_Unfiltered_<timestamp>.csv for the rest.',
            '7. If a level has no remaining mails or no selectable region, it ends early and exports what is available; if the province/city/district columns are missing, the tool lists the missing levels and the actual headers.',
            '',
            'Note: reading xlsx/xls/xlsm requires Microsoft Excel or WPS Spreadsheets installed; reading csv does not require any spreadsheet suite.'
        )
        HelpSegmentLines    = @(
            '1. Prepare a workbook (xlsx / xls / xlsm / csv); the tracking column is auto-detected by header keywords.',
            '2. Choose "Segment Assist" to enter the prep menu: fake pointer switch (on / off, written to SegmentEnablePointers in settings immediately) / pointer count (shown only when no preset coordinates are set, minimum 1) / select workbook / start segment / back to main menu.',
            '3. If SegmentPresetCoordinates in settings.txt is filled (format (999,999),(999,999), multiple pairs separated by commas), the pointer-count item is hidden and pointer count = coordinate-pair count, so manual recording is skipped; if empty, each pointer coordinate is recorded by clicking manually (within 20 seconds each, Esc returns to the main menu). After clicking "Start segment", the mail input box coordinate is captured first (savable as SegmentMailBoxCoordinates); the script clicks it before each item to restore focus. When the switch is off, only paste and Enter are sent and no coordinates are captured.',
            '4. Click "Start segment" to read and dedupe the workbook, then confirm "About to process X valid tracking numbers" (Enter to start, Esc to cancel); a 3-second countdown follows — click the tracking input box on the target page during the countdown and keep the window focused.',
            '5. Per tracking number: a fake pointer first clicks the mail input box to restore focus → paste → Enter after the unified operation interval → each fake pointer flies and clicks its own coordinate in turn (every gap equals the unified SegmentClickGapSeconds, default 1 second) → no Enter at the end of the item; the next item starts after the same unified gap. With the switch off only paste and Enter are sent.',
            '6. Press Space to pause/resume and Esc to abort while running; remaining items are exported to a CSV in the result folder on abort.',
            '',
            'Note: reading xlsx/xls/xlsm requires Microsoft Excel or WPS Spreadsheets installed; fake-pointer clicks and real keystrokes act on the current foreground window — rehearse with testdata\模拟测试内网页.html before production use.'
        )
        HelpBarcodeLines    = @(
            '1. Prepare a table file (xlsx / xls / xlsm / csv); the tracking column is auto-detected by header keywords.',
            '2. Choose "Mail Barcode Generation" on the main menu to enter the file selection menu: select table file (current choice shown) / start barcode generation / back to the main menu; the file must be selected before starting. Valid numbers are extracted (deduplicated, abnormal ones skipped) and the first 10 are previewed.',
            '3. Click "Start barcode generation" and first enter the display interval per barcode (press Enter to use the settings default BarcodeIntervalSeconds of 1 second, range 0.1-60), then press Enter to confirm (Esc to cancel); after a 3-second countdown a popup shows each Code128 barcode in turn.',
            '4. During the run press Space to pause/continue and Esc to abort; on abort the remaining numbers are exported as CSV into the result folder.',
            '',
            'Note: barcodes are Code128, drawn in memory in real time with no image files written; keep the popup visible — a minimized or covered window cannot be scanned.'
        )
        HelpModifyLines    = @(
            '1. Prepare a workbook (xlsx / xls / xlsm / csv); the tracking column is auto-detected by header keywords.',
            '2. Choose "Mail Modify Assist" to enter the prep menu: pointer count (shown only when no preset pointers are set) / select workbook / start modify / back to main menu.',
            '3. After clicking "Start modify", the mail input box coordinate is captured first (click the tracking input box on the target page within 20 seconds, Esc returns to the main menu; the script clicks it before each item to restore focus, preventing focus loss after the previous save), then pointers are recorded one by one: each pointer first records its coordinate by clicking (within 20 seconds), then you enter the text to paste after it hits (e.g. 2000, Enter to leave empty for click only), and finally choose whether an extra Enter should follow the paste; after recording you may save to ModifyMailBoxCoordinates in settings.txt (format (999,999)) and ModifyPresetCoordinates (format (999,999,pasteValue,enter1or0)) so next time manual recording is skipped.',
            '4. Then enter the pointer operation interval (press Enter to use the settings default ModifyClickGapSeconds of 1.2 seconds, range 0.1-60), pick the workbook, and confirm "About to modify X valid tracking numbers" (Enter to start, Esc to cancel); a 3-second countdown follows — click the tracking input box on the target page during the countdown and keep the window focused.',
            '5. Per tracking number: a fake pointer first clicks the tracking input box to restore focus → paste → Enter after one operation interval → each fake pointer flies to its coordinate, clicks and pastes its own text (extra Enter if configured, one operation interval between pointers) → Alt+S is sent to save, followed by two Enters (the operation interval applies before each Enter and between the two) → after one operation interval the next item starts.',
            '6. Press Space to pause/resume and Esc to abort while running; remaining items are exported to a CSV in the result folder on abort.',
            '',
            'Note: reading xlsx/xls/xlsm requires Microsoft Excel or WPS Spreadsheets installed; fake-pointer clicks and real keystrokes (including Alt+S) act on the current foreground window — rehearse with testdata\模拟测试内网页.html before production use.'
        )
    }
}

