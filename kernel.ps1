#requires -Version 5.1
# PostEase - 邮帮手

# 参数：-Lang(zh/en) -SourceFile/-DispatchedFile(查询) -TrackingColumn(预留未用) -DispatchFile(配发) -Interval(0.3~60) -NoPause(跳过停顿)
param(
    [ValidateSet('zh', 'en')]
    [string]$Lang,
    [string]$SourceFile,
    [string]$DispatchedFile,
    [string]$TrackingColumn,
    [string]$DispatchFile,
    [Nullable[double]]$Interval,
    [switch]$NoPause
)

# 版本号
$Script:AppVersion = 'v0.6'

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

# ---------- 目录与日志路径：由脚本位置推导；report 存日志，result 存导出 ----------
$Script:RootDir = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Script:RootDir)) { $Script:RootDir = (Get-Location).Path }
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
    Write-Log ('Script root: {0}' -f (Format-LogValue $PSScriptRoot))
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
    $captureWasIntercepted = $false
    if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) {
        try {
            $captureWasIntercepted = [ChinaPostGlobalKeyHook]::InterceptEnabled
            [ChinaPostGlobalKeyHook]::InterceptEnabled = $false
            Suspend-KeyCapture
        }
        catch {
        }
    }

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
        if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) {
            try {
                [ChinaPostGlobalKeyHook]::DrainQueue()
                if ($captureWasIntercepted) {
                    [ChinaPostGlobalKeyHook]::InterceptEnabled = $true
                }
                Resume-KeyCapture
            }
            catch {
            }
        }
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
    if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) {
        try {
            [ChinaPostGlobalKeyHook]::InterceptEnabled = $false
            Suspend-KeyCapture
        }
        catch {
        }
    }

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
        if ($null -ne $Script:KeyMonitorReady -and $Script:KeyMonitorReady) {
            try {
                [ChinaPostGlobalKeyHook]::DrainQueue()
                Resume-KeyCapture
            }
            catch {
            }
        }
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

# 导出遗漏清单为 result 下 CSV（UTF-8：序号/邮件号/源表行号/文件名）；失败抛错
function Export-Result {
    param([object[]]$Items, [string]$SourcePath)

    try {
        $resultDir = Join-Path $PSScriptRoot 'result'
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
        $resultDir = Join-Path $PSScriptRoot 'result'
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
        Write-Host ''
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
    return $targets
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
    Write-Line ('  ' + (Get-T 'DispatchPauseHint')) 'DarkGray'
    Write-Line ('  ' + ((Get-T 'DispatchInterval') -f $interval)) 'DarkGray'

    if ($NoPause) {
        Write-Log 'Dispatch running without confirmation because NoPause was supplied'
    }
    else {
        Write-Host ''
        Write-Line ('  ' + ((Get-T 'DispatchConfirm') -f $valid.Count)) 'Yellow'
        Write-Host ''
        if (-not (Wait-DispatchConfirm)) {
            Write-Log 'Dispatch cancelled at the confirmation prompt'
            # 等 Esc 物理松开并清空钩子队列/控制台缓冲：长按 Esc 的重复键若漏进主菜单，会造成重绘错乱、旧提示残留
            Wait-EscReleased
            return
        }
    }

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false
    [void](Enter-KeyIntercept)

    $pasted = 0
    $index = 0
    $total = $valid.Count
    $pauseCount = 0
    $startTime = Get-Date

    # 统一操作间隔：与条间节奏同一个值（-Interval 参数或本次询问值）
    $clickGapSeconds = $interval
    $delayMs = $Script:PointerClickDelayMs

    $cursor = [ChinaPostMarkerNative]::Cursor()
    $homeX = $cursor.X
    $homeY = $cursor.Y

    $scale = 1
    try {
        $graphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
        $dpiScale = $graphics.DpiX / 96.0
        $graphics.Dispose()
        if ($dpiScale -ge 1.25) { $scale = [int][Math]::Round($dpiScale) }
    }
    catch {
    }

    $hostForm = $null
    $pointers = @()

    try {
        if ($targets.Count -gt 0) {
            $hostForm = New-PointerHost

            $palette = @(
                @(40, 110, 235),
                @(25, 160, 110),
                @(235, 140, 40),
                @(170, 70, 200),
                @(220, 60, 60),
                @(30, 160, 200)
            )

            for ($i = 0; $i -lt $targets.Count; $i++) {
                $rgb = $palette[($i % $palette.Count)]
                $body = [System.Drawing.Color]::FromArgb(255, $rgb[0], $rgb[1], $rgb[2])
                $edge = [System.Drawing.Color]::FromArgb(200, [Math]::Floor($rgb[0] * 0.3), [Math]::Floor($rgb[1] * 0.3), [Math]::Floor($rgb[2] * 0.3))
                $sprite = New-PointerSprite -Scale $scale -Body $body -Edge $edge
                $label = [string]($i + 1)
                $tagColor = [System.Drawing.Color]::FromArgb(215, $rgb[0], $rgb[1], $rgb[2])
                $pointer = New-PointerWindow -OwnerForm $hostForm -Sprite $sprite -Label $label -LabelColor $tagColor
                $pointers += $pointer
                Set-PointerPosition -Pointer $pointer -X ($homeX + 30 + 40 * $i) -Y ($homeY + 36)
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

            Show-Header
            if ($invisible.Count -gt 0) {
                Write-Line ('  ' + (Get-T 'PointerNotVisible')) 'Red'
                Write-Log ('Dispatch pointer windows invisible: {0}' -f ($invisible -join ', ')) 'ERROR'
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

        Write-Line ('  ' + (Get-T 'DispatchFocusHint')) 'Cyan'
        # 3 秒倒数供切换到目标网页，倒数期间 Esc 可中止
        for ($c = 3; $c -ge 1; $c--) {
            Write-Line ('  ' + ((Get-T 'DispatchCountdown') -f $c)) 'Yellow'
            Wait-DispatchInterval -Seconds 1
            if ($Script:DispatchAborted) { break }
        }

        # 主循环：逐条 粘贴邮件号 -> 统一间隔后回车 -> 假指针按统一间隔依次点击 -> 条与条之间按统一间隔
        while ($index -lt $total) {
            if ($Script:DispatchAborted) { break }

            $entry = $valid[$index]
            $index++
            Write-Line ('  ' + ((Get-T 'DispatchRunning') -f $index, $total, $entry.Tracking)) 'Gray'
            Write-Log ('Dispatch paste: index={0}/{1}, tracking={2}, row={3}' -f $index, $total, $entry.Tracking, $entry.Row)

            # 每条开始前先点击邮件号输入框恢复焦点，避免上一条操作后焦点丢失
            Invoke-MailBoxFocusClick -MailBox $mailBox -HomeX $homeX -HomeY $homeY -DelayMs $delayMs -LogLabel 'Dispatch' -Index $index

            $pasteOk = $false
            if (Set-SystemClipboard -Text $entry.Tracking) {
                Start-Sleep -Milliseconds 60
                if (Send-KeysToTarget -Keys '^v') {
                    $pasteOk = $true
                }
            }
            if ($pasteOk) { $pasted++ }
            else { Write-Log ('Dispatch paste failed for {0}' -f $entry.Tracking) 'ERROR' }

            if ($Script:DispatchAborted) { break }

            # 粘贴后隔一个统一操作间隔再回车（空格暂停 / Esc 中止有效）
            $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
            if ($waitResult -eq 'abort') { break }

            # 第一次回车：提交粘贴的邮件号
            if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
                Write-Log ('Dispatch enter failed for {0}' -f $entry.Tracking) 'ERROR'
            }

            # 回车后隔统一操作间隔假指针首次点击，之后每个指针间隔 clickGapSeconds 依次点击
            if ($pointers.Count -gt 0) {
                $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
                if ($waitResult -eq 'abort') { break }
                for ($p = 0; $p -lt $pointers.Count; $p++) {
                    if ($p -gt 0) {
                        $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
                        if ($waitResult -eq 'abort') { break }
                    }
                    Write-Line ('  ' + ((Get-T 'SegmentClicking') -f $pointers[$p].Label, $clickGapSeconds)) 'DarkGray'
                    Invoke-PointerFakeClick -Pointer $pointers[$p] -TargetX $targets[$p].X -TargetY $targets[$p].Y -HomeX $homeX -HomeY $homeY -DelayMs $delayMs
                    Write-Log ('Dispatch pointer click: index={0}, pointer={1}, target=({2},{3})' -f $index, $pointers[$p].Label, $targets[$p].X, $targets[$p].Y)
                }
                if ($Script:DispatchAborted) { break }
            }

            if ($index -lt $total) {
                $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
                if ($waitResult -eq 'abort') { break }
                if ($waitResult -eq 'paused') { $pauseCount++ }
            }
        }

        # 收尾：统计耗时与暂停次数写入日志
        Write-Host ''
        Write-Rule '=' 64
        $elapsed = ((Get-Date) - $startTime).TotalSeconds
        Write-Log ('Dispatch finished: pasted={0}, total={1}, aborted={2}, pauses={3}, elapsed={4:n1}s' -f $pasted, $total, $Script:DispatchAborted, $pauseCount, $elapsed)

        if ($Script:DispatchAborted) {
            Write-Line ('  ' + ((Get-T 'DispatchStopped') -f $pasted, $total)) 'Yellow'
            Write-Log 'Dispatch aborted by the user'
            $remain = @()
            for ($k = $index; $k -lt $total; $k++) { $remain += $valid[$k] }
            if ($remain.Count -gt 0) {
                $outFile = Export-DispatchRemaining -Items $remain -SourcePath $file
                if ($outFile) {
                    Write-Line ('  ' + ((Get-T 'DispatchRemaining') -f $remain.Count, $outFile)) 'Cyan'
                }
            }
        }
        else {
            Write-Line ('  ' + ((Get-T 'DispatchDone') -f $pasted)) 'Green'
        }

        if ($skipped.Count -gt 0) {
            Write-Line ('  ' + ((Get-T 'DispatchSkipped') -f $skipped.Count)) 'DarkYellow'
        }
        Write-Rule '-' 64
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

    $scale = 1
    try {
        $graphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
        $dpiScale = $graphics.DpiX / 96.0
        $graphics.Dispose()
        if ($dpiScale -ge 1.25) { $scale = [int][Math]::Round($dpiScale) }
    }
    catch {
    }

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
        foreach ($pm in [regex]::Matches($Script:SegmentPresetCoordinates, '\(\s*(\d+)\s*,\s*(\d+)\s*\)')) {
            $presetTargets += @{ X = [int]$pm.Groups[1].Value; Y = [int]$pm.Groups[2].Value }
        }
        if ($presetTargets.Count -gt $Script:PointerMaxCount) {
            Show-Header
            Write-Line ('  ' + ((Get-T 'SegmentPresetTooMany') -f $presetTargets.Count, $Script:PointerMaxCount)) 'Yellow'
            Write-Log ('Segment preset coordinates {0} exceed max pointers {1}, truncated' -f $presetTargets.Count, $Script:PointerMaxCount) 'WARN'
            $presetTargets = @($presetTargets | Select-Object -First $Script:PointerMaxCount)
            Write-Host ''
            Wait-AnyKey
        }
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
        foreach ($pm in [regex]::Matches($Script:SegmentPresetCoordinates, '\(\s*(\d+)\s*,\s*(\d+)\s*\)')) {
            $presetTargets += @{ X = [int]$pm.Groups[1].Value; Y = [int]$pm.Groups[2].Value }
        }
        if ($presetTargets.Count -gt $Script:PointerMaxCount) {
            $presetTargets = @($presetTargets | Select-Object -First $Script:PointerMaxCount)
        }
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

    # 询问页：先问是否保存坐标（仅手动录制），再问指针点击间隔，之后才读取表格
    Show-Header
    if ($manualRecorded) {
        Read-SaveCoordinatesChoice -Targets $targets -SettingKey 'SegmentPresetCoordinates' -LogLabel 'Segment' -MailBox $mailBox -MailBoxSettingKey 'SegmentMailBoxCoordinates'
    }
    # 操作间隔仅本次运行生效：输入值存局部变量，不覆盖 settings 默认值，重进功能仍显示 settings 默认
    $segmentGapSeconds = $Script:SegmentClickGapSeconds
    if ($targets.Count -gt 0) {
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

    Write-Host ''
    Write-Line ('  ' + (Get-T 'DispatchPauseHint')) 'DarkGray'

    Write-Host ''
    Write-Line ('  ' + ((Get-T 'SegmentConfirm') -f $valid.Count)) 'Yellow'
    Write-Host ''
    # 确认期间暂停按键抢占，否则 Esc 被全局钩子吞掉、Wait-DispatchConfirm 收不到而无法取消
    if ($Script:KeyMonitorReady) {
        try { [ChinaPostGlobalKeyHook]::InterceptEnabled = $false } catch { }
        Suspend-KeyCapture
    }
    $confirmed = Wait-DispatchConfirm
    if ($Script:KeyMonitorReady) {
        try {
            [ChinaPostGlobalKeyHook]::DrainQueue()
            [ChinaPostGlobalKeyHook]::InterceptEnabled = $true
        }
        catch {
        }
        Resume-KeyCapture
        Reset-KeyFlags
    }
    if (-not $confirmed) {
        Write-Log 'Segment assist cancelled at the confirmation prompt'
        # 等 Esc 物理松开并清空缓冲，避免长按 Esc 的重复键漏进主菜单
        Wait-EscReleased
        Exit-KeyIntercept
        return
    }

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false

    Write-Host ''
    Write-Line ('  ' + (Get-T 'DispatchFocusHint')) 'Cyan'
    # 3 秒倒数供切换到目标网页，倒数期间 Esc 可中止
    for ($c = 3; $c -ge 1; $c--) {
        Write-Line ('  ' + ((Get-T 'DispatchCountdown') -f $c)) 'Yellow'
        Wait-DispatchInterval -Seconds 1
        if ($Script:DispatchAborted) { break }
    }

    # 指针点击间隔使用本次运行输入值（默认 1 秒：粘贴/回车/指针/条间全部使用统一间隔）；条末无第二次回车
    $clickGapSeconds = $segmentGapSeconds
    if ($clickGapSeconds -lt 0.1 -or $clickGapSeconds -gt 60) { $clickGapSeconds = 1 }
    $delayMs = $Script:PointerClickDelayMs

    $cursor = [ChinaPostMarkerNative]::Cursor()
    $homeX = $cursor.X
    $homeY = $cursor.Y

    $scale = 1
    try {
        $graphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
        $dpiScale = $graphics.DpiX / 96.0
        $graphics.Dispose()
        if ($dpiScale -ge 1.25) { $scale = [int][Math]::Round($dpiScale) }
    }
    catch {
    }

    $hostForm = $null
    $pointers = @()
    $pasted = 0
    $index = 0
    $total = $valid.Count
    $startTime = Get-Date

    try {
        if ($targets.Count -gt 0) {
            $hostForm = New-PointerHost

            $palette = @(
                @(40, 110, 235),
                @(25, 160, 110),
                @(235, 140, 40),
                @(170, 70, 200),
                @(220, 60, 60),
                @(30, 160, 200)
            )

            for ($i = 0; $i -lt $targets.Count; $i++) {
                $rgb = $palette[($i % $palette.Count)]
                $body = [System.Drawing.Color]::FromArgb(255, $rgb[0], $rgb[1], $rgb[2])
                $edge = [System.Drawing.Color]::FromArgb(200, [Math]::Floor($rgb[0] * 0.3), [Math]::Floor($rgb[1] * 0.3), [Math]::Floor($rgb[2] * 0.3))
                $sprite = New-PointerSprite -Scale $scale -Body $body -Edge $edge
                $label = [string]($i + 1)
                $tagColor = [System.Drawing.Color]::FromArgb(215, $rgb[0], $rgb[1], $rgb[2])
                $pointer = New-PointerWindow -OwnerForm $hostForm -Sprite $sprite -Label $label -LabelColor $tagColor
                $pointers += $pointer
                Set-PointerPosition -Pointer $pointer -X ($homeX + 30 + 40 * $i) -Y ($homeY + 36)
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

            Show-Header
            if ($invisible.Count -gt 0) {
                Write-Line ('  ' + (Get-T 'PointerNotVisible')) 'Red'
                Write-Log ('Segment pointer windows invisible: {0}' -f ($invisible -join ', ')) 'ERROR'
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

        # 主循环：逐条 粘贴邮件号 -> 假指针按 2 秒间隔依次点击 -> 回车
        while ($index -lt $total) {
            if ($Script:DispatchAborted) { break }

            $entry = $valid[$index]
            $index++
            Write-Line ('  ' + ((Get-T 'SegmentRunning') -f $index, $total, $entry.Tracking)) 'Gray'
            Write-Log ('Segment paste: index={0}/{1}, tracking={2}, row={3}' -f $index, $total, $entry.Tracking, $entry.Row)

            # 每条开始前先点击邮件号输入框恢复焦点，避免上一条操作后焦点丢失
            Invoke-MailBoxFocusClick -MailBox $mailBox -HomeX $homeX -HomeY $homeY -DelayMs $delayMs -LogLabel 'Segment' -Index $index

            $pasteOk = $false
            if (Set-SystemClipboard -Text $entry.Tracking) {
                Start-Sleep -Milliseconds 60
                if (Send-KeysToTarget -Keys '^v') {
                    $pasteOk = $true
                }
            }
            if ($pasteOk) { $pasted++ }
            else { Write-Log ('Segment paste failed for {0}' -f $entry.Tracking) 'ERROR' }

            if ($Script:DispatchAborted) { break }

            # 粘贴后隔一个统一操作间隔再回车（空格暂停 / Esc 中止有效）
            $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
            if ($waitResult -eq 'abort') { break }

            # 第一次回车：提交粘贴的邮件号
            if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
                Write-Log ('Segment first enter failed for {0}' -f $entry.Tracking) 'ERROR'
            }

            # 1 秒后第一次假鼠标点击，之后每 1 秒下一个指针依次点击（假指针开关关闭时只粘贴与回车）
            if ($pointers.Count -gt 0) {
                $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
                if ($waitResult -eq 'abort') { break }
                for ($p = 0; $p -lt $pointers.Count; $p++) {
                    if ($p -gt 0) {
                        $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
                        if ($waitResult -eq 'abort') { break }
                    }
                    Write-Line ('  ' + ((Get-T 'SegmentClicking') -f $pointers[$p].Label, $clickGapSeconds)) 'DarkGray'
                    Invoke-PointerFakeClick -Pointer $pointers[$p] -TargetX $targets[$p].X -TargetY $targets[$p].Y -HomeX $homeX -HomeY $homeY -DelayMs $delayMs
                    Write-Log ('Segment pointer click: index={0}, pointer={1}, target=({2},{3})' -f $index, $pointers[$p].Label, $targets[$p].X, $targets[$p].Y)
                }
                if ($Script:DispatchAborted) { break }
            }

            # 条与条之间的节奏间隔：统一操作间隔
            if ($index -lt $total) {
                $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total
                if ($waitResult -eq 'abort') { break }
            }
        }

        Write-Host ''
        Write-Rule '=' 64
        $elapsed = ((Get-Date) - $startTime).TotalSeconds
        Write-Log ('Segment assist finished: pasted={0}, total={1}, aborted={2}, elapsed={3:n1}s' -f $pasted, $total, $Script:DispatchAborted, $elapsed)

        if ($Script:DispatchAborted) {
            Write-Line ('  ' + ((Get-T 'SegmentStopped') -f $pasted, $total)) 'Yellow'
            Write-Log 'Segment assist aborted by the user'
            $remain = @()
            for ($k = $index; $k -lt $total; $k++) { $remain += $valid[$k] }
            if ($remain.Count -gt 0) {
                $outFile = Export-DispatchRemaining -Items $remain -SourcePath $file
                if ($outFile) {
                    Write-Line ('  ' + ((Get-T 'DispatchRemaining') -f $remain.Count, $outFile)) 'Cyan'
                }
            }
        }
        else {
            Write-Line ('  ' + ((Get-T 'SegmentDone') -f $pasted)) 'Green'
        }

        if ($skipped.Count -gt 0) {
            Write-Line ('  ' + ((Get-T 'DispatchSkipped') -f $skipped.Count)) 'DarkYellow'
        }
        Write-Rule '-' 64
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
        foreach ($pm in [regex]::Matches($Script:ModifyPresetCoordinates, '\(\s*(\d+)\s*,\s*(\d+)\s*,\s*([^(),]*)\s*,\s*([01])\s*\)')) {
            $presetTargets += @{
                X = [int]$pm.Groups[1].Value
                Y = [int]$pm.Groups[2].Value
                Value = $pm.Groups[3].Value.Trim()
                EnterAfter = ($pm.Groups[4].Value -eq '1')
            }
        }
        if ($presetTargets.Count -gt $Script:PointerMaxCount) {
            Show-Header
            Write-Line ('  ' + ((Get-T 'SegmentPresetTooMany') -f $presetTargets.Count, $Script:PointerMaxCount)) 'Yellow'
            Write-Log ('Modify preset pointers {0} exceed max pointers {1}, truncated' -f $presetTargets.Count, $Script:PointerMaxCount) 'WARN'
            $presetTargets = @($presetTargets | Select-Object -First $Script:PointerMaxCount)
            Write-Host ''
            Wait-AnyKey
        }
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
    if ($targets.Count -gt 0) {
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

    Write-Host ''
    Write-Line ('  ' + (Get-T 'DispatchPauseHint')) 'DarkGray'

    Write-Host ''
    Write-Line ('  ' + ((Get-T 'ModifyConfirm') -f $valid.Count)) 'Yellow'
    Write-Host ''
    # 确认期间暂停按键抢占，否则 Esc 被全局钩子吞掉、Wait-DispatchConfirm 收不到而无法取消
    if ($Script:KeyMonitorReady) {
        try { [ChinaPostGlobalKeyHook]::InterceptEnabled = $false } catch { }
        Suspend-KeyCapture
    }
    $confirmed = Wait-DispatchConfirm
    if ($Script:KeyMonitorReady) {
        try {
            [ChinaPostGlobalKeyHook]::DrainQueue()
            [ChinaPostGlobalKeyHook]::InterceptEnabled = $true
        }
        catch {
        }
        Resume-KeyCapture
        Reset-KeyFlags
    }
    if (-not $confirmed) {
        Write-Log 'Modify assist cancelled at the confirmation prompt'
        Wait-EscReleased
        Exit-KeyIntercept
        return
    }

    $Script:SpacePressed = $false
    $Script:EscapePressed = $false
    $Script:DispatchAborted = $false

    Write-Host ''
    Write-Line ('  ' + (Get-T 'DispatchFocusHint')) 'Cyan'
    # 3 秒倒数供切换到目标网页，倒数期间 Esc 可中止
    for ($c = 3; $c -ge 1; $c--) {
        Write-Line ('  ' + ((Get-T 'ModifyCountdown') -f $c)) 'Yellow'
        Wait-DispatchInterval -Seconds 1
        if ($Script:DispatchAborted) { break }
    }

    # 指针操作间隔使用本次运行输入值（默认 1.2 秒：回车后 1.2 秒首个指针，之后每间隔一个指针）
    $clickGapSeconds = $modifyGapSeconds
    if ($clickGapSeconds -lt 0.1 -or $clickGapSeconds -gt 60) { $clickGapSeconds = 1.2 }
    $delayMs = $Script:PointerClickDelayMs

    $cursor = [ChinaPostMarkerNative]::Cursor()
    $homeX = $cursor.X
    $homeY = $cursor.Y

    $scale = 1
    try {
        $graphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
        $dpiScale = $graphics.DpiX / 96.0
        $graphics.Dispose()
        if ($dpiScale -ge 1.25) { $scale = [int][Math]::Round($dpiScale) }
    }
    catch {
    }

    $hostForm = $null
    $pointers = @()
    $pasted = 0
    $index = 0
    $total = $valid.Count
    $startTime = Get-Date

    try {
        $hostForm = New-PointerHost

        $palette = @(
            @(40, 110, 235),
            @(25, 160, 110),
            @(235, 140, 40),
            @(170, 70, 200),
            @(220, 60, 60),
            @(30, 160, 200)
        )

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

        Show-Header
        if ($invisible.Count -gt 0) {
            Write-Line ('  ' + (Get-T 'PointerNotVisible')) 'Red'
            Write-Log ('Modify pointer windows invisible: {0}' -f ($invisible -join ', ')) 'ERROR'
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

        # 主循环：逐条 粘贴邮件号 -> 回车 -> 指针依次点击并粘贴各自内容（按需补回车）-> Alt+S 保存
        while ($index -lt $total) {
            if ($Script:DispatchAborted) { break }

            $entry = $valid[$index]
            $index++
            Write-Line ('  ' + ((Get-T 'ModifyRunning') -f $index, $total, $entry.Tracking)) 'Gray'
            Write-Log ('Modify paste: index={0}/{1}, tracking={2}, row={3}' -f $index, $total, $entry.Tracking, $entry.Row)

            # 每条开始前先点击邮件号输入框恢复焦点，避免上一条 Alt+S/回车后焦点丢失；点击后光标飞回原位
            Invoke-MailBoxFocusClick -MailBox $mailBox -HomeX $homeX -HomeY $homeY -DelayMs $delayMs -LogLabel 'Modify' -Index $index

            $pasteOk = $false
            if (Set-SystemClipboard -Text $entry.Tracking) {
                Start-Sleep -Milliseconds 60
                if (Send-KeysToTarget -Keys '^v') {
                    $pasteOk = $true
                }
            }
            if ($pasteOk) { $pasted++ }
            else { Write-Log ('Modify paste failed for {0}' -f $entry.Tracking) 'ERROR' }

            if ($Script:DispatchAborted) { break }

            # 粘贴后隔一个统一操作间隔再回车（空格暂停 / Esc 中止有效）
            $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total -PausedKey 'ModifyPaused' -ResumeKey 'ModifyResume'
            if ($waitResult -eq 'abort') { break }

            # 第一次回车：提交粘贴的邮件号
            if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
                Write-Log ('Modify first enter failed for {0}' -f $entry.Tracking) 'ERROR'
            }

            # 操作间隔后第一个指针点击，之后每个指针隔一个操作间隔；命中后按各自配置粘贴内容并按需补回车
            $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total -PausedKey 'ModifyPaused' -ResumeKey 'ModifyResume'
            if ($waitResult -eq 'abort') { break }
            for ($p = 0; $p -lt $pointers.Count; $p++) {
                if ($p -gt 0) {
                    $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total -PausedKey 'ModifyPaused' -ResumeKey 'ModifyResume'
                    if ($waitResult -eq 'abort') { break }
                }
                Write-Line ('  ' + ((Get-T 'SegmentClicking') -f $pointers[$p].Label, $clickGapSeconds)) 'DarkGray'
                Invoke-PointerFakeClick -Pointer $pointers[$p] -TargetX $targets[$p].X -TargetY $targets[$p].Y -HomeX $homeX -HomeY $homeY -DelayMs $delayMs
                Write-Log ('Modify pointer click: index={0}, pointer={1}, target=({2},{3})' -f $index, $pointers[$p].Label, $targets[$p].X, $targets[$p].Y)

                if (-not [string]::IsNullOrEmpty($targets[$p].Value)) {
                    if (Set-SystemClipboard -Text $targets[$p].Value) {
                        Start-Sleep -Milliseconds 60
                        if (Send-KeysToTarget -Keys '^v') {
                            Start-Sleep -Milliseconds 150
                            Write-Log ('Modify pointer paste: index={0}, pointer={1}, value={2}' -f $index, $pointers[$p].Label, $targets[$p].Value)
                            if ($targets[$p].EnterAfter) {
                                if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
                                    Write-Log ('Modify pointer enter failed: index={0}, pointer={1}' -f $index, $pointers[$p].Label) 'ERROR'
                                }
                            }
                        }
                    }
                }
            }
            if ($Script:DispatchAborted) { break }

            # 条末发送 Alt+S 保存，随后补按两次回车（保存确认）
            Write-Line ('  ' + (Get-T 'ModifySaving')) 'DarkGray'
            if (-not (Send-KeysToTarget -Keys '%s')) {
                Write-Log ('Modify Alt+S failed for {0}' -f $entry.Tracking) 'ERROR'
            }
            else {
                Write-Log ('Modify Alt+S sent: index={0}, tracking={1}' -f $index, $entry.Tracking)
                # Alt+S 后补按两次回车，回车前与两次回车之间均使用统一操作间隔
                for ($e = 1; $e -le 2; $e++) {
                    $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total -PausedKey 'ModifyPaused' -ResumeKey 'ModifyResume'
                    if ($waitResult -eq 'abort') { break }
                    if ($Script:DispatchAborted) { break }
                    if (-not (Send-KeysToTarget -Keys '{ENTER}')) {
                        Write-Log ('Modify save enter {0} failed for {1}' -f $e, $entry.Tracking) 'ERROR'
                    }
                    else {
                        Write-Log ('Modify save enter {0} sent: index={1}' -f $e, $index)
                    }
                }
            }

            # 条与条之间的节奏间隔：统一操作间隔
            if ($index -lt $total) {
                $waitResult = Wait-PauseAwareInterval -Seconds $clickGapSeconds -Index $index -Total $total -PausedKey 'ModifyPaused' -ResumeKey 'ModifyResume'
                if ($waitResult -eq 'abort') { break }
            }
        }

        Write-Host ''
        Write-Rule '=' 64
        $elapsed = ((Get-Date) - $startTime).TotalSeconds
        Write-Log ('Modify assist finished: pasted={0}, total={1}, aborted={2}, elapsed={3:n1}s' -f $pasted, $total, $Script:DispatchAborted, $elapsed)

        if ($Script:DispatchAborted) {
            Write-Line ('  ' + ((Get-T 'ModifyStopped') -f $pasted, $total)) 'Yellow'
            Write-Log 'Modify assist aborted by the user'
            $remain = @()
            for ($k = $index; $k -lt $total; $k++) { $remain += $valid[$k] }
            if ($remain.Count -gt 0) {
                $outFile = Export-DispatchRemaining -Items $remain -SourcePath $file
                if ($outFile) {
                    Write-Line ('  ' + ((Get-T 'ModifyRemaining') -f $remain.Count, $outFile)) 'Cyan'
                }
            }
        }
        else {
            Write-Line ('  ' + ((Get-T 'ModifyDone') -f $pasted)) 'Green'
        }

        if ($skipped.Count -gt 0) {
            Write-Line ('  ' + ((Get-T 'ModifySkipped') -f $skipped.Count)) 'DarkYellow'
        }
        Write-Rule '-' 64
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

    Write-Host ''
    Write-Line ('  ' + (Get-T 'BarcodePauseHint')) 'DarkGray'
    Write-Host ''
    Write-Line ('  ' + ((Get-T 'BarcodeConfirm') -f $valid.Count)) 'Yellow'
    Write-Host ''
    # 确认期间暂停按键抢占，否则 Esc 被全局钩子吞掉、Wait-DispatchConfirm 收不到而无法取消
    if ($Script:KeyMonitorReady) {
        try { [ChinaPostGlobalKeyHook]::InterceptEnabled = $false } catch { }
        Suspend-KeyCapture
    }
    $confirmed = Wait-DispatchConfirm
    if ($Script:KeyMonitorReady) {
        try {
            [ChinaPostGlobalKeyHook]::DrainQueue()
            [ChinaPostGlobalKeyHook]::InterceptEnabled = $true
        }
        catch {
        }
        Resume-KeyCapture
        Reset-KeyFlags
    }
    if (-not $confirmed) {
        Write-Log 'Barcode display cancelled at the confirmation prompt'
        # 等 Esc 物理松开并清空缓冲，避免长按 Esc 的重复键漏进主菜单
        Wait-EscReleased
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

# ---------- 主循环运行时状态 ----------
$Script:ExitRequested = $false   # 主循环退出标志，启动时必须重置
$Script:LastResult = $null       # 最近一次查询结果，运行期临时数据

# 程序入口：1) 日志/标题/图标/置顶/版本/编码 2) 定语言（参数优先）3) 按扩展名定 COM 需求 4) 参数驱动或交互主循环
# 全程 try/finally，结束时恢复控制台编码并写会话结束日志
function Start-Main {
    # 加载 settings\settings.txt（唯一配置来源，缺失时自动生成）
    Initialize-AppSettings
    Initialize-Log
    Set-LegacyConsoleCompat
    Set-ConsoleWindowTitle
    Set-ConsoleWindowSize
    Set-ConsoleWindowIcon
    Set-ConsoleWindowTopMost
    Disable-ConsoleQuickEdit
    if ($PSVersionTable.PSVersion.Major -lt 5) {
        Write-Host 'This script requires PowerShell 5.1 or newer.' -ForegroundColor Red
        Write-Log ('Unsupported PowerShell version: {0}' -f $PSVersionTable.PSVersion) 'ERROR'
        return
    }

    $origEncoding = [Console]::OutputEncoding
    try {
        if ([Console]::IsOutputRedirected) {
            [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
        }
    }
    catch {
        Write-Log ('Failed to switch console encoding: {0}' -f $_.Exception.Message) 'WARN'
    }

    # 全局键盘监听启动时安装并常驻，所有模块共用；失败时各模块自行提示，不中断程序
    [void](Initialize-KeyMonitor)

    try {
        if (-not $Lang) {
            if (-not (Show-LanguageMenu)) {
                Write-Log 'Application exited at the language menu'
                return
            }
        }
        else {
            $Script:UiLang = $Lang
            Write-Log ('Language from parameter: {0}' -f $Lang)
        }

        Write-Log ('UI language: {0}' -f $Script:UiLang)
        Set-ConsoleWindowTitle

        $needsCom = $true
        # 仅当输入文件全为 .csv 时才不需要表格软件（CSV 由脚本自行解析）
        if ($SourceFile -and $SourceFile.EndsWith('.csv', [System.StringComparison]::OrdinalIgnoreCase) -and
            $DispatchedFile -and $DispatchedFile.EndsWith('.csv', [System.StringComparison]::OrdinalIgnoreCase)) {
            $needsCom = $false
        }
        if ($DispatchFile -and $DispatchFile.EndsWith('.csv', [System.StringComparison]::OrdinalIgnoreCase)) {
            $needsCom = $false
        }
        if ($needsCom -and -not (Test-ExcelComAvailable)) {
            Write-Host ''
            Write-Line ('  ' + (Get-T 'OfficeMissing')) 'Red'
            Write-Line ('  ' + (Get-T 'OfficeMissingHint')) 'Yellow'
            Write-Log 'Application aborted: no spreadsheet COM engine available' 'ERROR'
            if (-not $NoPause) { Wait-AnyKey }
            return
        }
        if (-not $needsCom) {
            Write-Log 'Spreadsheet COM engine is not required: all supplied files are CSV'
        }

        # 带全量参数时跳过主页直接执行，便于批处理/计划任务调用
        if ($SourceFile -and $DispatchedFile) {
            Write-Log 'Non-interactive mode: both workbook paths were supplied'
            Invoke-Lookup
            return
        }

        if ($DispatchFile) {
            Write-Log 'Non-interactive mode: dispatch file supplied'
            Invoke-Dispatch
            return
        }

        # 交互主循环：显示主页并分派，退出或取消时结束
        while (-not $Script:ExitRequested) {
            $index = Show-Menu
            switch ($index) {
                0 {
                    Write-Log 'Action: lookup'
                    Invoke-Lookup
                }
                1 {
                    Write-Log 'Action: dispatch'
                    Invoke-Dispatch
                }
                2 {
                    Write-Log 'Action: marker'
                    Invoke-MailMarker
                }
                3 {
                    Write-Log 'Action: region filter'
                    Invoke-RegionFilter
                }
                4 {
                    Write-Log 'Action: segment assist'
                    Invoke-SegmentAssist
                }
                5 {
                    Write-Log 'Action: mail barcode generation'
                    Invoke-BarcodeShow
                }
                6 {
                    Write-Log 'Action: modify assist'
                    Invoke-ModifyAssist
                }
                7 {
                    Write-Log 'Action: help'
                    Show-Help
                }
                8 {
                    Write-Log 'Action: exit'
                    $Script:ExitRequested = $true
                }
                default {
                    Write-Log 'Main menu cancelled, exiting'
                    $Script:ExitRequested = $true
                }
            }
        }
    }
    catch {
        Write-LogError 'Unhandled error in the main flow' $_
        throw
    }
    finally {
        Exit-KeyIntercept
        Stop-KeyMonitor
        try { [Console]::OutputEncoding = $origEncoding } catch { }
        Write-Log '========== Session end =========='
    }
}

# 顶层入口：调用 Start-Main；致命错误写日志并提示位置，等待按键
try {
    Start-Main
}
catch {
    Write-LogError 'Fatal error, the application stopped unexpectedly' $_
    Write-Host ''
    Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Red
    Write-Host ('  Log file: ' + $Script:LogPath) -ForegroundColor DarkGray
    Write-Host ''
    try { [void](Read-InputLine) } catch { }
}