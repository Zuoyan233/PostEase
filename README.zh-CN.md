# 邮帮手

一个基于 PowerShell 的中国邮政邮件处理辅助工具，把日常重复的查号、配发、标识、筛选、下段、条码与修改操作集中到同一个方向键菜单里。

> 本文档为简体中文版，英文版见 [README.md](README.md)。

---

## 1. 项目简介

**邮帮手（PostEase）** 以入口程序 [kernel.ps1](kernel.ps1) 为唯一启动点，并点源加载 `lib\` 下的功能模块（详见第 7 节）。它提供 **七个功能**，它们共用菜单、表格读取、日志、多语言、控制台标题/图标/尺寸，以及同一个常驻的全局键盘钩子。全部功能通过方向键主菜单进入，没有独立子程序。

主菜单共 9 项：「查询遗漏未封发邮件」「自动配发邮件」「标识邮件辅助」「省市区邮件筛选」「下段辅助」「邮件条码生成」「邮件修改辅助」，以及「其它选项」分组下的「使用说明」「退出程序」。

## 2. 功能一览

| # | 功能 | 说明 |
|---|---|---|
| 1 | 查询遗漏未封发邮件 | 读取源表格与已封发表格 → 源表内去重 → 与已封发对比 → 仅存在于源表的邮件号导出为 CSV |
| 2 | 自动配发邮件 | 逐条「点击邮件号输入框恢复焦点 → 粘贴 → 间隔后回车 → 假指针依次点击 → 下一条」，空格暂停、Esc 中止，未完成条目导出 CSV |
| 3 | 标识邮件辅助 | 按顺序录制每个假指针的点击坐标，随后各指针轮流飞往坐标并模拟点击，按设定间隔交接 |
| 4 | 省市区邮件筛选 | 省 → 市 → 区县三级复选筛选，结束时把筛中记录与未筛中记录分别导出两份 CSV |
| 5 | 下段辅助 | 复用假指针与粘贴/回车能力；准备菜单内含假指针开关（关闭时只做粘贴 + 回车，末条不回车） |
| 6 | 邮件条码生成 | 读取邮件号后逐条弹出顶层窗口展示 Code128 条码（内存绘制，无图片文件），空格暂停、Esc 中止 |
| 7 | 邮件修改辅助 | 每个指针可记录「坐标 + 粘贴内容 + 是否补回车」；每条末尾发送 `Alt+S` 保存并补两次回车 |

共同行为：

- 邮件号自动识别：按表头关键词匹配，找不到时回退到数据列特征打分。
- 队列构建：源表内先去重，格式异常（位数不足或含字母）条目跳过并统计，不静默丢弃。
- 计数前确认：显示待处理清单（前 10 条），Enter 开始、Esc 取消，确认后 3 秒倒数。
- 运行中「空格暂停 / Esc 中止」，中止后剩余条目自动导出到 `result\`。

## 3. 系统要求

| 项目 | 要求 |
|---|---|
| 操作系统 | Windows 7 及以上（兼容 Win7 / Win8.x 老旧控制台） |
| 运行环境 | Windows PowerShell 5.1 或 PowerShell 7 以上更高版本 |
| 表格读取 | `.csv` 由程序原生解析，无需办公软件；`.xlsx/.xls/.xlsm` 需要本机安装 Microsoft Excel 或 WPS 表格 |
| 注入类功能 | 自动配发 / 标识 / 下段 / 修改需要前台桌面会话（会注入真实按键与鼠标动作），无头或远程环境不可用 |
| 编码 | `kernel.ps1` 必须为 UTF-8 with BOM；启动器使用 `chcp 65001` |

>[!Warning]
> Windows PowerShell 6.x 不支持部分特性，硬性要求使用 Windows PowerShell 5.1 或 Windows PowerShell 7 以上更高版本。

若本机缺少 PowerShell，启动器会提示官方下载地址，用浏览器打开链接安装后重启即可：

- Windows PowerShell 5.1：<https://www.microsoft.com/en-us/download/details.aspx?id=54616>
- Windows PowerShell 7（Windows 10 / 11 推荐，含 MSI 安装步骤）：<https://learn.microsoft.com/zh-cn/powershell/scripting/install/install-powershell-on-windows?view=powershell-7.6#msi>

## 4. 快速开始

1. 双击 [启动邮帮手 - Launch PostEase.cmd](启动邮帮手%20-%20Launch%20PostEase.cmd)（推荐入口，会自动探测可用的 PowerShell）。
2. 首次运行按提示选择界面语言（简体中文 / English）。
3. 用 ↑ ↓ 移动光标、Enter 确认、Esc 返回主页，选择需要的功能。
4. 大部分功能先「选择表格」，再「开始 xxx」；首次使用建议先在 `testdata\` 的样例与 `模拟测试内网页.html` 上演练。

也可以直接运行程序（需允许执行策略）：

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File ".\kernel.ps1"
```

## 5. 配置文件 settings.txt

配置位于 `settings\settings.txt`（`Key = Value`，`#` 注释，UTF-8 BOM）。该文件是唯一配置来源，被删除时会按内置默认值重新生成；升级时缺失的键会在模板对应位置自动补齐，用户已填写的值不会被覆盖。

主要键值（默认值取自程序内 `$defaults`）：

| 键 | 默认值 | 说明 |
|---|---|---|
| `UiLang` | `zh` | 界面语言 |
| `PinToTop` | `true` | 控制台是否置顶 |
| `WindowWidth` / `WindowHeight` | `90` / `28` | 启动时窗口尺寸（0 表示保持原样） |
| `MailNumberKeywords` | `邮件号,运单号,单号,…` | 邮件号列的表头关键词 |
| `PointerMinCount` / `PointerMaxCount` | `2` / `20` | 假指针数量上下限 |
| `PointerRecordSeconds` | `20` | 坐标录制等待秒数 |
| `PointerClickDelayMs` | `0` | 每次点击前等待毫秒 |
| `DispatchEnablePointers` | `false` | 自动配发是否启用假指针 |
| `DispatchClickGapSeconds` | `0.5` | 自动配发统一操作间隔 |
| `DispatchPresetCoordinates` | 空 | 自动配发假指针预设坐标，`(999,999),(999,999)` |
| `DispatchMailBoxCoordinates` | 空 | 自动配发邮件号输入框坐标，`(999,999)` |
| `SegmentEnablePointers` | `false` | 下段辅助是否启用假指针 |
| `SegmentClickGapSeconds` | `1` | 下段辅助统一操作间隔 |
| `SegmentPresetCoordinates` / `SegmentMailBoxCoordinates` | 空 | 下段辅助预设坐标 / 输入框坐标 |
| `MarkerDefaultIntervalSeconds` | `2` | 标识邮件默认交接间隔 |
| `MarkerPresetCoordinates` | 空 | 标识邮件预设坐标 |
| `ModifyClickGapSeconds` | `1.2` | 邮件修改辅助统一操作间隔 |
| `ModifyPresetCoordinates` | 空 | 修改辅助预设，`(x,y,粘贴值,回车1或0)` |
| `ModifyMailBoxCoordinates` | 空 | 修改辅助邮件号输入框坐标 |
| `BarcodeIntervalSeconds` | `1` | 条码每条展示间隔（0.1～60） |
| `RegionProvinceKeywords` / `RegionCityKeywords` / `RegionDistrictKeywords` | `省份,省` / `市,城市,地级市` / `区县,区,县` | 省市区列的表头关键词 |
| `LastFileDialogDir` | 空 | 上次选文件所在目录，自动记录 |

## 6. 输出文件

运行时自动创建以下目录，请不要纳入版本控制：

| 路径 | 内容 |
|---|---|
| `report\execution_log.log` | 每次启动都会清空重建，记录环境、菜单选择、COM 探测、按键时序与错误堆栈 |
| `result\MissingTracking_<yyyyMMdd_HHmmss>.csv` | 查询遗漏结果（序号、邮件号码、源表行号、文件名） |
| `result\DispatchRemaining_<yyyyMMdd_HHmmss>.csv` | 配发 / 下段 / 修改 / 条码中止后的剩余条目 |
| `result\RegionFilter_<地区>_<yyyyMMdd_HHmmss>.csv` | 省市区筛中记录（含省市县列），未筛中记录为另一份带「未筛选」后缀的 CSV |

导出文件均为 UTF-8 **BOM**，避免 Excel 打开中文乱码。

## 7. 项目结构

```
PostEase\
├── kernel.ps1                              主程序入口：参数解析、按依赖顺序加载 lib 模块、启动主循环
├── updater.ps1                             更新版本程序：在线检查更新、升级、备份与还原
├── 检查更新 - Check Update.cmd             启动检查更新
├── 启动邮帮手 - Launch PostEase.cmd        双击入口：探测 PowerShell 版本后运行程序
├── AGENTS.md                               面向 AI 助手的开发规范文档（英文）
├── README.md                               英文版说明（默认入口）
├── README.zh-CN.md                         本文件（简体中文版）
├── LICENSE                                 开源许可证
├── .gitignore                              版本控制忽略规则（忽略 report / result / settings 等运行产物）
├── icon\32x32.ico                          启动时应用的控制台 / 任务栏图标
├── lib\                                    功能模块目录，由 kernel.ps1 按固定依赖顺序点源加载
│   ├── settings.ps1                        设置项默认值、读取 / 生成 settings.txt、中英文文案
│   ├── core.ps1                            目录与日志、控制台标题 / 图标 / 置顶、全局键盘钩子与发送原语
│   ├── table.ps1                           Excel(.xlsx/.xls/.xlsm) 与 CSV 读取、COM 调用与列识别
│   ├── menu.ps1                            箭头菜单、清屏、页头、主菜单与帮助页
│   ├── lookup.ps1                          邮件号查询、导出、配发表单菜单与省市区筛选
│   ├── automation.ps1                      共享自动化内核：配发流程、确认预览、间隔控制
│   ├── marker.ps1                          标识邮件辅助
│   ├── segment.ps1                         下段辅助与邮件号输入框坐标录制
│   ├── modify.ps1                          邮件修改辅助
│   └── barcode.ps1                         邮件条码生成（Code128 弹窗）
├── settings\settings.txt                   全部用户配置（首次运行自动生成）
├── report\execution_log.log                运行日志（每次启动清空重建）
├── result\                                 输出结果（序号、邮件号码、源表行号、文件名）
├── testdata\                               测试数据与本地模拟页面
│   ├── 源表格_测试.xlsx                    查询用源表样例
│   ├── 已封发_测试.xlsx                    已封发表样例
│   ├── 邮件号_200条_测试.xlsx              配发 / 标识 / 下段 / 修改用号码样例
│   ├── 省市区_测试.xlsx                    省市区筛选样例
│   ├── 邮件号_省市区镇.xlsx                号码与省市区镇对照样例
│   └── 模拟测试内网页.html                 本地模拟操作页面
├── backup\                                 备份目录
└── update\                                 本地更新包目录
```

## 8. 常见问题

| 现象 | 处理建议 |
|---|---|
| 双击启动报错、中文乱码 | 确认 `kernel.ps1` 为 UTF-8 with BOM |
| 读 xlsx 提示未检测到表格软件 | 安装 WPS Office 或 Microsoft Excel |
| 空格 / Esc 无响应 | 需在正常前台终端运行；全局键盘钩子安装失败时功能会提示不可用 |
| 配发内容贴错位置 | 运行期间不要切换窗口或点击其它控件，先按 Esc 中止再操作 |
| Win7 / Win8.x 控制台显示异常 | 程序会自动切换代码页到 936 并设置 TrueType 字体，如仍异常请查看日志 `report\execution_log.log` |

## 9. 边界与注意事项

- 工具依靠模拟键盘与鼠标操作，**不涉及登录凭据、页面元素定位或浏览器自动化**，目标页面由用户自行打开与登录。
- `settings\settings.txt` 升级时建议先备份，再把自定义参数迁移到新生成的配置，避免使用旧键产生异常。
- `testdata\` 中的数据均为测试样例，请勿放入真实业务数据。
- 请勿在配发 / 标识 / 下段 / 修改 / 条码运行过程中抢占鼠标键盘，以免操作落在错误控件上。