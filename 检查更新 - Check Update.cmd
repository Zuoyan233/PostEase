@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Launching PostEase Updater please wait...

rem 更新器启动程序：自动寻找可用的 PowerShell，再运行同目录下的 updater.ps1
rem Launcher for the updater: probe for an available PowerShell, then run updater.ps1 in the same directory

rem 更新器路径（%~dp0 指本文件所在目录）
set "SCRIPT=%~dp0updater.ps1"
if not exist "%SCRIPT%" (
    echo.
    echo [ERROR] 未找到 updater.ps1 / updater.ps1 not found:
    echo   "%SCRIPT%"
    echo.
    pause
    exit /b 1
)

rem 最低要求的 PowerShell 版本（updater.ps1 声明 #requires -Version 5.1）
set "MINPS=5.1"
set "PSEXE="

rem 按顺序探测候选 PowerShell：先找 PowerShell 7，如果不存在再回退到 Powershell（5.1）
rem Probe in order PowerShell: PowerShell 7, then fall back to Powershell (5.1)
for /f "delims=" %%P in ('where pwsh 2^>nul') do if not defined PSEXE call :TryCandidate "%%P" "7.0"
if not defined PSEXE call :TryCandidate "%ProgramFiles%\PowerShell\7\pwsh.exe" "7.0"
if not defined PSEXE call :TryCandidate "%ProgramFiles(x86)%\PowerShell\7\pwsh.exe" "7.0"
if not defined PSEXE call :TryCandidate "%LOCALAPPDATA%\Microsoft\WindowsApps\pwsh.exe" "7.0"
if not defined PSEXE call :TryCandidate "%ProgramData%\Microsoft\Windows\Appx\PowerShell\pwsh.exe" "7.0"
if not defined PSEXE call :TryCandidate "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not defined PSEXE (
    for /f "delims=" %%P in ('where powershell 2^>nul') do if not defined PSEXE call :TryCandidate "%%P"
)

if not defined PSEXE goto :NoPowerShell

rem 运行更新器：不加载配置文件，绕过程序执行策略，多余参数原样透传
"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -Command "& '%SCRIPT%'" %*
endlocal & exit /b 0

:NoPowerShell
echo.
echo ================================================================
echo   错误：未检测到可用的 PowerShell %MINPS% 或更高版本的 PowerShell 7
echo   ERROR: PowerShell %MINPS% or newer of PowerShell 7 was not found
echo ================================================================
echo.
echo   请安装 PowerShell 5.1 或更高版本的 PowerShell 7 后，重新运行本程序。
echo   Please install PowerShell 5.1 or newer of PowerShell 7, then run this program again.
echo.
echo   PowerShell 5.1 下载地址（请用浏览器打开以下链接安装）：
echo   PowerShell 5.1 Download link (open the link below in a browser to install):
echo     - https://www.microsoft.com/en-us/download/details.aspx?id=54616
echo.
echo   Windows 10 / 11 用户建议优先安装 PowerShell 7（请用浏览器打开以下链接安装）：
echo   Windows 10 / 11 users may prefer installing PowerShell 7 (open the link below in a browser to install) instead:
echo     - https://learn.microsoft.com/zh-cn/powershell/scripting/install/install-powershell-on-windows?view=powershell-7.6#msi
echo.
echo  Press any key to continue . . .
pause >nul
exit /b 1

rem 检查候选是否可用且版本达标（第二个参数为可选的最低版本要求，缺省用 MINPS），通过则记录到 PSEXE
:TryCandidate
if defined PSEXE goto :eof
if not exist "%~1" goto :eof
set "MINREQ=%MINPS%"
if not "%~2"=="" set "MINREQ=%~2"
"%~1" -NoProfile -ExecutionPolicy Bypass -Command "if ($PSVersionTable.PSVersion -lt [version]'%MINREQ%') { exit 42 } else { exit 0 }" >nul 2>nul
if errorlevel 42 goto :eof
if errorlevel 1 goto :eof
set "PSEXE=%~1"
goto :eof