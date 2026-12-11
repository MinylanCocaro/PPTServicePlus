# 以管理员身份运行：注册 PowerPoint 加载项，并可选地设置随 Windows 启动。
# WPS 演示没有可靠的加载项注册方式，因此通过托盘常驻的 Overlay 进程支持。

param(
    [string]$InstallDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist'),
    [switch]$SkipOffice,
    [switch]$NoAutoStart
)

$ErrorActionPreference = 'Stop'

$principal = New-Object Security.Principal.WindowsPrincipal(
    [Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw '请以管理员身份运行 PowerShell，再执行本脚本。'
}

$addIn = Join-Path $InstallDir 'PPTService+.AddIn.dll'
$overlay = Join-Path $InstallDir 'PPTService+.exe'
if (-not (Test-Path $addIn)) { throw "找不到 $addIn，请先运行 scripts\build.ps1。" }
if (-not (Test-Path $overlay)) { throw "找不到 $overlay，请先运行 scripts\build.ps1。" }

# AnyCPU 程序集，同时注册 32 位与 64 位 COM，兼容不同位数的 Office。
$regAsm32 = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\RegAsm.exe'
$regAsm64 = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe'
$registered = $false
foreach ($regAsm in @($regAsm32, $regAsm64)) {
    if (-not (Test-Path $regAsm)) { continue }
    Write-Host "注册 COM：$regAsm"
    & $regAsm /codebase $addIn
    if ($LASTEXITCODE -ne 0) { throw "RegAsm 注册失败：$regAsm" }
    $registered = $true
}
if (-not $registered) { throw '找不到 .NET Framework 4.x 的 RegAsm.exe。' }

if (-not $SkipOffice) {
    $key = 'HKCU:\Software\Microsoft\Office\PowerPoint\AddIns\PPTService.Next.AddIn'
    New-Item -Path $key -Force | Out-Null
    Set-ItemProperty -Path $key -Name 'Description' -Value 'PPTService+'
    Set-ItemProperty -Path $key -Name 'FriendlyName' -Value '演示工具'
    Set-ItemProperty -Path $key -Name 'LoadBehavior' -Value 3 -Type DWord
    Write-Host '已注册 PowerPoint 加载项（每用户）。' -ForegroundColor Green
}

if (-not $NoAutoStart) {
    $run = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
    New-Item -Path $run -Force | Out-Null
    Remove-ItemProperty -Path $run -Name 'PPTService.Next.Overlay' -ErrorAction SilentlyContinue
    Set-ItemProperty -Path $run -Name 'PPTService+' `
        -Value ('"' + $overlay + '" --watch')
    Write-Host '已设置 Overlay 随 Windows 启动（用于 WPS 演示与托盘入口）。' -ForegroundColor Green
}

Write-Host ''
Write-Host '完成。启动 PowerPoint 后会出现「演示」选项卡；' -ForegroundColor Cyan
Write-Host '开始放映时工具条会自动出现，也可从托盘图标手动打开。'
