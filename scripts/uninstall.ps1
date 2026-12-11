# 以管理员身份运行：撤销注册。不会删除用户的批注与白板数据。
param(
    [string]$InstallDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist')
)

$ErrorActionPreference = 'Stop'

$principal = New-Object Security.Principal.WindowsPrincipal(
    [Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw '请以管理员身份运行 PowerShell，再执行本脚本。'
}

Get-Process 'PPTService+' -ErrorAction SilentlyContinue | Stop-Process -Force
Get-Process 'PPTService.Next.Overlay' -ErrorAction SilentlyContinue | Stop-Process -Force

$addIn = Join-Path $InstallDir 'PPTService+.AddIn.dll'
if (Test-Path $addIn) {
    $regAsm32 = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\RegAsm.exe'
    $regAsm64 = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe'
    foreach ($regAsm in @($regAsm32, $regAsm64)) {
        if (Test-Path $regAsm) {
            & $regAsm /unregister $addIn | Out-Null
        }
    }
}

$key = 'HKCU:\Software\Microsoft\Office\PowerPoint\AddIns\PPTService.Next.AddIn'
if (Test-Path $key) { Remove-Item $key -Recurse -Force }

$run = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
if (Test-Path $run) {
    Remove-ItemProperty -Path $run -Name 'PPTService+' -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $run -Name 'PPTService.Next.Overlay' -ErrorAction SilentlyContinue
}

Write-Host '已卸载加载项与开机启动项。' -ForegroundColor Green
Write-Host '批注与白板数据仍保留在：%LocalAppData%\PPTService.Next'
