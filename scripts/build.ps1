param(
    [ValidateSet('Debug', 'Release')]
    [string]$Configuration = 'Release'
)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$solution = Join-Path $root 'PPTService.Next.sln'
$dist = Join-Path $root 'dist'

Write-Host "构建 $solution ($Configuration)" -ForegroundColor Cyan
& dotnet build $solution -c $Configuration --nologo
if ($LASTEXITCODE -ne 0) { throw '构建失败。' }

$overlayOut = Join-Path $root "src\PPTService.Next.Overlay\bin\$Configuration"
if (-not (Test-Path (Join-Path $overlayOut 'PPTService+.exe'))) {
    $overlayOut = Join-Path $overlayOut 'net48'
}
if (-not (Test-Path (Join-Path $overlayOut 'PPTService+.exe'))) {
    throw "找不到 PPTService+.exe，请检查输出目录：$overlayOut"
}

if (Test-Path $dist) { Remove-Item $dist -Recurse -Force }
New-Item -ItemType Directory -Path $dist | Out-Null

Copy-Item (Join-Path $overlayOut '*') $dist -Recurse -Force

$addInOut = Join-Path $root "src\PPTService.Next.AddIn\bin\$Configuration"
if (-not (Test-Path (Join-Path $addInOut 'PPTService+.AddIn.dll'))) {
    $addInOut = Join-Path $addInOut 'net48'
}
foreach ($name in @('PPTService+.AddIn.dll', 'PPTService+.AddIn.pdb')) {
    $file = Join-Path $addInOut $name
    if (Test-Path $file) { Copy-Item $file $dist -Force }
}

# 同步安装包的 staging，避免 NSIS 把上一次构建的旧文件打进安装包。
$staging = Join-Path $root 'installer\staging'
if (Test-Path $staging) { Remove-Item $staging -Recurse -Force }
New-Item -ItemType Directory -Path $staging | Out-Null
Copy-Item (Join-Path $dist '*') $staging -Recurse -Force

Write-Host "输出目录：$dist" -ForegroundColor Green
Get-ChildItem $dist | Sort-Object Name | Select-Object Name, Length
