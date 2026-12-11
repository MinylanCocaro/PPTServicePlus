# Verify project layout and version consistency. No build required.
# Usage: powershell -ExecutionPolicy Bypass -File scripts\verify.ps1

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$errors = New-Object System.Collections.Generic.List[string]

function Require-File([string]$relative, [string]$label) {
    $path = Join-Path $root $relative
    if (-not (Test-Path -LiteralPath $path)) {
        $errors.Add("Missing ${label}: $relative")
    }
}

$required = @(
    @('PPTService.Next.sln', 'solution'),
    @('src\PPTService.Next.AddIn\PPTService.Next.AddIn.csproj', 'add-in project'),
    @('src\PPTService.Next.AddIn\Connect.cs', 'add-in entry'),
    @('src\PPTService.Next.AddIn\Interop\OfficeInterfaces.cs', 'Office interop'),
    @('src\PPTService.Next.Overlay\PPTService.Next.Overlay.csproj', 'overlay project'),
    @('src\PPTService.Next.Overlay\App.xaml', 'overlay app'),
    @('src\PPTService.Next.Overlay\AppController.cs', 'overlay controller'),
    @('src\PPTService.Next.Overlay\app.manifest', 'application manifest'),
    @('src\PPTService.Next.Overlay\Services\PowerPointSession.cs', 'PowerPoint session'),
    @('src\PPTService.Next.Overlay\Services\ThumbnailService.cs', 'thumbnail service'),
    @('src\PPTService.Next.Overlay\Services\AppPaths.cs', 'storage paths'),
    @('src\PPTService.Next.Overlay\UI\StageWindow.xaml', 'stage window'),
    @('src\PPTService.Next.Overlay\UI\InkOverlayWindow.xaml', 'ink overlay'),
    @('src\PPTService.Next.Overlay\UI\OverviewWindow.xaml', 'overview window'),
    @('assets\app.ico', 'application icon'),
    @('scripts\build.ps1', 'build script'),
    @('installer\PPTService.Next.nsi', 'installer script')
)
foreach ($item in $required) { Require-File $item[0] $item[1] }

# The legacy whiteboard UI was removed; fail if it is reintroduced by accident.
if (Test-Path (Join-Path $root 'src\PPTService.Next.Overlay\UI\WhiteboardWindow.xaml')) {
    $errors.Add('Dead UI still present: UI\WhiteboardWindow.xaml')
}

function Read-Text([string]$relative) {
    Get-Content -LiteralPath (Join-Path $root $relative) -Raw
}

function Match-Group([string]$text, [string]$pattern, [string]$label) {
    $match = [regex]::Match($text, $pattern)
    if (-not $match.Success) {
        Write-Host "  ! cannot parse $label" -ForegroundColor Yellow
        return $null
    }
    return $match.Groups[1].Value
}

function Normalize-Version([string]$value) {
    if ([string]::IsNullOrWhiteSpace($value)) { return $null }
    $parts = $value.Split('.')
    if ($parts.Length -lt 2) { return $null }
    $major = 0; $minor = 0; $patch = 0
    [void][int]::TryParse($parts[0], [ref]$major)
    [void][int]::TryParse($parts[1], [ref]$minor)
    if ($parts.Length -ge 3) { [void][int]::TryParse($parts[2], [ref]$patch) }
    return "$major.$minor.$patch"
}

$overlayProject = Read-Text 'src\PPTService.Next.Overlay\PPTService.Next.Overlay.csproj'
$addinProject = Read-Text 'src\PPTService.Next.AddIn\PPTService.Next.AddIn.csproj'
$addinInfo = Read-Text 'src\PPTService.Next.AddIn\Properties\AssemblyInfo.cs'
$installer = Read-Text 'installer\PPTService.Next.nsi'

$versions = [ordered]@{
    'Overlay csproj'     = Normalize-Version (Match-Group $overlayProject '<Version>([^<]+)</Version>' 'Overlay <Version>')
    'AddIn AssemblyInfo' = Normalize-Version (Match-Group $addinInfo 'AssemblyVersion\("([^"]+)"\)' 'AddIn AssemblyVersion')
    'Installer product'  = Normalize-Version (Match-Group $installer 'VIProductVersion\s+"([^"]+)"' 'installer VIProductVersion')
    'Installer display'  = Normalize-Version (Match-Group $installer 'DisplayVersion"\s+"([^"]+)"' 'installer DisplayVersion')
}

$distinct = @($versions.Values | Where-Object { $_ } | Select-Object -Unique)
if ($distinct.Count -ne 1) {
    $detail = ($versions.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', '
    $errors.Add("Version mismatch: $detail")
}
$normalized = if ($distinct.Count -eq 1) { $distinct[0] } else { 'unknown' }

if ($overlayProject -notmatch '<TargetFramework>net48</TargetFramework>' -or
    $addinProject -notmatch '<TargetFramework>net48</TargetFramework>') {
    $errors.Add('Both projects must target net48')
}

if ($errors.Count -gt 0) {
    foreach ($message in $errors) { Write-Host "FAIL  $message" -ForegroundColor Red }
    exit 1
}

Write-Host "OK    layout complete, version $normalized consistent" -ForegroundColor Green
