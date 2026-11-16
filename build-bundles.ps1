Param(
    # Folder that holds the built ElectricalCommands.bundle.
    # Defaults to the installed ApplicationPlugins directory; releases use a staging folder.
    [string]$SourceRoot = "$env:APPDATA\Autodesk\ApplicationPlugins",

    # Where to write the zip (relative or absolute). Default: repo AutoCADCommands/dist.
    [string]$OutputRoot = "AutoCADCommands\dist",

    # Optional explicit version override. If empty, script reads from version.props.
    [string]$Version = ""
)

# Zips ElectricalCommands.bundle into the single release asset
# ElectricalCommands-v<version>.zip. Run build.ps1 first.

$ErrorActionPreference = "Stop"
$bundleName = "ElectricalCommands"

function Get-VersionFromProps {
    param([string]$VersionOverride)

    if ($VersionOverride) {
        return $VersionOverride
    }

    $propsPath = Join-Path $PSScriptRoot "version.props"
    if (Test-Path $propsPath) {
        $verNode = ([xml](Get-Content $propsPath)).Project.PropertyGroup.Version
        if ($verNode) {
            return $verNode
        }
    }

    return "0.0.0"
}

$Version = Get-VersionFromProps -VersionOverride $Version
if (-not ([System.IO.Path]::IsPathRooted($SourceRoot))) {
    $SourceRoot = Join-Path (Get-Location) $SourceRoot
}
if (-not ([System.IO.Path]::IsPathRooted($OutputRoot))) {
    $OutputRoot = Join-Path (Get-Location) $OutputRoot
}
New-Item -ItemType Directory -Force -Path $OutputRoot | Out-Null

$bundlePath = Join-Path $SourceRoot "$bundleName.bundle"
$zipPath = Join-Path $OutputRoot ("{0}-v{1}.zip" -f $bundleName, $Version)

Write-Host "=== AutoCAD Bundle Packaging ==="
Write-Host "Bundle  : $bundlePath"
Write-Host "Zip     : $zipPath"
Write-Host "Version : $Version"
Write-Host ""

if (-not (Test-Path -LiteralPath $bundlePath)) {
    throw "Bundle missing: $bundlePath. Run build.ps1 with the same -SourceRoot before packaging."
}

$manifestPath = Join-Path $bundlePath "PackageContents.xml"
if (-not (Test-Path -LiteralPath $manifestPath)) {
    throw "Missing $manifestPath. Run build.ps1 (it calls finish-bundle.ps1) before packaging."
}
$manifest = [xml](Get-Content -LiteralPath $manifestPath -Raw)
if ($manifest.ApplicationPackage.AppVersion -ne $Version) {
    throw "Version mismatch in $manifestPath. Rebuild with version.props set to $Version."
}
foreach ($entry in $manifest.SelectNodes('//ComponentEntry')) {
    if (-not (Test-Path -LiteralPath (Join-Path $bundlePath $entry.ModuleName))) {
        throw "Missing module $($entry.ModuleName) in $bundlePath"
    }
}

$catalogPath = Join-Path $bundlePath "commands.json"
if (-not (Test-Path -LiteralPath $catalogPath)) {
    throw "Missing $catalogPath. Run build.ps1 before packaging."
}
$catalog = Get-Content -LiteralPath $catalogPath -Raw | ConvertFrom-Json
if ($catalog.version -ne $Version) {
    throw "Version mismatch in $catalogPath. Rebuild with version.props set to $Version."
}

$versionText = (Get-Content -LiteralPath (Join-Path $bundlePath "version.txt") -Raw).Trim()
if ($versionText -ne "v$Version") {
    throw "version.txt says '$versionText'; expected 'v$Version'."
}

if (Test-Path -LiteralPath $zipPath) {
    Remove-Item -LiteralPath $zipPath -Force
}

# The zip holds the bundle's contents directly (PackageContents.xml at the top), which is
# the layout the desktop installer extracts into ElectricalCommands.bundle.
Add-Type -AssemblyName "System.IO.Compression.FileSystem" -ErrorAction Stop
[System.IO.Compression.ZipFile]::CreateFromDirectory($bundlePath, $zipPath)

$sizeMb = (Get-Item -LiteralPath $zipPath).Length / 1MB
Write-Host ("[pack] {0} ({1:N1} MB)" -f $zipPath, $sizeMb)
Write-Host ""
Write-Host "Done. Upload this zip as the GitHub Release asset."
