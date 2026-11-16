[CmdletBinding()]
param(
    # Folder that holds ElectricalCommands.bundle (the same value the build was given).
    [string]$SourceRoot = "$env:APPDATA\Autodesk\ApplicationPlugins",

    # Optional explicit version override. If empty, read from version.props.
    [string]$Version = "",

    # Delete the per-plugin bundles that releases up to v0.3.0 installed next to this one.
    # Left in place, AutoCAD loads every command twice.
    [switch]$RemoveLegacyBundles
)

# Completes ElectricalCommands.bundle after "dotnet build" has copied the plugin DLLs
# into it: PackageContents.xml, version.txt, the AutoLISP files, and commands.json (the
# list of commands the ACIES desktop app lets a user switch on or off).

$ErrorActionPreference = "Stop"
$repoRoot = $PSScriptRoot
$bundleName = "ElectricalCommands"

# Plugins inside the bundle, in the order AutoCAD loads them. GetAttributesCommands is
# built but left out: the desktop app has never offered it.
$modules = @(
    @{ Id = "GeneralCommands";         Title = "General drafting" },
    @{ Id = "TextCommands";            Title = "Text" },
    @{ Id = "PlotCommands";            Title = "Plotting" },
    @{ Id = "CleanCADCommands";        Title = "Clean CAD" },
    @{ Id = "T24Commands";             Title = "Title 24" },
    @{ Id = "LFSCommands";             Title = "Lighting fixture schedule" },
    @{ Id = "ControlScheduleCommands"; Title = "Control schedule" },
    @{ Id = "AuditCommands";           Title = "Project audit" }
)
$loaderAssembly = "AutoCADCommands.Loader"
$lispLoader = "ElectricalCommands.AutoLispCommands.lsp"
$legacyBundles = @(
    "AuditCommands", "AutoLispCommands", "CleanCADCommands", "ControlScheduleCommands",
    "GeneralCommands", "GetAttributesCommands", "LFSCommands", "PlotCommands",
    "T24Commands", "TextCommands"
) | ForEach-Object { "ElectricalCommands.$_.bundle" }

function Get-BundleVersion {
    param([string]$Override)
    if ($Override) { return $Override }
    $propsPath = Join-Path $repoRoot "version.props"
    if (Test-Path -LiteralPath $propsPath) {
        $node = ([xml](Get-Content -LiteralPath $propsPath -Raw)).Project.PropertyGroup.Version
        if ($node) { return [string]$node }
    }
    return "0.0.0"
}

function Write-Utf8File {
    param([string]$Path, [string]$Text)
    [System.IO.File]::WriteAllText($Path, $Text, (New-Object System.Text.UTF8Encoding($false)))
}

# The .cs files a project compiles: its Compile Include items minus its Compile Remove items.
function Get-CompiledSources {
    param([string]$ProjectPath)
    $projectDir = Split-Path -Parent $ProjectPath
    $project = [xml](Get-Content -LiteralPath $ProjectPath -Raw)
    $resolve = {
        param($pattern)
        Get-ChildItem -Path (Join-Path $projectDir $pattern) -File -ErrorAction SilentlyContinue |
            ForEach-Object { $_.FullName }
    }
    $included = @($project.SelectNodes("//Compile[@Include]") | ForEach-Object { & $resolve $_.Include })
    $removed = @($project.SelectNodes("//Compile[@Remove]") | ForEach-Object { & $resolve $_.Remove })
    return @($included | Where-Object { $removed -notcontains $_ } | Sort-Object -Unique)
}

function Read-SourceWithoutLineComments {
    param([string]$Path)
    $lines = Get-Content -LiteralPath $Path | Where-Object { $_ -notmatch '^\s*//' }
    return ($lines -join "`n")
}

function Read-Descriptions {
    param([string]$ModuleDir, [string]$ModuleId)
    $path = Join-Path $ModuleDir ("{0}_descriptions.json" -f $ModuleId)
    $result = @{ Commands = @{}; Links = @{} }
    if (-not (Test-Path -LiteralPath $path)) { return $result }
    $json = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
    foreach ($section in @(@("commands", "Commands"), @("links", "Links"))) {
        $node = $json.($section[0])
        if ($node) {
            foreach ($property in $node.PSObject.Properties) {
                $result[$section[1]][$property.Name.ToUpperInvariant()] = [string]$property.Value
            }
        }
    }
    return $result
}

$Version = Get-BundleVersion -Override $Version
if (-not [System.IO.Path]::IsPathRooted($SourceRoot)) { $SourceRoot = Join-Path (Get-Location) $SourceRoot }
$SourceRoot = [System.IO.Path]::GetFullPath($SourceRoot)
$bundleDir = Join-Path $SourceRoot "$bundleName.bundle"
$contentsDir = Join-Path $bundleDir "Contents"
$commandsRoot = Join-Path $repoRoot "AutoCADCommands"

Write-Host "=== Finish $bundleName.bundle ==="
Write-Host "BundleDir : $bundleDir"
Write-Host "Version   : $Version"
Write-Host ""

New-Item -ItemType Directory -Force -Path $contentsDir | Out-Null

# --- Commands that other commands run ------------------------------------------------
# CLEANCAD and FINALIZE queue further commands with SendStringToExecute. Switching one of
# those off would break the command that queues it, so they are never offered.
$queuedCommands = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($source in Get-ChildItem -Path $commandsRoot -Recurse -Filter *.cs -File |
        Where-Object { $_.FullName -notmatch '\\(bin|obj)\\' }) {
    foreach ($line in Get-Content -LiteralPath $source.FullName) {
        if ($line -notmatch 'SendStringToExecute' -or $line -match '^\s*//') { continue }
        foreach ($literal in [regex]::Matches($line, '"([^"]*)"')) {
            foreach ($token in [regex]::Matches($literal.Groups[1].Value, '_\.?(-?[A-Za-z][A-Za-z0-9_-]*)')) {
                [void]$queuedCommands.Add($token.Groups[1].Value)
            }
        }
    }
}

# Explicit automation and editor dependencies that are not visible in a literal
# SendStringToExecute call (the desktop app and editor callbacks queue them).
$requiredCommands = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($line in Get-Content -LiteralPath (Join-Path $commandsRoot "required-commands.txt")) {
    $name = $line.Trim()
    if ($name -and -not $name.StartsWith("#")) { [void]$requiredCommands.Add($name) }
}

function Test-AlwaysOn {
    param([string]$Name)
    return $Name.StartsWith("-") -or $Name -match 'HEADLESS' -or $queuedCommands.Contains($Name) -or $requiredCommands.Contains($Name)
}

# --- Command catalog -----------------------------------------------------------------
$seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$catalogModules = @()
$alwaysOn = @()

foreach ($module in $modules) {
    $moduleDir = Join-Path $commandsRoot $module.Id
    $projectPath = Join-Path $moduleDir ("AutoCADCommands.{0}.csproj" -f $module.Id)
    if (-not (Test-Path -LiteralPath $projectPath)) { throw "Project not found: $projectPath" }

    $descriptions = Read-Descriptions -ModuleDir $moduleDir -ModuleId $module.Id
    $bundleDescription = [string]([xml](Get-Content -LiteralPath $projectPath -Raw)).SelectSingleNode("//AutoCADBundleDescription").InnerText

    $names = @()
    foreach ($source in Get-CompiledSources -ProjectPath $projectPath) {
        $text = Read-SourceWithoutLineComments -Path $source
        foreach ($match in [regex]::Matches($text, '\[\s*CommandMethod\s*\(\s*"([^"]+)"')) {
            $names += $match.Groups[1].Value.ToUpperInvariant()
        }
    }

    $commands = @()
    foreach ($name in ($names | Sort-Object -Unique)) {
        if (-not $seen.Add($name)) { continue }
        if (Test-AlwaysOn -Name $name) { $alwaysOn += $name; continue }
        $commands += [ordered]@{
            name        = $name
            description = [string]$descriptions.Commands[$name]
            link        = [string]$descriptions.Links[$name]
        }
    }

    $module.Description = $bundleDescription
    $catalogModules += [ordered]@{
        id          = $module.Id
        title       = $module.Title
        description = $bundleDescription
        kind        = "dotnet"
        commands    = $commands
    }
}

# --- AutoLISP ------------------------------------------------------------------------
$lispSourceDir = Join-Path $commandsRoot "AutoLispCommands"
$lispDir = Join-Path $contentsDir "lisp"
if (Test-Path -LiteralPath $lispDir) { Remove-Item -LiteralPath $lispDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $lispDir | Out-Null
Get-ChildItem -Path $lispSourceDir -Filter *.lsp -File | Copy-Item -Destination $lispDir -Force

$lispDescriptions = Read-Descriptions -ModuleDir $lispSourceDir -ModuleId "AutoLispCommands"
$lispNames = @()
$lispMap = @()
foreach ($file in Get-ChildItem -Path $lispSourceDir -Filter *.lsp -File) {
    foreach ($line in Get-Content -LiteralPath $file.FullName) {
        if ($line -match '^\s*\(defun\s+c:([^\s()]+)') {
            $lispNames += $Matches[1].ToUpperInvariant()
            $lispMap += "{0}|{1}" -f $file.Name, $Matches[1].ToUpperInvariant()
        }
    }
}
$lispNames = @($lispNames | Sort-Object -Unique)

# Which file defines which command. The AutoLISP loader skips a file whose commands are
# all switched off, and never touches a name that is not on this list.
Set-Content -LiteralPath (Join-Path $lispDir "ec-lisp-commands.txt") -Value ($lispMap | Sort-Object -Unique) -Encoding ASCII

$lispCommands = @()
foreach ($name in $lispNames) {
    if (-not $seen.Add($name)) { continue }
    $lispCommands += [ordered]@{
        name        = $name
        description = [string]$lispDescriptions.Commands[$name]
        link        = [string]$lispDescriptions.Links[$name]
    }
}
$catalogModules += [ordered]@{
    id          = "AutoLispCommands"
    title       = "AutoLISP utilities"
    description = "AutoLISP utilities for cleanup, revision clouds, keyed notes, and length totals."
    kind        = "lisp"
    commands    = $lispCommands
}

foreach ($name in $requiredCommands) {
    if (-not $seen.Contains($name)) { throw "Required command is not compiled: $name" }
}

$catalog = [ordered]@{
    schema   = 1
    version  = $Version
    settings = "%USERPROFILE%\Documents\ProjectManagementApp\autocad_disabled_commands.txt"
    alwaysOn = @($alwaysOn | Sort-Object -Unique)
    modules  = $catalogModules
}
Write-Utf8File -Path (Join-Path $bundleDir "commands.json") -Text ($catalog | ConvertTo-Json -Depth 8)

# --- PackageContents.xml -------------------------------------------------------------
function Get-ComponentEntries {
    param([string]$Framework)
    $entries = @()
    $assemblies = @($modules | ForEach-Object {
            @{ Assembly = "AutoCADCommands.$($_.Id)"; Description = $_.Description }
        })
    $assemblies += @{ Assembly = $loaderAssembly; Description = "Turns off the commands switched off in the ACIES app." }
    foreach ($item in $assemblies) {
        $description = [System.Security.SecurityElement]::Escape($item.Description)
        $entries += @"
    <ComponentEntry
      AppName="$($item.Assembly)"
      ModuleName="Contents\$Framework\$($item.Assembly).dll"
      AppDescription="$description"
      LoadOnAutoCADStartup="True"
      LoadOnCommandInvocation="True">
      <Commands>
        <Command Global="*" Local="*" />
      </Commands>
    </ComponentEntry>
"@
    }
    return ($entries -join "`r`n")
}

$packageContents = @"
<?xml version="1.0" encoding="utf-8"?>
<ApplicationPackage
  SchemaVersion="1.0"
  AutodeskProduct="AutoCAD"
  ProductType="Application"
  Name="$bundleName"
  Description="ACIES electrical drafting commands for AutoCAD."
  AppVersion="$Version"
  Author="ACIES Engineering"
  Icon=""
  OnlineDocumentation=""
  ProductCode="{6f0d3c5e-2a41-4b8e-9d57-3c1e8a4b7f20}"
  UpgradeCode="{b7f2d2c3-9b7b-4f1c-8a36-1e5c2f8d7c42}"
  HelpFile="">
  <CompanyDetails
    Name="ACIES Engineering"
    Url="www.acies.engineering"
    Email="jacob.h@acies.engineering" />

  <!-- AutoCAD 2025+ (.NET 8) -->
  <Components Description="AutoCAD 2025+">
    <RuntimeRequirements OS="Win64" Platform="AutoCAD*" SeriesMin="R25.0" />
$(Get-ComponentEntries -Framework "net8.0-windows")
  </Components>

  <!-- AutoCAD 2021-2024 (.NET Framework 4.8) -->
  <Components Description="AutoCAD 2021-2024">
    <RuntimeRequirements OS="Win64" Platform="AutoCAD*" SeriesMin="R24.0" SeriesMax="R24.9" />
$(Get-ComponentEntries -Framework "net48")
  </Components>

  <!-- AutoLISP utilities: the loader runs for every drawing and finds the other files
       through the support path. -->
  <Components Description="AutoLISP utilities">
    <RuntimeRequirements OS="Win64" Platform="AutoCAD*" SupportPath="./Contents/lisp" />
    <ComponentEntry
      AppName="ElectricalLoader"
      ModuleName="./Contents/lisp/$lispLoader"
      PerDocument="True" />
  </Components>

</ApplicationPackage>
"@
Write-Utf8File -Path (Join-Path $bundleDir "PackageContents.xml") -Text $packageContents

# ASCII, no newline: the desktop app shows this text as the installed version.
Set-Content -LiteralPath (Join-Path $bundleDir "version.txt") -Value "v$Version" -Encoding ASCII -NoNewline

# --- Legacy bundles ------------------------------------------------------------------
$legacyFound = @($legacyBundles | ForEach-Object { Join-Path $SourceRoot $_ } | Where-Object { Test-Path -LiteralPath $_ })
if ($legacyFound.Count -gt 0) {
    if ($RemoveLegacyBundles) {
        foreach ($path in $legacyFound) {
            Remove-Item -LiteralPath $path -Recurse -Force
            Write-Host "[removed] $path"
        }
    }
    else {
        Write-Warning ("{0} per-plugin bundle(s) from v0.3.0 or earlier sit next to $bundleName.bundle in $SourceRoot. AutoCAD would load every command twice. Rerun with -RemoveLegacyBundles, or delete them." -f $legacyFound.Count)
    }
}

$commandCount = ($catalogModules | ForEach-Object { $_.commands.Count } | Measure-Object -Sum).Sum
Write-Host "[done] PackageContents.xml, version.txt, commands.json ($commandCount switchable commands, $(@($alwaysOn).Count) always on), lisp\"
