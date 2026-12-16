param(
  [string]$DotnetPath = 'dotnet',
  [string]$CoreConsole = 'C:\Program Files\Autodesk\AutoCAD 2025\accoreconsole.exe'
)
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$output = Join-Path $repoRoot 'build/arealabel-probe'
$bundleRoot = Join-Path $repoRoot 'build/arealabel-bundles'
New-Item -ItemType Directory -Path $output -Force | Out-Null
& $DotnetPath build (Join-Path $repoRoot 'AutoCADCommands/GeneralCommands/AutoCADCommands.GeneralCommands.csproj') -c Release --no-restore --nologo -v quiet -m:1 '-p:UseSharedCompilation=false' "-p:AutoCADBundleRoot=$bundleRoot" -clp:ErrorsOnly
if ($LASTEXITCODE -ne 0) { throw 'GeneralCommands build failed.' }
& $DotnetPath build (Join-Path $PSScriptRoot 'AreaLabelProbe.csproj') -c Release '-p:TargetFrameworks=net8.0-windows' --nologo -v quiet -m:1 '-p:UseSharedCompilation=false' -clp:ErrorsOnly
if ($LASTEXITCODE -ne 0) { throw 'Probe build failed.' }
$assembly = (Join-Path $bundleRoot 'ElectricalCommands.bundle/Contents/net8.0-windows/AutoCADCommands.GeneralCommands.dll').Replace('\', '/')
$probe = (Join-Path $PSScriptRoot 'bin/Release/net8.0-windows/Acies.AreaLabelProbe.dll').Replace('\', '/')
$savedAssembly = $env:ACIES_AREALABEL_ASSEMBLY
$savedReport = $env:ACIES_AREALABEL_REPORT
$savedDrawing = $env:ACIES_AREALABEL_DRAWING
try {
  $env:ACIES_AREALABEL_ASSEMBLY = $assembly
  $reportPath = Join-Path $output ('report-' + [guid]::NewGuid().ToString('N') + '.txt')
  $env:ACIES_AREALABEL_REPORT = $reportPath
  $env:ACIES_AREALABEL_DRAWING = Join-Path $output ('room-' + [guid]::NewGuid().ToString('N') + '.dwg')
  $commands = @('SECURELOAD', '0', '_NETLOAD', ('"' + $assembly + '"'), '_NETLOAD', ('"' + $probe + '"'), 'AREALABELPROBE', '_QUIT', '_Y')
  $scriptPath = Join-Path $output 'probe.scr'
  $commands | Set-Content -LiteralPath $scriptPath -Encoding ascii
  $profile = 'AreaLabelProbe' + [guid]::NewGuid().ToString('N')
  $arguments = '/s "' + $scriptPath + '" /l en-US /isolate ' + $profile + ' "' + (Join-Path $output $profile) + '"'
  $process = Start-Process -FilePath $CoreConsole -ArgumentList $arguments -WorkingDirectory $output -WindowStyle Hidden `
    -RedirectStandardOutput (Join-Path $output 'probe.log') -RedirectStandardError (Join-Path $output 'probe.err') -PassThru
  if (-not $process.WaitForExit(45000)) { $process.Kill(); throw "Probe timed out. See $output" }
  if ($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $reportPath)) { throw "Probe failed to produce a report. See $output" }
  $report = Get-Content -LiteralPath $reportPath
  Write-Output $report
  if ($report.Count -ne 13 -or ($report | Where-Object { -not $_.StartsWith('PASS:') })) { throw 'AREALABEL assertions failed.' }
} finally {
  $env:ACIES_AREALABEL_ASSEMBLY = $savedAssembly
  $env:ACIES_AREALABEL_REPORT = $savedReport
  $env:ACIES_AREALABEL_DRAWING = $savedDrawing
}
