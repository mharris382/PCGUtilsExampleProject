<#
.SYNOPSIS
  Sync the PCGUtils example museum levels with MuseumLayout.xlsx (headless Unreal run).

.EXAMPLE
  .\MuseumLayout.ps1                      # dry run: validate and list every change, touch nothing
  .\MuseumLayout.ps1 -Apply -Save         # make the changes and save the levels that changed
  .\MuseumLayout.ps1 -Level DynMesh       # only one level (dry run)
  .\MuseumLayout.ps1 -Export              # pull the levels into the workbook (read only in Unreal)
  .\MuseumLayout.ps1 -Export -Maps /Game/L_Samples_Overview   # also pull a level the sheet lacks
  .\MuseumLayout.ps1 -Check               # validate the workbook only (no Unreal)

  The example project must not be open in an editor for -Apply/-Export (two editors writing the same
  assets is unsafe). With the editor open, run the same thing from its Output Log (Python):
    py "<project>/Tools/MuseumLayout/museum_layout_unreal.py" --apply --save
#>
param(
    [switch]$Apply,
    [switch]$Save,
    [switch]$Prune,
    [switch]$Export,
    [switch]$Check,
    [string[]]$Level = @(),
    [string[]]$Maps = @(),
    [string]$Workbook = '',
    [string]$EngineRoot = ''
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$project = (Resolve-Path (Join-Path $here '..\..')).Path
$uproject = Join-Path $project 'PCGUtilsExamples.uproject'
if (-not $Workbook) { $Workbook = Join-Path $project 'MuseumLayout.xlsx' }
$builder = Join-Path $here 'build_workbook.py'

if ($Check) {
    & python $builder --check --workbook $Workbook
    exit $LASTEXITCODE
}

# Engine
if (-not $EngineRoot) {
    try { $EngineRoot = (Get-ItemProperty 'HKLM:\SOFTWARE\EpicGames\Unreal Engine\5.8' -ErrorAction Stop).InstalledDirectory } catch { }
}
if (-not $EngineRoot) { $EngineRoot = 'B:\UnrealEngine\UE_5.8' }
$cmd = Join-Path $EngineRoot 'Engine\Binaries\Win64\UnrealEditor-Cmd.exe'
if (-not (Test-Path $cmd)) { Write-Error "UnrealEditor-Cmd.exe not found under $EngineRoot (pass -EngineRoot)." }

# Never run next to an editor that has this project open.
$open = Get-CimInstance Win32_Process -Filter "Name='UnrealEditor.exe' OR Name='UnrealEditor-Cmd.exe'" |
    Where-Object { $_.CommandLine -and $_.CommandLine -match [regex]::Escape('PCGUtilsExamples.uproject') }
if ($open) {
    Write-Host "An editor already has PCGUtilsExamples.uproject open (PID $($open.ProcessId -join ', '))."
    Write-Host 'Run the tool from that editor instead (Output Log, Python):'
    $flags = @()
    if ($Apply) { $flags += '--apply' }; if ($Save) { $flags += '--save' }; if ($Prune) { $flags += '--prune' }; if ($Export) { $flags += '--export' }
    foreach ($l in $Level) { $flags += "--level $l" }
    Write-Host ("  py `"{0}`" {1}" -f ((Join-Path $here 'museum_layout_unreal.py') -replace '\\', '/'), ($flags -join ' '))
    exit 2
}

$py = (Join-Path $here 'museum_layout_unreal.py') -replace '\\', '/'
$args2 = @("--workbook", ($Workbook -replace '\\', '/'))
if ($Apply) { $args2 += '--apply' }
if ($Save) { $args2 += '--save' }
if ($Prune) { $args2 += '--prune' }
if ($Export) { $args2 += '--export' }
if ($Level.Count) { $args2 += @('--level', ($Level -join ',')) }
if ($Maps.Count) { $args2 += @('--maps', ($Maps -join ',')) }
$exportOut = Join-Path $project 'Saved\MuseumLayout\export.json'
if ($Export) { $args2 += @('--export-out', ($exportOut -replace '\\', '/')) }

$logDir = Join-Path $project 'Saved\MuseumLayout'
New-Item -ItemType Directory -Force $logDir | Out-Null
$log = Join-Path $logDir 'last_run.log'
$scriptArg = '-script="' + $py + ' ' + ($args2 -join ' ') + '"'
Write-Host "Running headless Unreal ($(if ($Apply) {'apply'} elseif ($Export) {'export'} else {'dry run'}))..."
$p = Start-Process -FilePath $cmd -ArgumentList @("`"$uproject`"", '-run=pythonscript', $scriptArg, '-unattended', '-nop4', '-nullrhi', '-nosplash', "-abslog=`"$log`"") -PassThru -WindowStyle Hidden
$p.WaitForExit()

$code = 3
foreach ($line in (Get-Content $log)) {
    $i = $line.IndexOf('[MuseumLayout] ')
    if ($i -ge 0 -and $line -notmatch 'LogInit: Display') {
        $text = $line.Substring($i + 15)
        Write-Host $text
        if ($text -match '^MuseumLayout exit code (\d+)') { $code = [int]$Matches[1] }
    }
}
if ($code -eq 3) { Write-Host "The script did not finish; see $log" }

if ($Export -and $code -eq 0) {
    & python $builder --merge $exportOut --workbook $Workbook
    $code = $LASTEXITCODE
}
exit $code
