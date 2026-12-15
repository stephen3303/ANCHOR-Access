# Moved data file test for an app built with the kit: when the shared data
# file has moved, does the app's start-up tell the user, ask them to find it,
# refuse a wrong file, and relink every table to the file they pick?
#
#   tools\Test-MovedBackend.ps1 -AppRoot <the app's access folder> -BackEnd <a built data file>
#
# It loads the app's code into a new scratch database in a temp folder, as
# build.ps1 does before it adds the forms (kit\modules, kit\adapters,
# src\modules, the light palette), plus the app's
# tests\modMovedBackendTest.bas, and runs that module's
# TestMovedBackend(dataFile, workFolder). The data file is copied into the
# temp folder first: the original and the app's own files are not changed.
# The test answers the app's Open window itself (KitSetBackendTestPicks, or
# the app's own hook), so no window opens; tools\AccessWatch.ps1 ends the run
# and fails it if Access shows any dialog. Prints PASS or FAIL and exits 1 on
# a failure. Needs Microsoft Access (2016+ / Microsoft 365).
param(
    [Parameter(Mandatory = $true)][string]$AppRoot,
    [Parameter(Mandatory = $true)][string]$BackEnd
)
$ErrorActionPreference = 'Stop'
$AppRoot = (Resolve-Path $AppRoot).Path
$BackEnd = (Resolve-Path $BackEnd).Path
$testModule = Join-Path $AppRoot 'tests\modMovedBackendTest.bas'
if (-not (Test-Path $testModule)) { throw "No moved data file test at $testModule" }

$work = Join-Path $env:TEMP ('MovedBackend_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force (Join-Path $work 'fe'), (Join-Path $work 'data'), (Join-Path $work 'stage') | Out-Null
$dataCopy = Join-Path (Join-Path $work 'data') (Split-Path $BackEnd -Leaf)
Copy-Item $BackEnd $dataCopy
$scratch = Join-Path $work 'fe\MovedBackendTest.accdb'

. (Join-Path $AppRoot 'tools\AccessWatch.ps1')
$files = @(Get-ChildItem (Join-Path $AppRoot 'kit\modules') -Filter *.bas)
$adapters = Join-Path $AppRoot 'kit\adapters'
if (Test-Path $adapters) { $files += @(Get-ChildItem $adapters -Filter *.bas) }
$files += @(Get-ChildItem (Join-Path $AppRoot 'src\modules') -Filter *.bas)
$palette = Join-Path $AppRoot 'src\themes\light\modTheme.bas'
if (Test-Path $palette) { $files += @(Get-Item $palette) }
$files += @(Get-Item $testModule)

$acc = New-Object -ComObject Access.Application
$watch = Start-AccessWatch $acc -TimeoutSec 300
$failed = $false
$result = ''
try {
    $acc.Visible = $false
    $acc.AutomationSecurity = 1
    $acc.NewCurrentDatabase($scratch)
    foreach ($f in $files) {
        $tmp = Join-Path (Join-Path $work 'stage') $f.Name
        $text = [IO.File]::ReadAllText($f.FullName) -replace "`r?`n", "`r`n"
        if ($text -match '[^\x00-\x7F]') { throw "$($f.Name) has a character outside ASCII." }
        [IO.File]::WriteAllText($tmp, $text, [Text.Encoding]::ASCII)
        $acc.LoadFromText(5, $f.BaseName, $tmp)
    }
    $bad = Test-AccessCompiles $acc $watch
    if ($bad) { throw "Compile error: $bad" }
    $a1 = [string]$dataCopy; $a2 = [string]$work
    $result = [string]$acc.Run('TestMovedBackend', [ref]$a1, [ref]$a2)
    if (-not $result.StartsWith('PASS')) { $failed = $true }
}
catch { $failed = $true; $result = "FAIL: $($_.Exception.Message)"; if (-not $watch.Killed) { Write-Host $_ } }
finally {
    try { $dialogs = Stop-AccessWatch $watch $acc }
    catch { $failed = $true; $result = "$result (Access didn't close cleanly: $($_.Exception.Message))" }
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Host $result
if ($dialogs) { Write-Host 'FAIL: Access showed the dialog(s) above.'; exit 1 }
if ($failed) { exit 1 }
