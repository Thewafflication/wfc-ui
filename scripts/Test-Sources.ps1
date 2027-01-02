<#
.SYNOPSIS
Runs the tests on the source files in a folder, with the WFC on the PATH.

.PARAMETER Root
The folder; it has the tests too.

.PARAMETER Arch
The processor that WFC is for.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root, [string]$Arch = 'x64')

$ErrorActionPreference = 'Stop'
$wfc = (Get-Command wfc).Source
$tests = "$Root/tests"
$failed = 0
$text = (& $wfc "$tests/units/DockTree.vbp" | Out-String) -replace "`r", ''
$wanted = [IO.File]::ReadAllText("$tests/units/DockTree.expected")
$good = $text.TrimEnd() -ceq ($wanted -replace "`r", '').TrimEnd()
if (-not $good) { $failed++; $text }
"$(if ($good) { 'pass' } else { 'FAIL' })  DockTree ($Arch)"

$cases = [ordered]@{ "$Root/example/DockExample" = 'library/docking-library' }
foreach ($unit in 'CodeView', 'PropertyGrid', 'ToolPalette') {
    $cases["$tests/units/$unit"] = "units/$unit"
}
foreach ($program in $cases.Keys) {
    $case = $cases[$program]
    cmake "-DWFC=$wfc" "-DEDITOR=$program.vbp" "-DCASE=$tests/$case.ui" `
        "-DEXPECTED=$tests/$case.expected" "-DFIXTURES=$tests/library" `
        "-DSCRATCH=$Root/out/$case" -P "$tests/run_ui_case.cmake"
    $good = $LASTEXITCODE -eq 0
    if (-not $good) { $failed++ }
    "$(if ($good) { 'pass' } else { 'FAIL' })  $case ($Arch)"
}
exit $failed
