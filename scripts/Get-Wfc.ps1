<#
.SYNOPSIS
Unpacks the released WFC on a build machine and puts it on the PATH.

.PARAMETER Arch
The processor that it is for.
#>
[CmdletBinding()]
param([ValidateSet('x86', 'x64', 'arm64')][string]$Arch = 'x64')

$ErrorActionPreference = 'Stop'
$work = "$env:RUNNER_TEMP/wfc-$Arch"
gh release download --repo Thewafflication/wfc --dir $work `
    --pattern "wfc-$Arch-*.zip"
if ($LASTEXITCODE) { throw 'WFC could not be downloaded.' }
Expand-Archive (Get-ChildItem "$work/*.zip")[0] "$work/program"
$wfc = @(Get-ChildItem "$work/program" -Recurse -Filter wfc.exe)[0]
$wfc.DirectoryName >> $env:GITHUB_PATH
& $wfc.FullName --version
