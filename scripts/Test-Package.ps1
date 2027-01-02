<#
.SYNOPSIS
Installs the package with WPM for real, runs the tests of this repository on
the installed files, and removes it.

.DESCRIPTION
For a Windows that is thrown away afterwards: the machine of a build service or
Windows Sandbox. It refuses to run elsewhere. WPM gets a data folder of its
own, and WFC_HOME is a folder of the test.

.PARAMETER Package
The package to install ...

.PARAMETER Repository
... or the address of a repository, from which WPM takes the newest one.

.PARAMETER Key
The public key to trust. Without it the package is taken unsigned.

.PARAMETER Version
The version that must come.

.PARAMETER Wpm
Path of wpm.exe.

.PARAMETER Arch
The processor to compile for.

.PARAMETER Work
Folder for the test; what is in it is deleted.
#>
[CmdletBinding()]
param(
    [string]$Package,
    [string]$Repository,
    [string]$Key,
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][string]$Wpm,
    [Parameter(Mandatory)][string]$Arch,
    [string]$Work = "$PSScriptRoot/../out/tests/package"
)

$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS -and
    -not (Test-Path 'C:\Users\WDAGUtilityAccount')) {
    throw 'Only for GitHub Actions or Windows Sandbox.'
}
$root = Split-Path $PSScriptRoot
$about = Import-PowerShellDataFile "$PSScriptRoot/package.psd1"
$name = $about.Name
if (Test-Path $Work) { Remove-Item -Recurse -Force $Work }
$Work = (New-Item -ItemType Directory -Force $Work).FullName
$env:WPM_DATA_DIR = "$Work\wpm"
$env:WFC_HOME = "$Work\WFC of a test"
$library = "lib\$($about.Folder)"
$folder = "$env:WFC_HOME\$library\$Version"
$null = New-Item -ItemType Directory "$env:WFC_HOME\$library\0.0.1"
$script:passed = $script:wrong = 0

function Test-Value([string]$Name, $Got, $Wanted) {
    if ("$Got" -ceq "$Wanted") {
        $script:passed++
        "pass  $Name"
    } else {
        $script:wrong++
        "FAIL  $Name`n  got    [$Got]`n  wanted [$Wanted]"
    }
}
function Invoke-Wpm {
    $script:text = & $Wpm @args 2>&1 | Out-String
    $script:code = $LASTEXITCODE
    "> wpm $args`n$text"
}

$install = @('install', $name)
if (-not $Repository) {
    $install = @('install', (Resolve-Path $Package).ProviderPath)
}
if ($Key) {
    if (-not $Repository) {
        Invoke-Wpm verify $install[1]
        Test-Value 'refused before the key is trusted' ($code -ne 0) 'True'
    }
    Invoke-Wpm trust add (Resolve-Path $Key).ProviderPath
    Test-Value 'trust' $code 0
} else { $install += '--allow-unsigned' }
if ($Repository) {
    Invoke-Wpm repo add $Repository
    Test-Value 'repo add' $code 0
    Invoke-Wpm update
    Test-Value 'update' $code 0
}
Invoke-Wpm @install
Test-Value 'install' $code 0
Test-Value 'says where' $text.Contains("is in $folder") 'True'
Test-Value 'version' (Get-Content "$folder\VERSION" -TotalCount 1) $Version
$files = @(git -C $root ls-files -- $about.Files)
if (-not $Repository) {
    $same = @($files | Where-Object {
            (Test-Path -LiteralPath "$folder\$_") -and
            (Get-FileHash -LiteralPath "$root\$_").Hash -eq
            (Get-FileHash -LiteralPath "$folder\$_").Hash
        }).Count
    Test-Value 'all files, unchanged' $same $files.Count
}

# The tests of this repository beside a copy of the installed files.
$project = "$Work\project"
Copy-Item -LiteralPath $folder $project -Recurse
Copy-Item "$root\tests" $project -Recurse -Force
$global:LASTEXITCODE = 0
& "$PSScriptRoot\Test-Sources.ps1" -Root $project -Arch $Arch
Test-Value 'the tests pass with the installed files' $LASTEXITCODE 0

Invoke-Wpm remove "$name-any-$Version"
Test-Value 'remove' $code 0
Test-Value 'its folder is gone' (Test-Path $folder) 'False'
$other = Test-Path "$env:WFC_HOME\$library\0.0.1"
Test-Value 'another version stays' $other 'True'

# For somebody who may not write to the folder of WFC.
$null = New-Item -ItemType File "$Work\closed"
$env:WFC_HOME = "$Work\closed"
$own = "$env:LOCALAPPDATA\Programs\WFC\$library\$Version"
Invoke-Wpm @install
$there = Test-Path "$own\README.md"
Test-Value 'a folder of the user instead' "$code $there" '0 True'
Invoke-Wpm remove "$name-any-$Version"
Test-Value 'removed there too' "$code $(Test-Path $own)" '0 False'
$machine = [Runtime.InteropServices.RuntimeInformation]::OSArchitecture
$how = if ($Key) { 'signed' } else { 'unsigned' }
"$passed passed, $wrong failed ($Arch, $machine Windows, $how)"
exit $wrong
