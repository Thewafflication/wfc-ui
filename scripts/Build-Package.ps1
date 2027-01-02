<#
.SYNOPSIS
Puts the source files into a WPM package: <name>-any-<version>.zip.

.DESCRIPTION
scripts/package.psd1 says what the package is and which files it has. It is for
every processor, because the files are compiled with the program that uses
them. It installs to lib\<folder>\<version> of WFC, beside other versions, so
that a project keeps the one it was written for.

.PARAMETER Wpm
Path of wpm.exe.

.PARAMETER SigningKey
File with the private key of the releases; unsigned without it.

.PARAMETER Output
Folder for the package.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Wpm,
    [string]$SigningKey,
    [string]$Output = "$PSScriptRoot/../out/packages"
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$about = Import-PowerShellDataFile "$PSScriptRoot/package.psd1"
$name = $about.Name
$version = (Get-Content "$root/VERSION" -TotalCount 1).Trim()
$work = "$root/out/package-files"
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
$null = New-Item -ItemType Directory -Force "$work/.wpm", $Output
$files = @(git -C $root ls-files -- $about.Files)
if ($LASTEXITCODE -or -not $files) { throw 'Git lists no files to pack.' }
foreach ($file in $files) {
    $target = "$work/payload/$file"
    $null = New-Item -ItemType Directory -Force (Split-Path $target)
    Copy-Item -LiteralPath "$root/$file" $target
}
foreach ($file in 'VERSION', 'LICENSE', 'README.md') {
    if (-not (Test-Path "$work/payload/$file")) { throw "No $file packed." }
}

# Where WFC is: WFC_HOME, or the folder its own package takes. Somebody who may
# not write there gets a folder of their own.
$folder = "lib\$($about.Folder)\$version"
$place = @"
@echo off
setlocal
set "MINE=%LOCALAPPDATA%\Programs\WFC\$folder"
set "ALL=%ProgramW6432%"
if not defined ALL set "ALL=%ProgramFiles%"
set "ALL=%ALL%\WFC"
if defined WFC_HOME set "ALL=%WFC_HOME%"
set "ALL=%ALL%\$folder"
"@
$install = @"
$place
set "TO=%ALL%"
mkdir "%TO%" 2>nul
copy /y "%~dp0..\payload\VERSION" "%TO%\" >nul 2>&1 || set "TO=%MINE%"
if not exist "%TO%\" mkdir "%TO%" || exit /b 1
xcopy "%~dp0..\payload\*" "%TO%\" /E /I /Q /Y || exit /b 1
echo $name $version is in %TO%
exit /b 0
"@
$remove = @"
$place
for %%F in ("%ALL%" "%MINE%") do if exist "%%~F\VERSION" (
  rmdir /s /q "%%~F"
  if exist "%%~F\" exit /b 1
  echo Removed %%~F
)
exit /b 0
"@
$package = @"
name=$name
version=$version
arch=any
debug=false
description=$($about.About)
tags=$($about.Tags)
license=$($about.License)
maintainer=Jordan Waughtal
homepage=https://github.com/Thewafflication/$name
repo=https://github.com/Thewafflication/$name
source-revision=$(git -C $root rev-parse HEAD)
"@
$support = @{
    'install.cmd' = $install
    'remove.cmd' = $remove
    'package.txt' = $package
    'wpmignore.txt' = '.wpm/'
}
foreach ($file in $support.Keys) {
    $text = ($support[$file] -replace "`r?`n", "`r`n") + "`r`n"
    [IO.File]::WriteAllText("$work/.wpm/$file", $text, [Text.Encoding]::ASCII)
}
$arguments = @('build', (Resolve-Path $work).ProviderPath,
    (Resolve-Path $Output).ProviderPath)
if ($SigningKey) {
    $arguments += '--sign', (Resolve-Path $SigningKey).ProviderPath
}
& $Wpm @arguments | Out-Host
if ($LASTEXITCODE) { throw 'WPM did not build the package.' }
Get-Item "$Output/$name-any-$version.zip"
