# Copyright (c) 2026 Neil Colvin.
# Licensed under the MIT License. See LICENSE file in the project root for full license information.

param([Parameter(Mandatory)][string]$OutputDirectory, [string]$HeadersPath)

$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$work = Join-Path $project 'work/mapi-build'
$null = New-Item -ItemType Directory -Path $work, $OutputDirectory -Force
$OutputDirectory = (Resolve-Path -LiteralPath $OutputDirectory).Path

if (!$HeadersPath) {
    $commit = '65bbdf4190569d9b4dd1d143d25ba1959ec82d44'
    $HeadersPath = Join-Path $work "MAPIStubLibrary-$commit/include"
    if (!(Test-Path -LiteralPath (Join-Path $HeadersPath 'MAPIX.h'))) {
        $zip = Join-Path $work "mapi-headers-$commit.zip"
        Invoke-WebRequest -Uri "https://codeload.github.com/microsoft/MAPIStubLibrary/zip/$commit" -OutFile $zip
        Expand-Archive -LiteralPath $zip -DestinationPath $work -Force
    }
}
$HeadersPath = (Resolve-Path -LiteralPath $HeadersPath).Path
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
$vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (!$vs) { throw 'Install the Visual Studio MSVC x86/x64 tools and Windows SDK to build the MAPI helper.' }
$vcvars = Join-Path $vs 'VC/Auxiliary/Build/vcvarsall.bat'
$sdkRoot = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots' -Name KitsRoot10).KitsRoot10
$sdk = Get-ChildItem -LiteralPath (Join-Path $sdkRoot 'Include') -Directory | Where-Object {
    (Test-Path (Join-Path $_.FullName 'um/windows.h')) -and (Test-Path (Join-Path $_.FullName 'ucrt/corecrt.h'))
} | Sort-Object { [version]$_.Name } -Descending | Select-Object -First 1
if (!$sdk) { throw 'A complete Windows SDK is required to build the MAPI helper.' }
$sdkLib = Join-Path $sdkRoot "Lib/$($sdk.Name)"
$compiler = Join-Path $work 'compile-mapi.cmd'
$source = Join-Path $project 'src/PSTMessageUtility.Mapi/MoveContents.cpp'

foreach ($arch in 'x86','x64') {
    $exe = Join-Path $work "PSTMessageUtility.Mapi.$arch.exe"
    $obj = Join-Path $work "MoveContents.$arch.obj"
    Set-Content -LiteralPath $compiler -Encoding ASCII -Value @"
@echo off
call "$vcvars" $arch
if errorlevel 1 exit /b %errorlevel%
set "INCLUDE=%INCLUDE%;$($sdk.FullName)\um;$($sdk.FullName)\shared;$($sdk.FullName)\ucrt;$($sdk.FullName)\winrt"
set "LIB=%LIB%;$sdkLib\um\$arch;$sdkLib\ucrt\$arch"
cl /nologo /std:c++17 /EHsc /W4 /WX /O2 /MT /I"$HeadersPath" /Fo"$obj" /Fe"$exe" "$source" mapi32.lib bcrypt.lib
exit /b %errorlevel%
"@
    & $env:ComSpec /d /c $compiler
    if ($LASTEXITCODE -ne 0) { throw "Native MAPI $arch build failed ($LASTEXITCODE)." }
    Copy-Item -LiteralPath $exe -Destination $OutputDirectory -Force
}
