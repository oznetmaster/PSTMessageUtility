# Copyright (c) 2026 Neil Colvin.
# Licensed under the MIT License. See LICENSE file in the project root for full license information.

param(
    [string]$OutputDirectory,
    [string]$MapiHeadersPath
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (!$OutputDirectory) { $OutputDirectory = Join-Path $root 'artifacts/release' }
$OutputDirectory = [IO.Path]::GetFullPath($OutputDirectory)
if ([Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture -ne 'X64') {
    throw 'Build the Windows x64 package from a 64-bit x64 PowerShell process.'
}
$version = ([xml](Get-Content -LiteralPath (Join-Path $root 'Directory.Build.props') -Raw)).Project.PropertyGroup.Version
$staging = Join-Path $root ('work/release/' + [guid]::NewGuid().ToString('N'))
$desktop = Join-Path $staging 'desktop'
$archive = Join-Path $OutputDirectory "PSTMessageUtility-$version-win-x64.zip"
if (Test-Path -LiteralPath $archive) { throw "The target ZIP already exists at $archive." }

& (Join-Path $root 'build.ps1') -OutputDirectory $staging -MapiHeadersPath $MapiHeadersPath
# v1.0.5 and v1.0.6 require the compatibility template in downloaded ZIPs. Setup retires it.
Copy-Item -LiteralPath (Join-Path $root 'src/PSTMessageUtility.App/safety.json') -Destination $desktop
$required = @('PSTMessageUtility.exe', 'PSTMessageUtility.OutlookLauncher.dll',
    'PSTMessageUtility.Mapi.x86.exe', 'PSTMessageUtility.Mapi.x64.exe',
    'Help.html', 'safety.json', 'Install.cmd', 'Install.ps1', 'Uninstall.cmd', 'Set-OutlookLauncher.ps1', 'Remove-PreviousVersion.ps1', 'LICENSE')
foreach ($file in $required) {
    if (!(Test-Path -LiteralPath (Join-Path $desktop $file) -PathType Leaf)) { throw "Missing release file $file." }
}

$inventory = foreach ($file in Get-ChildItem -LiteralPath $desktop -File -Recurse | Where-Object { $_.Extension -ne '.pdb' } | Sort-Object FullName) {
    $relative = $file.FullName.Substring($desktop.Length + 1)
    $sha256 = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
    "$sha256  $relative"
}
Set-Content -LiteralPath (Join-Path $desktop 'PackageFiles.sha256') -Encoding utf8 -Value $inventory

$null = New-Item -ItemType Directory -Path $OutputDirectory -Force
$paths = Get-ChildItem -LiteralPath $desktop | Where-Object { $_.Extension -ne '.pdb' } | Select-Object -ExpandProperty FullName
Compress-Archive -LiteralPath $paths -DestinationPath $archive
$hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
Set-Content -LiteralPath "$archive.sha256" -Encoding ascii -Value "$hash  $([IO.Path]::GetFileName($archive))"
Write-Output $archive
