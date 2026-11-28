# Copyright (c) 2026 Neil Colvin.
# Licensed under the MIT License. See LICENSE file in the project root for full license information.

param(
    [switch]$SkipTests,
    [string]$OutputDirectory = (Join-Path $PSScriptRoot 'artifacts'),
    [string]$MapiHeadersPath
)
$ErrorActionPreference='Stop'
$projectRoot=$PSScriptRoot
$OutputDirectory=[IO.Path]::GetFullPath($OutputDirectory)
if ($MapiHeadersPath) { $MapiHeadersPath = (Resolve-Path -LiteralPath $MapiHeadersPath).Path }
$desktop=Join-Path $OutputDirectory 'desktop'
$cli=Join-Path $OutputDirectory 'cli'
$env:DOTNET_CLI_HOME=Join-Path $projectRoot 'work\dotnet-home'
$env:NUGET_PACKAGES=Join-Path $projectRoot 'work\packages'
$env:DOTNET_CLI_TELEMETRY_OPTOUT='1'
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE='false'
Push-Location $projectRoot
try {
    dotnet restore PSTMessageUtility.slnx --locked-mode
    if($LASTEXITCODE -ne 0){throw 'Restore failed'}
    dotnet build PSTMessageUtility.slnx -c Release --no-restore
    if($LASTEXITCODE -ne 0){throw 'Build failed'}
    if(-not $SkipTests){
        dotnet test tests\PSTMessageUtility.Tests\PSTMessageUtility.Tests.csproj -c Release --no-build --no-restore --logger 'trx;LogFileName=offline-build.trx' --results-directory work\validation
        if($LASTEXITCODE -ne 0){throw 'Offline tests failed'}
        dotnet test tests\PSTMessageUtility.App.Tests\PSTMessageUtility.App.Tests.csproj -c Release --no-build --no-restore --logger 'trx;LogFileName=wpf-offscreen.trx' --results-directory work\validation
        if($LASTEXITCODE -ne 0){throw 'Offscreen WPF tests failed'}
    }
    dotnet publish src\PSTMessageUtility.App\PSTMessageUtility.App.csproj -c Release --no-build --no-restore -o $desktop
    if($LASTEXITCODE -ne 0){throw 'Desktop publish failed'}
    dotnet publish src\PSTMessageUtility.Cli\PSTMessageUtility.Cli.csproj -c Release --no-build --no-restore -o $cli
    if($LASTEXITCODE -ne 0){throw 'CLI publish failed'}
    & (Join-Path $projectRoot 'scripts/Build-Mapi.ps1') -OutputDirectory $desktop -HeadersPath $MapiHeadersPath
    Copy-Item -LiteralPath (Join-Path $desktop 'PSTMessageUtility.Mapi.x86.exe'),(Join-Path $desktop 'PSTMessageUtility.Mapi.x64.exe') -Destination $cli -Force
    Copy-Item -LiteralPath src\PSTMessageUtility.OutlookLauncher\bin\Release\net48\PSTMessageUtility.OutlookLauncher.dll -Destination $desktop -Force
    Copy-Item -LiteralPath scripts\Set-OutlookLauncher.ps1,scripts\Install.ps1,scripts\Install.cmd,scripts\Uninstall.cmd,scripts\Remove-PreviousVersion.ps1 -Destination $desktop -Force
    Copy-Item -LiteralPath src\PSTMessageUtility.App\safety.json -Destination (Join-Path $cli 'safety.json') -Force
    foreach($folder in @($desktop,$cli)){
        Copy-Item -LiteralPath README.md,CHANGELOG.md,RELEASE-NOTES.md,LICENSE,THIRD-PARTY-NOTICES.txt -Destination $folder -Force
        Copy-Item -LiteralPath licenses -Destination $folder -Recurse -Force
    }
} finally {Pop-Location}
