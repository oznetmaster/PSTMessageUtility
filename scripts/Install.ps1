# Copyright (c) 2026 Neil Colvin.
# Licensed under the MIT License. See LICENSE file in the project root for full license information.

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

function Test-NetFramework {
    $framework = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -Name Release -ErrorAction SilentlyContinue
    return $framework.Release -ge 528040 # The lowest .NET Framework 4.8 release key.
}

function Test-DesktopRuntime {
    $registration = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\dotnet\Setup\InstalledVersions\x64' -Name InstallLocation -ErrorAction SilentlyContinue
    $roots = @($registration.InstallLocation, (Join-Path ([Environment]::GetFolderPath('ProgramFiles')) 'dotnet'))
    foreach ($root in ($roots | Where-Object { $_ } | Select-Object -Unique)) {
        $dotnet = Join-Path $root 'dotnet.exe'
        if (!(Test-Path -LiteralPath $dotnet -PathType Leaf)) { continue }

        $runtimes = & $dotnet --list-runtimes
        if ($LASTEXITCODE -eq 0 -and
            $runtimes -match '^Microsoft\.WindowsDesktop\.App\s+10\.0\.\d+\s+\[' -and
            $runtimes -match '^Microsoft\.NETCore\.App\s+10\.0\.\d+\s+\[') {
            return $true
        }
    }
    return $false
}

function Get-DesktopRuntimePackage {
    $metadata = Invoke-RestMethod -UseBasicParsing -TimeoutSec 60 -Uri 'https://builds.dotnet.microsoft.com/dotnet/release-metadata/10.0/releases.json'
    $latest = $metadata.releases |
        ForEach-Object { $_.windowsdesktop } |
        Where-Object { $_.version -match '^10\.0\.\d+$' } |
        Sort-Object { [version]$_.version } -Descending |
        Select-Object -First 1
    $packages = @($latest.files | Where-Object { $_.rid -eq 'win-x64' -and $_.name -eq 'windowsdesktop-runtime-win-x64.exe' })
    if ($packages.Count -ne 1 -or $packages[0].hash -notmatch '^[0-9a-f]{128}$' -or
        $packages[0].url -notmatch '^https://') {
        throw 'Microsoft release metadata does not contain a valid x64 .NET 10 Desktop Runtime installer.'
    }
    return $packages[0]
}

function Install-MicrosoftRuntime([string]$Name, [uri]$Uri, [string[]]$Arguments, [string]$Sha512) {
    $folder = Join-Path ([IO.Path]::GetTempPath()) ('PSTMessageUtility-setup-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -Path $folder -ItemType Directory
    $installer = Join-Path $folder 'runtime.exe'
    try {
        Write-Host "Downloading $Name from Microsoft..."
        Invoke-WebRequest -UseBasicParsing -Uri $Uri -TimeoutSec 300 -OutFile $installer
        $locked = [IO.File]::Open($installer, 'Open', 'Read', 'Read')
        try {
            if ($Sha512 -and (Get-FileHash -LiteralPath $installer -Algorithm SHA512).Hash -ine $Sha512) {
                throw "The downloaded $Name installer does not match its Microsoft checksum."
            }
            $signature = Get-AuthenticodeSignature -LiteralPath $installer
            if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch '(?:^|,\s*)O=Microsoft Corporation(?:,|$)') {
                throw "The downloaded $Name installer does not have a valid Microsoft signature."
            }

            Write-Host "Installing $Name. Approve the Windows administrator prompt if it appears."
            $process = Start-Process -FilePath $installer -ArgumentList $Arguments -Verb RunAs -WindowStyle Hidden -Wait -PassThru
            try {
                if ($process.ExitCode -notin 0, 3010) { throw "$Name setup failed with exit code $($process.ExitCode)." }
                return $process.ExitCode
            } finally { $process.Dispose() }
        } finally { $locked.Dispose() }
    } finally {
        try {
            [IO.File]::Delete($installer)
            [IO.Directory]::Delete($folder, $false)
        } catch {
            Write-Warning "Could not remove the temporary installer directory: $folder"
        }
    }
}

function Install-Prerequisites {
    if (!(Test-NetFramework)) {
        $result = Install-MicrosoftRuntime -Name '.NET Framework 4.8' -Uri 'https://go.microsoft.com/fwlink/?LinkId=2088631' -Arguments @('/q', '/norestart')
        if ($result -eq 3010) { return 3010 }
        if (!(Test-NetFramework)) { throw '.NET Framework 4.8 or later was not detected after setup.' }
    }
    if (!(Test-DesktopRuntime)) {
        $package = Get-DesktopRuntimePackage
        $result = Install-MicrosoftRuntime -Name 'the x64 .NET 10 Desktop Runtime' -Uri $package.url -Sha512 $package.hash -Arguments @('/install', '/quiet', '/norestart')
        if ($result -eq 3010) { return 3010 }
        if (!(Test-DesktopRuntime)) { throw 'The x64 .NET 10 Desktop Runtime was not detected after setup.' }
    }
    return 0
}

if ($env:PROCESSOR_ARCHITECTURE -ne 'AMD64') { throw 'Use the PSTMessageUtility x64 release on x64 Windows.' }
$register = Join-Path $PSScriptRoot 'Set-OutlookLauncher.ps1'
foreach ($file in @('PSTMessageUtility.exe', 'PSTMessageUtility.OutlookLauncher.dll', 'Set-OutlookLauncher.ps1')) {
    if (!(Test-Path -LiteralPath (Join-Path $PSScriptRoot $file) -PathType Leaf)) {
        throw 'Extract the entire PSTMessageUtility release ZIP before running Install.cmd.'
    }
}

Write-Host 'Checking the required Microsoft runtimes...'
if ([int][Net.ServicePointManager]::SecurityProtocol -ne 0) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
}
if ((Install-Prerequisites) -eq 3010) {
    Write-Host 'The runtime requires a Windows restart. Restart Windows, then run Install.cmd again to finish.'
    exit 3010
}
# Use the currently registered installation as the source for any pre-updater settings and journals.
$previousDirectory = $PSScriptRoot
$classKey = 'HKCU:\Software\Classes\CLSID\{1B22FDA0-BD15-46FA-A438-C68D7A2AC632}\InprocServer32'
$previous = (Get-ItemProperty -LiteralPath $classKey -Name CodeBase -ErrorAction SilentlyContinue).CodeBase
if ($previous) {
    $uri = [uri]$previous
    if ($uri.IsFile -and (Split-Path -Leaf $uri.LocalPath) -ieq 'PSTMessageUtility.OutlookLauncher.dll' -and
        (Test-Path -LiteralPath $uri.LocalPath -PathType Leaf)) {
        $previousDirectory = Split-Path -Parent $uri.LocalPath
    }
}
function Invoke-UtilityDataSetup([string]$Command, [string]$Failure) {
    $process = Start-Process -FilePath (Join-Path $PSScriptRoot 'PSTMessageUtility.exe') `
        -ArgumentList ($Command + ' "' + $previousDirectory + '"') -WindowStyle Hidden -Wait -PassThru
    try {
        if ($process.ExitCode -ne 0) { throw $Failure }
    } finally { $process.Dispose() }
}

Invoke-UtilityDataSetup '--migrate-data' 'Could not migrate safety settings and journals. Check access to %LOCALAPPDATA%\PSTMessageUtility and run setup again.'
& $register
Invoke-UtilityDataSetup '--retire-safety-files' 'Could not remove an installation copy of safety.json. Check the file and run setup again.'
