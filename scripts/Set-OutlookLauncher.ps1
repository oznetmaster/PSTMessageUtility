# Copyright (c) 2026 Neil Colvin.
# Licensed under the MIT License. See LICENSE file in the project root for full license information.

param([switch]$Uninstall)

$ErrorActionPreference = 'Stop'
$progId = 'PSTMessageUtility.OutlookLauncher'
$className = 'PSTMessageUtility.OutlookLauncher.Connect'
$classId = '{1B22FDA0-BD15-46FA-A438-C68D7A2AC632}'
$classes = 'Software\Classes'
$classKey = "$classes\CLSID\$classId"
$outlookKey = "Software\Microsoft\Office\Outlook\Addins\$progId"
$views = if ([Environment]::Is64BitOperatingSystem) { 'Registry64','Registry32' } else { 'Registry32' }

function Set-KeyValues($base, [string]$path, [System.Collections.IDictionary]$values) {
    $key = $base.CreateSubKey($path)
    try {
        foreach ($entry in $values.GetEnumerator()) { $key.SetValue([string]$entry.Key, $entry.Value) }
    } finally { $key.Dispose() }
}

if (!$Uninstall) {
    $directory = $PSScriptRoot
    if (!(Test-Path -LiteralPath (Join-Path $directory 'PSTMessageUtility.OutlookLauncher.dll') -PathType Leaf)) {
        $directory = Join-Path (Split-Path -Parent $PSScriptRoot) 'artifacts\desktop'
    }
    $dll = (Get-Item -LiteralPath (Join-Path $directory 'PSTMessageUtility.OutlookLauncher.dll')).FullName
    if (!(Test-Path -LiteralPath (Join-Path $directory 'PSTMessageUtility.exe') -PathType Leaf)) {
        throw 'Build PSTMessageUtility before registering the launcher.'
    }
    $assembly = [Reflection.AssemblyName]::GetAssemblyName($dll)
    $identity = @{
        Class = $className
        Assembly = $assembly.FullName
        RuntimeVersion = 'v4.0.30319'
        # Match RegAsm's file URI so .NET Framework can load launchers from paths with spaces.
        CodeBase = [uri]::new($dll).ToString()
    }
}

foreach ($view in $views) {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
    try {
        if ($Uninstall) {
            foreach ($key in @($outlookKey, "$classes\$progId", $classKey)) { $base.DeleteSubKeyTree($key, $false) }
            continue
        }
        # Match the .NET Framework COM registration layout in the current user's registry.
        Set-KeyValues $base "$classes\$progId" @{ '' = $className }
        Set-KeyValues $base "$classes\$progId\CLSID" @{ '' = $classId }
        Set-KeyValues $base $classKey @{ '' = $className }
        Set-KeyValues $base "$classKey\ProgId" @{ '' = $progId }
        Set-KeyValues $base "$classKey\InprocServer32" ($identity + @{ '' = 'mscoree.dll'; ThreadingModel = 'Both' })
        Set-KeyValues $base "$classKey\InprocServer32\$($assembly.Version)" $identity
        Set-KeyValues $base "$classKey\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" @{}
        Set-KeyValues $base $outlookKey @{
            FriendlyName = 'PST Message Utility'
            Description = 'Find duplicates and manage folder contents in Outlook PSTs.'
            LoadBehavior = [int]3
        }
    } finally { $base.Dispose() }
}

if ($Uninstall) { Write-Output 'Outlook launcher unregistered for the current user.' }
else { Write-Output 'Outlook launcher registered for the current user.' }
if (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) { Write-Output 'Restart classic Outlook to apply the change.' }
