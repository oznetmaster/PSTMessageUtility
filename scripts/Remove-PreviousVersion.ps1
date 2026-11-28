# Copyright (c) 2026 Neil Colvin.
# Licensed under the MIT License. See LICENSE file in the project root for full license information.

param(
    [Parameter(Mandatory)][string]$PreviousDirectory,
    [Parameter(Mandatory)][int]$UpdaterProcessId
)

$ErrorActionPreference = 'Stop'
$log = Join-Path $PSScriptRoot 'update-cleanup.log'
$previous = [IO.Path]::GetFullPath($PreviousDirectory).TrimEnd('\')
$updated = [IO.Path]::GetFullPath($PSScriptRoot).TrimEnd('\')
$manifest = Join-Path $previous 'PackageFiles.sha256'

try {
    if ($previous -ieq $updated -or $previous -ieq [IO.Path]::GetPathRoot($PreviousDirectory).TrimEnd('\')) {
        throw 'The previous installation path is invalid.'
    }
    if (!(Test-Path -LiteralPath $manifest -PathType Leaf) -or
        !(Test-Path -LiteralPath (Join-Path $previous 'PSTMessageUtility.dll') -PathType Leaf)) {
        throw 'The previous installation inventory is missing.'
    }

    $updater = Get-Process -Id $UpdaterProcessId -ErrorAction SilentlyContinue
    if ($updater) {
        try {
            if ($updater.Path -ine (Join-Path $previous 'PSTMessageUtility.exe')) {
                throw 'The updater process did not match the previous installation.'
            }
            $updater.WaitForExit()
        } finally { $updater.Dispose() }
    }

    $entries = foreach ($line in Get-Content -LiteralPath $manifest) {
        if ($line -notmatch '^([0-9a-fA-F]{64})  (.+)$') { throw 'The previous installation inventory is invalid.' }
        $hash = $Matches[1]
        $relative = $Matches[2]
        if ([IO.Path]::IsPathRooted($relative) -or $relative -match '[:/]' -or
            ($relative -split '\\') -contains '..') {
            throw 'The previous installation inventory contains an invalid path.'
        }
        if ($relative -ieq 'safety.json' -or $relative -imatch '^work\\' -or $relative -imatch '\.pst$') { continue }
        $path = [IO.Path]::GetFullPath((Join-Path $previous $relative))
        if (!$path.StartsWith($previous + '\',[StringComparison]::OrdinalIgnoreCase)) {
            throw 'The previous installation inventory contains a path outside its folder.'
        }
        [pscustomobject]@{ Path = $path; Hash = $hash }
    }

    $retained = @()
    foreach ($entry in $entries) {
        if (!(Test-Path -LiteralPath $entry.Path -PathType Leaf)) { continue }
        try {
            for ($part = $entry.Path; $part -ine $previous; $part = Split-Path -Parent $part) {
                if ((Get-Item -LiteralPath $part -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) {
                    throw 'Linked path'
                }
            }
            if ((Get-FileHash -LiteralPath $entry.Path -Algorithm SHA256).Hash -ine $entry.Hash) { throw 'File changed' }
            [IO.File]::Delete($entry.Path)
        } catch {
            $retained += "$($entry.Path) ($($_.Exception.GetBaseException().Message))"
        }
    }

    if ($retained.Count -eq 0) {
        [IO.File]::Delete($manifest)
        Set-Content -LiteralPath $log -Value 'Previous program files removed. User settings and work files were retained.'
    } else {
        Set-Content -LiteralPath $log -Value (@('Some previous program files were retained:') + $retained)
    }
} catch {
    Set-Content -LiteralPath $log -Value "Previous program files were retained. $($_.Exception.GetBaseException().Message)"
    exit 1
}
