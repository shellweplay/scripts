#requires -Version 5.1
<#
.SYNOPSIS
    Count visible AD users by home directory and drive mapping configuration.
.DESCRIPTION
    Read homeDirectory and homeDrive only in an approved OU. Report whether both,
    only one, or neither is visibly populated; flag invalid types or drive-letter
    shape. No directory paths or names exported. Missing may mean unreadable;
    DirectoryOnly may be normal for local paths. No path existence, UNC format,
    share permission or actual mapping checks. Includes user-based service accounts.
.PARAMETER SearchBase
    Authorized OU distinguished name.
.PARAMETER SearchScope
    OneLevel (default) or Subtree.
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADHomeDirectoryCoverage.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-09). Initial release. Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, read access to the OU and
    homeDirectory and homeDrive. CSV: Bucket (Both, DirectoryOnly, DriveOnly, NeitherVisible, Invalid),
    Count (visible users), ReportAsOfUtc (frozen UTC timestamp).
    Five rows including zero counts; no directory writes. Protect exports.
.LINK
    https://learn.microsoft.com/en-us/windows/win32/adschema/a-homedirectory
.LINK
    https://learn.microsoft.com/en-us/windows/win32/adschema/a-homedrive
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('(?i)^(OU=).+')]
    [string]$SearchBase,

    [ValidateSet('OneLevel', 'Subtree')]
    [string]$SearchScope = 'OneLevel',

    [ValidateNotNullOrEmpty()]
    [string]$Server,

    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory = '.'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Resolve a literal directory before querying; no folders are created automatically.
$destination = Get-Item -LiteralPath $OutputDirectory
if ($destination -isnot [System.IO.DirectoryInfo]) {
    throw 'OutputDirectory must be an existing filesystem directory.'
}

Import-Module ActiveDirectory -ErrorAction Stop
$query = @{
    Filter = '*'
    SearchBase = $SearchBase
    SearchScope = $SearchScope
    ResultPageSize = 500
    ErrorAction = 'Stop'
    Properties = @('homeDirectory','homeDrive')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
$buckets = @('Both','DirectoryOnly','DriveOnly','NeitherVisible','Invalid')
$counts = @{}
foreach ($bucket in $buckets) { $counts[$bucket] = 0L }
Get-ADUser @query | ForEach-Object {
    # Treat absent/null/whitespace as not visibly configured; never access paths.
    $dp = $_.PSObject.Properties['homeDirectory']
    $hp = $_.PSObject.Properties['homeDrive']
    $dir = if ($null -ne $dp) { $dp.Value } else { $null }
    $drive = if ($null -ne $hp) { $hp.Value } else { $null }
    if (($null -ne $dir -and $dir -isnot [string]) -or
        ($null -ne $drive -and $drive -isnot [string])) { $bucket = 'Invalid' }
    else {
        $hasDir = -not [string]::IsNullOrWhiteSpace($dir)
        $hasDrive = -not [string]::IsNullOrWhiteSpace($drive)
        if ($hasDrive -and $drive -cnotmatch '^[A-Z]:
}
$rows = foreach ($bucket in $buckets) {
    [pscustomobject]@{ Bucket = $bucket; Count = $counts[$bucket]; ReportAsOfUtc = $now.ToString('o') }
}

# Text from the directory is never written to these reports. The first row is a
# fixed header even if this OU contains no visible objects. CreateNew is atomic
# and never overwrites an existing report. Acquire it before managing cleanup.
$columns = @('Bucket', 'Count', 'ReportAsOfUtc')
$header = ($columns | ForEach-Object { '"{0}"' -f $_ }) -join ','
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [System.Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADHomeDirectoryCoverage-{0}.csv' -f $stamp)
$file = [System.IO.File]::Open($path, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
try {
    try {
        $writer = [System.IO.StreamWriter]::new($file, [System.Text.UTF8Encoding]::new($true))
        try {
            $writer.WriteLine($header)
            $rows | Select-Object -Property $columns | ConvertTo-Csv -NoTypeInformation |
                Select-Object -Skip 1 | ForEach-Object { $writer.WriteLine($_) }
        }
        finally {
            $writer.Dispose()
        }
    }
    finally {
        $file.Dispose()
    }
}
catch {
    try {
        [System.IO.File]::Delete($path)
    }
    catch {
        Write-Warning 'Could not remove the incomplete local report.'
    }
    throw
}
Write-Host "Visible users: $(($counts.Values | Measure-Object -Sum).Sum); report: $path"
Get-Item -LiteralPath $path
) { $bucket = 'Invalid' }
        elseif ($hasDir -and $hasDrive) { $bucket = 'Both' }
        elseif ($hasDir) { $bucket = 'DirectoryOnly' }
        elseif ($hasDrive) { $bucket = 'DriveOnly' }
        else { $bucket = 'NeitherVisible' }
    }
    $counts[$bucket]++
}
$rows = foreach ($bucket in $buckets) {
    [pscustomobject]@{ Bucket = $bucket; Count = $counts[$bucket]; ReportAsOfUtc = $now.ToString('o') }
}

# Text from the directory is never written to these reports. The first row is a
# fixed header even if this OU contains no visible objects. CreateNew is atomic
# and never overwrites an existing report. Acquire it before managing cleanup.
$columns = @('Bucket', 'Count', 'ReportAsOfUtc')
$header = ($columns | ForEach-Object { '"{0}"' -f $_ }) -join ','
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [System.Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADHomeDirectoryCoverage-{0}.csv' -f $stamp)
$file = [System.IO.File]::Open($path, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
try {
    try {
        $writer = [System.IO.StreamWriter]::new($file, [System.Text.UTF8Encoding]::new($true))
        try {
            $writer.WriteLine($header)
            $rows | Select-Object -Property $columns | ConvertTo-Csv -NoTypeInformation |
                Select-Object -Skip 1 | ForEach-Object { $writer.WriteLine($_) }
        }
        finally {
            $writer.Dispose()
        }
    }
    finally {
        $file.Dispose()
    }
}
catch {
    try {
        [System.IO.File]::Delete($path)
    }
    catch {
        Write-Warning 'Could not remove the incomplete local report.'
    }
    throw
}
Write-Host "Visible users: $(($counts.Values | Measure-Object -Sum).Sum); report: $path"
Get-Item -LiteralPath $path
