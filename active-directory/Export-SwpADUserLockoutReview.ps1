#requires -Version 5.1
<#
.SYNOPSIS
    Count visible AD user lockout states in an approved OU.
.DESCRIPTION
    One paged Get-ADUser read from an explicitly selected AD DS server.
    Counts LockedOut, NotLockedOut and Unknown. Only Boolean values are trusted.
    Includes user-based service accounts, not computers or managed service accounts.
    The state is computed by the queried server at read time. It can change during
    the query and differ across servers; it is not lockout history, root cause,
    failed sign-in count or proof that an account can authenticate. No account
    identities, lockout timestamps or passwords are exported.
.PARAMETER SearchBase
    Authorized OU distinguished name.
.PARAMETER SearchScope
    OneLevel (default) or Subtree.
.PARAMETER Server
    Required approved AD DS server (not a global catalog port).
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADUserLockoutReview.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-07). Initial release. Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, delegated read access to
    users and the computed lockout state in the approved OU.
    CSV: Bucket (classification), Count (visible users), ReportAsOfUtc
    (query start, not a transactional snapshot). Three rows including zeros.
    Timestamped UTF-8 CSV, no overwrite or partial report on failed query.
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/search-adaccount
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('(?i)^(OU=).+')]
    [string]$SearchBase,

    [ValidateSet('OneLevel', 'Subtree')]
    [string]$SearchScope = 'OneLevel',

    [Parameter(Mandatory)]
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
    Properties = @('LockedOut')
}
$query.Server = $Server

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
$buckets = @('LockedOut','NotLockedOut','Unknown')
$counts = @{}
foreach ($bucket in $buckets) { $counts[$bucket] = 0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['LockedOut']
    $bucket = 'Unknown'
    # Do not cast strings such as 'false' to Boolean; they are not evidence.
    if ($null -ne $property -and $property.Value -is [bool]) {
        $bucket = if ($property.Value) { 'LockedOut' } else { 'NotLockedOut' }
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
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADUserLockoutReview-{0}.csv' -f $stamp)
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
