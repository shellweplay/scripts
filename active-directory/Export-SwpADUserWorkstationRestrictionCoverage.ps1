#requires -Version 5.1
<#
.SYNOPSIS
    Inventory legacy workstation logon restriction metadata for visible AD users.
.DESCRIPTION
    One paged OU read of userWorkstations. Counts Configured, Blank,
    MissingOrNotVisible and Invalid. No account identities or workstation
    names exported. This is a legacy attribute inventory, not a recommendation
    to configure it; Microsoft recommends other logon controls instead.
    Missing or blank does not prove unrestricted logon or effective access.
    Includes disabled users and user-based service accounts.
.PARAMETER SearchBase
    Authorized OU distinguished name.
.PARAMETER SearchScope
    OneLevel (default) or Subtree.
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADUserWorkstationRestrictionCoverage.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-18). Initial release. Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, delegated read access to the
    OU and userWorkstations attribute. CSV: Bucket, Count, ReportAsOfUtc.
    Four rows including zeros. Configured means a nonblank comma-separated
    list with no empty entries, not verified computer names. Invalid includes
    nonstring data or empty list elements. UTC UTF-8 CSV; no overwrite.
    No directory writes or partial output on query failure.
.LINK
    https://learn.microsoft.com/en-us/windows/win32/adschema/a-userworkstations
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
    Properties = @('userWorkstations')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
$buckets = @('Configured','Blank','MissingOrNotVisible','Invalid')
$counts = @{}
foreach ($bucket in $buckets) { $counts[$bucket] = 0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['userWorkstations']
    $bucket = 'MissingOrNotVisible'
    if ($null -ne $property -and $null -ne $property.Value) {
        # The legacy attribute is a single comma-delimited string; never export names.
        $value = $property.Value
        if ($value -is [string]) {
            $bucket = if ([string]::IsNullOrWhiteSpace($value)) { 'Blank' }
            elseif (@($value.Split(',') | Where-Object { [string]::IsNullOrWhiteSpace($_) }).Count -gt 0) { 'Invalid' }
            else { 'Configured' }
        }
        else { $bucket = 'Invalid' }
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
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADUserWorkstationRestrictionCoverage-{0}.csv' -f $stamp)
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
