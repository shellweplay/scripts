#requires -Version 5.1
<#
.SYNOPSIS
    Count AD user principal name suffix coverage in an authorized OU.
.DESCRIPTION
    Counts visible users by a simple UPN shape check and approved suffix list.
    Does not export UPNs, suffixes, account names or DNs. Not a full UPN syntax
    validator, uniqueness check, domain verification or proof of successful sign-in.
    Missing and unreadable values cannot be distinguished.
    Computer and managed service accounts are outside Get-ADUser scope.
.PARAMETER SearchBase
    Distinguished name of the authorized OU.
.PARAMETER SearchScope
    OneLevel (default) or Subtree.
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER ApprovedSuffix
    1-100 approved suffix strings, without @ or whitespace; case insensitive.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADUpnSuffixCoverage.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -ApprovedSuffix 'mylab.dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    ShellWePlay version 1.0.0 (2026-12-01), initial release. Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, read access to OU and userPrincipalName.
    CSV: Bucket (ApprovedSuffix, OtherSuffix, UnexpectedShape, MissingOrNotVisible),
    Count (visible users), ReportAsOfUtc (frozen UTC). Includes zero-count buckets.
    Shape requires exactly one @ and nonempty non-whitespace parts. No DNS lookup.
    No directory writes. Timestamped UTF-8 CSV never overwrites existing files.
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
    https://learn.microsoft.com/en-us/windows/win32/adschema/a-userprincipalname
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

    [Parameter(Mandatory)]
    [ValidateCount(1,100)]
    [ValidatePattern('^[^@\s]+\z')]
    [string[]]$ApprovedSuffix,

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
    Properties = @('userPrincipalName')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
$counts = [ordered]@{ ApprovedSuffix = 0L; OtherSuffix = 0L; UnexpectedShape = 0L; MissingOrNotVisible = 0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['UserPrincipalName']
    $value = if ($null -ne $property) { $property.Value } else { $null }
    if ($null -eq $value -or ($value -is [string] -and [string]::IsNullOrWhiteSpace($value))) {
        $counts.MissingOrNotVisible++
    }
    elseif ($value -is [string] -and $value -match '^[^@\s]+@([^@\s]+)\z') {
        if ($Matches[1] -iin $ApprovedSuffix) { $counts.ApprovedSuffix++ }
        else { $counts.OtherSuffix++ }
    }
    else { $counts.UnexpectedShape++ }
}
$rows = foreach ($key in $counts.Keys) {
    [pscustomobject]@{ Bucket = $key; Count = $counts[$key]; ReportAsOfUtc = $now.ToString('o') }
}

# Text from the directory is never written to these reports. The first row is a
# fixed header even if this OU contains no visible objects. CreateNew is atomic
# and never overwrites an existing report. Acquire it before managing cleanup.
$columns = @('Bucket', 'Count', 'ReportAsOfUtc')
$header = ($columns | ForEach-Object { '"{0}"' -f $_ }) -join ','
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [System.Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADUpnSuffixCoverage-{0}.csv' -f $stamp)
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
