#requires -Version 5.1
<#
.SYNOPSIS
    Count AD user objects with visible SID history by enabled state.
.DESCRIPTION
    Read one authorized OU. Count visible user objects once by the presence of
    SIDHistory and account state. No user names, SIDs or historical SID values
    are exported. SID history can be legitimate migration metadata; its presence
    does not establish effective access, a migration date or improper use.
    Empty, unreturned and unusable values cannot establish absence. Computers
    and managed service accounts are outside Get-ADUser scope.
.PARAMETER SearchBase
    Distinguished name of the authorized OU; no default domain-wide scope.
.PARAMETER SearchScope
    OneLevel (default) or Subtree (explicit nested OUs).
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; defaults to current directory.
.EXAMPLE
    .\Export-SwpADUserSidHistoryCoverage.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    ShellWePlay version 1.0.0 (2026-12-03), initial release. Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory and read access to selected OU,
    sIDHistory and enabled state. No directory writes.
    CSV: Bucket (PresentEnabled, PresentDisabled, PresentStateUnknown,
    MissingOrNotVisible), Count (visible user objects), ReportAsOfUtc (run UTC).
    Multiple historical values count once. No validation of historical SID origin.
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
    https://learn.microsoft.com/en-us/windows/win32/adschema/a-sidhistory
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
    Properties = @('sIDHistory')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
$counts = [ordered]@{ PresentEnabled = 0L; PresentDisabled = 0L; PresentStateUnknown = 0L; MissingOrNotVisible = 0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['sIDHistory']
    $present = $false
    if ($null -ne $property) {
        foreach ($historicalSid in $property.Value) {
            if ($historicalSid -is [System.Security.Principal.SecurityIdentifier] -or
                ($historicalSid -is [string] -and -not [string]::IsNullOrWhiteSpace($historicalSid))) {
                $present = $true
                break
            }
        }
    }
    $state = $_.PSObject.Properties['Enabled']
    if (-not $present) { $counts.MissingOrNotVisible++ }
    elseif ($null -eq $state -or $state.Value -isnot [bool]) { $counts.PresentStateUnknown++ }
    elseif ($state.Value) { $counts.PresentEnabled++ }
    else { $counts.PresentDisabled++ }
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
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADUserSidHistoryCoverage-{0}.csv' -f $stamp)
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
