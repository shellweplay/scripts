#requires -Version 5.1
<#
.SYNOPSIS
    Count AD user objects with visible service principal name (SPN) registrations.
.DESCRIPTION
    Reads one authorized OU and counts user objects by SPN presence and enabled state.
    Only aggregate counts leave the directory query; no account names or SPN strings
    are exported. An SPN is configuration metadata, not proof of actual service use,
    ownership, exposure, or effective access. Computer and managed service accounts
    are outside Get-ADUser scope. Missing and unreadable attributes cannot be separated.
.PARAMETER SearchBase
    Distinguished name of the authorized OU; no default domain-wide scope.
.PARAMETER SearchScope
    OneLevel (default) or Subtree (explicit nested OUs).
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; defaults to current directory.
.EXAMPLE
    .\Export-SwpADUserSpnCoverage.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    ShellWePlay version 1.0.0 (2026-11-30), initial release. Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, read access to OU, servicePrincipalName
    and user account enabled state. No directory writes.
    CSV: Bucket (PresentEnabled, PresentDisabled, PresentStateUnknown,
    MissingOrNotVisible), Count (visible user objects), ReportAsOfUtc (run UTC).
    Each visible user is counted once; multiple SPNs do not multiply a count.
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
    https://learn.microsoft.com/en-us/windows/win32/adschema/a-serviceprincipalname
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
    Properties = @('servicePrincipalName')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
$counts = [ordered]@{ PresentEnabled = 0L; PresentDisabled = 0L; PresentStateUnknown = 0L; MissingOrNotVisible = 0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['servicePrincipalName']
    $present = $false
    if ($null -ne $property) {
        foreach ($spn in $property.Value) {
            if ($spn -is [string] -and -not [string]::IsNullOrWhiteSpace($spn)) {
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
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADUserSpnCoverage-{0}.csv' -f $stamp)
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
