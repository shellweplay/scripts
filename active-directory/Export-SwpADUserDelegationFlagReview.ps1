#requires -Version 5.1
<#
.SYNOPSIS
    Count configured delegation flags on visible AD user objects in an approved OU.
.DESCRIPTION
    One paged read of userAccountControl. Three independent flags, each with
    Set, Clear and Unknown counts; each flag's counts sum to visible users.
    No identities or raw masks exported. Not a complete delegation inventory:
    constrained delegation targets, resource-based delegation, computers and
    actual Kerberos usage are outside scope. Clear is not proof of safe access.
.PARAMETER SearchBase
    Authorized OU distinguished name.
.PARAMETER SearchScope
    OneLevel (default) or Subtree.
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADUserDelegationFlagReview.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-08). Initial release. Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, delegated read access to
    the OU and userAccountControl. CSV: Flag, State, Count, ReportAsOfUtc.
    Nine rows including zeros; UTC timestamped UTF-8 CSV, no overwrite.
    No directory writes. No partial output on query failure.
.LINK
    https://learn.microsoft.com/en-us/troubleshoot/windows-server/identity/useraccountcontrol-manipulate-account-properties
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
    Properties = @('userAccountControl')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
# The three UAC bits are independent; never treat their counts as disjoint users.
$flags = [ordered]@{ TrustedForDelegation = 0x80000; AccountNotDelegated = 0x100000; TrustedToAuthForDelegation = 0x1000000 }
$states = @('Set','Clear','Unknown')
$counts = @{}
foreach ($flag in $flags.Keys) {
    foreach ($state in $states) { $counts["${flag}:$state"] = 0L }
}
$total = 0L
Get-ADUser @query | ForEach-Object {
    $total++
    $property = $_.PSObject.Properties['userAccountControl']
    $valid = $false
    $mask = 0L
    if ($null -ne $property -and $null -ne $property.Value) {
        $value = $property.Value
        if ($value -is [int] -or $value -is [long] -or $value -is [uint32]) {
            $mask = [long]$value
            $valid = $mask -ge 0 -and $mask -le [uint32]::MaxValue
        }
    }
    foreach ($flag in $flags.Keys) {
        $state = if (-not $valid) { 'Unknown' } elseif (($mask -band $flags[$flag]) -ne 0) { 'Set' } else { 'Clear' }
        $counts["${flag}:$state"]++
    }
}
$rows = foreach ($flag in $flags.Keys) {
    foreach ($state in $states) {
        [pscustomobject]@{ Flag = $flag; State = $state; Count = $counts["${flag}:$state"]; ReportAsOfUtc = $now.ToString('o') }
    }
}

# Text from the directory is never written to these reports. The first row is a
# fixed header even if this OU contains no visible objects. CreateNew is atomic
# and never overwrites an existing report. Acquire it before managing cleanup.
$columns = @('Flag', 'State', 'Count', 'ReportAsOfUtc')
$header = ($columns | ForEach-Object { '"{0}"' -f $_ }) -join ','
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [System.Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADUserDelegationFlagReview-{0}.csv' -f $stamp)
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
Write-Host "Visible users: $total; report: $path"
Get-Item -LiteralPath $path
