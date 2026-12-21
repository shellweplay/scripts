#requires -Version 5.1
<#
.SYNOPSIS
    Count visible AD users by DC-computed password expiration.
.DESCRIPTION
    Read msDS-UserPasswordExpiryTimeComputed in one approved OU on an
    explicit AD DS server. Separate already expired, expiring within the
    review window, later, zero, maximum FILETIME sentinel, and unknown.
    Includes enabled and disabled users; no names or password values exported.
    The computed date reflects the responding DC and effective password policy
    at read time, not account expiration, last sign-in, or guaranteed access.
    Maximum Int64 can result from account flags or unlimited effective password
    age; it is not proof that PasswordNeverExpires is set. Zero can reflect
    zero or absent pwdLastSet. Unknown is never counted as expired.
.PARAMETER SearchBase
    Approved OU distinguished name. No default domain-wide query.
.PARAMETER SearchScope
    OneLevel by default; Subtree only when approved.
.PARAMETER Server
    Explicit authorized AD DS domain controller (not a GC port or AD LDS).
.PARAMETER DaysAhead
    Positive whole days, 1 to 3650; default 30. Exact UTC elapsed-day window.
.PARAMETER OutputDirectory
    Existing protected local filesystem folder.
.EXAMPLE
    .\Export-SwpADPasswordExpiryComputedReview.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -DaysAhead 30 -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-20). Initial release; Lab validation pending.
    Windows PowerShell 5.1; RSAT ActiveDirectory; delegated OU and attribute
    read access; AD DS 2008 or later; local write access.
    CSV: Bucket (Expired, DueWithinWindow, Later, Zero, NoFiniteExpiry, Unknown),
    Count, DaysAhead, ReportAsOfUtc, WindowEndUtc. Expired includes equality
    at report time; DueWithinWindow includes the upper endpoint. No partial CSV
    is written on query failure; timestamped UTF-8 CSV refuses overwrite.
.LINK
    https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-adts/f9e9b7e2-c7ac-4db6-ba38-71d9696981e9
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('(?i)^OU=.+')][string]$SearchBase,
    [ValidateSet('OneLevel','Subtree')][string]$SearchScope = 'OneLevel',
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Server,
    [ValidateRange(1,3650)][int]$DaysAhead = 30,
    [ValidateNotNullOrEmpty()][string]$OutputDirectory = '.'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($Server)) { throw 'Specify an approved AD DS server.' }
$destination = Get-Item -LiteralPath $OutputDirectory
if ($destination -isnot [IO.DirectoryInfo]) { throw 'OutputDirectory must be an existing filesystem directory.' }
Import-Module ActiveDirectory -ErrorAction Stop

# Freeze the interval once, then request only the constructed property.
$now = [datetime]::UtcNow
$end = $now.AddDays($DaysAhead)
$query = @{
    Filter = '*'
    SearchBase = $SearchBase
    SearchScope = $SearchScope
    Server = $Server
    ResultPageSize = 500
    Properties = @('msDS-UserPasswordExpiryTimeComputed')
    ErrorAction = 'Stop'
}
$counts = [ordered]@{ Expired=0L; DueWithinWindow=0L; Later=0L; Zero=0L; NoFiniteExpiry=0L; Unknown=0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['msDS-UserPasswordExpiryTimeComputed']
    $raw = if ($null -ne $property) { $property.Value }
    $value = 0L
    if ($null -eq $raw -or [string]$raw -notmatch '^[0-9]+$' -or -not [long]::TryParse([string]$raw,[ref]$value)) {
        $counts.Unknown++
    }
    elseif ($value -eq 0) { $counts.Zero++ }
    elseif ($value -eq [long]::MaxValue) { $counts.NoFiniteExpiry++ }
    else {
        try { $date = [datetime]::FromFileTimeUtc($value) }
        catch { $date = $null }
        if ($null -eq $date) { $counts.Unknown++ }
        elseif ($date -le $now) { $counts.Expired++ }
        elseif ($date -le $end) { $counts.DueWithinWindow++ }
        else { $counts.Later++ }
    }
}
# Do not acquire the output file until the entire paged query succeeds.
$rows = foreach ($key in $counts.Keys) {
    [pscustomobject][ordered]@{ Bucket=$key; Count=$counts[$key]; DaysAhead=$DaysAhead; ReportAsOfUtc=$now.ToString('o'); WindowEndUtc=$end.ToString('o') }
}
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ',[Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path $destination.FullName ('Export-SwpADPasswordExpiryComputedReview-{0}.csv' -f $stamp)
$file = [IO.File]::Open($path,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
try {
    try {
        $writer = [IO.StreamWriter]::new($file,[Text.UTF8Encoding]::new($true))
        try { $rows | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $writer.WriteLine($_) } }
        finally { $writer.Dispose() }
    }
    finally { $file.Dispose() }
}
catch {
    try { [IO.File]::Delete($path) }
    catch { Write-Warning 'Could not remove the incomplete local report.' }
    throw
}
Write-Host "Visible users: $(($counts.Values | Measure-Object -Sum).Sum); UTC window: $($now.ToString('o')) through $($end.ToString('o')); report: $path"
Get-Item -LiteralPath $path
