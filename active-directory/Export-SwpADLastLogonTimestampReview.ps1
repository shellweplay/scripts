#requires -Version 5.1
<#
.SYNOPSIS
    Count visible AD user accounts by approximate replicated logon timestamp age.
.DESCRIPTION
    Reads lastLogonTimestamp in one authorized OU on an explicit AD DS server.
    Counts recent, older, zero, unavailable, malformed and future values.
    Includes enabled and disabled user objects. Exports aggregate counts only.
    The replicated timestamp is updated at a configurable interval and is not
    the exact last logon or proof of inactivity. Zero or missing does not prove
    an account has never logged on. Use corroborating evidence before action.
.PARAMETER SearchBase
    Approved OU distinguished name. No default domain-wide query.
.PARAMETER SearchScope
    OneLevel by default; Subtree only when approved.
.PARAMETER Server
    Authorized AD DS server, not a global catalog port.
.PARAMETER DaysBack
    Elapsed-day review threshold, 1 to 3650; default 90. Values at the cutoff
    count as Recent. Older means strictly before that cutoff.
.PARAMETER OutputDirectory
    Existing protected local filesystem folder.
.EXAMPLE
    .\Export-SwpADLastLogonTimestampReview.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -DaysBack 90 -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-22). Initial release; Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, delegated OU/attribute read
    access and local write access. No directory modifications.
    CSV: Bucket (Recent, Older, Zero, Unavailable, Malformed, Future),
    Count, DaysBack, ReportAsOfUtc, WindowStartUtc. Timestamped UTF-8 CSV
    refuses overwrite. Failed query aborts without writing a partial report.
.LINK
    https://learn.microsoft.com/en-us/windows/win32/adschema/a-lastlogontimestamp
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('(?i)^OU=.+')][string]$SearchBase,
    [ValidateSet('OneLevel','Subtree')][string]$SearchScope = 'OneLevel',
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Server,
    [ValidateRange(1,3650)][int]$DaysBack = 90,
    [ValidateNotNullOrEmpty()][string]$OutputDirectory = '.'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($Server)) { throw 'Specify an approved AD DS server.' }
$destination = Get-Item -LiteralPath $OutputDirectory
if ($destination -isnot [IO.DirectoryInfo]) { throw 'OutputDirectory must be an existing filesystem directory.' }
Import-Module ActiveDirectory -ErrorAction Stop

# Freeze the cutoff once. The AD cmdlet consumes the paged OU query.
$now = [datetime]::UtcNow
$start = $now.AddDays(-$DaysBack)
$query = @{
    Filter = '*'
    SearchBase = $SearchBase
    SearchScope = $SearchScope
    Server = $Server
    ResultPageSize = 500
    Properties = @('lastLogonTimestamp')
    ErrorAction = 'Stop'
}
$counts = [ordered]@{ Recent=0L; Older=0L; Zero=0L; Unavailable=0L; Malformed=0L; Future=0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['lastLogonTimestamp']
    $raw = if ($null -ne $property) { $property.Value }
    $value = 0L
    if ($null -eq $raw) { $counts.Unavailable++ }
    elseif ([string]$raw -notmatch '^[0-9]+$' -or -not [long]::TryParse([string]$raw,[ref]$value)) {
        $counts.Malformed++
    }
    elseif ($value -eq 0) { $counts.Zero++ }
    else {
        try { $date = [datetime]::FromFileTimeUtc($value) }
        catch { $date = $null }
        if ($null -eq $date) { $counts.Malformed++ }
        elseif ($date -gt $now) { $counts.Future++ }
        elseif ($date -ge $start) { $counts.Recent++ }
        else { $counts.Older++ }
    }
}
# Do not acquire the output file until the entire paged query succeeds.
$rows = foreach ($key in $counts.Keys) {
    [pscustomobject][ordered]@{ Bucket=$key; Count=$counts[$key]; DaysBack=$DaysBack; ReportAsOfUtc=$now.ToString('o'); WindowStartUtc=$start.ToString('o') }
}
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ',[Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path $destination.FullName ('Export-SwpADLastLogonTimestampReview-{0}.csv' -f $stamp)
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
Write-Host "Visible users: $(($counts.Values | Measure-Object -Sum).Sum); UTC window: $($start.ToString('o')) through $($now.ToString('o')); report: $path"
Get-Item -LiteralPath $path
