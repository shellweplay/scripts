#requires -Version 5.1
<#
.SYNOPSIS
    Count the smart-card-required account-control flag in one approved AD OU.
.DESCRIPTION
    Reads userAccountControl from visible user objects, including disabled users.
    Classifies the SMARTCARD_REQUIRED (0x40000) bit without exporting names or
    raw attribute values. Missing and invalid values are separate categories.
    This is account configuration metadata, not proof of actual authentication,
    certificate readiness, MFA enforcement, or a complete access assessment.
.PARAMETER SearchBase
    Approved OU distinguished name; no default domain-wide scope.
.PARAMETER SearchScope
    OneLevel by default; Subtree only when approved.
.PARAMETER Server
    Authorized AD DS server, not a global catalog port.
.PARAMETER OutputDirectory
    Existing protected local filesystem directory.
.EXAMPLE
    .\Export-SwpADSmartcardRequirementReview.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-25). Initial release; Lab validation pending.
    Windows PowerShell 5.1; RSAT ActiveDirectory; authorized OU and
    userAccountControl read access. No directory modifications.
    CSV: Bucket (FlagSet, FlagClear, Unavailable, Malformed), Count,
    ReportAsOfUtc. Timestamped UTF-8 CSV refuses overwrite.
    A failed paged query aborts before export; only visible objects are counted.
.LINK
    https://learn.microsoft.com/en-us/troubleshoot/windows-server/active-directory/useraccountcontrol-manipulate-account-properties
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('(?i)^OU=.+')][string]$SearchBase,
    [ValidateSet('OneLevel','Subtree')][string]$SearchScope = 'OneLevel',
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Server,
    [ValidateNotNullOrEmpty()][string]$OutputDirectory = '.'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($Server)) { throw 'Specify an approved AD DS server.' }
$destination = Get-Item -LiteralPath $OutputDirectory
if ($destination -isnot [IO.DirectoryInfo]) { throw 'OutputDirectory must be an existing filesystem directory.' }
Import-Module ActiveDirectory -ErrorAction Stop

# Freeze observation time. The AD cmdlet consumes the paged OU query.
$now = [datetime]::UtcNow
$query = @{
    Filter = '*'
    SearchBase = $SearchBase
    SearchScope = $SearchScope
    Server = $Server
    ResultPageSize = 500
    Properties = @('userAccountControl')
    ErrorAction = 'Stop'
}
$counts = [ordered]@{ FlagSet=0L; FlagClear=0L; Unavailable=0L; Malformed=0L }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['userAccountControl']
    $raw = if ($null -ne $property) { $property.Value }
    $value = 0L
    if ($null -eq $raw) { $counts.Unavailable++ }
    elseif ([string]$raw -notmatch '^[0-9]+$' -or -not [long]::TryParse([string]$raw,[ref]$value) -or $value -le 0 -or $value -gt [int]::MaxValue) {
        $counts.Malformed++
    }
    elseif (($value -band 0x40000) -ne 0) { $counts.FlagSet++ }
    else { $counts.FlagClear++ }
}
# Do not acquire the output file until the entire paged query succeeds.
$rows = foreach ($key in $counts.Keys) {
    [pscustomobject][ordered]@{ Bucket=$key; Count=$counts[$key]; ReportAsOfUtc=$now.ToString('o') }
}
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ',[Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path $destination.FullName ('Export-SwpADSmartcardRequirementReview-{0}.csv' -f $stamp)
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
Write-Host "Visible users: $(($counts.Values | Measure-Object -Sum).Sum); as of UTC: $($now.ToString('o')); report: $path"
Get-Item -LiteralPath $path
