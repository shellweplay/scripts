#requires -Version 7.0
<#
.SYNOPSIS
Review recorded Entra account creation timestamps for an approved user roster.
.DESCRIPTION
Read only id and createdDateTime for 1-250 approved user object GUIDs. One GET per
unique ID. Report the current account's recorded Entra creation time and completed
elapsed days. For synchronized users, this is initial Entra creation, not on-prem
creation. Some older users have null timestamps. It is not hire date, invitation
email date, sign-in activity, or proof of continuous access. No deleted users,
tenant-wide discovery, Graph writes, sign-in or consent. The SDK handles transient
retries; a failed read aborts the entire export rather than leaving partial data.
.PARAMETER TenantId
Intended tenant GUID; requires matching Global, delegated, Process-scoped context.
.PARAMETER ObjectId
1-250 approved user object GUIDs. Duplicates ignored.
.PARAMETER CsvDirectory
Existing protected filesystem directory; default current directory. No overwrite.
.EXAMPLE
# Fictional mylab.dev tenant and user IDs; replace with approved values.
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'User.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraUserCreationTimestampReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
.NOTES
Version 1.0.0 (2026-12-03), initial release. Lab validation pending.
PowerShell 7, Microsoft.Graph.Authentication, approved delegated User.Read.All
and sufficient directory visibility. User.ReadBasic.All omits createdDateTime.
ObjectId: approved user GUID. CreatedDateTimeUtc: normalized returned timestamp
or blank. AccountAgeDays: completed elapsed days, blank if unavailable or future.
TimestampStatus: Reported, MissingOrNotVisible, Invalid, or Future.
ReportAsOfUtc: frozen UTC timestamp. Protect the dated local UTF-8 CSV.
References: https://learn.microsoft.com/en-us/graph/api/user-get?view=graph-rest-1.0
https://learn.microsoft.com/en-us/graph/api/resources/user?view=graph-rest-1.0
https://learn.microsoft.com/en-us/graph/permissions-reference
https://learn.microsoft.com/en-us/graph/throttling
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][guid]$TenantId,
    [Parameter(Mandatory)][ValidateCount(1,250)][guid[]]$ObjectId,
    [ValidateNotNullOrEmpty()][string]$CsvDirectory = '.'
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function Get-SwpField {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [System.Collections.IDictionary]) { return ,($Object[$Name]) }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -ne $property) { return ,($property.Value) }
    return $null
}

function Get-SwpVerifiedContext {
    param([guid]$ExpectedTenant, [string]$Scope)
    $current = Get-MgContext
    if ($null -eq $current -or [string](Get-SwpField $current 'TenantId') -ine $ExpectedTenant.ToString() -or
        (Get-SwpField $current 'AuthType') -ine 'Delegated' -or
        (Get-SwpField $current 'ContextScope') -ine 'Process' -or
        (Get-SwpField $current 'Environment') -ine 'Global' -or
        [string]::IsNullOrWhiteSpace([string](Get-SwpField $current 'Account'))) {
        throw 'Connect to the supplied tenant in a delegated, Global, Process-scoped Graph session first. No query was made with the unverified context.'
    }
    if ($Scope -notin (Get-SwpField $current 'Scopes')) {
        throw "The current context lacks the required delegated scope: $Scope. This report never grants or requests it."
    }
    return $current
}

if ($TenantId -eq [guid]::Empty -or [guid]::Empty -in $ObjectId) {
    throw 'Tenant and object identifiers must be nonzero GUIDs.'
}
$directory = Get-Item -LiteralPath $CsvDirectory -ErrorAction Stop
if ($directory.PSProvider.Name -ne 'FileSystem' -or -not $directory.PSIsContainer) {
    throw 'CsvDirectory must be an existing filesystem directory.'
}
if (-not (Get-Command Get-MgContext -ErrorAction SilentlyContinue) -or
    -not (Get-Command Invoke-MgGraphRequest -ErrorAction SilentlyContinue)) {
    throw 'Microsoft.Graph.Authentication is required; review and install it separately. This report installs nothing.'
}

$requiredScope = 'User.Read.All'
$context = Get-SwpVerifiedContext $TenantId $requiredScope
$account = [string](Get-SwpField $context 'Account')
$clientId = [string](Get-SwpField $context 'ClientId')
$asOf = [DateTimeOffset]::UtcNow
$seen = [System.Collections.Generic.HashSet[guid]]::new()
$rows = [System.Collections.Generic.List[object]]::new()
foreach ($id in $ObjectId) {
    # One GET for each unique approved ID; no tenant enumeration or pagination.
    if (-not $seen.Add($id)) { continue }
    Write-Progress -Activity 'Entra user creation timestamp review' -Status "Read $($rows.Count) of $($ObjectId.Count) submitted entries"
    $verified = Get-SwpVerifiedContext $TenantId $requiredScope
    if ([string](Get-SwpField $verified 'Account') -ine $account -or
        [string](Get-SwpField $verified 'ClientId') -ine $clientId) {
        throw 'The Graph account or client changed. No partial report was written.'
    }
    $uri = 'https://graph.microsoft.com/v1.0/users/{0}?$select=id,createdDateTime' -f $id.ToString()
    try {
        $record = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    }
    catch {
        throw "Graph could not read selected object $id. Verify the approved roster and access, and retry later if throttled. No partial report was written. Graph error: $($_.Exception.Message)"
    }
    if ([string](Get-SwpField $record 'id') -ine $id.ToString()) {
        throw "Graph did not return the expected ID for object $id. No partial report was written."
    }

    # The SDK can return ISO text or typed dates. Reject strings without a
    # time-zone suffix instead of guessing local time.
    $raw = Get-SwpField $record 'createdDateTime'
    $parsed = [DateTimeOffset]::MinValue
    $valid = $false
    $status = 'Invalid'
    if ($null -eq $raw -or ($raw -is [string] -and [string]::IsNullOrWhiteSpace($raw))) {
        $status = 'MissingOrNotVisible'
    }
    elseif ($raw -is [DateTimeOffset]) {
        $parsed = $raw.ToUniversalTime()
        $valid = $true
    }
    elseif ($raw -is [DateTime] -and $raw.Kind -ne [DateTimeKind]::Unspecified) {
        $parsed = [DateTimeOffset]::new($raw).ToUniversalTime()
        $valid = $true
    }
    elseif ($raw -is [string] -and $raw -match '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,7})?(?:Z|[+-]\d{2}:\d{2})$') {
        $valid = [DateTimeOffset]::TryParse($raw, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)
        if ($valid) { $parsed = $parsed.ToUniversalTime() }
    }
    $createdUtc = ''
    $age = $null
    if ($valid) {
        $createdUtc = $parsed.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
        if ($parsed -gt $asOf) { $status = 'Future' }
        else {
            $status = 'Reported'
            $age = [long][Math]::Floor(($asOf - $parsed).TotalDays)
        }
    }
    $data = [ordered]@{
        ObjectId = $id.ToString()
        CreatedDateTimeUtc = $createdUtc
        AccountAgeDays = $age
        TimestampStatus = $status
        ReportAsOfUtc = $asOf.ToString('o')
    }
    $rows.Add([pscustomobject]$data)
}
Write-Progress -Activity 'Entra user creation timestamp review' -Completed

$stamp = $asOf.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$csvPath = Join-Path $directory.FullName "Entra_UserCreationTimestampReview-${stamp}.csv"
$stream = $null
$writer = $null
$created = $false
try {
    # CreateNew atomically refuses an existing filename, even with concurrent runs.
    $stream = [IO.File]::Open($csvPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    $created = $true
    $writer = [IO.StreamWriter]::new($stream, [Text.UTF8Encoding]::new($false))
    foreach ($line in ($rows.ToArray() | ConvertTo-Csv -NoTypeInformation)) { $writer.WriteLine($line) }
    $writer.Dispose()
}
catch {
    try {
        if ($null -ne $writer) { $writer.Dispose() }
    }
    finally {
        if ($null -ne $stream) { $stream.Dispose() }
        if ($created) { [IO.File]::Delete($csvPath) }
    }
    throw
}
finally {
    if ($null -ne $stream) { $stream.Dispose() }
}
Write-Host "Users: $($rows.Count); report: $csvPath"
[pscustomobject]@{ Rows = $rows.Count; CsvPath = $csvPath }
