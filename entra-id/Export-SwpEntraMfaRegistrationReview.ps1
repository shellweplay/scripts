#requires -Version 7.0
<#
.SYNOPSIS
    Review reported MFA registration and capability for selected Entra users.
.DESCRIPTION
    Reads one Graph v1.0 userRegistrationDetails report object per approved
    user ID. Distinguishes registered from policy-allowed capable status.
    Only explicit Boolean values are classified; missing or malformed values
    remain Unknown. Does not export user names, registered methods, or secrets.
    Report data can be delayed and disabled users may not be represented.
    Registration/capability does not prove MFA enforcement or actual MFA use.
.PARAMETER TenantId
    Intended tenant GUID; matching Global delegated Process context required.
.PARAMETER ObjectId
    1-250 explicitly approved user GUIDs; duplicates ignored.
.PARAMETER CsvDirectory
    Existing protected local filesystem directory, default current directory.
.EXAMPLE
    # Fictional mylab.dev IDs; replace locally and create ./Reports.
    Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'AuditLog.Read.All' -ContextScope Process -Environment Global
    ./Export-SwpEntraMfaRegistrationReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
.NOTES
    Version 1.0.0 (2026-12-22). Initial release; Lab validation pending.
    PowerShell 7, Microsoft.Graph.Authentication, delegated AuditLog.Read.All,
    an approved supported role such as Reports Reader, Entra ID P1/P2 for
    Authentication Methods Activity, and sufficient visibility. No role activation,
    consent or authentication by this script. No sign-in or audit event collection.
    CSV: ObjectId (approved user GUID), MfaRegistrationStatus (Registered,
    NotRegistered, Unknown), MfaCapabilityStatus (Capable, NotCapable, Unknown),
    ReportAsOfUtc (report observation, not the source's update timestamp).
    The GET-by-ID endpoint does not support OData query parameters. It can
    return other registration metadata; only the two Boolean fields are used.
    SDK transient retries apply; failed GET aborts, including missing reports.
    Timestamped UTF-8 CSV refuses overwrite.
.LINK
    https://learn.microsoft.com/en-us/graph/api/userregistrationdetails-get?view=graph-rest-1.0
.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/userregistrationdetails?view=graph-rest-1.0
.LINK
    https://learn.microsoft.com/en-us/entra/identity/authentication/howto-authentication-methods-activity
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

function Protect-SwpCsvCell {
    param($Value)
    # Neutralize formula-like text without coercing real numeric report values.
    if ($Value -is [string] -and $Value -match '^[\s\p{Cc}\p{Cf}]*[=+@-]') { return "'" + $Value }
    return $Value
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

$requiredScope = 'AuditLog.Read.All'
$context = Get-SwpVerifiedContext $TenantId $requiredScope
$account = [string](Get-SwpField $context 'Account')
$clientId = [string](Get-SwpField $context 'ClientId')
$asOf = [DateTimeOffset]::UtcNow
$seen = [System.Collections.Generic.HashSet[guid]]::new()
$rows = [System.Collections.Generic.List[object]]::new()
foreach ($id in $ObjectId) {
    # One GET for each unique approved ID; no tenant enumeration or pagination.
    if (-not $seen.Add($id)) { continue }
    Write-Progress -Activity 'Entra MFA registration review' -Status "Read $($rows.Count) of $($ObjectId.Count) submitted entries"
    $verified = Get-SwpVerifiedContext $TenantId $requiredScope
    if ([string](Get-SwpField $verified 'Account') -ine $account -or
        [string](Get-SwpField $verified 'ClientId') -ine $clientId) {
        throw 'The Graph account or client changed. No partial report was written.'
    }
    $uri = 'https://graph.microsoft.com/v1.0/reports/authenticationMethods/userRegistrationDetails/{0}' -f $id.ToString()
    try {
        $record = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    }
    catch {
        throw "Graph could not read selected object $id. Verify the approved roster and access, and retry later if throttled. No partial report was written."
    }
    if ([string](Get-SwpField $record 'id') -ine $id.ToString()) {
        throw "Graph did not return the expected ID for object $id. No partial report was written."
    }

    $data = [ordered]@{ ObjectId = $id.ToString() }
    # Explicit Boolean values only; do not coerce strings or missing values.
    $registered = Get-SwpField $record 'isMfaRegistered'
    $capable = Get-SwpField $record 'isMfaCapable'
    $data['MfaRegistrationStatus'] = if ($registered -isnot [bool]) { 'Unknown' }
        elseif ($registered) { 'Registered' } else { 'NotRegistered' }
    $data['MfaCapabilityStatus'] = if ($capable -isnot [bool]) { 'Unknown' }
        elseif ($capable) { 'Capable' } else { 'NotCapable' }
    $data['ReportAsOfUtc'] = $asOf.ToString('o')
    foreach ($key in @($data.Keys)) { $data[$key] = Protect-SwpCsvCell $data[$key] }
    $rows.Add([pscustomobject]$data)
}
Write-Progress -Activity 'Entra MFA registration review' -Completed

$stamp = $asOf.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$csvPath = Join-Path $directory.FullName "Entra_MfaRegistrationReview-${stamp}.csv"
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
Write-Host ('Reviewed {0} unique users; saved: {1}' -f $rows.Count, $csvPath)
[pscustomobject]@{ Rows = $rows.Count; CsvPath = $csvPath }
