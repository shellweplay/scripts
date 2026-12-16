#requires -Version 7.0
<#
.SYNOPSIS
Review the configured Entra userType classification for an approved user roster.
.DESCRIPTION
Reads id and userType from Graph v1.0 for approved user object GUIDs.
One GET per unique ID; no tenant enumeration, credentials, memberships or sign-ins.
Member or Guest is a directory classification, not proof of employment, external
identity origin, invitation acceptance, or effective access. SDK transient retries
apply; failed reads abort rather than exporting a partial roster.
.PARAMETER TenantId
Intended tenant GUID; matching Global, delegated, Process-scoped context required.
.PARAMETER ObjectId
1-250 approved user object GUIDs; duplicates ignored.
.PARAMETER CsvDirectory
Existing protected filesystem directory; default current directory. No overwrite.
.EXAMPLE
# Fictional mylab.dev tenant and user IDs; replace locally.
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'User.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraUserTypeReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
.NOTES
Version 1.0.0 (2026-12-06), initial release. Lab validation pending.
PowerShell 7, Microsoft.Graph.Authentication, approved delegated User.Read.All
and sufficient visibility. User.ReadBasic.All does not include userType.
Use a dedicated session; protect local CSVs. No sign-in or consent by report.
CSV: ObjectId (user GUID), UserTypeReview (Member, Guest, MissingOrNotVisible,
Unexpected or Invalid), ReportAsOfUtc (frozen UTC run timestamp).
No raw unexpected values or personal profile fields exported. No directory writes.
References: https://learn.microsoft.com/en-us/graph/api/user-get?view=graph-rest-1.0
https://learn.microsoft.com/en-us/graph/api/resources/users?view=graph-rest-1.0
https://learn.microsoft.com/en-us/graph/api/resources/user?view=graph-rest-1.0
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
    Write-Progress -Activity 'Entra user type review' -Status "Read $($rows.Count) of $($ObjectId.Count) submitted entries"
    $verified = Get-SwpVerifiedContext $TenantId $requiredScope
    if ([string](Get-SwpField $verified 'Account') -ine $account -or
        [string](Get-SwpField $verified 'ClientId') -ine $clientId) {
        throw 'The Graph account or client changed. No partial report was written.'
    }
    $uri = 'https://graph.microsoft.com/v1.0/users/{0}?$select=id,userType' -f $id.ToString()
    try {
        $record = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    }
    catch {
        throw "Graph could not read selected object $id. Verify the approved roster and access, and retry later if throttled. No partial report was written. Graph error: $($_.Exception.Message)"
    }
    if ([string](Get-SwpField $record 'id') -ine $id.ToString()) {
        throw "Graph did not return the expected ID for object $id. No partial report was written."
    }

    $rawType = Get-SwpField $record 'userType'
    $classification = if ($null -eq $rawType) { 'MissingOrNotVisible' }
        elseif ($rawType -isnot [string]) { 'Invalid' }
        elseif ([string]::IsNullOrWhiteSpace($rawType)) { 'MissingOrNotVisible' }
        elseif ($rawType -ceq 'Member') { 'Member' }
        elseif ($rawType -ceq 'Guest') { 'Guest' }
        else { 'Unexpected' }
    $rows.Add([pscustomobject][ordered]@{
        ObjectId = $id.ToString()
        UserTypeReview = $classification
        ReportAsOfUtc = $asOf.ToString('o')
    })
}
Write-Progress -Activity 'Entra user type review' -Completed

$stamp = $asOf.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$csvPath = Join-Path $directory.FullName "Entra_UserTypeReview-${stamp}.csv"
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
