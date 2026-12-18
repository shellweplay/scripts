#requires -Version 7.0
<#
.SYNOPSIS
Review exposed app role definitions on approved Entra application registrations.
.DESCRIPTION
Reads appRoles from Graph v1.0 for 1-250 approved application object IDs.
Counts total, enabled and disabled role definitions, plus roles that allow
User (users/groups) or Application (application service principals).
A role may allow both; audience counts overlap. No role IDs, values,
descriptions, assignments, grants or credential data exported.
Defined roles are not proof of assignment, consent, access or usage.
No sign-in, consent or Graph writes. SDK handles transient retries;
a failed read aborts without writing a partial report.
.PARAMETER TenantId
Intended tenant GUID; matching Global, delegated, Process-scoped context required.
.PARAMETER ObjectId
1-250 approved application object GUIDs; duplicates ignored.
.PARAMETER CsvDirectory
Existing protected filesystem directory; default current directory. No overwrite.
.EXAMPLE
# Fictional mylab.dev tenant and application IDs; replace locally.
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'Application.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraAppExposedRoleReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
.NOTES
Version 1.0.0 (2026-12-18), initial release. Lab validation pending.
PowerShell 7, Microsoft.Graph.Authentication, approved delegated Application.Read.All
and sufficient object visibility. Use a dedicated session; protect CSVs.
ObjectId, ApplicationClientId, AppName, ObjectType identify the selected app.
RoleCount, EnabledRoleCount, DisabledRoleCount, UserAllowedRoleCount,
ApplicationAllowedRoleCount: definition counts, blank when unknown.
RoleCollectionStatus: Present, Empty, Unavailable or Malformed.
ReportAsOfUtc: frozen UTC timestamp. Formula-like text escaped.
Timestamped UTF-8 CSV never overwrites. No tenant enumeration.
.LINK
https://learn.microsoft.com/en-us/graph/api/application-get?view=graph-rest-1.0
.LINK
https://learn.microsoft.com/en-us/graph/api/resources/approle?view=graph-rest-1.0
.LINK
https://learn.microsoft.com/en-us/graph/permissions-reference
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

$requiredScope = 'Application.Read.All'
$context = Get-SwpVerifiedContext $TenantId $requiredScope
$account = [string](Get-SwpField $context 'Account')
$clientId = [string](Get-SwpField $context 'ClientId')
$asOf = [DateTimeOffset]::UtcNow
$seen = [System.Collections.Generic.HashSet[guid]]::new()
$rows = [System.Collections.Generic.List[object]]::new()
foreach ($id in $ObjectId) {
    # One GET for each unique approved ID; no tenant enumeration or pagination.
    if (-not $seen.Add($id)) { continue }
    Write-Progress -Activity 'Entra exposed app role review' -Status "Read $($rows.Count) of $($ObjectId.Count) submitted entries"
    $verified = Get-SwpVerifiedContext $TenantId $requiredScope
    if ([string](Get-SwpField $verified 'Account') -ine $account -or
        [string](Get-SwpField $verified 'ClientId') -ine $clientId) {
        throw 'The Graph account or client changed. No partial report was written.'
    }
    $uri = 'https://graph.microsoft.com/v1.0/applications/{0}?$select=id,appId,displayName,appRoles' -f $id.ToString()
    try {
        $record = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    }
    catch {
        throw "Graph could not read selected object $id. Verify the approved roster and access, and retry later if throttled. No partial report was written. Graph error: $($_.Exception.Message)"
    }
    if ([string](Get-SwpField $record 'id') -ine $id.ToString()) {
        throw "Graph did not return the expected ID for object $id. No partial report was written."
    }

    $data = [ordered]@{ ObjectId = $id.ToString() }
    $client = [guid]::Empty
    $rawClient = Get-SwpField $record 'appId'
    $data['ApplicationClientId'] = if ($rawClient -is [string] -and [guid]::TryParse($rawClient, [ref]$client) -and $client -ne [guid]::Empty) { $client.ToString() } else { '' }
    $name = Get-SwpField $record 'displayName'
    $data['AppName'] = if ($name -is [string]) { $name } else { '' }
    $type = Get-SwpField $record '@odata.type'
    $data['ObjectType'] = if ($type -is [string]) { $type } else { '' }
    # Count only fully interpretable definitions. Empty and missing are distinct.
    $roles = Get-SwpField $record 'appRoles'
    $countFields = @('RoleCount','EnabledRoleCount','DisabledRoleCount','UserAllowedRoleCount','ApplicationAllowedRoleCount')
    foreach ($field in $countFields) { $data[$field] = '' }
    $data['RoleCollectionStatus'] = 'Unavailable'
    if ($null -ne $roles) {
        $data['RoleCollectionStatus'] = 'Malformed'
        if ($roles -is [System.Collections.IList]) {
            $valid = $true
            $enabled = 0L; $disabled = 0L; $users = 0L; $apps = 0L
            $roleIds = [System.Collections.Generic.HashSet[guid]]::new()
            foreach ($role in $roles) {
                $roleId = [guid]::Empty
                $rawId = Get-SwpField $role 'id'
                $state = Get-SwpField $role 'isEnabled'
                $allowed = Get-SwpField $role 'allowedMemberTypes'
                if ($rawId -isnot [string] -or -not [guid]::TryParse($rawId, [ref]$roleId) -or
                    $roleId -eq [guid]::Empty -or -not $roleIds.Add($roleId) -or
                    $state -isnot [bool] -or $allowed -isnot [System.Collections.IList] -or
                    $allowed.Count -lt 1 -or $allowed.Count -gt 2) { $valid = $false; break }
                $kinds = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                foreach ($kind in $allowed) {
                    if ($kind -isnot [string] -or $kind -cnotin @('User','Application') -or -not $kinds.Add($kind)) {
                        $valid = $false; break
                    }
                }
                if (-not $valid) { break }
                if ($state) { $enabled++ } else { $disabled++ }
                if ($kinds.Contains('User')) { $users++ }
                if ($kinds.Contains('Application')) { $apps++ }
            }
            if ($valid) {
                $data['RoleCount'] = $roles.Count
                $data['EnabledRoleCount'] = $enabled
                $data['DisabledRoleCount'] = $disabled
                $data['UserAllowedRoleCount'] = $users
                $data['ApplicationAllowedRoleCount'] = $apps
                $data['RoleCollectionStatus'] = if ($roles.Count -eq 0) { 'Empty' } else { 'Present' }
            }
        }
    }
    $data['ReportAsOfUtc'] = $asOf.ToString('o')
    foreach ($key in @($data.Keys)) { $data[$key] = Protect-SwpCsvCell $data[$key] }
    $rows.Add([pscustomobject]$data)
}
Write-Progress -Activity 'Entra exposed app role review' -Completed

$stamp = $asOf.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$csvPath = Join-Path $directory.FullName "Entra_AppExposedRoleReview-${stamp}.csv"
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
Write-Host "Applications: $($rows.Count); report: $csvPath"
[pscustomobject]@{ Rows = $rows.Count; CsvPath = $csvPath }
