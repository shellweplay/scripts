#requires -Version 7.0
<#
.SYNOPSIS
    Review visible on-premises provisioning error metadata for selected Entra users.
.DESCRIPTION
    Read the selected users' onPremisesProvisioningErrors collection through Graph v1.0.
    Count reported entries and known UPN or proxy-address PropertyConflict cases.
    Other or unknown entries are counted separately; never export the conflicting
    property value, error text, UPN or proxy address. An empty collection only
    describes what Graph returned; it does not prove successful synchronization
    or rule out other provisioning problems. No directory writes or enumeration.
.PARAMETER TenantId
    Intended tenant GUID; matching Global delegated Process-scoped context required.
.PARAMETER ObjectId
    1-250 explicitly approved user object GUIDs, deduplicated.
.PARAMETER CsvDirectory
    Existing protected local filesystem directory, default current directory.
.EXAMPLE
    # Fictional mylab.dev IDs; replace locally and create ./Reports.
    Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'User.Read.All' -ContextScope Process -Environment Global
    ./Export-SwpEntraUserProvisioningErrorReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
.NOTES
    Version 1.0.0 (2026-12-21). Initial release; Lab validation pending.
    PowerShell 7, Microsoft.Graph.Authentication, approved delegated User.Read.All
    and adequate user visibility. No authentication or consent by this script.
    ObjectId: approved user GUID. ErrorCollectionStatus: Present, Empty,
    Unavailable or Malformed. ReturnedErrorCount, UpnConflictCount,
    ProxyAddressConflictCount, OtherOrUnknownCount: blank for unavailable or
    malformed collections; the last three sum to the returned count.
    ReportAsOfUtc: frozen UTC observation. SDK transient retries apply; any
    failed GET aborts before export. Timestamped UTF-8 CSV refuses overwrite.
.LINK
    https://learn.microsoft.com/en-us/graph/api/user-get?view=graph-rest-1.0
.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/user?view=graph-rest-1.0
.LINK
    https://learn.microsoft.com/en-us/graph/api/resources/onpremisesprovisioningerror?view=graph-rest-1.0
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
    Write-Progress -Activity 'Entra provisioning error review' -Status "Read $($rows.Count) of $($ObjectId.Count) submitted entries"
    $verified = Get-SwpVerifiedContext $TenantId $requiredScope
    if ([string](Get-SwpField $verified 'Account') -ine $account -or
        [string](Get-SwpField $verified 'ClientId') -ine $clientId) {
        throw 'The Graph account or client changed. No partial report was written.'
    }
    $uri = 'https://graph.microsoft.com/v1.0/users/{0}?$select=id,onPremisesProvisioningErrors' -f $id.ToString()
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
    # Inspect metadata only; the Graph complex property may include sensitive values.
    $errors = Get-SwpField $record 'onPremisesProvisioningErrors'
    $status = 'Unavailable'
    $total = $null; $upn = $null; $proxy = $null; $other = $null
    if ($null -ne $errors) {
        if ($errors -isnot [System.Collections.IList]) { $status = 'Malformed' }
        else {
            $total = $errors.Count; $upn = 0; $proxy = 0; $other = 0
            $status = if ($total -eq 0) { 'Empty' } else { 'Present' }
            foreach ($item in $errors) {
                $category = Get-SwpField $item 'category'
                $field = Get-SwpField $item 'propertyCausingError'
                if ($category -is [string] -and $field -is [string] -and $category -ieq 'PropertyConflict' -and $field -ieq 'UserPrincipalName') { $upn++ }
                elseif ($category -is [string] -and $field -is [string] -and $category -ieq 'PropertyConflict' -and $field -ieq 'ProxyAddress') { $proxy++ }
                else { $other++ }
            }
        }
    }
    $data['ErrorCollectionStatus'] = $status
    $data['ReturnedErrorCount'] = $total
    $data['UpnConflictCount'] = $upn
    $data['ProxyAddressConflictCount'] = $proxy
    $data['OtherOrUnknownCount'] = $other
    $data['ReportAsOfUtc'] = $asOf.ToString('o')
    foreach ($key in @($data.Keys)) { $data[$key] = Protect-SwpCsvCell $data[$key] }
    $rows.Add([pscustomobject]$data)
}
Write-Progress -Activity 'Entra provisioning error review' -Completed

$stamp = $asOf.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$csvPath = Join-Path $directory.FullName "Entra_UserProvisioningErrorReview-${stamp}.csv"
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
