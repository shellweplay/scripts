#requires -Version 7.0
[CmdletBinding()]
param([string]$SourceDirectory = (Join-Path $PSScriptRoot '../entra-id'))
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$tenant = [guid]'11111111-1111-4111-8111-111111111111'
$id = [guid]'22222222-2222-4222-8222-222222222222'
$id2 = [guid]'33333333-3333-4333-8333-333333333333'
$out = Join-Path ([IO.Path]::GetTempPath()) ("swp-entra-mock-" + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $out)
$global:SwpBatchTestContext = [ordered]@{
    TenantId = $tenant.ToString(); AuthType = 'Delegated'; ContextScope = 'Process'; Environment = 'Global'
    Scopes = @('User.Read.All', 'User.ReadBasic.All', 'GroupMember.Read.All', 'Group.Read.All', 'Application.Read.All'); Account = 'mock@example.invalid'; ClientId = $tenant.ToString()
}
$global:SwpBatchTestRequests = [System.Collections.Generic.List[string]]::new()
$global:SwpBatchTestFixture = @{}
$global:SwpBatchTestFailId = ''
$global:SwpBatchTestWrongId = ''
function Get-MgContext { return $global:SwpBatchTestContext }
function Invoke-MgGraphRequest {
    [CmdletBinding()]param([string]$Method, [string]$Uri, [string]$OutputType)
    if ($Method -cne 'GET' -or $OutputType -cne 'PSObject') { throw 'Unexpected Graph request from mock.' }
    if ($Uri -cmatch '^https://graph\.microsoft\.com/v1\.0/reports/authenticationMethods/userRegistrationDetails/([0-9a-f-]{36})\z') {
        $requestId = $Matches[1]
        $selected = @('isMfaRegistered','isMfaCapable','userPrincipalName','methodsRegistered')
    }
    elseif ($Uri -cmatch '^https://graph\.microsoft\.com/v1\.0/(users|groups|applications|servicePrincipals)/([0-9a-f-]{36})\?\$select=([a-zA-Z,]+)\z') {
        $requestId = $Matches[2]
        $selected = $Matches[3].Split(',')
    }
    else { throw 'Unexpected Graph request from mock.' }
    $global:SwpBatchTestRequests.Add($Uri)
    if ($requestId -eq $global:SwpBatchTestFailId) { throw 'Simulated provider failure' }
    $response = [ordered]@{ id = $requestId }
    if ($global:SwpBatchTestWrongId) { $response['id'] = $global:SwpBatchTestWrongId }
    foreach ($key in $global:SwpBatchTestFixture.Keys) {
        if ($key -cne '@odata.type' -and $key -cnotin $selected) { throw "Missing Graph property in request: $key" }
        $response[$key] = $global:SwpBatchTestFixture[$key]
    }
    return [pscustomobject]$response
}
function Assert-SwpEqual {
    param($Actual, $Expected, [string]$Why)
    if ([string]$Actual -cne [string]$Expected) { throw "$Why expected <$Expected>, got <$Actual>." }
}
function Invoke-SwpCase {
    param([string]$Report, [string]$Resource, [hashtable]$Fields, [hashtable]$Expected, [guid[]]$Ids = @($id, $id))
    $global:SwpBatchTestFixture = $Fields
    $global:SwpBatchTestRequests.Clear()
    $path = Join-Path $SourceDirectory "Export-SwpEntra$Report.ps1"
    $summary = & $path -TenantId $tenant -ObjectId $Ids -CsvDirectory $out
    $rows = @(Import-Csv -LiteralPath $summary.CsvPath)
    Assert-SwpEqual $rows.Count 1 "$Report cases"
    Assert-SwpEqual $summary.Rows 1 "$Report summary"
    Assert-SwpEqual $global:SwpBatchTestRequests.Count 1 "$Report should deduplicate identical input IDs"
    if (-not $global:SwpBatchTestRequests[0].Contains("/v1.0/$Resource/")) { throw "Wrong resource in $Report" }
    Assert-SwpEqual $rows[0].ObjectId $id.ToString() "$Report object ID"
    if ($Report -eq 'AppCertificateCryptoReview') { Write-Host ("Synthetic certificate evidence: {0}; key type: {1}; class: {2}; OID: {3}" -f $rows[0].EvidenceStatus, $rows[0].KeyType, $rows[0].CryptoClass, $rows[0].PublicKeyOid) }
    foreach ($key in $Expected.Keys) { Assert-SwpEqual ($rows[0].$key) $Expected[$key] "$Report / $key" }
    if ($Report -eq 'UserCreationTimestampReview' -and $rows[0].TimestampStatus -eq 'Reported') {
        $age = [long][Math]::Floor(([DateTimeOffset]$rows[0].ReportAsOfUtc - [DateTimeOffset]$rows[0].CreatedDateTimeUtc).TotalDays)
        Assert-SwpEqual $rows[0].AccountAgeDays $age 'Creation age from frozen report timestamp'
    }
    if ($rows[0].ReportAsOfUtc -notmatch '\+00:00$') { throw 'Expected UTC report timestamp.' }
    if ($Report -eq 'HybridLinkCoverage' -and (Get-Content -LiteralPath $summary.CsvPath -Raw) -match 'fictional-anchor') { throw 'Anchor leaked.' }
    if ($Report -eq 'EmployeeIdCoverage' -and (Get-Content -LiteralPath $summary.CsvPath -Raw) -match 'PRIVATE_FIXTURE') { throw 'Employee ID leaked into CSV.' }
    Remove-Item -LiteralPath $summary.CsvPath
}
function Assert-SwpRejected {
    param([scriptblock]$Operation, [string]$ErrorPattern, [int]$ExpectedCalls)
    $global:SwpBatchTestRequests.Clear()
    try { & $Operation; throw 'Operation was not rejected.' }
    catch {
        if ($_.Exception.Message -notlike $ErrorPattern) { throw }
    }
    Assert-SwpEqual $global:SwpBatchTestRequests.Count $ExpectedCalls 'Failure path Graph call count'
    Assert-SwpEqual @(Get-ChildItem -LiteralPath $out).Count 0 'Failure path must not leave a CSV'
}
try {
    $scripts = @(Get-ChildItem -LiteralPath $SourceDirectory -Filter 'Export-SwpEntra*.ps1' | Where-Object Name -notin @(
        'Export-SwpEntraRecentAppRegistrations.ps1', 'Export-SwpEntraPendingGuestInvitations.ps1'))
    # Require every previously published report and this pair's new report by name.
    # Parse all discovered scripts below so later additions do not require a fragile fixed count.
    $requiredScripts = @(
        'Export-SwpEntraAppAssignmentRequirement.ps1',
        'Export-SwpEntraAppAudienceReview.ps1',
        'Export-SwpEntraAppCertificateCryptoReview.ps1',
        'Export-SwpEntraAppCredentialExpiry.ps1',
        'Export-SwpEntraAppFallbackClientReview.ps1',
        'Export-SwpEntraAppExposedRoleReview.ps1',
        'Export-SwpEntraAppIdentifierUriCoverage.ps1',
        'Export-SwpEntraAppRedirectUriCoverage.ps1',
        'Export-SwpEntraAppRequestedPermissionReview.ps1',
        'Export-SwpEntraDynamicGroupState.ps1',
        'Export-SwpEntraEmployeeIdCoverage.ps1',
        'Export-SwpEntraGroupDocumentationGaps.ps1',
        'Export-SwpEntraGroupExpirationReview.ps1',
        'Export-SwpEntraGroupMailReadiness.ps1',
        'Export-SwpEntraHybridLinkCoverage.ps1',
        'Export-SwpEntraHybridSyncFreshness.ps1',
        'Export-SwpEntraLicenseAssignmentPresence.ps1',
        'Export-SwpEntraOrganizationProfileGaps.ps1',
        'Export-SwpEntraPasswordTimestampReview.ps1',
        'Export-SwpEntraPreferredLanguageReadiness.ps1',
        'Export-SwpEntraPrimaryMailReview.ps1',
        'Export-SwpEntraRosterAccountState.ps1',
        'Export-SwpEntraServicePrincipalAccountState.ps1',
        'Export-SwpEntraServicePrincipalSsoModeReview.ps1',
        'Export-SwpEntraServicePrincipalRegistrationTenantReview.ps1',
        'Export-SwpEntraUsageLocationReadiness.ps1',
        'Export-SwpEntraUserCreationTimestampReview.ps1',
        'Export-SwpEntraUserTypeReview.ps1',
        'Export-SwpEntraMfaRegistrationReview.ps1',
        'Export-SwpEntraGroupRoleAssignableReview.ps1'
    )
    foreach ($required in $requiredScripts) {
        if ($required -notin $scripts.Name) { throw "Required standalone report missing: $required" }
    }
    Assert-SwpEqual @($scripts.Name | Sort-Object -Unique).Count $scripts.Count 'Unique standalone report filenames'
    foreach ($file in $scripts) {
        $tokens = $null; $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
        if ($errors.Count -gt 0) { throw "PowerShell parser error: $($file.Name) / $($errors[0])" }
    }

    Invoke-SwpCase EmployeeIdCoverage users @{ employeeId = '=PRIVATE_FIXTURE' } @{ EmployeeIdReview = 'Present' }
    Invoke-SwpCase EmployeeIdCoverage users @{ employeeId = ' ' } @{ EmployeeIdReview = 'Missing or unreturned' }
    Invoke-SwpCase EmployeeIdCoverage users @{} @{ EmployeeIdReview = 'Missing or unreturned' }
    Invoke-SwpCase EmployeeIdCoverage users @{ employeeId = 123 } @{ EmployeeIdReview = 'Unexpected type' }
    Invoke-SwpCase RosterAccountState users @{ accountEnabled = $false; userType = 'Member' } @{ AccountState = 'Disabled'; UserType = 'Member' }
    Invoke-SwpCase RosterAccountState users @{ accountEnabled = 'false'; userType = 'Other' } @{ AccountState = 'Unknown'; UserType = 'Unknown' }
    Invoke-SwpCase OrganizationProfileGaps users @{ department = 'Sales'; jobTitle = '  ' } @{
        MissingFields = 'jobTitle;officeLocation'; MissingCount = 2 }
    Invoke-SwpCase PrimaryMailReview users @{ mail = 'alternate@example.invalid'; userPrincipalName = 'signin@example.invalid' } @{
        MailReview = 'Different values' }
    Invoke-SwpCase UsageLocationReadiness users @{ usageLocation = 'us' } @{ UsageLocation = 'US'; UsageLocationReview = 'Two-letter format' }
    Invoke-SwpCase UsageLocationReadiness users @{ usageLocation = 'USA' } @{ UsageLocation = ''; UsageLocationReview = 'Unexpected format' }
    Invoke-SwpCase LicenseAssignmentPresence users @{ assignedLicenses = @(@{ skuId = $id2.ToString() }, @{ skuId = $id2.ToString() }) } @{
        AssignedSkuCount = '1'; LicenseReview = 'Assigned' }
    Invoke-SwpCase LicenseAssignmentPresence users @{ assignedLicenses = @() } @{ AssignedSkuCount = '0'; LicenseReview = 'None returned' }
    Invoke-SwpCase LicenseAssignmentPresence users @{ assignedLicenses = @(@{ skuId = 'invalid' }) } @{
        AssignedSkuCount = ''; LicenseReview = 'Unknown' }
    Invoke-SwpCase HybridSyncFreshness users @{ onPremisesSyncEnabled = $true; onPremisesLastSyncDateTime = '2020-01-01T02:00:00+02:00' } @{
        SyncState = 'Currently synced'; LastSyncUtc = '2020-01-01T00:00:00.0000000+00:00'; SyncReview = 'Review age' }
    Invoke-SwpCase HybridSyncFreshness users @{ onPremisesSyncEnabled = $true; onPremisesLastSyncDateTime = 'not-a-date' } @{
        LastSyncUtc = ''; ElapsedDays = ''; SyncReview = 'Timestamp unavailable' }
    Invoke-SwpCase HybridLinkCoverage users @{ onPremisesSyncEnabled = $true; onPremisesImmutableId = 'fictional-anchor' } @{
        SyncState = 'Currently synced'; ImmutableIdReview = 'Present' }
    Invoke-SwpCase HybridLinkCoverage users @{ onPremisesSyncEnabled = $false; onPremisesImmutableId = ' ' } @{
        SyncState = 'Not currently synced'; ImmutableIdReview = 'Blank or unreturned' }
    Invoke-SwpCase HybridLinkCoverage users @{ onPremisesSyncEnabled = 'true'; onPremisesImmutableId = 123 } @{
        SyncState = 'Not reported or invalid'; ImmutableIdReview = 'Unexpected type' }
    Invoke-SwpCase HybridLinkCoverage users @{} @{
        SyncState = 'Not reported or invalid'; ImmutableIdReview = 'Blank or unreturned' }
    Invoke-SwpCase PreferredLanguageReadiness users @{ preferredLanguage = [string]([char]9) + '=2+2' } @{
        PreferredLanguage = "'" + [char]9 + '=2+2'; LanguageReview = 'Present' }
    Invoke-SwpCase GroupDocumentationGaps groups @{ displayName = 'Example'; description = '' } @{
        NameField = 'Present'; DescriptionField = 'Blank or unreturned' }
    Invoke-SwpCase GroupMailReadiness groups @{ mailEnabled = $true; mail = ' ' } @{ MailState = 'Mail-enabled'; MailReview = 'Review mail field' }
    Invoke-SwpCase GroupExpirationReview groups @{ groupTypes = @('Unified'); expirationDateTime = [datetimeoffset]::UtcNow.AddDays(5).ToString('o') } @{
        GroupKind = 'Microsoft 365'; ExpiryReview = 'Within window' }
    Invoke-SwpCase GroupExpirationReview groups @{ groupTypes = @('Unified') } @{
        GroupKind = 'Microsoft 365'; ExpiresUtc = ''; ExpiryReview = 'Not reported' }
    Invoke-SwpCase GroupExpirationReview groups @{ groupTypes = @() } @{ GroupKind = 'Not Microsoft 365'; ExpiryReview = 'Not applicable' }
    Invoke-SwpCase GroupExpirationReview groups @{} @{ GroupKind = 'Unknown'; ExpiryReview = 'Unknown group type' }

    Invoke-SwpCase DynamicGroupState groups @{ groupTypes = @('DynamicMembership'); membershipRuleProcessingState = 'On' } @{ MembershipMode = 'Dynamic'; ProcessingReview = 'On' }
    Invoke-SwpCase DynamicGroupState groups @{ groupTypes = @('Unified','DynamicMembership'); membershipRuleProcessingState = 'Paused' } @{ MembershipMode = 'Dynamic'; ProcessingReview = 'Paused' }
    Invoke-SwpCase DynamicGroupState groups @{ groupTypes = @('DynamicMembership') } @{ MembershipMode = 'Dynamic'; ProcessingReview = 'Not reported or invalid' }
    Invoke-SwpCase DynamicGroupState groups @{ groupTypes = @() } @{ MembershipMode = 'Assigned'; ProcessingReview = 'Not applicable' }
    Invoke-SwpCase DynamicGroupState groups @{} @{ MembershipMode = 'Unknown'; ProcessingReview = 'Unknown group type' }

    Invoke-SwpCase UserCreationTimestampReview users @{ createdDateTime = '2020-01-01T02:00:00+02:00' } @{ CreatedDateTimeUtc = '2020-01-01T00:00:00.0000000+00:00'; TimestampStatus = 'Reported' }
    Invoke-SwpCase UserCreationTimestampReview users @{} @{ CreatedDateTimeUtc = ''; TimestampStatus = 'MissingOrNotVisible'; AccountAgeDays = '' }
    Invoke-SwpCase UserCreationTimestampReview users @{ createdDateTime = '2020-01-01T00:00:00' } @{ CreatedDateTimeUtc = ''; TimestampStatus = 'Invalid'; AccountAgeDays = '' }
    Invoke-SwpCase UserCreationTimestampReview users @{ createdDateTime = '9998-01-01T00:00:00Z' } @{ CreatedDateTimeUtc = '9998-01-01T00:00:00.0000000+00:00'; TimestampStatus = 'Future'; AccountAgeDays = '' }
    $creation = Join-Path $SourceDirectory 'Export-SwpEntraUserCreationTimestampReview.ps1'
    $global:SwpBatchTestContext['Scopes'] = @('User.ReadBasic.All')
    Assert-SwpRejected { & $creation -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All', 'User.ReadBasic.All', 'GroupMember.Read.All', 'Group.Read.All', 'Application.Read.All')
    $global:SwpBatchTestFixture = @{ createdDateTime = '2020-01-01T00:00:00Z' }
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $creation -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    Invoke-SwpCase AppAudienceReview applications @{ appId = $id2.ToString(); displayName = '=2+2'; signInAudience = 'AzureADMyOrg' } @{ ApplicationClientId = $id2.ToString(); AppName = "'=2+2"; SignInAudience = 'AzureADMyOrg'; AudienceReview = 'Single tenant'; ObjectType = '' }
    Invoke-SwpCase AppAudienceReview applications @{ signInAudience = 'AzureADMultipleOrgs' } @{ AudienceReview = 'Multiple organizations' }
    Invoke-SwpCase AppAudienceReview applications @{ signInAudience = 'AzureADandPersonalMicrosoftAccount' } @{ AudienceReview = 'Organizations and personal' }
    Invoke-SwpCase AppAudienceReview applications @{ signInAudience = 'PersonalMicrosoftAccount'; '@odata.type' = '#microsoft.graph.agentIdentityBlueprint' } @{ AudienceReview = 'Personal only'; ObjectType = '#microsoft.graph.agentIdentityBlueprint' }
    Invoke-SwpCase AppAudienceReview applications @{ signInAudience = 'futureValue'; appId = 'invalid' } @{ AudienceReview = 'Unknown'; ApplicationClientId = '' }
    Invoke-SwpCase AppAudienceReview applications @{} @{ AudienceReview = 'Unknown'; SignInAudience = 'Unknown' }
    Invoke-SwpCase AppAssignmentRequirement servicePrincipals @{ appId = $id2.ToString(); displayName = '=2+2'; servicePrincipalType = 'Application'; appRoleAssignmentRequired = $true } @{ AssignmentRequired = 'True'; AppName = "'=2+2"; ServicePrincipalType = 'Application' }
    Invoke-SwpCase AppAssignmentRequirement servicePrincipals @{ appRoleAssignmentRequired = $false } @{ AssignmentRequired = 'False' }
    Invoke-SwpCase AppAssignmentRequirement servicePrincipals @{ appRoleAssignmentRequired = 'false' } @{ AssignmentRequired = 'Unknown' }
    Invoke-SwpCase AppAssignmentRequirement servicePrincipals @{} @{ AssignmentRequired = 'Unknown'; ServicePrincipalType = '' }
    $assignment = Join-Path $SourceDirectory 'Export-SwpEntraAppAssignmentRequirement.ps1'
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $assignment -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All', 'User.ReadBasic.All', 'GroupMember.Read.All', 'Group.Read.All', 'Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $assignment -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    Invoke-SwpCase PasswordTimestampReview users @{ lastPasswordChangeDateTime = [datetimeoffset]::UtcNow.AddDays(-5.5).ToString('o') } @{ TimestampStatus = 'Reported'; AgeDays = 5 }
    Invoke-SwpCase PasswordTimestampReview users @{} @{ TimestampStatus = 'Not reported'; AgeDays = ''; PasswordTimestampUtc = '' }
    Invoke-SwpCase PasswordTimestampReview users @{ lastPasswordChangeDateTime = 'bad date' } @{ TimestampStatus = 'Invalid'; AgeDays = '' }
    Invoke-SwpCase PasswordTimestampReview users @{ lastPasswordChangeDateTime = [datetimeoffset]::UtcNow.AddDays(1).ToString('o') } @{ TimestampStatus = 'Future'; AgeDays = '' }
    # Reset the selected-property mock before testing a second-ID provider failure.
    $global:SwpBatchTestFixture = @{}
    $password = Join-Path $SourceDirectory 'Export-SwpEntraPasswordTimestampReview.ps1'
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $password -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    $app = Join-Path $SourceDirectory 'Export-SwpEntraAppAudienceReview.ps1'
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $app -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All', 'User.ReadBasic.All', 'GroupMember.Read.All', 'Group.Read.All', 'Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $app -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    $roster = Join-Path $SourceDirectory 'Export-SwpEntraRosterAccountState.ps1'
    $global:SwpBatchTestFixture = @{ accountEnabled = $true; userType = 'Member' }
    Assert-SwpRejected { & $roster -TenantId $id2 -ObjectId $id -CsvDirectory $out } '*unverified context*' 0
    Assert-SwpRejected { & $roster -TenantId $tenant -ObjectId ([guid]::Empty) -CsvDirectory $out } '*nonzero GUIDs*' 0
    $global:SwpBatchTestContext['AuthType'] = 'AppOnly'
    Assert-SwpRejected { & $roster -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*unverified context*' 0
    $global:SwpBatchTestContext['AuthType'] = 'Delegated'
    $global:SwpBatchTestContext['Scopes'] = @('Group.Read.All')
    Assert-SwpRejected { & $roster -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All', 'User.ReadBasic.All', 'GroupMember.Read.All', 'Group.Read.All', 'Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $roster -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    $global:SwpBatchTestWrongId = $id2.ToString()
    Assert-SwpRejected { & $roster -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*did not return the expected ID*' 1

    # December 4: state flag must be boolean, deduplicate and reject failed reads.
    $global:SwpBatchTestWrongId = ''
    Invoke-SwpCase ServicePrincipalAccountState servicePrincipals @{ accountEnabled = $true; displayName = '=2+2'; servicePrincipalType = 'Application' } @{ AccountState = 'Enabled'; AppName = "'=2+2"; ServicePrincipalType = 'Application' }
    Invoke-SwpCase ServicePrincipalAccountState servicePrincipals @{ accountEnabled = $false; servicePrincipalType = 'ManagedIdentity' } @{ AccountState = 'Disabled'; ServicePrincipalType = 'ManagedIdentity' }
    Invoke-SwpCase ServicePrincipalAccountState servicePrincipals @{ accountEnabled = 'false' } @{ AccountState = 'Unknown' }
    Invoke-SwpCase ServicePrincipalAccountState servicePrincipals @{} @{ AccountState = 'Unknown' }
    $sp = Join-Path $SourceDirectory 'Export-SwpEntraServicePrincipalAccountState.ps1'
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $sp -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $sp -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''

    # Real ephemeral lab public certificate; no tenant and no private-key export.
    $rsa = [Security.Cryptography.RSA]::Create(2048)
    try {
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=lab.mylab.dev', $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $certificate = $request.CreateSelfSigned([DateTimeOffset]::UtcNow.AddDays(-1), [DateTimeOffset]::UtcNow.AddDays(1))
        try {
            $public = [Convert]::ToBase64String($certificate.Export([Security.Cryptography.X509Certificates.X509ContentType]::Cert))
            $hash = $certificate.GetCertHashString([Security.Cryptography.HashAlgorithmName]::SHA256)
            Invoke-SwpCase AppCertificateCryptoReview applications @{ keyCredentials = @(@{ type = 'AsymmetricX509Cert'; key = $public }) } @{ EvidenceStatus = 'ParsedCertificate'; CryptoClass = 'ClassicalPublicKey'; KeySizeBits = 2048; PublicKeyOid = '1.2.840.113549.1.1.1'; CertificateSha256 = $hash }
        }
        finally { $certificate.Dispose() }
    }
    finally { $rsa.Dispose() }
    $ec = [Security.Cryptography.ECDsa]::Create([Security.Cryptography.ECCurve+NamedCurves]::nistP256)
    try {
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=ec.mylab.dev', $ec, [Security.Cryptography.HashAlgorithmName]::SHA256)
        $certificate = $request.CreateSelfSigned([DateTimeOffset]::UtcNow.AddDays(-1), [DateTimeOffset]::UtcNow.AddDays(1))
        try {
            $public = [Convert]::ToBase64String($certificate.Export([Security.Cryptography.X509Certificates.X509ContentType]::Cert))
            Invoke-SwpCase AppCertificateCryptoReview applications @{ keyCredentials = @(@{ type = 'AsymmetricX509Cert'; key = $public }) } @{ EvidenceStatus = 'ParsedCertificate'; CryptoClass = 'ClassicalPublicKey'; KeySizeBits = 256; PublicKeyOid = '1.2.840.10045.2.1' }
        }
        finally { $certificate.Dispose() }
    }
    finally { $ec.Dispose() }
    Invoke-SwpCase AppCertificateCryptoReview applications @{ keyCredentials = @(@{ type = 'AsymmetricX509Cert'; key = 'not base64!' }) } @{ EvidenceStatus = 'CertificateMalformedOrUnsupported'; CryptoClass = 'Unknown' }
    Invoke-SwpCase AppCertificateCryptoReview applications @{ keyCredentials = @(@{ type = 'AsymmetricX509Cert' }) } @{ EvidenceStatus = 'PublicCertificateUnavailable'; CryptoClass = 'Unknown' }
    Invoke-SwpCase AppCertificateCryptoReview applications @{ keyCredentials = @() } @{ EvidenceStatus = 'NoKeyCredentials' }
    Invoke-SwpCase AppCertificateCryptoReview applications @{} @{ EvidenceStatus = 'CollectionUnavailable' }
    Invoke-SwpCase AppCertificateCryptoReview applications @{ keyCredentials = 'wrong' } @{ EvidenceStatus = 'CollectionMalformed' }
    Invoke-SwpCase AppCertificateCryptoReview applications @{ keyCredentials = @(@{ type = 'Symmetric'; key = 'ignored' }) } @{ EvidenceStatus = 'NonX509KeyType'; CryptoClass = 'ConventionalSymmetricMetadata' }
    $pqcApp = Join-Path $SourceDirectory 'Export-SwpEntraAppCertificateCryptoReview.ps1'
    $global:SwpBatchTestFixture = @{}
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $pqcApp -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $pqcApp -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')

    # December 6: classification rather than identity-origin inference.
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Invoke-SwpCase UserTypeReview users @{ userType = 'Member' } @{ UserTypeReview = 'Member' }
    Invoke-SwpCase UserTypeReview users @{ userType = 'Guest' } @{ UserTypeReview = 'Guest' }
    Invoke-SwpCase UserTypeReview users @{} @{ UserTypeReview = 'MissingOrNotVisible' }
    Invoke-SwpCase UserTypeReview users @{ userType = 42 } @{ UserTypeReview = 'Invalid' }
    Invoke-SwpCase UserTypeReview users @{ userType = 'Other' } @{ UserTypeReview = 'Unexpected' }
    $typePath = Join-Path $SourceDirectory 'Export-SwpEntraUserTypeReview.ps1'
    $global:SwpBatchTestContext['Scopes'] = @('User.ReadBasic.All')
    Assert-SwpRejected { & $typePath -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')

    # Restore application scope after the December 6 user-type cases.
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    Invoke-SwpCase AppIdentifierUriCoverage applications @{ identifierUris = @('api://private-lab-uri','https://api.mylab.dev') } @{ IdentifierUriStatus = 'Present'; IdentifierUriCount = '2' }
    Invoke-SwpCase AppIdentifierUriCoverage applications @{ identifierUris = @() } @{ IdentifierUriStatus = 'Empty'; IdentifierUriCount = '0' }
    Invoke-SwpCase AppIdentifierUriCoverage applications @{} @{ IdentifierUriStatus = 'Unavailable'; IdentifierUriCount = '' }
    Invoke-SwpCase AppIdentifierUriCoverage applications @{ identifierUris = 'api://wrong-shape' } @{ IdentifierUriStatus = 'Malformed'; IdentifierUriCount = '' }
    Invoke-SwpCase AppIdentifierUriCoverage applications @{ identifierUris = @('api://valid', ' ') } @{ IdentifierUriStatus = 'Malformed'; IdentifierUriCount = '' }
    $uriApp = Join-Path $SourceDirectory 'Export-SwpEntraAppIdentifierUriCoverage.ps1'
    $global:SwpBatchTestFixture = @{ identifierUris = @('api://private-lab-uri') }
    $summary = & $uriApp -TenantId $tenant -ObjectId $id -CsvDirectory $out
    if ((Get-Content -LiteralPath $summary.CsvPath -Raw) -match 'private-lab-uri') { throw 'Identifier URI leaked' }
    Remove-Item -LiteralPath $summary.CsvPath
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $uriApp -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $uriApp -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    Invoke-SwpCase AppFallbackClientReview applications @{ isFallbackPublicClient = $true } @{ FallbackClientType = 'PublicClient' }
    Invoke-SwpCase AppFallbackClientReview applications @{ isFallbackPublicClient = $false } @{ FallbackClientType = 'ConfidentialClient' }
    Invoke-SwpCase AppFallbackClientReview applications @{ isFallbackPublicClient = 'false' } @{ FallbackClientType = 'Unknown' }
    Invoke-SwpCase AppFallbackClientReview applications @{} @{ FallbackClientType = 'Unknown' }
    $fallbackApp = Join-Path $SourceDirectory 'Export-SwpEntraAppFallbackClientReview.ps1'
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $fallbackApp -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $fallbackApp -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    $permissionFixture = @(@{ resourceAppId = $id2.ToString(); resourceAccess = @(@{id=$id.ToString();type='Scope'}, @{id=$id2.ToString();type='Role'}) })
    Invoke-SwpCase AppRequestedPermissionReview applications @{ requiredResourceAccess = $permissionFixture } @{ RequestStatus = 'Present'; ResourceCount = '1'; ScopeCount = '1'; RoleCount = '1' }
    Invoke-SwpCase AppRequestedPermissionReview applications @{ requiredResourceAccess = @() } @{ RequestStatus = 'Empty'; ResourceCount = '0'; ScopeCount = '0'; RoleCount = '0' }
    Invoke-SwpCase AppRequestedPermissionReview applications @{} @{ RequestStatus = 'Unavailable'; ResourceCount = ''; ScopeCount = ''; RoleCount = '' }
    Invoke-SwpCase AppRequestedPermissionReview applications @{ requiredResourceAccess = @(@{resourceAppId=$id2.ToString();resourceAccess=@(@{id=$id.ToString();type='Unexpected'})}) } @{ RequestStatus = 'Malformed'; ResourceCount = ''; ScopeCount = ''; RoleCount = '' }
    $permissionApp = Join-Path $SourceDirectory 'Export-SwpEntraAppRequestedPermissionReview.ps1'
    $global:SwpBatchTestFixture = @{ requiredResourceAccess = $permissionFixture }
    $summary = & $permissionApp -TenantId $tenant -ObjectId $id -CsvDirectory $out
    if ((Get-Content -LiteralPath $summary.CsvPath -Raw) -match $id2.ToString()) { throw 'Requested permission or resource ID leaked' }
    Remove-Item -LiteralPath $summary.CsvPath
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $permissionApp -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $permissionApp -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''

    # December 9: each redirect platform is classified independently.
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    Invoke-SwpCase AppRedirectUriCoverage applications @{ web = @{ redirectUris = @('https://private-lab-redirect.mylab.dev') }; spa = @{ redirectUris = @() }; publicClient = @{ redirectUris = 'bad' } } @{ WebRedirectUriCount = '1'; WebRedirectUriStatus = 'Present'; SpaRedirectUriCount = '0'; SpaRedirectUriStatus = 'Empty'; PublicClientRedirectUriCount = ''; PublicClientRedirectUriStatus = 'Malformed' }
    Invoke-SwpCase AppRedirectUriCoverage applications @{} @{ WebRedirectUriStatus = 'Unavailable'; SpaRedirectUriStatus = 'Unavailable'; PublicClientRedirectUriStatus = 'Unavailable' }
    Invoke-SwpCase AppRedirectUriCoverage applications @{ web = @{ redirectUris = @(' ') }; spa = 'bad' } @{ WebRedirectUriStatus = 'Malformed'; SpaRedirectUriStatus = 'Malformed' }
    $redirectApp = Join-Path $SourceDirectory 'Export-SwpEntraAppRedirectUriCoverage.ps1'
    $global:SwpBatchTestFixture = @{ web = @{ redirectUris = @('https://private-lab-redirect.mylab.dev') } }
    $summary = & $redirectApp -TenantId $tenant -ObjectId $id -CsvDirectory $out
    if ((Get-Content -LiteralPath $summary.CsvPath -Raw) -match 'private-lab-redirect') { throw 'Redirect URI leaked' }
    Remove-Item -LiteralPath $summary.CsvPath
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $redirectApp -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $redirectApp -TenantId $tenant -ObjectId @($id, $id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    # December 18: exposed definitions, overlapping audiences, unknown and failure paths.
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $role1 = @{ id = $id.ToString(); isEnabled = $true; allowedMemberTypes = @('User','Application'); value = 'private-lab-role' }
    $role2 = @{ id = $id2.ToString(); isEnabled = $false; allowedMemberTypes = @('User') }
    Invoke-SwpCase AppExposedRoleReview applications @{ appRoles = @($role1,$role2) } @{ RoleCount = '2'; EnabledRoleCount = '1'; DisabledRoleCount = '1'; UserAllowedRoleCount = '2'; ApplicationAllowedRoleCount = '1'; RoleCollectionStatus = 'Present' }
    Invoke-SwpCase AppExposedRoleReview applications @{ appRoles = @() } @{ RoleCount = '0'; EnabledRoleCount = '0'; RoleCollectionStatus = 'Empty' }
    Invoke-SwpCase AppExposedRoleReview applications @{} @{ RoleCount = ''; RoleCollectionStatus = 'Unavailable' }
    Invoke-SwpCase AppExposedRoleReview applications @{ appRoles = 'bad' } @{ RoleCount = ''; RoleCollectionStatus = 'Malformed' }
    Invoke-SwpCase AppExposedRoleReview applications @{ appRoles = @($role1,$role1) } @{ RoleCount = ''; RoleCollectionStatus = 'Malformed' }
    Invoke-SwpCase AppExposedRoleReview applications @{ appRoles = @(@{id=$id.ToString();isEnabled='true';allowedMemberTypes=@('User')}) } @{ RoleCount = ''; RoleCollectionStatus = 'Malformed' }
    $roleApp = Join-Path $SourceDirectory 'Export-SwpEntraAppExposedRoleReview.ps1'
    $global:SwpBatchTestFixture = @{ appRoles = @($role1,$role2) }
    $summary = & $roleApp -TenantId $tenant -ObjectId $id -CsvDirectory $out
    if ((Get-Content -LiteralPath $summary.CsvPath -Raw) -match 'private-lab-role') { throw 'Role value leaked' }
    Remove-Item -LiteralPath $summary.CsvPath
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $roleApp -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $roleApp -TenantId $tenant -ObjectId @($id,$id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    # December 19: preferred SSO configuration, not actual sign-in.
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    foreach ($mode in @('password','saml','oidc','notSupported')) {
        Invoke-SwpCase ServicePrincipalSsoModeReview servicePrincipals @{ preferredSingleSignOnMode=$mode } @{ PreferredSsoMode=$mode; SsoModeStatus='Reported' }
    }
    Invoke-SwpCase ServicePrincipalSsoModeReview servicePrincipals @{ preferredSingleSignOnMode=$null } @{ PreferredSsoMode=''; SsoModeStatus='MissingOrNull' }
    Invoke-SwpCase ServicePrincipalSsoModeReview servicePrincipals @{} @{ PreferredSsoMode=''; SsoModeStatus='MissingOrNull' }
    Invoke-SwpCase ServicePrincipalSsoModeReview servicePrincipals @{ preferredSingleSignOnMode=' ' } @{ PreferredSsoMode=''; SsoModeStatus='Blank' }
    Invoke-SwpCase ServicePrincipalSsoModeReview servicePrincipals @{ preferredSingleSignOnMode=42 } @{ PreferredSsoMode=''; SsoModeStatus='Malformed' }
    Invoke-SwpCase ServicePrincipalSsoModeReview servicePrincipals @{ preferredSingleSignOnMode='private-lab-unknown' } @{ PreferredSsoMode=''; SsoModeStatus='OtherReported' }
    $ssoReport = Join-Path $SourceDirectory 'Export-SwpEntraServicePrincipalSsoModeReview.ps1'
    $global:SwpBatchTestFixture = @{preferredSingleSignOnMode='saml'}
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $ssoReport -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $ssoReport -TenantId $tenant -ObjectId @($id,$id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    # December 20: application registration tenant, not owner identities.
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{servicePrincipalType='Application';appOwnerOrganizationId=$tenant.ToString()} @{RegistrationTenantReview='SameTenant'}
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{servicePrincipalType='Application';appOwnerOrganizationId=$id2.ToString()} @{RegistrationTenantReview='OtherTenant'}
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{servicePrincipalType='Application'} @{RegistrationTenantReview='Unavailable'}
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{servicePrincipalType='Application';appOwnerOrganizationId='bad'} @{RegistrationTenantReview='Malformed'}
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{servicePrincipalType='ManagedIdentity'} @{RegistrationTenantReview='NotApplicable'}
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{servicePrincipalType='Legacy'} @{RegistrationTenantReview='NotApplicable'}
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{} @{RegistrationTenantReview='UnknownPrincipalType'}
    Invoke-SwpCase ServicePrincipalRegistrationTenantReview servicePrincipals @{'@odata.type'='#microsoft.graph.agentIdentityBlueprintPrincipal';servicePrincipalType='Application';appOwnerOrganizationId=$tenant.ToString()} @{RegistrationTenantReview='DerivedType'}
    $tenantReview = Join-Path $SourceDirectory 'Export-SwpEntraServicePrincipalRegistrationTenantReview.ps1'
    $global:SwpBatchTestFixture = @{servicePrincipalType='Application';appOwnerOrganizationId=$id2.ToString()}
    $summary = & $tenantReview -TenantId $tenant -ObjectId $id -CsvDirectory $out
    if ((Get-Content -LiteralPath $summary.CsvPath -Raw) -match [regex]::Escape($id2.ToString())) { throw 'Registration tenant GUID leaked' }
    Remove-Item -LiteralPath $summary.CsvPath
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $tenantReview -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Application.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $tenantReview -TenantId $tenant -ObjectId @($id,$id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    # December 21: provisioning metadata; never export conflicting values.
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    $provisioning = @(
        @{category='PropertyConflict';propertyCausingError='UserPrincipalName';value='private-conflict@mylab.dev'}
        @{category='PropertyConflict';propertyCausingError='ProxyAddress';value='private-conflict@mylab.dev'}
        @{category='FutureCategory';propertyCausingError='Other';value='private-conflict@mylab.dev'}
    )
    Invoke-SwpCase UserProvisioningErrorReview users @{onPremisesProvisioningErrors=$provisioning} @{ErrorCollectionStatus='Present';ReturnedErrorCount='3';UpnConflictCount='1';ProxyAddressConflictCount='1';OtherOrUnknownCount='1'}
    Invoke-SwpCase UserProvisioningErrorReview users @{onPremisesProvisioningErrors=@()} @{ErrorCollectionStatus='Empty';ReturnedErrorCount='0'}
    Invoke-SwpCase UserProvisioningErrorReview users @{} @{ErrorCollectionStatus='Unavailable';ReturnedErrorCount=''}
    Invoke-SwpCase UserProvisioningErrorReview users @{onPremisesProvisioningErrors=$null} @{ErrorCollectionStatus='Unavailable';ReturnedErrorCount=''}
    Invoke-SwpCase UserProvisioningErrorReview users @{onPremisesProvisioningErrors='malformed'} @{ErrorCollectionStatus='Malformed';ReturnedErrorCount=''}
    $provisionReport = Join-Path $SourceDirectory 'Export-SwpEntraUserProvisioningErrorReview.ps1'
    $global:SwpBatchTestFixture = @{onPremisesProvisioningErrors=$provisioning}
    $summary = & $provisionReport -TenantId $tenant -ObjectId $id -CsvDirectory $out
    if ((Get-Content -LiteralPath $summary.CsvPath -Raw) -match 'private-conflict') { throw 'Conflict value leaked' }
    Remove-Item -LiteralPath $summary.CsvPath
    $global:SwpBatchTestContext['Scopes'] = @('User.ReadBasic.All')
    Assert-SwpRejected { & $provisionReport -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $provisionReport -TenantId $tenant -ObjectId @($id,$id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    # December 22: registration != policy-allowed capability; no methods or names exported.
    $global:SwpBatchTestContext['Scopes'] = @('AuditLog.Read.All')
    Invoke-SwpCase MfaRegistrationReview reports/authenticationMethods/userRegistrationDetails @{isMfaRegistered=$true;isMfaCapable=$false} @{MfaRegistrationStatus='Registered';MfaCapabilityStatus='NotCapable'}
    Invoke-SwpCase MfaRegistrationReview reports/authenticationMethods/userRegistrationDetails @{isMfaRegistered=$false;isMfaCapable=$false} @{MfaRegistrationStatus='NotRegistered';MfaCapabilityStatus='NotCapable'}
    Invoke-SwpCase MfaRegistrationReview reports/authenticationMethods/userRegistrationDetails @{isMfaRegistered='true';isMfaCapable=$true} @{MfaRegistrationStatus='Unknown';MfaCapabilityStatus='Capable'}
    Invoke-SwpCase MfaRegistrationReview reports/authenticationMethods/userRegistrationDetails @{} @{MfaRegistrationStatus='Unknown';MfaCapabilityStatus='Unknown'}
    $mfaReport = Join-Path $SourceDirectory 'Export-SwpEntraMfaRegistrationReview.ps1'
    $global:SwpBatchTestFixture = @{isMfaRegistered=$true;isMfaCapable=$true;userPrincipalName='private-fixture@mylab.dev';methodsRegistered=@('private-method')}
    $summary = & $mfaReport -TenantId $tenant -ObjectId $id -CsvDirectory $out
    if ((Get-Content -LiteralPath $summary.CsvPath -Raw) -match 'private-fixture|private-method') { throw 'Registration metadata leaked' }
    Remove-Item -LiteralPath $summary.CsvPath
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $mfaReport -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('AuditLog.Read.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $mfaReport -TenantId $tenant -ObjectId @($id,$id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    # December 25: role assignability is not a role assignment.
    $global:SwpBatchTestContext['Scopes'] = @('Group.ReadBasic.All')
    Invoke-SwpCase GroupRoleAssignableReview groups @{isAssignableToRole=$true} @{RoleAssignableStatus='FlagSet'}
    Invoke-SwpCase GroupRoleAssignableReview groups @{isAssignableToRole=$false} @{RoleAssignableStatus='FlagClear'}
    Invoke-SwpCase GroupRoleAssignableReview groups @{isAssignableToRole='false'} @{RoleAssignableStatus='Unknown'}
    Invoke-SwpCase GroupRoleAssignableReview groups @{isAssignableToRole=$null} @{RoleAssignableStatus='Unknown'}
    Invoke-SwpCase GroupRoleAssignableReview groups @{} @{RoleAssignableStatus='Unknown'}
    $roleReport = Join-Path $SourceDirectory 'Export-SwpEntraGroupRoleAssignableReview.ps1'
    $global:SwpBatchTestContext['Scopes'] = @('User.Read.All')
    Assert-SwpRejected { & $roleReport -TenantId $tenant -ObjectId $id -CsvDirectory $out } '*lacks the required delegated scope*' 0
    $global:SwpBatchTestContext['Scopes'] = @('Group.ReadBasic.All')
    $global:SwpBatchTestFailId = $id2.ToString()
    Assert-SwpRejected { & $roleReport -TenantId $tenant -ObjectId @($id,$id2) -CsvDirectory $out } '*No partial report was written*' 2
    $global:SwpBatchTestFailId = ''
    Write-Host 'Entra identity batch: parser, report and guarded-failure cases passed; no network.'
}
finally {
    Remove-Item -LiteralPath $out -Recurse -Force
}
