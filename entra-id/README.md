# Entra ID scripts

These PowerShell 7 tools use Microsoft Graph to inspect selected directory objects.
They are review previews: **live tenant validation is pending**. Existing website
CI exercises authentication/context checks, paging, failures, and exports with
mocked Graph responses; it never connects to a tenant.

| Script | Purpose | Website guide |
| --- | --- | --- |
| [Connect-SwpEntra.ps1](Connect-SwpEntra.ps1) | Explicit delegated sign-in to the expected tenant. | [Connection guide](https://shellweplay.vercel.app/scripts/entra-connect) |
| [Get-SwpEntraUser.ps1](Get-SwpEntraUser.ps1) | Selected user properties or an explicitly bounded filter. | [User guide](https://shellweplay.vercel.app/scripts/entra-user) |
| [Get-SwpEntraGroupReport.ps1](Get-SwpEntraGroupReport.ps1) | Visible owners and direct or transitive members of one group. | [Group guide](https://shellweplay.vercel.app/scripts/entra-group-report) |
| [Export-SwpEntraRecentAppRegistrations.ps1](Export-SwpEntraRecentAppRegistrations.ps1) | Current applications registered in a UTC lookback window, current owners, and certificate/client-secret metadata in two CSVs. | [Recent app registrations](https://shellweplay.vercel.app/scripts/entra-recent-app-registrations) |
| [Export-SwpEntraPendingGuestInvitations.ps1](Export-SwpEntraPendingGuestInvitations.ps1) | Current guests pending acceptance, with account/state dates and optional account age. | [Pending guest invitations](https://shellweplay.vercel.app/scripts/entra-pending-guest-invitations) |

## Prerequisites

Use an approved test tenant/account, PowerShell 7, and the
`Microsoft.Graph.Authentication` module installed through your approved process.
These scripts do not install modules or grant consent. They support the Global
Microsoft Graph cloud and require a process-scoped delegated context for the
explicit tenant ID.

The connection helper requests `User.Read.All` for `-Purpose Users` or
`GroupMember.Read.All` for `-Purpose Groups`; `Both` is an explicit option.
Use the permissions approved for your task. The reports validate the tenant,
context, and required scopes before querying. The connection helper also checks
the account when you supply `-ExpectedAccount`; otherwise, verify its displayed
account before running a report.

## Examples

Run from the repository root. The GUIDs and user name below are fictional lab
placeholders; replace them locally with the identifiers for your approved test.

```powershell
# Connect for a selected user read, then inspect that user.
./entra-id/Connect-SwpEntra.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -Purpose Users
./entra-id/Get-SwpEntraUser.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -UserId 'alex@mylab.dev'

# Separately connect for group reads, then inspect direct members and visible owners.
./entra-id/Connect-SwpEntra.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -Purpose Groups
./entra-id/Get-SwpEntraGroupReport.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -GroupId '22222222-2222-4222-8222-222222222222' -Membership Direct

# End the dedicated Graph session when finished.
Disconnect-MgGraph
```

`Get-SwpEntraUser.ps1` also accepts an explicit `-Filter` instead of `-UserId`.
Both report scripts bound page/record counts and retries. Optional
`-CsvDirectory` must point to an **existing filesystem directory**. Exports use new
timestamped filenames and preserve existing files. They can contain directory
data; select appropriate protected storage. The website never receives reports.

## Interpreting the results

The group report returns visible relationships, not a complete access inventory.
Graph v1.0 member/owner endpoints have service-principal and group-source
limitations. Hidden membership needs additional permissions and account rights;
the script does not request them automatically. Missing names can indicate limited
visibility, not deleted accounts. Transitive membership is a flat list rather than
the paths through nested groups. These reports do not inspect directory roles,
PIM eligibility, Azure resource RBAC, or all effective access.

See the embedded help and website guides for the complete parameters and limits,
plus Microsoft's [Graph authentication documentation](https://learn.microsoft.com/en-us/powershell/microsoftgraph/authentication-commands),
[member endpoint documentation](https://learn.microsoft.com/en-us/graph/api/group-list-members?view=graph-rest-1.0),
and [owner endpoint documentation](https://learn.microsoft.com/en-us/graph/api/group-list-owners?view=graph-rest-1.0).
## November 2026 launch reports

Each Entra report requires explicitly approved object IDs and a verified delegated Graph context in the specified tenant. Reports are read-only and export selected status fields to local CSV.

| Script | Purpose | Website guide |
| --- | --- | --- |
| [`Export-SwpEntraRosterAccountState.ps1`](Export-SwpEntraRosterAccountState.ps1) | Check the reported enabled state for a selected onboarding, transfer, or offboarding roster. | [Guide](https://shellweplay.vercel.app/scripts/entra-roster-account-state) |
| [`Export-SwpEntraOrganizationProfileGaps.ps1`](Export-SwpEntraOrganizationProfileGaps.ps1) | Find missing department, job title, and office fields on a known roster without copying field values. | [Guide](https://shellweplay.vercel.app/scripts/entra-organization-profile-gaps) |
| [`Export-SwpEntraPrimaryMailReview.ps1`](Export-SwpEntraPrimaryMailReview.ps1) | Review whether the Graph mail field is populated and how it compares with the sign-in name, without exporting either value. | [Guide](https://shellweplay.vercel.app/scripts/entra-primary-mail-review) |
| [`Export-SwpEntraUsageLocationReadiness.ps1`](Export-SwpEntraUsageLocationReadiness.ps1) | Check whether selected users have a usage location in the expected two-letter form before a licensing review. | [Guide](https://shellweplay.vercel.app/scripts/entra-usage-location-readiness) |
| [`Export-SwpEntraLicenseAssignmentPresence.ps1`](Export-SwpEntraLicenseAssignmentPresence.ps1) | See whether Graph reports any assigned license SKU for each selected user before investigating entitlement or onboarding gaps. | [Guide](https://shellweplay.vercel.app/scripts/entra-license-assignment-presence) |
| [`Export-SwpEntraHybridSyncFreshness.ps1`](Export-SwpEntraHybridSyncFreshness.ps1) | Review the last recorded sync timestamp for selected hybrid users against a configurable elapsed-day threshold. | [Guide](https://shellweplay.vercel.app/scripts/entra-hybrid-sync-freshness) |
| [`Export-SwpEntraPreferredLanguageReadiness.ps1`](Export-SwpEntraPreferredLanguageReadiness.ps1) | Check if the preferredLanguage field is populated before planning communications to a selected roster. | [Guide](https://shellweplay.vercel.app/scripts/entra-preferred-language-readiness) |
| [`Export-SwpEntraGroupDocumentationGaps.ps1`](Export-SwpEntraGroupDocumentationGaps.ps1) | Check selected groups for missing descriptions or names without exposing the contents of either. | [Guide](https://shellweplay.vercel.app/scripts/entra-group-documentation-gaps) |
| [`Export-SwpEntraGroupMailReadiness.ps1`](Export-SwpEntraGroupMailReadiness.ps1) | Cross-check mailEnabled and mail field presence for selected groups before handing off an email-address review. | [Guide](https://shellweplay.vercel.app/scripts/entra-group-mail-readiness) |
| [`Export-SwpEntraGroupExpirationReview.ps1`](Export-SwpEntraGroupExpirationReview.ps1) | Check the policy-reported expiry of selected Microsoft 365 groups against a configurable review window. | [Guide](https://shellweplay.vercel.app/scripts/entra-group-expiration-review) |

Live directory validation is pending. Do not infer a complete inventory or use these reports alone to change identity state.

## Hybrid link coverage

[Export-SwpEntraHybridLinkCoverage.ps1](Export-SwpEntraHybridLinkCoverage.ps1) reads an approved roster of up to 250 unique user GUIDs using PowerShell 7, Microsoft.Graph.Authentication and approved delegated User.Read.All in the intended Global Process-scoped tenant. Supply `-TenantId`, `-ObjectId`, and an existing `-CsvDirectory`. CSV: ObjectId, SyncState, ImmutableIdReview, ReportAsOfUtc. No raw anchor values, no matching or remediation; null does not prove never synced. Lab validation pending. See embedded help for a fictional example.


## November 29 — dynamic group state

[Export-SwpEntraDynamicGroupState.ps1](Export-SwpEntraDynamicGroupState.ps1) — Reports dynamic or assigned membership and configured On/Paused processing for up to 250 approved group GUIDs. PowerShell 7, Microsoft.Graph.Authentication, delegated Group.Read.All. No rule text or members requested. Configured state is not proof of successful evaluation or effective access. Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/entra-dynamic-group-state).

## November 30 — application audience review

[Export-SwpEntraAppAudienceReview.ps1](Export-SwpEntraAppAudienceReview.ps1) reads configured signInAudience for 1–250 approved application object IDs in a verified Global Process delegated session. PowerShell 7, Microsoft.Graph.Authentication, approved Application.Read.All. CSV: ObjectId, ApplicationClientId, AppName, ObjectType, SignInAudience, AudienceReview, ReportAsOfUtc. No credentials, tenant-wide discovery or writes. Configuration does not prove effective authorization or actual sign-ins. Lab validation pending. See embedded help for fictional mylab.dev example.

## December 1 — enterprise application assignment requirement

[Export-SwpEntraAppAssignmentRequirement.ps1](Export-SwpEntraAppAssignmentRequirement.ps1) reads the configured appRoleAssignmentRequired flag for 1–250 approved service principal object IDs. PowerShell 7, Microsoft.Graph.Authentication, delegated Application.Read.All, matching Global Process context and sufficient visibility. True, False and Unknown are distinct. No assignments or credentials read; configuration is not effective access. Lab validation pending. See embedded fictional mylab.dev example.

## December 2 — password timestamp review

[Export-SwpEntraPasswordTimestampReview.ps1](Export-SwpEntraPasswordTimestampReview.ps1) reads the Entra password creation/change timestamp for 1–250 approved user IDs, with approved delegated User.Read.All, PowerShell 7 and Microsoft.Graph.Authentication. CSV: ObjectId, PasswordTimestampUtc, AgeDays, TimestampStatus, ReportAsOfUtc. Missing, invalid and future timestamps are not zero age. Not evidence of password expiry, actual authentication, or upstream password age. Lab validation pending. See embedded help for mylab.dev examples.

## December 3 — user creation timestamp review

[Export-SwpEntraUserCreationTimestampReview.ps1](Export-SwpEntraUserCreationTimestampReview.ps1) reviews recorded Entra creation times for 1–250 approved user GUIDs. PowerShell 7, Microsoft.Graph.Authentication, approved delegated User.Read.All in a matching Global Process session. CSV: ObjectId, CreatedDateTimeUtc, AccountAgeDays, TimestampStatus, ReportAsOfUtc. Missing, invalid and future timestamps do not become zero age. For synced users this is Entra creation, not original AD creation. Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/entra-user-creation-timestamp-review).

## December 4 report

- [Export-SwpEntraServicePrincipalAccountState.ps1](Export-SwpEntraServicePrincipalAccountState.ps1) — Review reported enabled state for approved service principal object IDs. [Guide](https://shellweplay.vercel.app/scripts/entra-service-principal-account-state). Lab validation pending.

## Post-Quantum Identity Readiness

[Application public certificate cryptography review](Export-SwpEntraAppCertificateCryptoReview.ps1): approved application object GUIDs; parse available public certificates in memory to identify algorithms, not expiry-window or creation-window inventory. PowerShell 7, delegated Application.Read.All, no tenant enumeration or credential secret export. Lab validation pending.

## December 6 — user type review

[Export-SwpEntraUserTypeReview.ps1](Export-SwpEntraUserTypeReview.ps1) classifies Member, Guest, missing/unreadable, unexpected and invalid userType for up to 250 approved user GUIDs. PowerShell 7, Microsoft.Graph.Authentication and approved delegated User.Read.All. No inference of identity origin or effective access. Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/entra-user-type-review).
## December 5: App ID URI configuration coverage

[Export-SwpEntraAppIdentifierUriCoverage.ps1](Export-SwpEntraAppIdentifierUriCoverage.ps1) — v1.0.0. Review 1–250 approved application object GUIDs; count configured identifierUris without exporting URI values. Present, Empty, Unavailable or Malformed; blank count for unknown data. Empty may be normal. No scope, consent, access or URI correctness assessment. PowerShell 7, Microsoft.Graph.Authentication, approved delegated Application.Read.All, matching Global Process context and object visibility. No sign-in by script; no partial CSV on read failure. Lab validation pending; offline fixtures added.

```powershell
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'Application.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraAppIdentifierUriCoverage.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
```

## December 7 — application fallback client review

[Export-SwpEntraAppFallbackClientReview.ps1](Export-SwpEntraAppFallbackClientReview.ps1) v1.0.0: read isFallbackPublicClient for 1–250 approved app registration object GUIDs with PowerShell 7, Microsoft.Graph.Authentication and approved delegated Application.Read.All in a verified Global Process session. CSV: ObjectId, ApplicationClientId, AppName, ObjectType, FallbackClientType, ReportAsOfUtc. PublicClient, ConfidentialClient and Unknown are distinct. Configuration does not prove actual OAuth flow or effective access. No credentials or grants read. Lab validation pending. See embedded mylab.dev example.

## December 8 — requested API permissions

[Export-SwpEntraAppRequestedPermissionReview.ps1](Export-SwpEntraAppRequestedPermissionReview.ps1) counts configured resource entries, delegated Scope entries and application Role entries for 1–250 approved application object IDs. PowerShell 7, Microsoft.Graph.Authentication, delegated Application.Read.All, verified Global Process context. Unknown or malformed collections have blank counts; explicit empty has zero counts. No grants, permission IDs or credentials exported; configuration is not consent or effective access. Lab validation pending.

```powershell
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'Application.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraAppRequestedPermissionReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
```

## December 9 — Entra redirect URI platform coverage

[Export-SwpEntraAppRedirectUriCoverage.ps1](Export-SwpEntraAppRedirectUriCoverage.ps1) — For approved app object IDs, count returned web, SPA and public-client redirect URIs independently, separating empty, unavailable and malformed collections. PowerShell 7, Graph Authentication and approved delegated Application.Read.All. No URI values, credentials or effective-access claims. Lab validation pending.

## November 25, 2026 reports — lab validation pending

Use an existing protected Reports folder in a dedicated PowerShell 7 process. Example GUID and operator domain mylab.dev are fictional. Replace them locally; review approved consent before connecting. The two reports never connect themselves.

```powershell
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'Application.Read.All','User.ReadBasic.All' -ContextScope Process
./entra-id/Export-SwpEntraRecentAppRegistrations.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -DaysBack 30 -CsvDirectory './Reports'
Disconnect-MgGraph
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'User.Read.All' -ContextScope Process
./entra-id/Export-SwpEntraPendingGuestInvitations.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -MinimumAccountAgeDays 30 -CsvDirectory './Reports'
Disconnect-MgGraph
```

The app report prompts when DaysBack is omitted. It scans current applications, not deleted objects, and includes derived types. Owners are current metadata, not creators. A failed owner lookup does not count as zero; known IDs/types survive a later-page failure. The guest report selects Guest objects and checks PendingAcceptance, not invitation send time or proof of never redeeming. MinimumAccountAgeDays defaults to zero, including unknown creation ages. Both reports follow all returned pages within explicit bounds; a failed main collection aborts. CSV uses UTC date, no overwrite, [null] for unavailable cells, and formula protection. Neither report exports secret values or raw certificate/key material; neither queries audit logs or sign-ins. Graph visibility and eventual consistency still apply; no additional license-dependent API is requested. See embedded help for Microsoft references and parameters. The matching website guides were merged in website PR #16; live tenant validation remains pending.

### Recent app registrations v1.1.0 — credential metadata

This is an enhancement to the same report and filename. `DaysBack` still means
**applications created in the last X days**; it does not filter when credentials
were added or which credentials expire soon. Only matching applications' current
credential metadata appears. It is not a tenant-wide expiry inventory.

The same run writes two files in the existing `CsvDirectory`:

| File | Rows and additions |
| --- | --- |
| `Entra_AppRegistrations_yyyy-MM-dd.csv` | One row per matching app, including apps with no credentials. All original columns and owner metadata remain; appended columns are `CertificateCount`, `ClientSecretCount`, `OtherKeyCredentialCount`, `ExpiredCredentialCount`, and `CredentialMetadataStatus`. |
| `Entra_AppRegistrationCredentials_yyyy-MM-dd.csv` | One row per returned credential, joined by `ApplicationObjectId` or `ApplicationClientId`. Apps with no credentials produce no invented detail rows. |

The credential CSV columns, in order, are `AppName`, `ApplicationClientId`,
`ApplicationObjectId`, `CredentialKind`, `CredentialDescription`, `CredentialId`,
`StartDateTimeUtc`, `EndDateTimeUtc`, `DaysUntilExpiry`, `ValidityStatus`, `KeyType`,
`KeyUsage`, `CustomKeyIdentifierHex`, `IdentifierStatus`, and `ReportAsOfUtc`.

`CredentialDescription` comes from the credential's optional `displayName`.
`CredentialId` is its `keyId`. The start/end columns are **validity endpoints**,
not credential creation or upload dates. `DaysUntilExpiry` is signed fractional
days rounded to two decimals against the same frozen UTC timestamp in both files;
unusable endpoints or an invalid range leave it `[null]`. Existing CSV formula
protection also prefixes negative day text with an apostrophe.

`AsymmetricX509Cert` and `X509Cert` keys are `Certificate`; other key types are
`OtherKey`. Entries in `passwordCredentials` are `ClientSecret`. A missing key
type remains an `OtherKey` detail row with unknown certificate/other-key counts,
so it is never presented as a confirmed non-certificate inventory.

| Status field | Meaning |
| --- | --- |
| `ValidityStatus` | `Expired` when end is at/before report time; `NotYetValid` when start is later; otherwise `WithinValidityPeriod`. `UnknownDates` means an endpoint is missing/unusable. `InvalidDateRange` means start is at/after end. These describe timestamps, not whether an application works or which credential it uses. |
| `CredentialMetadataStatus` | `Complete` means both collections were returned with usable metadata. `LimitedDetails` means the collections are known but a date, ID, type, usage or malformed field is unusable. `Incomplete` means a collection/item was missing or malformed. `Unavailable` means both collections were absent/null. Optional absent descriptions/custom identifiers alone do not downgrade the status. |
| `IdentifierStatus` | Two independent tokens: `KeyId=Valid`, `KeyId=Missing`, or `KeyId=Invalid`; and `CustomKeyIdentifier=Decoded`, `CustomKeyIdentifier=Absent`, `CustomKeyIdentifier=Invalid`, or `CustomKeyIdentifier=NotApplicable`, separated by a semicolon. Client-secret custom identifiers are ignored and marked `NotApplicable`. |

Successfully returned, usable collections can produce zero counts; only explicit
empty arrays establish that a collection has no credentials. An unavailable or
malformed collection leaves its affected counts `[null]`; usable rows from a
partially malformed collection are retained. An unknown validity interval or
incomplete collection leaves `ExpiredCredentialCount` `[null]` rather than
claiming zero expired credentials. Known credential counts remain usable even
when an optional description is absent or another detail is unavailable.

`CustomKeyIdentifierHex` converts a key credential's returned base64/binary custom
identifier to hex. It is `[null]` for client secrets because Microsoft marks that
password property "Do not use." It is **not a verified certificate thumbprint**: the identifier can be
supplied independently. `secretText`, secret hints, raw certificates and private
key material are never exported. Existing secret values cannot be read back with
this report. No additional permission beyond the original delegated
`Application.Read.All` and `User.ReadBasic.All` is requested. The selected
`keyCredentials` property has a tenant-level Graph throttle (currently 150
requests/minute); bounded GET retries honor `Retry-After` and stop if the budget
is exceeded.

Zero matching apps produce two header-only files. Both filenames are protected
by atomic create-new writes. If the companion export fails, the script attempts
to remove files created by that run, reports any cleanup failure explicitly, and
does not print a successful pair. It preserves existing files; use another
existing output directory when repeating a report on the same UTC date.

The report remains **lab validation pending**. Offline mocks exercise formatting,
null/empty distinctions, date boundaries and failures, but do not validate live
tenant permissions or service behavior. Microsoft's
[application list](https://learn.microsoft.com/en-us/graph/api/application-list?view=graph-rest-1.0),
[keyCredential](https://learn.microsoft.com/en-us/graph/api/resources/keycredential?view=graph-rest-1.0),
and [passwordCredential](https://learn.microsoft.com/en-us/graph/api/resources/passwordcredential?view=graph-rest-1.0)
documentation describe the source fields and limits.

## App credential expiration across current registrations (v1.0.0)

[Export-SwpEntraAppCredentialExpiry.ps1](Export-SwpEntraAppCredentialExpiry.ps1) is distinct from the recent registration report: an older app can have a credential expiring tomorrow. It follows all visible application list pages, uses only delegated Application.Read.All, includes certificates/client secrets/other keys, and does not read owners, sign-ins, audit logs or enterprise application service principals. Lab validation pending.

```powershell
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'Application.Read.All' -ContextScope Process
./entra-id/Export-SwpEntraAppCredentialExpiry.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -DaysAhead 30 -IncludeExpired -CsvDirectory './Reports'
```

The fictional mylab.dev tenant GUID must be replaced locally. Default: future 30-day validity-end window; IncludeExpired also includes already-expired credentials. Unknown/invalid dates are retained regardless of window. CoverageWarning rows distinguish unavailable, incomplete and limited metadata; they are not credentials. One dated Entra_AppCredentialExpiry_yyyy-MM-dd.csv, UTF-8, never overwrites, header-only if no rows. See complete help for columns and bounds. The Graph collection endpoint returns metadata; raw certificate data is only available through a single-object selection, which is not used. Secret hints and secret values are never exported. Credential validity is not application usage, health, or upload time; a custom identifier is not a verified thumbprint. Current application objects only, including derived types; not an atomic snapshot or a full workload identity inventory. Validate known expiry dates, permissions and coverage warnings in a lab.

References: [List applications](https://learn.microsoft.com/en-us/graph/api/application-list?view=graph-rest-1.0), [keyCredential](https://learn.microsoft.com/en-us/graph/api/resources/keycredential?view=graph-rest-1.0), [passwordCredential](https://learn.microsoft.com/en-us/graph/api/resources/passwordcredential?view=graph-rest-1.0).

## Employee ID coverage (v1.0.0)

[Export-SwpEntraEmployeeIdCoverage.ps1](Export-SwpEntraEmployeeIdCoverage.ps1) reads employeeId only for 1–250 approved user GUIDs with delegated User.Read.All and exports ObjectId, EmployeeIdReview and ReportAsOfUtc. The value itself is never exported. Presence is not proof of HR accuracy or uniqueness. Lab validation pending.

```powershell
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'User.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraEmployeeIdCoverage.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
```


## December 18 identity reports

- [Entra exposed app role review](https://shellweplay.vercel.app/scripts/entra-app-exposed-role-review): counts configured app-role definitions for approved application object IDs, including enabled/disabled and allowed principal categories. No role values or assignments exported.

Both v1.0.0; Lab validation pending. Offline fixture cases authored; hosted checks pending. No live reads or writes.

## December 19 — service principal preferred SSO mode (v1.0.0)

[Export-SwpEntraServicePrincipalSsoModeReview.ps1](Export-SwpEntraServicePrincipalSsoModeReview.ps1) reviews preferredSingleSignOnMode on 1–250 approved service principal GUIDs. A missing/null value can occur for older SAML or OIDC applications; it does not prove no SSO. Mode values and collection status are distinct; no actual sign-in, assignment or access claims. PowerShell 7, Microsoft.Graph.Authentication and matching delegated Global Process context with Application.Read.All. Lab validation pending.

```powershell
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'Application.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraServicePrincipalSsoModeReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
```

One GET per unique ID; failed reads abort. UTC dated local CSV, no overwrite. [Microsoft Graph servicePrincipal](https://learn.microsoft.com/en-us/graph/api/resources/serviceprincipal?view=graph-rest-1.0).


## December 20 — Service principal registration tenant review

[`Export-SwpEntraServicePrincipalRegistrationTenantReview.ps1`](Export-SwpEntraServicePrincipalRegistrationTenantReview.ps1): classify selected application-backed service principals by whether their registration tenant matches the current tenant. Not current owner or verified publisher; no raw registration tenant GUID exported. Delegated Application.Read.All; no directory writes; Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/entra-service-principal-registration-tenant-review).


### User provisioning error review

[Export-SwpEntraUserProvisioningErrorReview.ps1](Export-SwpEntraUserProvisioningErrorReview.ps1) — selected user GUIDs, Graph v1.0 onPremisesProvisioningErrors, counts only; no conflicting values exported. PowerShell 7, Microsoft.Graph.Authentication, approved delegated User.Read.All. [Guide](https://shellweplay.vercel.app/scripts/entra-user-provisioning-error-review). Lab validation pending.


## December 22 identity reports

- [Entra MFA registration review](Export-SwpEntraMfaRegistrationReview.ps1): selected user registration/capability metadata, not MFA enforcement or actual usage. [Guide](https://shellweplay.vercel.app/scripts/entra-mfa-registration-review).

Both v1.0.0; Lab validation pending. Offline fixture cases authored; hosted checks required. No live directory access.

### Group role-assignability review

[Export-SwpEntraGroupRoleAssignableReview.ps1](Export-SwpEntraGroupRoleAssignableReview.ps1) — Report the role-assignable flag for approved group IDs using Graph v1.0; not actual role assignment or effective access. PowerShell 7, Microsoft.Graph.Authentication, delegated Group.ReadBasic.All; property visibility lab verification pending. [Guide](https://shellweplay.vercel.app/scripts/entra-group-role-assignable-review). Lab validation pending.
