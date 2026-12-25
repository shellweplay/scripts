# ShellWePlay Scripts

Documented administration scripts from [ShellWePlay](https://shellweplay.vercel.app/).
This repository holds the script source. The website provides guides, examples,
and matching copy/download controls.

## Script collection

| Script | Purpose | Guide | Validation status |
| --- | --- | --- | --- |
| [Export-SwpADServiceAccounts.ps1](active-directory/Export-SwpADServiceAccounts.ps1) | Export user-based service accounts from an OU, including account dates, enabled state, location, and literal `owner` details. | [Service-account report](https://shellweplay.vercel.app/scripts/export-ad-service-accounts) | Lab validation pending |
| [Get-ADGroupTypeCount.ps1](active-directory/Get-ADGroupTypeCount.ps1) | Count security and distribution groups with one paged query; optionally export the totals. | [AD group counts](https://shellweplay.vercel.app/scripts/count-ad-groups) | Live AD and compatibility validation pending |
| [Connect-SwpEntra.ps1](entra-id/Connect-SwpEntra.ps1) | Connect explicitly to the intended Entra tenant with selected delegated read scopes. | [Connect to Entra](https://shellweplay.vercel.app/scripts/entra-connect) | Preview; live tenant validation pending |
| [Get-SwpEntraUser.ps1](entra-id/Get-SwpEntraUser.ps1) | Inspect one selected Entra user or an explicit bounded filter. | [Entra user details](https://shellweplay.vercel.app/scripts/entra-user) | Preview; live tenant validation pending |
| [Get-SwpEntraGroupReport.ps1](entra-id/Get-SwpEntraGroupReport.ps1) | Report one group's visible owners and direct or flat transitive members. | [Entra group report](https://shellweplay.vercel.app/scripts/entra-group-report) | Preview; live tenant validation pending |
| [Export-SwpEntraRecentAppRegistrations.ps1](entra-id/Export-SwpEntraRecentAppRegistrations.ps1) | Current applications registered in a UTC lookback window, with current owners and certificate/client-secret metadata in a companion CSV. | [Recent app registrations](https://shellweplay.vercel.app/scripts/entra-recent-app-registrations) | v1.1.0; lab validation pending |
| [Export-SwpEntraPendingGuestInvitations.ps1](entra-id/Export-SwpEntraPendingGuestInvitations.ps1) | Current guests pending acceptance, with account/state dates and optional account age. | [Pending guest invitations](https://shellweplay.vercel.app/scripts/entra-pending-guest-invitations) | Lab validation pending |
| [ShellWePlay.Prompt.ps1](powershell/ShellWePlay.Prompt.ps1) | Add a local date/time prompt to the current PowerShell session. | [Shell Lab](https://shellweplay.vercel.app/shell-lab) | Interactive Windows/terminal validation pending |

Category documentation: [Active Directory](active-directory/README.md),
[Entra ID](entra-id/README.md), and [PowerShell customization](powershell/README.md).

## Improving an existing script

Keep one maintained script for each operational question. Add related fields,
filters, or output details to that script when its purpose and query scope remain
the same. Create a separate script when the question or scope changes materially.
For example, credential details belong in the recent app-registration report;
finding credentials that expire soon across all applications would be a distinct
report, because app creation age must not exclude older applications.

Keep filenames stable. Record the version and revision notes in the complete
script and use Git history to retain earlier revisions; do not create `_v2`,
`_new`, or `_final` copies. Use patch versions for fixes, minor versions for
compatible additions, and major versions for breaking parameter, output, or
behavior changes with migration notes. Document any added CSV columns or files.

Continue the existing PR while it is open. After it is merged, use a new focused
PR against the same script. Each revision includes updated help, examples,
meaningful offline checks, and the matching website guide and exact source pin.
Keep lab-validation status explicit; passing mocked checks does not validate a
script against a live directory.

## Read before running

Each script contains help and comments. Review its source, required modules,
permissions, parameters, and output behavior before running it in your own lab.
Examples use lab names and fictional identifiers. Replace those values locally.

- AD and Entra reports make no directory changes, but can perform substantial reads and write local CSV files.
- The Entra connection helper performs an explicit delegated sign-in when you run it; the report scripts require that connection separately.
- The prompt replaces the prompt function in the current session. It does not install a theme or edit a profile.
- Keep real identities, credentials, environment configuration, and generated reports out of the repository.

For example, from the repository root:

```powershell
Get-Help .\active-directory\Export-SwpADServiceAccounts.ps1 -Full
```

## What validation means here

The initial six scripts are unchanged copies of the existing website downloads.
Existing website CI has exercised the Entra tools with mocked Graph responses and
the prompt in an isolated PowerShell process. Those checks do not establish live
tenant, Active Directory, Windows PowerShell, or interactive terminal validation.
The service-account report has received static review; its PowerShell runtime and
live AD testing remain pending. The status beside each script stays explicit until
real environment results are recorded.

New categories will be added with their first published script.

## November 2026 launch reports

Ten on-prem AD and ten Entra identity reports focused on operational data quality and lifecycle checks. These are local tools, not a hosted directory connection. Protect output files.

| Script | Purpose | Website guide | Validation |
| --- | --- | --- | --- |
| [`Export-SwpADProfileCompleteness.ps1`](active-directory/Export-SwpADProfileCompleteness.ps1) | Count populated department, office, title, and company fields for visible user objects in an OU. | [Guide](https://shellweplay.vercel.app/scripts/ad-profile-completeness) | Lab validation pending |
| [`Export-SwpADGroupDocumentationCoverage.ps1`](active-directory/Export-SwpADGroupDocumentationCoverage.ps1) | Count how many visible groups have a description and a managed-by reference, without exposing either field. | [Guide](https://shellweplay.vercel.app/scripts/ad-group-documentation-coverage) | Lab validation pending |
| [`Export-SwpADAccountStateTotals.ps1`](active-directory/Export-SwpADAccountStateTotals.ps1) | Summarize enabled, disabled, and unknown states for visible user objects in an OU. | [Guide](https://shellweplay.vercel.app/scripts/ad-account-state-totals) | Lab validation pending |
| [`Export-SwpADAccountCreationTrend.ps1`](active-directory/Export-SwpADAccountCreationTrend.ps1) | Count currently visible accounts by UTC creation month within a configurable recent window. | [Guide](https://shellweplay.vercel.app/scripts/ad-account-creation-trend) | Lab validation pending |
| [`Export-SwpADAccountExpiryBuckets.ps1`](active-directory/Export-SwpADAccountExpiryBuckets.ps1) | Bucket visible user objects by configured AD account-expiration time, without exposing identities. | [Guide](https://shellweplay.vercel.app/scripts/ad-account-expiry-buckets) | Lab validation pending |
| [`Export-SwpADDepartmentDistribution.ps1`](active-directory/Export-SwpADDepartmentDistribution.ps1) | Count visible users mapped to administrator-supplied department labels; all other values stay aggregated. | [Guide](https://shellweplay.vercel.app/scripts/ad-department-distribution) | Lab validation pending |
| [`Export-SwpADOfficeDistribution.ps1`](active-directory/Export-SwpADOfficeDistribution.ps1) | Count visible users mapped to administrator-supplied office labels; all other values stay aggregated. | [Guide](https://shellweplay.vercel.app/scripts/ad-office-distribution) | Lab validation pending |
| [`Export-SwpADDuplicateMailCounts.ps1`](active-directory/Export-SwpADDuplicateMailCounts.ps1) | Count duplicates in the visible mail field without revealing any values or account identities. | [Guide](https://shellweplay.vercel.app/scripts/ad-duplicate-mail-counts) | Lab validation pending |
| [`Export-SwpADDuplicateEmployeeIdCounts.ps1`](active-directory/Export-SwpADDuplicateEmployeeIdCounts.ps1) | Count duplicates in the visible employee ID field without revealing any values or account identities. | [Guide](https://shellweplay.vercel.app/scripts/ad-duplicate-employee-id-counts) | Lab validation pending |
| [`Export-SwpADEmployeeTypeCoverage.ps1`](active-directory/Export-SwpADEmployeeTypeCoverage.ps1) | Measure how many user objects have a known, other, or unspecified employee classification against an approved list. | [Guide](https://shellweplay.vercel.app/scripts/ad-employee-type-coverage) | Lab validation pending |
| [`Export-SwpEntraRosterAccountState.ps1`](entra-id/Export-SwpEntraRosterAccountState.ps1) | Check the reported enabled state for a selected onboarding, transfer, or offboarding roster. | [Guide](https://shellweplay.vercel.app/scripts/entra-roster-account-state) | Lab validation pending |
| [`Export-SwpEntraOrganizationProfileGaps.ps1`](entra-id/Export-SwpEntraOrganizationProfileGaps.ps1) | Find missing department, job title, and office fields on a known roster without copying field values. | [Guide](https://shellweplay.vercel.app/scripts/entra-organization-profile-gaps) | Lab validation pending |
| [`Export-SwpEntraPrimaryMailReview.ps1`](entra-id/Export-SwpEntraPrimaryMailReview.ps1) | Review whether the Graph mail field is populated and how it compares with the sign-in name, without exporting either value. | [Guide](https://shellweplay.vercel.app/scripts/entra-primary-mail-review) | Lab validation pending |
| [`Export-SwpEntraUsageLocationReadiness.ps1`](entra-id/Export-SwpEntraUsageLocationReadiness.ps1) | Check whether selected users have a usage location in the expected two-letter form before a licensing review. | [Guide](https://shellweplay.vercel.app/scripts/entra-usage-location-readiness) | Lab validation pending |
| [`Export-SwpEntraLicenseAssignmentPresence.ps1`](entra-id/Export-SwpEntraLicenseAssignmentPresence.ps1) | See whether Graph reports any assigned license SKU for each selected user before investigating entitlement or onboarding gaps. | [Guide](https://shellweplay.vercel.app/scripts/entra-license-assignment-presence) | Lab validation pending |
| [`Export-SwpEntraHybridSyncFreshness.ps1`](entra-id/Export-SwpEntraHybridSyncFreshness.ps1) | Review the last recorded sync timestamp for selected hybrid users against a configurable elapsed-day threshold. | [Guide](https://shellweplay.vercel.app/scripts/entra-hybrid-sync-freshness) | Lab validation pending |
| [`Export-SwpEntraPreferredLanguageReadiness.ps1`](entra-id/Export-SwpEntraPreferredLanguageReadiness.ps1) | Check if the preferredLanguage field is populated before planning communications to a selected roster. | [Guide](https://shellweplay.vercel.app/scripts/entra-preferred-language-readiness) | Lab validation pending |
| [`Export-SwpEntraGroupDocumentationGaps.ps1`](entra-id/Export-SwpEntraGroupDocumentationGaps.ps1) | Check selected groups for missing descriptions or names without exposing the contents of either. | [Guide](https://shellweplay.vercel.app/scripts/entra-group-documentation-gaps) | Lab validation pending |
| [`Export-SwpEntraGroupMailReadiness.ps1`](entra-id/Export-SwpEntraGroupMailReadiness.ps1) | Cross-check mailEnabled and mail field presence for selected groups before handing off an email-address review. | [Guide](https://shellweplay.vercel.app/scripts/entra-group-mail-readiness) | Lab validation pending |
| [`Export-SwpEntraGroupExpirationReview.ps1`](entra-id/Export-SwpEntraGroupExpirationReview.ps1) | Check the policy-reported expiry of selected Microsoft 365 groups against a configurable review window. | [Guide](https://shellweplay.vercel.app/scripts/entra-group-expiration-review) | Lab validation pending |

Offline verification: run `pwsh -NoProfile -File ./tests/Invoke-SwpADReportFixtureTests.ps1` and `pwsh -NoProfile -File ./tests/Invoke-SwpEntraReportFixtureTests.ps1` from the repository root. The fixtures do not connect to real AD or Graph. Windows RSAT, Windows PowerShell 5.1, and live directory validation remain pending.

Keep filenames stable. Extend an existing script when the operational question stays the same; use a new filename only for a materially different question or scope. Review complete source and check results before running in a live environment.

## Read-only reporting utilities

All examples use fictional values. Nothing uploads a file or changes a directory.
Run in an authorized lab first and keep local exports access-controlled.

| Source | Use |
| --- | --- |
| [Export-SwpADUserRosterStatus.ps1](active-directory/Export-SwpADUserRosterStatus.ps1) | Distinguish enabled, disabled, not visible in scope, and failed lookups for accounts supplied in a text file. |
| [Export-SwpADAdminCountReview.ps1](active-directory/Export-SwpADAdminCountReview.ps1) | Review adminCount flags using only a supplied roster and approved group DNs or SIDs; never infer that a flag is safe to clear. |
| [Find-SwpADGroupsByNote.ps1](active-directory/Find-SwpADGroupsByNote.ps1) | Match literal text in AD group Notes without exporting the Notes field. |
| [Export-SwpADGroupAttributes.ps1](active-directory/Export-SwpADGroupAttributes.ps1) | Export standard group metadata for expressly selected OUs; Notes are optional. |
| [Export-SwpMatchingCsvRows.ps1](powershell/Export-SwpMatchingCsvRows.ps1) | Combine matching rows from same-schema local CSVs with source filenames. |
| [Find-SwpADGroupMemberAdditions.spl](splunk/Find-SwpADGroupMemberAdditions.spl) | Splunk recipe for Windows event 4728 using an approved group SID lookup. See [setup](splunk/README.md). |

Run the five offline PowerShell fixtures with `pwsh -NoProfile -File ./tests/Invoke-SwpUtilityFixtureTests.ps1`.
No live AD or Splunk validation is claimed. The SPL recipe is not PowerShell.

## November 28 daily reports

- [AD manager reference coverage](active-directory/Export-SwpADManagerReferenceCoverage.ps1): aggregate counts in an authorized OU; no manager DNs exported.
- [Entra hybrid link coverage](entra-id/Export-SwpEntraHybridLinkCoverage.ps1): approved roster, sync flag and immutable-ID presence only; no anchor values exported.

Both v1.0.0, Lab validation pending. See category guides and offline fixture suites.


## November 29 identity reports

| Script | Purpose | Guide | Validation |
| --- | --- | --- | --- |
| [Export-SwpADPasswordAgeReview.ps1](active-directory/Export-SwpADPasswordAgeReview.ps1) | Password age buckets in an authorized OU | [Guide](https://shellweplay.vercel.app/scripts/ad-password-age-review) | Lab validation pending |
| [Export-SwpEntraDynamicGroupState.ps1](entra-id/Export-SwpEntraDynamicGroupState.ps1) | Dynamic membership processing configuration | [Guide](https://shellweplay.vercel.app/scripts/entra-dynamic-group-state) | Lab validation pending |

## November 30 identity reports

- [AD user SPN coverage](active-directory/Export-SwpADUserSpnCoverage.ps1): aggregate user SPN presence by enabled state in an authorized OU. [Guide](https://www.shellweplay.com/scripts/ad-user-spn-coverage).
- [Entra application audience review](entra-id/Export-SwpEntraAppAudienceReview.ps1): configured sign-in audiences for approved application object IDs. [Guide](https://www.shellweplay.com/scripts/entra-app-audience-review).

Both v1.0.0, Lab validation pending. Offline fixtures cover these reports; no live directory access.

## December 1 identity reports

- [AD UPN suffix coverage](active-directory/Export-SwpADUpnSuffixCoverage.ps1): count approved, other, unexpected and missing UPN shapes within an authorized OU; no UPN values exported. [Guide](https://www.shellweplay.com/scripts/ad-upn-suffix-coverage).
- [Entra enterprise application assignment requirement](entra-id/Export-SwpEntraAppAssignmentRequirement.ps1): report the configured assignment-required flag for approved service principal IDs. [Guide](https://www.shellweplay.com/scripts/entra-app-assignment-requirement).

Both v1.0.0, Lab validation pending. Offline fixtures added; no live access.

## December 2 daily reports

- [AD group scope distribution](active-directory/Export-SwpADGroupScopeDistribution.ps1): scoped aggregate counts; no group identities or membership lists.
- [Entra password timestamp review](entra-id/Export-SwpEntraPasswordTimestampReview.ps1): approved roster of user IDs, selected password creation/change metadata, no credential values.

Both read-only; Lab validation pending.

## December 4 identity reports

- [Export-SwpADPrimaryGroupCoverage.ps1](active-directory/Export-SwpADPrimaryGroupCoverage.ps1) — primary group RID coverage. [Guide](https://shellweplay.vercel.app/scripts/ad-primary-group-coverage).
- [Export-SwpEntraServicePrincipalAccountState.ps1](entra-id/Export-SwpEntraServicePrincipalAccountState.ps1) — service principal account state. [Guide](https://shellweplay.vercel.app/scripts/entra-service-principal-account-state).

Lab validation pending. Mocked fixture cases added; exact-head CI pending.

## Post-Quantum Identity Readiness

[AD Kerberos configuration](active-directory/Export-SwpADKerberosEncryptionReview.ps1) and [Entra application public certificate review](entra-id/Export-SwpEntraAppCertificateCryptoReview.ps1) inventory configured identity evidence, not actual negotiated cryptography or PQC compliance. Both Lab validation pending. See the [initiative](https://github.com/OmarNuno/shellweplay/issues/31).

## December 6 identity reports

- [AD account-level logon script coverage](active-directory/Export-SwpADLogonScriptCoverage.ps1): aggregate scriptPath coverage in an approved OU.
- [Entra user type review](entra-id/Export-SwpEntraUserTypeReview.ps1): classification for an approved user roster.

Both v1.0.0, Lab validation pending. Offline fixtures added; no live directory access.
## December 5 identity reports

- [AD user description coverage](active-directory/Export-SwpADUserDescriptionCoverage.ps1): aggregate documentation coverage for visible users in an authorized OU. [Guide](https://shellweplay.vercel.app/scripts/ad-user-description-coverage).
- [Entra App ID URI coverage](entra-id/Export-SwpEntraAppIdentifierUriCoverage.ps1): selected app registrations, identifier URI count and collection status; no URI values. [Guide](https://shellweplay.vercel.app/scripts/entra-app-identifier-uri-coverage).

Both v1.0.0, Lab validation pending. Offline mocked fixture cases added; exact-head CI pending.

## December 7 identity reports

- [AD user lockout review](active-directory/Export-SwpADUserLockoutReview.ps1): aggregate visible lockout states on an approved AD DS server. [Guide](https://shellweplay.vercel.app/scripts/ad-user-lockout-review).
- [Entra application fallback client review](entra-id/Export-SwpEntraAppFallbackClientReview.ps1): configured fallback client type for approved application IDs. [Guide](https://shellweplay.vercel.app/scripts/entra-app-fallback-client-review).

Both v1.0.0, Lab validation pending. Mocked fixtures added; exact-head CI pending. No live queries.

## December 8 identity reports

- [AD user delegation flag review](active-directory/Export-SwpADUserDelegationFlagReview.ps1): independent configured delegation flag counts in an authorized OU. [Guide](https://shellweplay.vercel.app/scripts/ad-user-delegation-flag-review).
- [Entra application requested permission review](entra-id/Export-SwpEntraAppRequestedPermissionReview.ps1): counts configured API permission entries for approved app registrations, not granted consent. [Guide](https://shellweplay.vercel.app/scripts/entra-app-requested-permission-review).

Both v1.0.0, Lab validation pending. Mocked fixtures added; no live directory access.

## December 9 identity reports

- [AD home directory coverage](active-directory/Export-SwpADHomeDirectoryCoverage.ps1): aggregate directory/drive configuration coverage.
- [Entra redirect URI platform coverage](entra-id/Export-SwpEntraAppRedirectUriCoverage.ps1): per-platform redirect counts for approved application IDs.

Both v1.0.0; Lab validation pending. Mocked fixtures added; exact-head CI pending.

## November 26 identity reports

| Script | Purpose | Guide | Validation |
| --- | --- | --- | --- |
| [Export-SwpADExpiringUserAccounts.ps1](active-directory/Export-SwpADExpiringUserAccounts.ps1) | Upcoming AD account expiration in a selected OU; not password expiry. | [AD account expiration](https://shellweplay.vercel.app/scripts/ad-expiring-user-accounts) | Lab validation pending |
| [Export-SwpEntraAppCredentialExpiry.ps1](entra-id/Export-SwpEntraAppCredentialExpiry.ps1) | Credential validity-end window across all visible current app registrations, regardless of creation date. | [Entra app credential expiry](https://shellweplay.vercel.app/scripts/entra-app-credential-expiry) | Lab validation pending |

## November 27, 2026 reports

| Script | Purpose | Website guide | Validation |
| --- | --- | --- | --- |
| [Export-SwpADPasswordNeverExpiresTotals.ps1](active-directory/Export-SwpADPasswordNeverExpiresTotals.ps1) | Count the password-never-expires flag in an authorized OU. | [Guide](https://shellweplay.vercel.app/scripts/ad-password-never-expires-totals) | Lab validation pending |
| [Export-SwpEntraEmployeeIdCoverage.ps1](entra-id/Export-SwpEntraEmployeeIdCoverage.ps1) | Check employee ID field presence for an approved roster without exporting values. | [Guide](https://shellweplay.vercel.app/scripts/entra-employee-id-coverage) | Lab validation pending |

Run the existing offline fixture suites above. No live lab results yet.


## December 18 identity reports

- [AD legacy workstation restriction coverage](https://shellweplay.vercel.app/scripts/ad-user-workstation-restriction-coverage): aggregate visible `userWorkstations` metadata in an approved OU. No computer names or account identities exported. Legacy inventory only, not effective logon access.
- [Entra exposed app role review](https://shellweplay.vercel.app/scripts/entra-app-exposed-role-review): counts configured app-role definitions for approved application object IDs, including enabled/disabled and allowed principal categories. No role values or assignments exported.

Both v1.0.0; Lab validation pending. Offline fixture cases authored; hosted checks pending. No live reads or writes.

## December 19 identity reports

- [AD direct group membership composition](active-directory/Export-SwpADGroupDirectMemberTypeReview.ps1): counts direct members by class for approved group GUIDs, not effective access. [Guide](https://shellweplay.vercel.app/scripts/ad-group-direct-member-type-review).
- [Entra preferred SSO mode review](entra-id/Export-SwpEntraServicePrincipalSsoModeReview.ps1): configured preferred mode for approved service principal IDs; missing values are not proof of no SSO. [Guide](https://shellweplay.vercel.app/scripts/entra-service-principal-sso-mode-review).

Both v1.0.0, Lab validation pending. Offline mocked cases added; hosted checks pending. No live directory access.


## December 20 identity reports

- [AD computed password expiry review](active-directory/Export-SwpADPasswordExpiryComputedReview.ps1): finite expiry and sentinel counts for an approved OU on an explicit AD DS server.
- [Entra service principal registration tenant review](entra-id/Export-SwpEntraServicePrincipalRegistrationTenantReview.ps1): same/other tenant classification for approved enterprise app IDs; not ownership or trust.

Both v1.0.0, Lab validation pending. Offline mock cases added; hosted validation required. No live reads or writes.


## December 21 identity reports

- [AD group manager resolution](active-directory/Export-SwpADGroupManagerResolution.ps1): classify visible managedBy target resolution for selected group GUIDs. [Guide](https://shellweplay.vercel.app/scripts/ad-group-manager-resolution).
- [Entra user provisioning error review](entra-id/Export-SwpEntraUserProvisioningErrorReview.ps1): count returned synchronization error metadata for an approved user roster without exporting conflicting values. [Guide](https://shellweplay.vercel.app/scripts/entra-user-provisioning-error-review).

Both v1.0.0; Lab validation pending. Offline fixtures authored; exact-head CI required. No live queries.


## December 22 identity reports

- [AD approximate logon timestamp review](active-directory/Export-SwpADLastLogonTimestampReview.ps1): count recent, older and unavailable or invalid replicated timestamp values in an approved OU. [Guide](https://shellweplay.vercel.app/scripts/ad-last-logon-timestamp-review).
- [Entra MFA registration review](entra-id/Export-SwpEntraMfaRegistrationReview.ps1): selected user registration/capability metadata, not MFA enforcement or actual usage. [Guide](https://shellweplay.vercel.app/scripts/entra-mfa-registration-review).

Both v1.0.0; Lab validation pending. Offline fixture cases authored; hosted checks required. No live directory access.

## December 25 identity reports

- [Export-SwpADSmartcardRequirementReview.ps1](active-directory/Export-SwpADSmartcardRequirementReview.ps1) — Count the smart-card-required UAC bit for visible users in an approved OU; no names or raw flags exported. Not proof of actual authentication. Windows PowerShell 5.1, RSAT, delegated reads. [Guide](https://shellweplay.vercel.app/scripts/ad-smartcard-requirement-review). Lab validation pending.
- [Export-SwpEntraGroupRoleAssignableReview.ps1](entra-id/Export-SwpEntraGroupRoleAssignableReview.ps1) — Report the role-assignable flag for approved group IDs using Graph v1.0; not actual role assignment or effective access. PowerShell 7, Microsoft.Graph.Authentication, delegated Group.ReadBasic.All; property visibility lab verification pending. [Guide](https://shellweplay.vercel.app/scripts/entra-group-role-assignable-review). Lab validation pending.

Both v1.0.0. Offline fixtures authored; hosted validation required. No live directory access.
