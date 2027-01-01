# Active Directory scripts

| Script | Purpose | Website guide |
| --- | --- | --- |
| [Export-SwpADServiceAccounts.ps1](Export-SwpADServiceAccounts.ps1) | Export user-based service accounts and literal LDAP owner details. | [Service-account report](https://shellweplay.vercel.app/scripts/export-ad-service-accounts) |
| [Get-ADGroupTypeCount.ps1](Get-ADGroupTypeCount.ps1) | Count security and distribution groups in a selected scope. | [AD group counts](https://shellweplay.vercel.app/scripts/count-ad-groups) |

## Export AD service-account users

[Export-SwpADServiceAccounts.ps1](Export-SwpADServiceAccounts.ps1) exports enabled and disabled AD user accounts from a designated Service Accounts OU. By default, it includes child OUs.

**Validation: live Active Directory testing is pending.** The source has received static review, but PowerShell runtime execution has not yet been verified.

### Scope and requirements

OU placement defines which accounts are reported. The script does not detect whether an account actually runs a service. It covers user-based accounts; standalone and group managed service accounts (sMSAs/gMSAs) are outside its scope.

The script is read-only in Active Directory and creates a local CSV report. It uses the current Windows credentials and requires:

- Windows PowerShell 5.1.
- The `ActiveDirectory` module, available through RSAT.
- Network access to AD and permission to read the relevant objects and attributes.
- Permission to create or write the output folder.

### Run the script

Run these examples from the repository root. All domain values below use the `mylab.dev` lab.

```powershell
# Use OU=Service Accounts,DC=mylab,DC=dev and include child OUs.
# Write the report to a Reports folder in the current directory.
.\active-directory\Export-SwpADServiceAccounts.ps1

# Specify the lab scope and output folder; show the selected controller.
.\active-directory\Export-SwpADServiceAccounts.ps1 `
    -Server 'mylab.dev' `
    -SearchBase 'OU=Service Accounts,DC=mylab,DC=dev' `
    -OutputDirectory 'C:\Reports' `
    -Verbose

# Query one controller and include only users directly in the selected OU.
.\active-directory\Export-SwpADServiceAccounts.ps1 `
    -Server 'dc01.mylab.dev' `
    -SearchScope OneLevel

# Read the complete embedded help.
Get-Help .\active-directory\Export-SwpADServiceAccounts.ps1 -Full
```

`SearchScope` accepts `Subtree` (the default) or `OneLevel`. One controller is selected for the run and used for both the account query and owner lookups. Repeated owner DNs are resolved once and cached.

### CSV fields

| Column | Meaning |
| --- | --- |
| `SamAccountName` | The account's AD logon name. |
| `CreatedDate` | The object's `whenCreated` timestamp, converted to UTC ISO 8601 format. |
| `Enabled` | Whether the user account is enabled. |
| `OU` | The immediate parent distinguished name, preserving the actual child OU path. |
| `Owner` | The literal LDAP `owner` value, as a distinguished name. |
| `OwnerDisplayName` | The referenced object's `displayName`, when returned. |
| `OwnerResolutionStatus` | The result of reading and resolving the owner, as described below. |

### What owner means

This script reads the exact LDAP attribute **`owner`**. Its use on user objects depends on the directory schema. It is separate from the owner shown on the object's **Security** tab, separate from `managedBy`, and does not establish who created the account.

A blank result can mean the attribute is unset, inapplicable, or unreadable. It is not proof that the account has no responsible owner. See Microsoft's [Owner attribute documentation](https://learn.microsoft.com/en-us/windows/win32/adschema/a-owner).

| Status | Meaning |
| --- | --- |
| `NotReturned` | No nonblank `owner` value was returned. |
| `Resolved` | The owner DN was resolved and a nonblank `displayName` was returned. |
| `DisplayNameNotReturned` | The owner object was resolved, but no nonblank `displayName` was returned. |
| `Unresolved` | The owner lookup failed on the selected controller. The raw owner DN is retained. |

An owner in another domain may not resolve through the selected controller. `Unresolved` does not establish that the referenced object has been deleted.

### Output behavior

The script creates a UTF-8 CSV named `ServiceAccounts_yyyy-MM-dd.csv`, using the local run date. If that filename already exists, it adds an `HHmmssfff` time suffix. Existing files are not overwritten.

Rows are sorted by `SamAccountName`. The account query and report preparation finish before export begins. If the initial query fails or finds no users, no CSV is created. Individual owner lookup failures retain the account row and record an `Unresolved` status.

After a successful export, the script displays the row count and file path, then returns the CSV file object to the PowerShell pipeline.

## Count AD groups

[Get-ADGroupTypeCount.ps1](Get-ADGroupTypeCount.ps1) counts security and distribution groups with one paged, subtree query. It counts each group as it arrives, without expanding membership or retaining the full set of group objects.

**Validation: live Active Directory and PowerShell compatibility testing are pending.** This preview is intended for Windows PowerShell 5.1, or PowerShell 7 on Windows with a compatible `ActiveDirectory` module. It requires read access to the selected scope and network access to a domain controller.

### Parameters and examples

| Parameter | Behavior |
| --- | --- |
| `Server` | Optional controller; normal AD discovery is used when omitted. Subsequent reads use the same responding controller. |
| `SearchBase` | Optional OU/container DN, including children. Defaults to the selected controller's default naming context. |
| `CsvPath` | Optional new CSV filename. The parent folder must already exist; existing files are never overwritten. |

Run from the repository root, replacing these `mylab.dev` examples with your lab values:

```powershell
# Return totals for one lab OU and its children.
.\active-directory\Get-ADGroupTypeCount.ps1 `
    -Server 'dc01.mylab.dev' `
    -SearchBase 'OU=Lab,DC=mylab,DC=dev'

# Also save the totals to a new CSV in the current directory.
.\active-directory\Get-ADGroupTypeCount.ps1 `
    -Server 'dc01.mylab.dev' `
    -SearchBase 'OU=Lab,DC=mylab,DC=dev' `
    -CsvPath '.\GroupCounts.csv'
```

The result contains `Server`, `SearchBase`, `Security`, `Distribution`, `Total`, `StartedAt`, `CompletedAt`, and `ElapsedSeconds`. A query failure or unexpected group category aborts the result, so partial counts are not reported as complete.

Counts cover readable groups within the chosen scope during the query. They are not a forest-wide or atomic snapshot. The script makes no AD changes, but large reads consume domain-controller resources; begin with a small lab OU.
## November 2026 launch reports

Each AD report requires one explicit, approved OU. One-level search is the default; subtree is opt-in. Reports use delegated read permissions and export local aggregates, not individual account identifiers.

| Script | Purpose | Website guide |
| --- | --- | --- |
| [`Export-SwpADProfileCompleteness.ps1`](Export-SwpADProfileCompleteness.ps1) | Count populated department, office, title, and company fields for visible user objects in an OU. | [Guide](https://shellweplay.vercel.app/scripts/ad-profile-completeness) |
| [`Export-SwpADGroupDocumentationCoverage.ps1`](Export-SwpADGroupDocumentationCoverage.ps1) | Count how many visible groups have a description and a managed-by reference, without exposing either field. | [Guide](https://shellweplay.vercel.app/scripts/ad-group-documentation-coverage) |
| [`Export-SwpADAccountStateTotals.ps1`](Export-SwpADAccountStateTotals.ps1) | Summarize enabled, disabled, and unknown states for visible user objects in an OU. | [Guide](https://shellweplay.vercel.app/scripts/ad-account-state-totals) |
| [`Export-SwpADAccountCreationTrend.ps1`](Export-SwpADAccountCreationTrend.ps1) | Count currently visible accounts by UTC creation month within a configurable recent window. | [Guide](https://shellweplay.vercel.app/scripts/ad-account-creation-trend) |
| [`Export-SwpADAccountExpiryBuckets.ps1`](Export-SwpADAccountExpiryBuckets.ps1) | Bucket visible user objects by configured AD account-expiration time, without exposing identities. | [Guide](https://shellweplay.vercel.app/scripts/ad-account-expiry-buckets) |
| [`Export-SwpADDepartmentDistribution.ps1`](Export-SwpADDepartmentDistribution.ps1) | Count visible users mapped to administrator-supplied department labels; all other values stay aggregated. | [Guide](https://shellweplay.vercel.app/scripts/ad-department-distribution) |
| [`Export-SwpADOfficeDistribution.ps1`](Export-SwpADOfficeDistribution.ps1) | Count visible users mapped to administrator-supplied office labels; all other values stay aggregated. | [Guide](https://shellweplay.vercel.app/scripts/ad-office-distribution) |
| [`Export-SwpADDuplicateMailCounts.ps1`](Export-SwpADDuplicateMailCounts.ps1) | Count duplicates in the visible mail field without revealing any values or account identities. | [Guide](https://shellweplay.vercel.app/scripts/ad-duplicate-mail-counts) |
| [`Export-SwpADDuplicateEmployeeIdCounts.ps1`](Export-SwpADDuplicateEmployeeIdCounts.ps1) | Count duplicates in the visible employee ID field without revealing any values or account identities. | [Guide](https://shellweplay.vercel.app/scripts/ad-duplicate-employee-id-counts) |
| [`Export-SwpADEmployeeTypeCoverage.ps1`](Export-SwpADEmployeeTypeCoverage.ps1) | Measure how many user objects have a known, other, or unspecified employee classification against an approved list. | [Guide](https://shellweplay.vercel.app/scripts/ad-employee-type-coverage) |

Live directory validation is pending. Do not infer a complete inventory or use these reports alone to change identity state.

## Targeted reporting utilities

Use a known, authorized domain controller and explicitly approved inputs. Use a new output path for each run.
A report covers only the selected server and visible objects. It is not authorization to change anything.

- [Roster status](Export-SwpADUserRosterStatus.ps1): one sAMAccountName per text line; bounded batch size; “NotFound” applies to the selected search base, while “LookupFailed” means the query did not complete.
- [adminCount review](Export-SwpADAdminCountReview.ps1): a CSV with a SamAccountName header and approved group DNs or SIDs. Recursive comparison can include nested members, but a non-match is not an effective-permissions or AdminSDHolder assessment.
- [Group Notes search](Find-SwpADGroupsByNote.ps1): literal substring query within an OU; exports matching group names and timestamps, not Notes.
- [Group attributes](Export-SwpADGroupAttributes.ps1): one or more OUs, standard schema only, overlapping results deduplicated. Add `-IncludeNotes` only when the report is approved to include that text.

Output is confidential. For machine joins, note that formula-like text is prefixed with an apostrophe for safer spreadsheet handling. Keep lab validation separate from offline fixture results.

## Manager reference coverage

[Export-SwpADManagerReferenceCoverage.ps1](Export-SwpADManagerReferenceCoverage.ps1) counts nonblank and missing/unreturned manager references among visible user objects. Windows PowerShell 5.1, RSAT and OU/attribute read access required. OneLevel by default; Subtree is explicit. Use `-SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory './Reports'` with an existing folder. Local UTF-8 timestamped CSV: Field, Present, MissingOrNotVisible, Total. No manager resolution or actual manager DNs exported. Presence is not proof of reporting accuracy. Lab validation pending.


## November 29 — password age review

[Export-SwpADPasswordAgeReview.ps1](Export-SwpADPasswordAgeReview.ps1) — Counts recorded password-set age in one authorized OU. Windows PowerShell 5.1, RSAT ActiveDirectory and read access. Default 90 elapsed days; zero, older, newer and unknown are separate buckets. No identities or password values exported. Zero does not prove a password was never assigned; age is not inactivity or expiry. Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/ad-password-age-review).

## November 30 — user SPN coverage

[Export-SwpADUserSpnCoverage.ps1](Export-SwpADUserSpnCoverage.ps1) counts visible user objects with SPNs by enabled state in one authorized OU. Windows PowerShell 5.1, RSAT and delegated attribute read access; no SPN strings or names exported. OneLevel default, Subtree explicit. CSV: Bucket, Count, ReportAsOfUtc. Missing or not visible is not proof of absence; SPNs do not establish actual service usage or effective access. Lab validation pending. See embedded help for mylab.dev example.

## December 1 — UPN suffix coverage

[Export-SwpADUpnSuffixCoverage.ps1](Export-SwpADUpnSuffixCoverage.ps1) counts approved suffix, other suffix, unexpected shape and missing/unreturned UPN values in one authorized OU. Windows PowerShell 5.1, RSAT and read access. Supply `-ApprovedSuffix 'mylab.dev'`, `-SearchBase 'OU=Lab,DC=mylab,DC=dev'` and existing output directory. No names or suffixes exported. Simple shape check only; does not establish valid sign-in, uniqueness or verified domains. Lab validation pending.

## December 2 — group scope distribution

[Export-SwpADGroupScopeDistribution.ps1](Export-SwpADGroupScopeDistribution.ps1) counts the 12 combinations of Global, Universal, DomainLocal or Unknown scope and Security, Distribution or Unknown category in an approved OU. Windows PowerShell 5.1 and RSAT ActiveDirectory; delegated OU/groupType reads. CSV: GroupScope, GroupCategory, Count, ReportAsOfUtc. No names or member data; not effective access. Lab validation pending. See embedded help for mylab.dev examples.

## December 3 — user SID history coverage

[Export-SwpADUserSidHistoryCoverage.ps1](Export-SwpADUserSidHistoryCoverage.ps1) counts users with visible SIDHistory by enabled state. Windows PowerShell 5.1, RSAT and delegated OU/attribute read access. OneLevel by default, Subtree explicit. CSV: Bucket, Count, ReportAsOfUtc. No SID values or identities exported; presence is not proof of effective access or misuse. Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/ad-user-sid-history-coverage).

## December 4 report

- [Export-SwpADPrimaryGroupCoverage.ps1](Export-SwpADPrimaryGroupCoverage.ps1) — Count visible user primary group RID classifications without exporting account identities. [Guide](https://shellweplay.vercel.app/scripts/ad-primary-group-coverage). Lab validation pending.

## Post-Quantum Identity Readiness

[Kerberos encryption configuration review](Export-SwpADKerberosEncryptionReview.ps1): aggregate user-object configured masks and SPN presence within an explicit OU. Missing, zero and other bits are distinct; no actual encryption usage or PQC proof. Windows PowerShell 5.1 / RSAT; lab validation pending.

## December 6 — account-level logon script coverage

[Export-SwpADLogonScriptCoverage.ps1](Export-SwpADLogonScriptCoverage.ps1) counts configured, blank, missing/unreadable and invalid scriptPath values in an approved OU; no actual paths or identities exported. Windows PowerShell 5.1, RSAT and delegated read access. Configuration is not runtime evidence; no GPO inspection. Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/ad-logon-script-coverage).
## December 5: AD user description coverage

[Export-SwpADUserDescriptionCoverage.ps1](Export-SwpADUserDescriptionCoverage.ps1) — v1.0.0. Count populated, blank, missing/not visible and invalid user descriptions in an authorized OU. No account identities or descriptions exported. OneLevel by default; optional Subtree. Windows PowerShell 5.1, RSAT and delegated read access. Four UTC-stamped aggregate rows, including zero counts. Existing protected output folder; no overwrite. Presence does not establish documentation accuracy. Lab validation pending; offline fixtures added.

```powershell
.\Export-SwpADUserDescriptionCoverage.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -OutputDirectory '.\Reports'
```

## December 7 — AD user lockout review

[Export-SwpADUserLockoutReview.ps1](Export-SwpADUserLockoutReview.ps1) v1.0.0: aggregate visible user lockout states (LockedOut, NotLockedOut, Unknown) in an approved OU on an explicitly chosen AD DS server. Windows PowerShell 5.1, RSAT ActiveDirectory and delegated user/computed-state reads. OneLevel default; Subtree explicit. CSV: Bucket, Count, ReportAsOfUtc; no identities or lockout history. State can change during collection and differ by server. Lab validation pending. See embedded mylab.dev example.

## December 8 — user delegation flags

[Export-SwpADUserDelegationFlagReview.ps1](Export-SwpADUserDelegationFlagReview.ps1) counts three independent userAccountControl flags (TrustedForDelegation, AccountNotDelegated, TrustedToAuthForDelegation) as Set, Clear or Unknown. Nine rows, including zero counts. Counts across different flags overlap. Windows PowerShell 5.1, RSAT, delegated OU and attribute read access. OneLevel default, Subtree explicit. No identities or masks exported; not a complete delegation inventory or actual Kerberos usage. Lab validation pending.

```powershell
.\Export-SwpADUserDelegationFlagReview.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -OutputDirectory '.\Reports'
```

## December 9 — AD home directory coverage

[Export-SwpADHomeDirectoryCoverage.ps1](Export-SwpADHomeDirectoryCoverage.ps1) — Count Both, DirectoryOnly, DriveOnly, NeitherVisible and Invalid configurations in an approved OU. Windows PowerShell 5.1, RSAT and delegated homeDirectory/homeDrive reads. No account identities or paths; no share or actual mapping checks. Lab validation pending.

## Upcoming AD user-account expiration (v1.0.0)

[Export-SwpADExpiringUserAccounts.ps1](Export-SwpADExpiringUserAccounts.ps1) is a read-only Windows PowerShell 5.1/RSAT report using the current Windows identity and a caller-selected DC FQDN and OU DN. It uses the raw accountExpires FILETIME filter and rechecks returned dates. Zero and Int64.MaxValue mean never expires. Already-expired accounts are outside this future window; this is not password expiration or a sign-in test. Lab validation pending.

```powershell
.\active-directory\Export-SwpADExpiringUserAccounts.ps1 -Server 'dc01.mylab.dev' -SearchBase 'OU=Lab,DC=mylab,DC=dev' -DaysAhead 30 -CsvDirectory 'C:\Reports'
```

Defaults: 30 days, Subtree, both enabled and disabled. Optional EnabledOnly, OneLevel, MaxRecords and PageSize. The dated UTF-8 AD_ExpiringUserAccounts_yyyy-MM-dd.csv is created only after the query completes, never overwritten, and header-only if empty. Fields and limitations are in the script help; all dates use UTC, days are fractional. A bound exceeded or invalid returned candidate fails the report. The report cannot see unreadable attributes and is not a forest inventory. Validate known expiration dates (including both never-expire sentinels), OU scope and disabled accounts in a lab.

Reference: [accountExpires](https://learn.microsoft.com/en-us/windows/win32/adschema/a-accountexpires) and [Get-ADUser](https://learn.microsoft.com/en-us/powershell/module/activedirectory/get-aduser).

## Password-never-expires flag totals (v1.0.0)

[Export-SwpADPasswordNeverExpiresTotals.ps1](Export-SwpADPasswordNeverExpiresTotals.ps1) counts the flag by NeverExpires, FlagNotSet and Unknown, including disabled users. It is not an effective password-expiry or compliance report. No account identifiers are exported. Lab validation pending.

```powershell
./Export-SwpADPasswordNeverExpiresTotals.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory './Reports'
```


## December 18 identity reports

- [AD legacy workstation restriction coverage](https://shellweplay.vercel.app/scripts/ad-user-workstation-restriction-coverage): aggregate visible `userWorkstations` metadata in an approved OU. No computer names or account identities exported. Legacy inventory only, not effective logon access.

Both v1.0.0; Lab validation pending. Offline fixture cases authored; hosted checks pending. No live reads or writes.

## December 19 — direct group membership composition (v1.0.0)

[Export-SwpADGroupDirectMemberTypeReview.ps1](Export-SwpADGroupDirectMemberTypeReview.ps1) counts returned direct members by object class for 1–250 approved group GUIDs on an explicit AD DS server. No member identities, recursive expansion or directory writes. Primary-group-only and transitive membership are not included; ADWS/cross-domain resolution errors abort before export. Windows PowerShell 5.1, RSAT and delegated read access. Lab validation pending.

```powershell
./Export-SwpADGroupDirectMemberTypeReview.ps1 -GroupId '22222222-2222-4222-8222-222222222222' -Server 'dc01.mylab.dev' -OutputDirectory './Reports'
```

Dated UTF-8 CSV includes GroupObjectId, ReturnedMemberCount, UserCount, NestedGroupCount, ComputerCount, OtherClassCount, UnknownClassCount, ReportAsOfUtc. A zero result is not proof of no access. [Microsoft reference](https://learn.microsoft.com/powershell/module/activedirectory/get-adgroupmember).


## December 20 — DC-computed password expiry review

[`Export-SwpADPasswordExpiryComputedReview.ps1`](Export-SwpADPasswordExpiryComputedReview.ps1): scoped aggregate counts by constructed expiry time, not account expiry or password age. Explicit AD DS server and OU required. UTC window, zero/max FILETIME sentinels and unknown values distinct. Read-only, local UTF-8 CSV; Lab validation pending. [Guide](https://shellweplay.vercel.app/scripts/ad-password-expiry-computed-review).


### Group manager reference resolution

[Export-SwpADGroupManagerResolution.ps1](Export-SwpADGroupManagerResolution.ps1) — selected group GUIDs, literal managedBy target read on the same approved server, cached resolution and explicit unresolved status. No target DN or name in the CSV. Windows PowerShell 5.1; RSAT and delegated reads. [Guide](https://shellweplay.vercel.app/scripts/ad-group-manager-resolution). Lab validation pending.


## December 22 identity reports

- [AD approximate logon timestamp review](Export-SwpADLastLogonTimestampReview.ps1): count recent, older and unavailable or invalid replicated timestamp values in an approved OU. [Guide](https://shellweplay.vercel.app/scripts/ad-last-logon-timestamp-review).

Both v1.0.0; Lab validation pending. Offline fixture cases authored; hosted checks required. No live directory access.

### Smart-card requirement review

[Export-SwpADSmartcardRequirementReview.ps1](Export-SwpADSmartcardRequirementReview.ps1) — Count the smart-card-required UAC bit for visible users in an approved OU; no names or raw flags exported. Not proof of actual authentication. Windows PowerShell 5.1, RSAT, delegated reads. [Guide](https://shellweplay.vercel.app/scripts/ad-smartcard-requirement-review). Lab validation pending.
