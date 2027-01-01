#requires -Version 5.1
[CmdletBinding()]
param(
    [string]$SourceDirectory = (Join-Path (Split-Path $PSScriptRoot) 'active-directory')
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (Get-Module ActiveDirectory) { throw 'Run fixture tests in a fresh PowerShell process.' }

function Assert-Equal {
    param($Actual, $Expected, [string]$Label)
    if ($Actual -cne $Expected) {
        throw "${Label}: expected [$Expected], got [$Actual]."
    }
}

function Invoke-Report {
    param([string]$Name, [hashtable]$Arguments = @{})
    $reportPath = Join-Path $SourceDirectory ('Export-SwpAD' + $Name + '.ps1')
    $base = @{ SearchBase = 'OU=Lab,DC=example,DC=test'; OutputDirectory = $output }
    $result = & $reportPath @base @Arguments
    if ($result -isnot [System.IO.FileInfo]) { throw "Expected one CSV file for $Name." }
    if ($result.Name -notmatch '-\d{8}T\d{9}Z\.csv$') { throw "Missing UTC timestamp: $($result.Name)." }
    $script:lastFile = $result.FullName
    Import-Csv -LiteralPath $result.FullName
}

function Assert-Bucket {
    param([object[]]$Rows, [string]$Column, [string]$Name, [int]$Count)
    $match = @($Rows | Where-Object { $_.$Column -ceq $Name })
    Assert-Equal $match.Count 1 "$Column/$Name row count"
    Assert-Equal $match[0].Count $Count "$Column/$Name count"
}

$previousModulePath = $env:PSModulePath
$fixture = Join-Path ([System.IO.Path]::GetTempPath()) ('swp-ad-fixtures-' + [guid]::NewGuid().ToString('N'))
$output = Join-Path $fixture 'reports'
$fakeModule = Join-Path $fixture 'ActiveDirectory'
try {
    $null = New-Item -ItemType Directory -Path $output, $fakeModule
    @'
function Get-ADUser {
    [CmdletBinding()]
    param($Filter, $SearchBase, $SearchScope, $ResultPageSize, $Properties, $Server)
    $global:SwpAdLastQuery = $PSBoundParameters
    if ($global:SwpAdQueryFailure) {
        $global:SwpAdUsers[0]
        throw 'Synthetic directory query failure'
    }
    $global:SwpAdUsers
}
function Get-ADGroup {
    [CmdletBinding()]
    param($Filter, $SearchBase, $SearchScope, $ResultPageSize, $Properties, $Server, $Identity)
    $global:SwpAdLastQuery = $PSBoundParameters
    if ($PSBoundParameters.ContainsKey('Identity')) {
        if ($global:SwpAdManagerGroupFail) { throw 'Synthetic group lookup failure' }
        return [pscustomobject]@{ObjectGUID=$Identity; managedBy=$global:SwpAdManagerDn}
    }
    $global:SwpAdGroups
}
function Get-ADObject {
    [CmdletBinding()]
    param($Identity, $Server)
    if ($Server -ne 'dc01.mylab.dev' -or $Identity -ne $global:SwpAdManagerDn) { throw 'Unexpected reference query' }
    $global:SwpAdManagerCalls++
    if ($global:SwpAdManagerFail) { throw 'Synthetic target lookup failure' }
    [pscustomobject]@{objectClass=$global:SwpAdManagerClass}
}
function Get-ADGroupMember {
    [CmdletBinding()]
    param($Identity, $Server, [switch]$Recursive)
    if ($Recursive -or $Server -ne 'dc01.mylab.dev') { throw 'Unexpected membership query scope' }
    $global:SwpAdMemberCalls++
    $global:SwpAdMembers
    if ($global:SwpAdMemberFail) { throw 'Synthetic membership query failure' }
}
Export-ModuleMember -Function Get-ADUser, Get-ADGroup, Get-ADGroupMember, Get-ADObject
'@ | Set-Content -LiteralPath (Join-Path $fakeModule 'ActiveDirectory.psm1') -Encoding ASCII
    $env:PSModulePath = $fixture + [System.IO.Path]::PathSeparator + $previousModulePath

    $utcNow = [datetime]::UtcNow
    $global:SwpAdQueryFailure = $false
    $global:SwpAdLastQuery = $null
    $global:SwpAdUsers = @(
        [pscustomobject]@{
            Enabled = $true; PasswordNeverExpires = $true; sIDHistory = @('S-1-5-21-111-222-333-1001','S-1-5-21-111-222-333-1002'); servicePrincipalName = @('HTTP/lab.mylab.dev','HOST/lab.mylab.dev'); whenCreated = $utcNow; pwdLastSet = 0L
            AccountExpirationDate = $utcNow.AddDays(-1); accountExpires = 12345L
            Manager = 'CN=Never Export'; Department = ' Lab North '; Office = '=1+1'; Title = 'Tech'; Company = 'Lab'
            mail = ' hidden@example.test '; EmployeeID = '-secret1'; employeeType = 'Employee'
        }
        [pscustomobject]@{
            Enabled = $false; PasswordNeverExpires = $true; sIDHistory = 'S-1-5-21-111-222-333-1003'; servicePrincipalName = 'HTTP/disabled.mylab.dev'; whenCreated = $utcNow.AddYears(-2); pwdLastSet = $utcNow.AddDays(-120).ToFileTimeUtc()
            AccountExpirationDate = $utcNow.AddDays(2); accountExpires = 12346L
            Department = 'lab north'; Office = 'Annex'; Title = ' '; Company = 'Lab'
            mail = 'HIDDEN@example.test'; EmployeeID = ' -SECRET1 '; employeeType = 'Temp'
        }
        [pscustomobject]@{
            Enabled = $true; PasswordNeverExpires = $false; whenCreated = $utcNow.AddDays(70); pwdLastSet = $utcNow.AddDays(-5).ToFileTimeUtc()
            AccountExpirationDate = $utcNow.AddDays(70); accountExpires = 12347L
            Department = 'Another'; Office = '=1+1'; Title = 'Temp'; Company = ' '
            mail = 'else@example.test'; EmployeeID = '001'; employeeType = ' contractor '
        }
        [pscustomobject]@{ Enabled = $null; sIDHistory = 'S-1-5-21-111-222-333-1004'; servicePrincipalName = @('HTTP/unknown.mylab.dev'); accountExpires = [int64]::MaxValue; Department = ' ' }
        [pscustomobject]@{ accountExpires = 8000L }
    )
    $global:SwpAdGroups = @(
        [pscustomobject]@{ Description = '=do not write'; ManagedBy = 'CN=Never Export'; GroupScope = 'Global'; GroupCategory = 'Security' }
        [pscustomobject]@{ Description = ' '; GroupScope = 'Universal'; GroupCategory = 'Distribution' }
    )

    $expected = @{
        AccountCreationTrend = 6; AccountExpiryBuckets = 5; AccountStateTotals = 3
        DepartmentDistribution = 4; DuplicateEmployeeIdCounts = 1; DuplicateMailCounts = 1
        EmployeeTypeCoverage = 3; GroupDocumentationCoverage = 2; OfficeDistribution = 4
        ProfileCompleteness = 4; PasswordNeverExpiresTotals = 3; ManagerReferenceCoverage = 1; PasswordAgeReview = 4; UserSpnCoverage = 4; UserSidHistoryCoverage = 4; GroupScopeDistribution = 12
    }
    foreach ($name in ($expected.Keys | Sort-Object)) {
        $fileName = Join-Path $SourceDirectory ('Export-SwpAD' + $name + '.ps1')
        $tokens = $null
        $parseErrors = $null
        $ast = [Management.Automation.Language.Parser]::ParseFile($fileName, [ref]$tokens, [ref]$parseErrors)
        Assert-Equal @($parseErrors).Count 0 "$name parse errors"
        $directoryCommands = @($ast.FindAll({
            param($node)
            $node -is [Management.Automation.Language.CommandAst] -and $node.GetCommandName() -match '-AD'
        }, $true) | ForEach-Object { $_.GetCommandName() })
        $expectedCommand = if ($name -in @('GroupDocumentationCoverage','GroupScopeDistribution')) { 'Get-ADGroup' } else { 'Get-ADUser' }
        Assert-Equal ($directoryCommands -join ',') $expectedCommand "$name directory commands"
        $arguments = @{}
        switch ($name) {
            'AccountCreationTrend' { $arguments.Months = 4 }
            'AccountExpiryBuckets' { $arguments.DaysAhead = 30 }
            'DepartmentDistribution' { $arguments.Labels = @('Lab North','Lab South') }
            'OfficeDistribution' { $arguments.Labels = @('=1+1','Annex') }
            'EmployeeTypeCoverage' { $arguments.ApprovedValues = @('Employee','Contractor') }
            'GroupDocumentationCoverage' {
                $arguments.SearchScope = 'Subtree'
                $arguments.Server = 'dc1.example.test'
            }
        }

        $rows = @(Invoke-Report $name $arguments)
        Assert-Equal $rows.Count $expected[$name] "$name CSV rows"
        Assert-Equal $global:SwpAdLastQuery['SearchBase'] 'OU=Lab,DC=example,DC=test' "$name search base"
        Assert-Equal $global:SwpAdLastQuery['ResultPageSize'] 500 "$name page size"
        Assert-Equal $global:SwpAdLastQuery['Filter'] '*' "$name scoped filter"
        if ($name -eq 'GroupDocumentationCoverage') {
            Assert-Equal $global:SwpAdLastQuery['SearchScope'] 'Subtree' 'Explicit subtree'
            Assert-Equal $global:SwpAdLastQuery['Server'] 'dc1.example.test' 'Explicit server'
        }
        else {
            Assert-Equal $global:SwpAdLastQuery['SearchScope'] 'OneLevel' "$name default scope"
            Assert-Equal $global:SwpAdLastQuery.ContainsKey('Server') $false "$name default server"
        }
        switch ($name) {
            'AccountCreationTrend' {
                Assert-Bucket $rows PeriodUtc ($utcNow.ToString('yyyy-MM', [Globalization.CultureInfo]::InvariantCulture)) 1
                Assert-Bucket $rows PeriodUtc Earlier 1
                Assert-Bucket $rows PeriodUtc Unknown 3
            }
            'AccountExpiryBuckets' {
                foreach ($bucket in @('Expired','DueWithinWindow','Later','NoExpiryOrNotVisible','Unknown')) {
                    Assert-Bucket $rows Bucket $bucket 1
                }
            }
            'AccountStateTotals' {
                Assert-Bucket $rows State Enabled 2
                Assert-Bucket $rows State Disabled 1
                Assert-Bucket $rows State Unknown 2
            }
            'PasswordNeverExpiresTotals' {
                Assert-Bucket $rows State NeverExpires 2
                Assert-Bucket $rows State FlagNotSet 1
                Assert-Bucket $rows State Unknown 2
                Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'PasswordNeverExpires' 'Explicit flag selection'
            }
            'DepartmentDistribution' {
                Assert-Bucket $rows Label 'Lab North' 2
                Assert-Bucket $rows Label 'Lab South' 0
                Assert-Bucket $rows Bucket Other 1
                Assert-Bucket $rows Bucket MissingOrNotVisible 2
            }
            'OfficeDistribution' {
                Assert-Bucket $rows Label "'=1+1" 2
                Assert-Bucket $rows Label 'Annex' 1
                Assert-Bucket $rows Bucket MissingOrNotVisible 2
            }
            { $_ -in 'DuplicateEmployeeIdCounts','DuplicateMailCounts' } {
                Assert-Equal $rows[0].PopulatedObjects 3 "$name populated"
                Assert-Equal $rows[0].MissingOrNotVisible 2 "$name missing"
                Assert-Equal $rows[0].DuplicateValues 1 "$name groups"
                Assert-Equal $rows[0].ObjectsWithDuplicateValue 2 "$name affected"
            }
            'EmployeeTypeCoverage' {
                Assert-Bucket $rows Bucket Recognized 2
                Assert-Bucket $rows Bucket Other 1
                Assert-Bucket $rows Bucket MissingOrNotVisible 2
            }
            'GroupDocumentationCoverage' {
                foreach ($row in $rows) {
                    Assert-Equal $row.Present 1 'Group field present'
                    Assert-Equal $row.MissingOrNotVisible 1 'Group field missing'
                    Assert-Equal $row.Total 2 'Group population'
                }
            }
            'ManagerReferenceCoverage' {
                Assert-Equal $rows[0].Field Manager 'Manager field'
                Assert-Equal $rows[0].Present 1 'Manager present'
                Assert-Equal $rows[0].MissingOrNotVisible 4 'Manager missing'
                Assert-Equal $rows[0].Total 5 'Manager population'
            }
            'GroupScopeDistribution' {
                Assert-Equal ($rows | Where-Object { $_.GroupScope -eq 'Global' -and $_.GroupCategory -eq 'Security' }).Count 1 'Global/security count'
                Assert-Equal ($rows | Where-Object { $_.GroupScope -eq 'Universal' -and $_.GroupCategory -eq 'Distribution' }).Count 1 'Universal/distribution count'
                Assert-Equal ($rows | Where-Object { $_.GroupScope -eq 'Unknown' -and $_.GroupCategory -eq 'Unknown' }).Count 0 'Unknown count'
                Assert-Equal ($rows | Measure-Object -Property Count -Sum).Sum 2 'Total groups'
            }
            'UserSidHistoryCoverage' {
                Assert-Bucket $rows Bucket PresentEnabled 1
                Assert-Bucket $rows Bucket PresentDisabled 1
                Assert-Bucket $rows Bucket PresentStateUnknown 1
                Assert-Bucket $rows Bucket MissingOrNotVisible 2
                Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'sIDHistory' 'Explicit SID history selection'
            }
            'UserSpnCoverage' {
                Assert-Bucket $rows Bucket PresentEnabled 1
                Assert-Bucket $rows Bucket PresentDisabled 1
                Assert-Bucket $rows Bucket PresentStateUnknown 1
                Assert-Bucket $rows Bucket MissingOrNotVisible 2
                Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'servicePrincipalName' 'Explicit SPN selection'
            }
            'PasswordAgeReview' {
                Assert-Bucket $rows Bucket Zero 1
                Assert-Bucket $rows Bucket AtOrAboveThreshold 1
                Assert-Bucket $rows Bucket BelowThreshold 1
                Assert-Bucket $rows Bucket Unknown 2
                Assert-Equal $rows[0].AgeDays 90 'Age threshold'
            }
            'ProfileCompleteness' {
                $department = $rows | Where-Object Field -eq Department
                Assert-Equal $department.Present 3 'Department present'
                Assert-Equal $department.MissingOrNotVisible 2 'Department missing'
                Assert-Equal $department.Total 5 'Department population'
            }
        }

        $csvText = Get-Content -LiteralPath $script:lastFile -Raw
        if ($csvText -match 'S-1-5-21-111-222-333|HTTP/|HOST/|hidden@example|secret1|CN=Never Export|=do not write|"Another"') {
            throw "Source attribute leaked in $name."
        }
        Write-Host "PASS $name"
    }

    # December 1: parse and check directory commands before testing classification.
    $upnPath = Join-Path $SourceDirectory 'Export-SwpADUpnSuffixCoverage.ps1'
    $tokens = $null; $parseErrors = $null
    $upnAst = [Management.Automation.Language.Parser]::ParseFile($upnPath, [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'UPN parser errors'
    $upnCommands = @($upnAst.FindAll({
        param($node)
        $node -is [Management.Automation.Language.CommandAst] -and $node.GetCommandName() -match '-AD'
    }, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($upnCommands -join ',') 'Get-ADUser' 'UPN read-only directory commands'
    # Classify suffixes without exporting any UPN values.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ UserPrincipalName = 'hidden@MYLAB.DEV' }
        [pscustomobject]@{ UserPrincipalName = 'other@elsewhere.test' }
        [pscustomobject]@{ UserPrincipalName = 'broken@@mylab.dev' }
        [pscustomobject]@{ UserPrincipalName = ' ' }
        [pscustomobject]@{}
    )
    $suffixRows = @(Invoke-Report UpnSuffixCoverage @{ApprovedSuffix = @('mylab.dev')})
    Assert-Bucket $suffixRows Bucket ApprovedSuffix 1
    Assert-Bucket $suffixRows Bucket OtherSuffix 1
    Assert-Bucket $suffixRows Bucket UnexpectedShape 1
    Assert-Bucket $suffixRows Bucket MissingOrNotVisible 2
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'userPrincipalName' 'UPN attribute selection'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'mylab\.dev|elsewhere\.test|hidden@') { throw 'UPN leaked.' }
    $suffixBefore = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $suffixFailed = $false
    try { $null = Invoke-Report UpnSuffixCoverage @{ApprovedSuffix = @('mylab.dev')} }
    catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $suffixFailed = $true }
    Assert-Equal $suffixFailed $true 'UPN query failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $suffixBefore 'No partial UPN report'
    $global:SwpAdQueryFailure = $false
    Write-Host 'PASS UpnSuffixCoverage'

    # December 4: primary group RID, malformed/missing, and query failure.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ primaryGroupID = 513 }
        [pscustomobject]@{ primaryGroupID = 1234 }
        [pscustomobject]@{ primaryGroupID = '513' }
        [pscustomobject]@{ primaryGroupID = $true }
        [pscustomobject]@{ primaryGroupID = 0 }
        [pscustomobject]@{ primaryGroupID = $null }
        [pscustomobject]@{}
    )
    $primaryPath = Join-Path $SourceDirectory 'Export-SwpADPrimaryGroupCoverage.ps1'
    $tokens = $null; $parseErrors = $null
    $primaryAst = [Management.Automation.Language.Parser]::ParseFile($primaryPath, [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Primary group parser'
    $cmd = @($primaryAst.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Primary group read only'
    $primaryRows = @(Invoke-Report PrimaryGroupCoverage)
    Assert-Bucket $primaryRows Bucket DomainUsersRid 2
    Assert-Bucket $primaryRows Bucket OtherRid 1
    Assert-Bucket $primaryRows Bucket Invalid 2
    Assert-Bucket $primaryRows Bucket MissingOrNotVisible 2
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'primaryGroupID' 'Primary group select'
    $primaryBefore = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $primaryFailed = $false
    try { $null = Invoke-Report PrimaryGroupCoverage }
    catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $primaryFailed = $true }
    Assert-Equal $primaryFailed $true 'Primary group failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $primaryBefore 'No partial primary group report'
    $global:SwpAdQueryFailure = $false
    Write-Host 'PASS PrimaryGroupCoverage'

    # PQ identity: explicit zero, legacy + AES, AES, extra bits, missing and malformed.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ 'msDS-SupportedEncryptionTypes' = 0 }
        [pscustomobject]@{ 'msDS-SupportedEncryptionTypes' = 28; servicePrincipalName = 'HTTP/lab.mylab.dev' }
        [pscustomobject]@{ 'msDS-SupportedEncryptionTypes' = 24 }
        [pscustomobject]@{ 'msDS-SupportedEncryptionTypes' = 32 }
        [pscustomobject]@{ 'msDS-SupportedEncryptionTypes' = $true }
        [pscustomobject]@{}
    )
    $pqc = @(Invoke-Report KerberosEncryptionReview)
    foreach ($finding in @('ExplicitZero','LegacyConfigured','ConventionalSymmetricConfigured','OtherBitsOnly','Invalid','MissingOrNotVisible')) {
        Assert-Bucket $pqc Finding $finding 1
    }
    $legacy = $pqc | Where-Object Finding -eq LegacyConfigured
    Assert-Equal $legacy.KnownFlags 'RC4;AES128;AES256' 'Legacy flags'
    Assert-Equal $legacy.SpnStatus Present 'SPN presence'
    Assert-Equal ($pqc | Where-Object Finding -eq OtherBitsOnly).OtherBitsHex '0x00000020' 'Preserved extra bits'
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'msDS-SupportedEncryptionTypes,servicePrincipalName' 'PQC select'
    $pqcBefore = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $pqcFailed = $false
    try { $null = Invoke-Report KerberosEncryptionReview } catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $pqcFailed = $true }
    Assert-Equal $pqcFailed $true 'PQC query failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $pqcBefore 'No partial PQC report'
    $global:SwpAdQueryFailure = $false
    $tokens = $null; $parseErrors = $null
    $pqcAst = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADKerberosEncryptionReview.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'PQC AD parser'
    $cmd = @($pqcAst.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'PQC AD read-only'
    Write-Host 'PASS KerberosEncryptionReview'

    # December 6: account-level scriptPath coverage; never emit the path.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ scriptPath = '\\mylab.dev\NETLOGON\private.cmd' }
        [pscustomobject]@{ scriptPath = ' ' }
        [pscustomobject]@{ scriptPath = 42 }
        [pscustomobject]@{}
    )
    $scriptCoverage = @(Invoke-Report LogonScriptCoverage)
    foreach ($bucket in @('Populated','Blank','Invalid','MissingOrNotVisible')) {
        Assert-Bucket $scriptCoverage Bucket $bucket 1
    }
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'scriptPath' 'Logon script select'
    if (($scriptCoverage | ConvertTo-Json) -match 'private\.cmd') { throw 'Path leaked' }
    Write-Host 'PASS LogonScriptCoverage'

    $before = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $didThrow = $false
    try { $null = Invoke-Report AccountStateTotals }
    catch {
        if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }
        $didThrow = $true
    }
    Assert-Equal $didThrow $true 'Query failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $before 'No partial output on query failure'

    $global:SwpAdQueryFailure = $false
    $global:SwpAdUsers = @()
    $empty = @(Invoke-Report AccountStateTotals)
    Assert-Bucket $empty State Enabled 0
    Assert-Bucket $empty State Disabled 0
    Assert-Bucket $empty State Unknown 0
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count ($before + 1) 'Earlier CSV kept on rerun'

    $didThrow = $false
    $file = Join-Path $SourceDirectory 'Export-SwpADAccountStateTotals.ps1'
    try { $null = & $file -SearchBase 'DC=example,DC=test' -OutputDirectory $output }
    catch [System.Management.Automation.ParameterBindingException] { $didThrow = $true }
    Assert-Equal $didThrow $true 'Domain-root scope rejected'
    # December 5: description coverage, no text leakage, fail-closed query.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ description = 'private-lab-description' }
        [pscustomobject]@{ description = ' ' }
        [pscustomobject]@{}
        [pscustomobject]@{ description = 42 }
    )
    $desc = @(Invoke-Report UserDescriptionCoverage)
    foreach ($bucket in @('Populated','Blank','MissingOrNotVisible','Invalid')) { Assert-Bucket $desc Bucket $bucket 1 }
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'description' 'Description selected'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'private-lab-description') { throw 'Description leaked' }
    $tokens = $null; $parseErrors = $null
    $descAst = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADUserDescriptionCoverage.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Description parser'
    $cmd = @($descAst.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Description read-only'
    $countBefore = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $failed = $false
    try { $null = Invoke-Report UserDescriptionCoverage } catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $failed = $true }
    Assert-Equal $failed $true 'Description failure'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $countBefore 'No partial description report'
    $global:SwpAdQueryFailure = $false
    $global:SwpAdUsers = @()
    $desc = @(Invoke-Report UserDescriptionCoverage)
    foreach ($bucket in @('Populated','Blank','MissingOrNotVisible','Invalid')) { Assert-Bucket $desc Bucket $bucket 0 }
    Write-Host 'PASS UserDescriptionCoverage'
    # December 7: strict Boolean classification, mandatory server and failed query.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ LockedOut = $true; Name = 'private-lab-name' }
        [pscustomobject]@{ LockedOut = $false }
        [pscustomobject]@{ LockedOut = 'false' }
        [pscustomobject]@{ LockedOut = $null }
        [pscustomobject]@{}
    )
    $lock = @(Invoke-Report UserLockoutReview @{Server = 'dc01.mylab.dev'})
    Assert-Bucket $lock Bucket LockedOut 1
    Assert-Bucket $lock Bucket NotLockedOut 1
    Assert-Bucket $lock Bucket Unknown 3
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'LockedOut' 'Lockout select'
    Assert-Equal $global:SwpAdLastQuery['Server'] 'dc01.mylab.dev' 'Explicit server'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'private-lab-name') { throw 'Identity leaked' }
    $tokens = $null; $parseErrors = $null
    $lockAst = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADUserLockoutReview.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Lockout parser'
    $cmd = @($lockAst.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Lockout read-only'
    $countBefore = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $failed = $false
    try { $null = Invoke-Report UserLockoutReview @{Server = 'dc01.mylab.dev'} } catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $failed = $true }
    Assert-Equal $failed $true 'Lockout failure'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $countBefore 'No partial lockout report'
    $global:SwpAdQueryFailure = $false
    $global:SwpAdUsers = @()
    $lock = @(Invoke-Report UserLockoutReview @{Server = 'dc01.mylab.dev'})
    foreach ($bucket in @('LockedOut','NotLockedOut','Unknown')) { Assert-Bucket $lock Bucket $bucket 0 }
    Write-Host 'PASS UserLockoutReview'

    $global:SwpAdUsers = @(
        [pscustomobject]@{ userAccountControl = 0x80200 }
        [pscustomobject]@{ userAccountControl = 0x1100200 }
        [pscustomobject]@{ userAccountControl = 512 }
        [pscustomobject]@{}
        [pscustomobject]@{ userAccountControl = -1 }
    )
    $delegation = @(Invoke-Report UserDelegationFlagReview)
    Assert-Equal $delegation.Count 9 'Delegation rows'
    foreach ($flag in @('TrustedForDelegation','AccountNotDelegated','TrustedToAuthForDelegation')) {
        $subset = @($delegation | Where-Object Flag -eq $flag)
        Assert-Bucket $subset State Set 1
        Assert-Bucket $subset State Clear 2
        Assert-Bucket $subset State Unknown 2
    }
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'userAccountControl' 'Delegation select'
    $tokens = $null; $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADUserDelegationFlagReview.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Delegation parser'
    $cmd = @($ast.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Delegation read-only'
    $beforeDelegation = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $failed = $false
    try { $null = Invoke-Report UserDelegationFlagReview } catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $failed = $true }
    Assert-Equal $failed $true 'Delegation failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeDelegation 'No partial delegation report'
    $global:SwpAdQueryFailure = $false
    Write-Host 'PASS UserDelegationFlagReview'

    # December 9: home directory and drive coverage, no path leakage.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ homeDirectory = '\\files.mylab.dev\private-lab-home'; homeDrive = 'H:' }
        [pscustomobject]@{ homeDirectory = 'C:\lab' }
        [pscustomobject]@{ homeDrive = 'H:' }
        [pscustomobject]@{}
        [pscustomobject]@{ homeDrive = 'bad' }
        [pscustomobject]@{ homeDirectory = 42 }
    )
    $homeRows = @(Invoke-Report HomeDirectoryCoverage)
    foreach ($bucket in @('Both','DirectoryOnly','DriveOnly','NeitherVisible')) { Assert-Bucket $homeRows Bucket $bucket 1 }
    Assert-Bucket $homeRows Bucket Invalid 2
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'homeDirectory,homeDrive' 'Home attribute select'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'private-lab-home') { throw 'Path leaked' }
    $beforeHome = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $failedHome = $false
    try { $null = Invoke-Report HomeDirectoryCoverage } catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $failedHome = $true }
    Assert-Equal $failedHome $true 'Home query failure'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeHome 'No partial home report'
    $global:SwpAdQueryFailure = $false
    Write-Host 'PASS HomeDirectoryCoverage'
    # December 18: legacy workstation restriction inventory; no names exported.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ userWorkstations = 'private-lab-pc,other-pc' }
        [pscustomobject]@{ userWorkstations = ' ' }
        [pscustomobject]@{}
        [pscustomobject]@{ userWorkstations = 42 }
        [pscustomobject]@{ userWorkstations = 'pc1,,pc2' }
    )
    $workstation = @(Invoke-Report UserWorkstationRestrictionCoverage)
    Assert-Bucket $workstation Bucket Configured 1
    Assert-Bucket $workstation Bucket Blank 1
    Assert-Bucket $workstation Bucket MissingOrNotVisible 1
    Assert-Bucket $workstation Bucket Invalid 2
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'userWorkstations' 'Workstation select'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'private-lab-pc') { throw 'Workstation name leaked' }
    $tokens = $null; $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADUserWorkstationRestrictionCoverage.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Workstation parser'
    $cmd = @($ast.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Workstation read-only'
    $beforeWorkstation = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $failed = $false
    try { $null = Invoke-Report UserWorkstationRestrictionCoverage } catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $failed = $true }
    Assert-Equal $failed $true 'Workstation failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeWorkstation 'No partial workstation report'
    $global:SwpAdQueryFailure = $false
    $global:SwpAdUsers = @()
    $empty = @(Invoke-Report UserWorkstationRestrictionCoverage)
    foreach ($bucket in @('Configured','Blank','MissingOrNotVisible','Invalid')) { Assert-Bucket $empty Bucket $bucket 0 }
    Write-Host 'PASS UserWorkstationRestrictionCoverage'
    # December 19: direct membership composition, deduplication and failure.
    $global:SwpAdMemberCalls = 0
    $global:SwpAdMemberFail = $false
    $global:SwpAdMembers = @(
        [pscustomobject]@{ objectClass = 'user'; Name = 'private-lab-user' }
        [pscustomobject]@{ objectClass = 'group' }
        [pscustomobject]@{ objectClass = 'computer' }
        [pscustomobject]@{ objectClass = 'foreignSecurityPrincipal' }
        [pscustomobject]@{}
    )
    $memberReport = Join-Path $SourceDirectory 'Export-SwpADGroupDirectMemberTypeReview.ps1'
    $gid = [guid]'22222222-2222-4222-8222-222222222222'
    $memberFile = & $memberReport -GroupId @($gid,$gid) -Server 'dc01.mylab.dev' -OutputDirectory $output
    $memberRows = @(Import-Csv -LiteralPath $memberFile.FullName)
    Assert-Equal $memberRows.Count 1 'Deduplicated group roster'
    Assert-Equal $global:SwpAdMemberCalls 1 'Single nonrecursive read'
    Assert-Equal $memberRows[0].GroupObjectId ($gid.ToString()) 'Group ID'
    Assert-Equal $memberRows[0].ReturnedMemberCount 5 'Returned member count'
    foreach ($column in @('UserCount','NestedGroupCount','ComputerCount','OtherClassCount','UnknownClassCount')) {
        Assert-Equal $memberRows[0].$column 1 $column
    }
    if ((Get-Content -LiteralPath $memberFile.FullName -Raw) -match 'private-lab-user') { throw 'Member name leaked' }
    $global:SwpAdMembers = @()
    $emptyMemberFile = & $memberReport -GroupId $gid -Server 'dc01.mylab.dev' -OutputDirectory $output
    $emptyMemberRows = @(Import-Csv -LiteralPath $emptyMemberFile.FullName)
    Assert-Equal $emptyMemberRows[0].ReturnedMemberCount 0 'Empty direct result'
    $global:SwpAdMembers = @([pscustomobject]@{objectClass='user'})
    $global:SwpAdMemberFail = $true
    $beforeMembers = @(Get-ChildItem -LiteralPath $output).Count
    $failedMembers = $false
    try { $null = & $memberReport -GroupId $gid -Server 'dc01.mylab.dev' -OutputDirectory $output }
    catch { if ($_.Exception.Message -ne 'Synthetic membership query failure') { throw }; $failedMembers = $true }
    Assert-Equal $failedMembers $true 'Partial membership failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeMembers 'No partial member report'
    $tokens = $null; $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($memberReport, [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Member report parser'
    $cmd = @($ast.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADGroupMember' 'Member report read-only'
    Write-Host 'PASS GroupDirectMemberTypeReview'
    # December 20: DC-computed password expiry, including both special FILETIME values.
    $fixtureNow = [datetime]::UtcNow
    $global:SwpAdUsers = @(
        [pscustomobject]@{ 'msDS-UserPasswordExpiryTimeComputed' = $fixtureNow.AddDays(-1).ToFileTimeUtc(); Name='private-fixture' }
        [pscustomobject]@{ 'msDS-UserPasswordExpiryTimeComputed' = $fixtureNow.AddDays(5).ToFileTimeUtc() }
        [pscustomobject]@{ 'msDS-UserPasswordExpiryTimeComputed' = $fixtureNow.AddDays(45).ToFileTimeUtc() }
        [pscustomobject]@{ 'msDS-UserPasswordExpiryTimeComputed' = 0L }
        [pscustomobject]@{ 'msDS-UserPasswordExpiryTimeComputed' = [long]::MaxValue }
        [pscustomobject]@{}
        [pscustomobject]@{ 'msDS-UserPasswordExpiryTimeComputed' = -1L }
        [pscustomobject]@{ 'msDS-UserPasswordExpiryTimeComputed' = 'invalid' }
    )
    $expiryRows = @(Invoke-Report PasswordExpiryComputedReview @{ Server='dc01.mylab.dev'; DaysAhead=30 })
    foreach ($bucket in @('Expired','DueWithinWindow','Later','Zero','NoFiniteExpiry')) { Assert-Bucket $expiryRows Bucket $bucket 1 }
    Assert-Bucket $expiryRows Bucket Unknown 3
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'msDS-UserPasswordExpiryTimeComputed' 'Computed expiry property'
    Assert-Equal $global:SwpAdLastQuery['Server'] 'dc01.mylab.dev' 'Explicit DC'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'private-fixture') { throw 'User identity leaked' }
    $beforeExpiry = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $expiryFailed = $false
    try { $null = Invoke-Report PasswordExpiryComputedReview @{Server='dc01.mylab.dev'} }
    catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $expiryFailed = $true }
    Assert-Equal $expiryFailed $true 'Computed expiry failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeExpiry 'No partial expiry CSV'
    $global:SwpAdQueryFailure = $false
    $tokens = $null; $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADPasswordExpiryComputedReview.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Expiry parser'
    $cmd = @($ast.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Expiry read-only'
    $global:SwpAdUsers = @()
    $emptyExpiry = @(Invoke-Report PasswordExpiryComputedReview @{Server='dc01.mylab.dev'})
    foreach ($bucket in @('Expired','DueWithinWindow','Later','Zero','NoFiniteExpiry','Unknown')) { Assert-Bucket $emptyExpiry Bucket $bucket 0 }
    Write-Host 'PASS PasswordExpiryComputedReview'
    # December 21: literal managedBy target resolution, cached and non-disclosing.
    $global:SwpAdManagerGroupFail = $false
    $global:SwpAdManagerFail = $false
    $global:SwpAdManagerCalls = 0
    $global:SwpAdManagerDn = 'CN=private-lab-target,OU=Lab,DC=mylab,DC=dev'
    $global:SwpAdManagerClass = 'user'
    $managerReport = Join-Path $SourceDirectory 'Export-SwpADGroupManagerResolution.ps1'
    $gid2 = [guid]'33333333-3333-4333-8333-333333333333'
    $managerFile = & $managerReport -GroupId @($gid,$gid2,$gid) -Server 'dc01.mylab.dev' -OutputDirectory $output
    $managerRows = @(Import-Csv -LiteralPath $managerFile.FullName)
    Assert-Equal $managerRows.Count 2 'Deduplicated groups'
    Assert-Equal $global:SwpAdManagerCalls 1 'Cached target'
    foreach ($row in $managerRows) { Assert-Equal $row.ManagerReferenceStatus 'ResolvedUser' 'Manager type' }
    if ((Get-Content -LiteralPath $managerFile.FullName -Raw) -match 'private-lab-target') { throw 'Manager DN leaked' }
    $global:SwpAdManagerFail = $true
    $managerFile = & $managerReport -GroupId $gid -Server 'dc01.mylab.dev' -OutputDirectory $output
    Assert-Equal (Import-Csv -LiteralPath $managerFile.FullName).ManagerReferenceStatus 'LookupUnresolved' 'Target failure stays unknown'
    $global:SwpAdManagerDn = $null
    $managerFile = & $managerReport -GroupId $gid -Server 'dc01.mylab.dev' -OutputDirectory $output
    Assert-Equal (Import-Csv -LiteralPath $managerFile.FullName).ManagerReferenceStatus 'BlankOrNotVisible' 'Missing reference'
    $global:SwpAdManagerGroupFail = $true
    $beforeManager = @(Get-ChildItem -LiteralPath $output).Count
    $managerFailed = $false
    try { $null = & $managerReport -GroupId $gid -Server 'dc01.mylab.dev' -OutputDirectory $output }
    catch { if ($_.Exception.Message -ne 'Synthetic group lookup failure') { throw }; $managerFailed = $true }
    Assert-Equal $managerFailed $true 'Primary failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeManager 'No partial manager CSV'
    $tokens = $null; $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($managerReport, [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Manager report parser'
    $cmd = @($ast.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADGroup,Get-ADObject' 'Manager report read-only'
    Write-Host 'PASS GroupManagerResolution'
    # December 22: approximate replicated timestamp and invalid/missing evidence.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ lastLogonTimestamp = $utcNow.AddDays(-5).ToFileTimeUtc(); Name='private-fixture' }
        [pscustomobject]@{ lastLogonTimestamp = $utcNow.AddDays(-120).ToFileTimeUtc() }
        [pscustomobject]@{ lastLogonTimestamp = 0L }
        [pscustomobject]@{}
        [pscustomobject]@{ lastLogonTimestamp = 'invalid' }
        [pscustomobject]@{ lastLogonTimestamp = [long]::MaxValue }
        [pscustomobject]@{ lastLogonTimestamp = $utcNow.AddDays(2).ToFileTimeUtc() }
    )
    $logonRows = @(Invoke-Report LastLogonTimestampReview @{Server='dc01.mylab.dev';DaysBack=90})
    foreach ($bucket in @('Recent','Older','Zero','Unavailable','Future')) { Assert-Bucket $logonRows Bucket $bucket 1 }
    Assert-Bucket $logonRows Bucket Malformed 2
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'lastLogonTimestamp' 'Replicated logon property'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'private-fixture') { throw 'User identity leaked' }
    $beforeLogon = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $logonFailed = $false
    try { $null = Invoke-Report LastLogonTimestampReview @{Server='dc01.mylab.dev'} }
    catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $logonFailed = $true }
    Assert-Equal $logonFailed $true 'Logon read failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeLogon 'No partial logon CSV'
    $global:SwpAdQueryFailure = $false
    $tokens = $null; $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADLastLogonTimestampReview.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Logon report parser'
    $cmd = @($ast.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Logon report read-only'
    $global:SwpAdUsers = @()
    $emptyLogon = @(Invoke-Report LastLogonTimestampReview @{Server='dc01.mylab.dev'})
    foreach ($bucket in @('Recent','Older','Zero','Unavailable','Malformed','Future')) { Assert-Bucket $emptyLogon Bucket $bucket 0 }
    Write-Host 'PASS LastLogonTimestampReview'
    # December 25: flag is account metadata, not actual smart-card use.
    $global:SwpAdUsers = @(
        [pscustomobject]@{ userAccountControl = 262656; Name='private-fixture' }
        [pscustomobject]@{ userAccountControl = 512 }
        [pscustomobject]@{}
        [pscustomobject]@{ userAccountControl = 'invalid' }
        [pscustomobject]@{ userAccountControl = 0 }
    )
    $smartRows = @(Invoke-Report SmartcardRequirementReview @{Server='dc01.mylab.dev'})
    foreach ($bucket in @('FlagSet','FlagClear','Unavailable')) { Assert-Bucket $smartRows Bucket $bucket 1 }
    Assert-Bucket $smartRows Bucket Malformed 2
    Assert-Equal ($global:SwpAdLastQuery['Properties'] -join ',') 'userAccountControl' 'Selected UAC property'
    if ((Get-Content -LiteralPath $script:lastFile -Raw) -match 'private-fixture|262656') { throw 'Raw identity metadata leaked' }
    $beforeSmart = @(Get-ChildItem -LiteralPath $output).Count
    $global:SwpAdQueryFailure = $true
    $smartFailed = $false
    try { $null = Invoke-Report SmartcardRequirementReview @{Server='dc01.mylab.dev'} }
    catch { if ($_.Exception.Message -ne 'Synthetic directory query failure') { throw }; $smartFailed = $true }
    Assert-Equal $smartFailed $true 'Smartcard read failure surfaced'
    Assert-Equal @(Get-ChildItem -LiteralPath $output).Count $beforeSmart 'No partial CSV'
    $global:SwpAdQueryFailure = $false
    $tokens = $null; $parseErrors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceDirectory 'Export-SwpADSmartcardRequirementReview.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-Equal @($parseErrors).Count 0 'Smartcard report parser'
    $cmd = @($ast.FindAll({param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match '-AD'}, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-Equal ($cmd -join ',') 'Get-ADUser' 'Smartcard report read-only'
    $global:SwpAdUsers = @()
    $emptySmart = @(Invoke-Report SmartcardRequirementReview @{Server='dc01.mylab.dev'})
    foreach ($bucket in @('FlagSet','FlagClear','Unavailable','Malformed')) { Assert-Bucket $emptySmart Bucket $bucket 0 }
    Write-Host 'PASS SmartcardRequirementReview'
    Write-Host 'PASS scope, no-match, no partial file, and rerun checks'
}
finally {
    Remove-Module ActiveDirectory -ErrorAction SilentlyContinue
    $env:PSModulePath = $previousModulePath
    Remove-Variable -Name SwpAdUsers, SwpAdGroups, SwpAdLastQuery, SwpAdQueryFailure, SwpAdMemberCalls, SwpAdMemberFail, SwpAdMembers, SwpAdManagerGroupFail, SwpAdManagerFail, SwpAdManagerCalls, SwpAdManagerDn, SwpAdManagerClass -Scope Global -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $fixture) { Remove-Item -LiteralPath $fixture -Recurse -Force }
}
