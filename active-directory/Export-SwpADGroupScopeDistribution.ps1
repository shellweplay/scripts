#requires -Version 5.1
<#
.SYNOPSIS
    Count AD groups by configured scope and category in an approved OU.
.DESCRIPTION
    Counts visible groups by Global, Universal, DomainLocal or Unknown scope and
    Security, Distribution or Unknown category. No group names or memberships are
    exported. Scope and category are configuration, not proof of effective access.
.PARAMETER SearchBase
    Authorized OU distinguished name.
.PARAMETER SearchScope
    OneLevel (default) or Subtree.
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADGroupScopeDistribution.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-02). Initial release; Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, delegated read access to the OU
    and groupType metadata. CSV: GroupScope, GroupCategory, Count, ReportAsOfUtc.
    All 12 combinations appear, including zero counts. Unknown is not proof of
    absence. Only local output; no changes or member enumeration.
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-adgroup
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('(?i)^(OU=).+')]
    [string]$SearchBase,

    [ValidateSet('OneLevel', 'Subtree')]
    [string]$SearchScope = 'OneLevel',

    [ValidateNotNullOrEmpty()]
    [string]$Server,

    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory = '.'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Resolve a literal directory before querying; no folders are created automatically.
$destination = Get-Item -LiteralPath $OutputDirectory
if ($destination -isnot [System.IO.DirectoryInfo]) {
    throw 'OutputDirectory must be an existing filesystem directory.'
}

Import-Module ActiveDirectory -ErrorAction Stop
$query = @{
    Filter = '*'
    SearchBase = $SearchBase
    SearchScope = $SearchScope
    ResultPageSize = 500
    ErrorAction = 'Stop'
    Properties = @('GroupScope','GroupCategory')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Do not emit a partial CSV if the directory query fails partway through.
$now = [DateTime]::UtcNow
$scopes = @('Global','Universal','DomainLocal','Unknown')
$categories = @('Security','Distribution','Unknown')
$counts = @{}
foreach ($scope in $scopes) {
    foreach ($category in $categories) { $counts["$scope/$category"] = 0L }
}
Get-ADGroup @query | ForEach-Object {
    $scope = 'Unknown'
    $category = 'Unknown'
    $p = $_.PSObject.Properties['GroupScope']
    if ($null -ne $p -and [string]$p.Value -cin $scopes) { $scope = [string]$p.Value }
    $p = $_.PSObject.Properties['GroupCategory']
    if ($null -ne $p -and [string]$p.Value -cin $categories) { $category = [string]$p.Value }
    $counts["$scope/$category"]++
}
$rows = foreach ($scope in $scopes) {
    foreach ($category in $categories) {
        [pscustomobject]@{ GroupScope = $scope; GroupCategory = $category; Count = $counts["$scope/$category"]; ReportAsOfUtc = $now.ToString('o') }
    }
}

# Text from the directory is never written to these reports. The first row is a
# fixed header even if this OU contains no visible objects. CreateNew is atomic
# and never overwrites an existing report. Acquire it before managing cleanup.
$columns = @('GroupScope', 'GroupCategory', 'Count', 'ReportAsOfUtc')
$header = ($columns | ForEach-Object { '"{0}"' -f $_ }) -join ','
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [System.Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADGroupScopeDistribution-{0}.csv' -f $stamp)
$file = [System.IO.File]::Open($path, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
try {
    try {
        $writer = [System.IO.StreamWriter]::new($file, [System.Text.UTF8Encoding]::new($true))
        try {
            $writer.WriteLine($header)
            $rows | Select-Object -Property $columns | ConvertTo-Csv -NoTypeInformation |
                Select-Object -Skip 1 | ForEach-Object { $writer.WriteLine($_) }
        }
        finally {
            $writer.Dispose()
        }
    }
    finally {
        $file.Dispose()
    }
}
catch {
    try {
        [System.IO.File]::Delete($path)
    }
    catch {
        Write-Warning 'Could not remove the incomplete local report.'
    }
    throw
}
Write-Host "Visible groups: $(($counts.Values | Measure-Object -Sum).Sum); report: $path"
Get-Item -LiteralPath $path
