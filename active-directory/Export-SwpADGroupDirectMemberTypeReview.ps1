#requires -Version 5.1
<#
.SYNOPSIS
    Review direct membership composition of explicitly selected AD groups.
.DESCRIPTION
    One nonrecursive Get-ADGroupMember call per unique approved group GUID.
    Counts returned users, nested groups, computers, other and unknown classes.
    No member identifiers are exported; no directory writes. Primary-group-only
    membership, transitive descendants, unreadable objects and unresolved
    cross-domain members may be absent. ADWS size limits and cross-forest
    resolution can cause errors; this cmdlet has no paging parameter.
    Any query error aborts the entire report. Not an effective-access inventory.
.PARAMETER GroupId
    1-250 approved AD group object GUIDs. Duplicate GUIDs are ignored.
.PARAMETER Server
    Explicit authorized AD DS server hosting the group's domain.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADGroupDirectMemberTypeReview.ps1 -GroupId '22222222-2222-4222-8222-222222222222' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-19). Initial release; Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, delegated group/member reads,
    local folder write permission. One row per unique selected GUID.
    GroupObjectId: input GUID. ReturnedMemberCount: count of returned entries.
    UserCount, NestedGroupCount, ComputerCount, OtherClassCount, UnknownClassCount:
    mutually exclusive buckets based on returned objectClass.
    ReportAsOfUtc: frozen UTC timestamp, not an atomic directory snapshot.
    Zero returned entries does not prove no access. Timestamped UTF-8 CSV
    refuses overwrite; no output until all reads complete successfully.
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-adgroupmember
.LINK
    https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-ada2/763d0861-f4f6-4251-847e-7e8dedcfe73f
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateCount(1,250)][guid[]]$GroupId,
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Server,
    [ValidateNotNullOrEmpty()][string]$OutputDirectory = '.'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([guid]::Empty -in $GroupId -or [string]::IsNullOrWhiteSpace($Server)) {
    throw 'Specify nonzero approved group GUIDs and an explicit server.'
}
$destination = Get-Item -LiteralPath $OutputDirectory -ErrorAction Stop
if ($destination -isnot [System.IO.DirectoryInfo]) {
    throw 'OutputDirectory must be an existing filesystem directory.'
}
Import-Module ActiveDirectory -ErrorAction Stop
$now = [DateTime]::UtcNow
$seen = [System.Collections.Generic.HashSet[guid]]::new()
$rows = [System.Collections.Generic.List[object]]::new()

# Direct members only; never recursively expand nested groups.
foreach ($id in $GroupId) {
    if (-not $seen.Add($id)) { continue }
    $counts = @{ UserCount = 0L; NestedGroupCount = 0L; ComputerCount = 0L; OtherClassCount = 0L; UnknownClassCount = 0L }
    Get-ADGroupMember -Identity ($id.ToString()) -Server $Server -ErrorAction Stop | ForEach-Object {
        $property = $_.PSObject.Properties['objectClass']
        $bucket = 'UnknownClassCount'
        if ($null -ne $property -and $property.Value -is [string] -and -not [string]::IsNullOrWhiteSpace($property.Value)) {
            $bucket = switch ($property.Value) {
                'user' { 'UserCount' }
                'group' { 'NestedGroupCount' }
                'computer' { 'ComputerCount' }
                default { 'OtherClassCount' }
            }
        }
        $counts[$bucket]++
    }
    $rows.Add([pscustomobject][ordered]@{
        GroupObjectId = $id.ToString()
        ReturnedMemberCount = ($counts.Values | Measure-Object -Sum).Sum
        UserCount = $counts.UserCount
        NestedGroupCount = $counts.NestedGroupCount
        ComputerCount = $counts.ComputerCount
        OtherClassCount = $counts.OtherClassCount
        UnknownClassCount = $counts.UnknownClassCount
        ReportAsOfUtc = $now.ToString('o')
    })
}

# All reads must succeed before acquiring the output file.
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path $destination.FullName ('Export-SwpADGroupDirectMemberTypeReview-{0}.csv' -f $stamp)
$file = [IO.File]::Open($path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
try {
    try {
        $writer = [IO.StreamWriter]::new($file, [Text.UTF8Encoding]::new($true))
        try {
            $rows.ToArray() | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $writer.WriteLine($_) }
        }
        finally { $writer.Dispose() }
    }
    finally { $file.Dispose() }
}
catch {
    try { [IO.File]::Delete($path) }
    catch { Write-Warning 'Could not remove the incomplete local report.' }
    throw
}
Write-Host "Groups reviewed: $($rows.Count); report: $path"
Get-Item -LiteralPath $path
