#requires -Version 5.1
<#
.SYNOPSIS
    Resolve managedBy references for a selected AD group roster.
.DESCRIPTION
    Reads one group per unique approved group GUID on an explicit AD DS server.
    Resolves the literal managedBy DN on that same server, caching repeated
    references. Does not export manager names, DNs or account identifiers.
    A missing attribute may reflect visibility; a failed target lookup does
    not prove the reference is stale or the target deleted. Other domains,
    insufficient rights and transient errors may prevent resolution.
    A resolved object does not establish accountable ownership or permissions.
.PARAMETER GroupId
    1-250 explicitly approved group object GUIDs; duplicates are ignored.
.PARAMETER Server
    Authorized AD DS server for the groups and their referenced objects.
.PARAMETER OutputDirectory
    Existing protected local filesystem folder; defaults to current folder.
.EXAMPLE
    .\Export-SwpADGroupManagerResolution.ps1 -GroupId '22222222-2222-4222-8222-222222222222' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-21). Initial release; Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, approved read access to
    selected groups and their referenced objects, and local folder write access.
    GroupObjectId: approved group GUID; ManagerReferenceStatus: BlankOrNotVisible,
    Malformed, ResolvedUser, ResolvedGroup, ResolvedOther, ResolvedUnknownClass,
    or LookupUnresolved. ReportAsOfUtc: frozen UTC observation.
    Group read failure aborts the report; target lookup failures are explicitly
    reported per row. Timestamped UTF-8 CSV refuses overwrite.
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-adgroup
.LINK
    https://learn.microsoft.com/powershell/module/activedirectory/get-adobject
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
$cache = [System.Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
$rows = [System.Collections.Generic.List[object]]::new()

foreach ($id in $GroupId) {
    if (-not $seen.Add($id)) { continue }
    # A group read failure stops the entire export, rather than hiding a missing row.
    $group = Get-ADGroup -Identity $id -Server $Server -Properties managedBy -ErrorAction Stop
    if ($null -eq $group -or [string]$group.ObjectGUID -ine $id.ToString()) {
        throw 'The group query did not return the expected object. No partial report was written.'
    }
    $property = $group.PSObject.Properties['managedBy']
    $dn = if ($null -ne $property) { $property.Value }
    $status = 'BlankOrNotVisible'
    if ($null -ne $dn -and $dn -isnot [string]) { $status = 'Malformed' }
    elseif (-not [string]::IsNullOrWhiteSpace($dn)) {
        # Accept a DN, not a GUID/SID/name or a filter expression.
        if ($dn -notmatch '^[A-Za-z][A-Za-z0-9-]*=.+,.+=.+$') { $status = 'Malformed' }
        elseif ($cache.ContainsKey($dn)) { $status = $cache[$dn] }
        else {
            $status = 'LookupUnresolved'
            try {
                $target = Get-ADObject -Identity $dn -Server $Server -ErrorAction Stop
                if ($null -ne $target) {
                    $kind = $target.PSObject.Properties['objectClass']
                    $status = 'ResolvedUnknownClass'
                    if ($null -ne $kind -and $kind.Value -is [string] -and -not [string]::IsNullOrWhiteSpace($kind.Value)) {
                        $status = switch ($kind.Value) {
                            'user' { 'ResolvedUser' }
                            'group' { 'ResolvedGroup' }
                            default { 'ResolvedOther' }
                        }
                    }
                }
            }
            catch {
                # Do not expose the referenced DN or infer deletion from an error.
                $status = 'LookupUnresolved'
            }
            $cache[$dn] = $status
        }
    }
    $rows.Add([pscustomobject][ordered]@{
        GroupObjectId = $id.ToString()
        ManagerReferenceStatus = $status
        ReportAsOfUtc = $now.ToString('o')
    })
}
# Only acquire the output file after every primary group read succeeded.
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path $destination.FullName ('Export-SwpADGroupManagerResolution-{0}.csv' -f $stamp)
$file = [IO.File]::Open($path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
try {
    try {
        $writer = [IO.StreamWriter]::new($file, [Text.UTF8Encoding]::new($true))
        try { $rows.ToArray() | ConvertTo-Csv -NoTypeInformation | ForEach-Object { $writer.WriteLine($_) } }
        finally { $writer.Dispose() }
    }
    finally { $file.Dispose() }
}
catch {
    try { [IO.File]::Delete($path) }
    catch { Write-Warning 'Could not remove the incomplete local report.' }
    throw
}
$unresolved = @($rows | Where-Object ManagerReferenceStatus -eq 'LookupUnresolved').Count
if ($unresolved -gt 0) { Write-Warning "$unresolved group reference(s) could not be resolved. See status in the CSV." }
Write-Host "Groups reviewed: $($rows.Count); report: $path"
Get-Item -LiteralPath $path
