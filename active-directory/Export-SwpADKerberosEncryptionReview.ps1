#requires -Version 5.1
<#
.SYNOPSIS
    Review configured Kerberos encryption flags on AD user objects.
.DESCRIPTION
    Reads one approved OU; includes user-based service accounts, not computer,
    sMSA or gMSA objects. Reports aggregate counts by mask and visible SPN
    presence, not account names, SPNs or keys. Missing/unreadable differs from
    explicit zero; neither establishes the effective KDC default. DES/RC4
    configuration is a legacy concern. AES flags describe symmetric algorithms,
    not proof of negotiated encryption, available keys, or PQC readiness.
    Other bits may represent capabilities rather than encryption algorithms.
.PARAMETER SearchBase
    Required approved OU distinguished name.
.PARAMETER SearchScope
    OneLevel (default) or Subtree.
.PARAMETER Server
    Optional approved AD DS server.
.PARAMETER OutputDirectory
    Existing protected filesystem directory; default current directory.
.EXAMPLE
    .\Export-SwpADKerberosEncryptionReview.ps1 -SearchBase 'OU=Lab,DC=mylab,DC=dev' -Server 'dc01.mylab.dev' -OutputDirectory '.\Reports'
.NOTES
    Version 1.0.0 (2026-12-04). Lab validation pending.
    Windows PowerShell 5.1, RSAT ActiveDirectory, read access to selected OU,
    msDS-SupportedEncryptionTypes and servicePrincipalName. No directory writes.
    CSV: ConfiguredMask (decimal or blank), KnownFlags (DES/RC4/AES flags),
    OtherBitsHex (bits outside 0x1F, not decoded), Finding (MissingOrNotVisible,
    Invalid, ExplicitZero, LegacyConfigured, ConventionalSymmetricConfigured,
    or OtherBitsOnly), SpnStatus (Present or MissingOrNotVisible), Count,
    ReportAsOfUtc. A zero-match query produces a header-only CSV.
    Configuration evidence only; review KDC/client policy and actual events
    separately. Report scope is visible users, not an enterprise inventory.
.LINK
    https://learn.microsoft.com/en-us/windows-server/security/kerberos/detect-remediate-rc4-kerberos
    https://learn.microsoft.com/powershell/module/activedirectory/get-aduser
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
    Properties = @('msDS-SupportedEncryptionTypes', 'servicePrincipalName')
}
if ($PSBoundParameters.ContainsKey('Server')) {
    $query.Server = $Server
}

# Aggregate while paging. Do not publish a partial report after query failure.
$now = [DateTime]::UtcNow
$groups = @{}
$flags = [ordered]@{ DES_CBC_CRC = 1; DES_CBC_MD5 = 2; RC4 = 4; AES128 = 8; AES256 = 16 }
Get-ADUser @query | ForEach-Object {
    $property = $_.PSObject.Properties['msDS-SupportedEncryptionTypes']
    $mask = $null
    $names = @()
    $other = ''
    $finding = 'MissingOrNotVisible'
    if ($null -ne $property -and $null -ne $property.Value) {
        $raw = $property.Value
        # AD returns an integer; reject coercion of booleans or fractional values.
        $parsed = 0L
        if (($raw -is [int] -or $raw -is [long] -or $raw -is [uint32] -or $raw -is [string]) -and
            [string]$raw -match '^\d+$' -and [long]::TryParse([string]$raw, [ref]$parsed) -and $parsed -le [uint32]::MaxValue) {
            $mask = $parsed
            $names = @($flags.Keys | Where-Object { ($mask -band $flags[$_]) -ne 0 })
            $other = '0x{0:X8}' -f ($mask -band 4294967264L)
            $finding = if ($mask -eq 0) { 'ExplicitZero' }
                elseif (($mask -band 7) -ne 0) { 'LegacyConfigured' }
                elseif (($mask -band 24) -ne 0) { 'ConventionalSymmetricConfigured' }
                else { 'OtherBitsOnly' }
        }
        else { $finding = 'Invalid' }
    }
    $spn = $_.PSObject.Properties['servicePrincipalName']
    $status = 'MissingOrNotVisible'
    if ($null -ne $spn) {
        foreach ($value in $spn.Value) {
            if ($value -is [string] -and -not [string]::IsNullOrWhiteSpace($value)) { $status = 'Present'; break }
        }
    }
    $key = "$finding|$mask|$status"
    if (-not $groups.ContainsKey($key)) {
        $groups[$key] = [pscustomobject]@{
            ConfiguredMask = $mask; KnownFlags = ($names -join ';'); OtherBitsHex = $other
            Finding = $finding; SpnStatus = $status; Count = 0L; ReportAsOfUtc = $now.ToString('o')
        }
    }
    $groups[$key].Count++
}
$rows = @($groups.Values | Sort-Object Finding, ConfiguredMask, SpnStatus)

# Text from the directory is never written to these reports. The first row is a
# fixed header even if this OU contains no visible objects. CreateNew is atomic
# and never overwrites an existing report. Acquire it before managing cleanup.
$columns = @('ConfiguredMask', 'KnownFlags', 'OtherBitsHex', 'Finding', 'SpnStatus', 'Count', 'ReportAsOfUtc')
$header = ($columns | ForEach-Object { '"{0}"' -f $_ }) -join ','
$stamp = $now.ToString('yyyyMMddTHHmmssfffZ', [System.Globalization.CultureInfo]::InvariantCulture)
$path = Join-Path -Path $destination.FullName -ChildPath ('Export-SwpADKerberosEncryptionReview-{0}.csv' -f $stamp)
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
Write-Host "Visible users: $(($rows | Measure-Object Count -Sum).Sum); report: $path"
Get-Item -LiteralPath $path
