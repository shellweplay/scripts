#requires -Version 7.0
<#
.SYNOPSIS
Inspect public X.509 certificate cryptography for approved Entra app registrations.
.DESCRIPTION
Reads one application per unique object GUID using Graph v1.0 keyCredentials.
Unlike expiry reports, decodes available public DER X.509 certificates in memory
to identify public-key and signature OIDs and RSA/EC key sizes. No password
credentials, owners, private keys, raw certificate exports or authentication
events are requested. Other key types are not decoded. Missing, malformed,
unsupported and empty collections remain distinct. No PQC compliance assertion:
an RSA or EC key is a classical public-key migration dependency, not evidence
of compromise. No certificate trust, chain, revocation, actual usage or
end-to-end protocol verification. Derived object types remain visible.
.PARAMETER TenantId
Intended tenant GUID; matching Global delegated Process-scoped Graph context.
.PARAMETER ObjectId
1-250 approved application object GUIDs (not client IDs).
.PARAMETER CsvDirectory
Existing protected filesystem directory; no overwrite, default current directory.
.EXAMPLE
# Fictional mylab.dev tenant and application IDs.
Connect-MgGraph -TenantId '11111111-1111-4111-8111-111111111111' -Scopes 'Application.Read.All' -ContextScope Process -Environment Global
./Export-SwpEntraAppCertificateCryptoReview.ps1 -TenantId '11111111-1111-4111-8111-111111111111' -ObjectId '22222222-2222-4222-8222-222222222222' -CsvDirectory './Reports'
.NOTES
Version 1.0.0 (2026-12-04). Lab validation pending.
PowerShell 7, Microsoft.Graph.Authentication; approved delegated Application.Read.All.
Single-object GET only; no collection paging needed, SDK transient retries apply.
Throttle: selected keyCredentials has a 150 requests/minute tenant limit;
requests are sequential and spaced at least 500 ms apart. A failed GET aborts
without partial output. A selected roster is not a tenant-wide inventory.
CSV fields: ObjectId, ApplicationClientId, AppName, ObjectType, CredentialId,
KeyType, KeyUsage, CredentialEnd (Graph validity end normalized UTC if valid),
EvidenceStatus, PublicKeyOid, SignatureOid, KeySizeBits, CertificateSha256
(hash of parsed public DER certificate, not customKeyIdentifier),
CryptoClass (ClassicalPublicKey, ConventionalSymmetricMetadata, Unknown),
ReportAsOfUtc. One row per returned key credential or coverage row per app
without a usable collection. Unknown fields are blank. Formula-like text escaped.
No owner lookup; join with separately authorized ownership metadata if needed.
References:
https://learn.microsoft.com/en-us/graph/api/application-get?view=graph-rest-1.0
https://learn.microsoft.com/en-us/graph/api/resources/keycredential?view=graph-rest-1.0
https://csrc.nist.gov/Projects/Post-Quantum-Cryptography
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

$requiredScope = 'Application.Read.All'
$context = Get-SwpVerifiedContext $TenantId $requiredScope
$account = [string](Get-SwpField $context 'Account')
$clientId = [string](Get-SwpField $context 'ClientId')
$asOf = [DateTimeOffset]::UtcNow
$seen = [System.Collections.Generic.HashSet[guid]]::new()
$rows = [System.Collections.Generic.List[object]]::new()
foreach ($id in $ObjectId) {
    # One GET for each unique approved ID; no tenant enumeration or pagination.
    if ($seen.Count -gt 1) { Start-Sleep -Milliseconds 500 }
    if (-not $seen.Add($id)) { continue }
    Write-Progress -Activity 'Entra certificate crypto review' -Status "Read $($rows.Count) of $($ObjectId.Count) submitted entries"
    $verified = Get-SwpVerifiedContext $TenantId $requiredScope
    if ([string](Get-SwpField $verified 'Account') -ine $account -or
        [string](Get-SwpField $verified 'ClientId') -ine $clientId) {
        throw 'The Graph account or client changed. No partial report was written.'
    }
    $uri = 'https://graph.microsoft.com/v1.0/applications/{0}?$select=id,appId,displayName,keyCredentials' -f $id.ToString()
    try {
        $record = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    }
    catch {
        throw "Graph could not read selected object $id. No partial report was written. Retry later or verify access."
    }
    if ([string](Get-SwpField $record 'id') -ine $id.ToString()) {
        throw "Graph did not return the expected ID for object $id. No partial report was written."
    }
    $keys = Get-SwpField $record 'keyCredentials'
    $coverage = ''
    if ($null -eq $keys) { $coverage = 'CollectionUnavailable' }
    elseif ($keys -isnot [System.Collections.IList]) { $coverage = 'CollectionMalformed' }
    elseif ($keys.Count -eq 0) { $coverage = 'NoKeyCredentials' }
    if ($coverage) { $keys = ,$null }
    foreach ($key in $keys) {
        $data = [ordered]@{
            ObjectId = $id.ToString(); ApplicationClientId = ''; AppName = ''; ObjectType = ''
            CredentialId = ''; KeyType = ''; KeyUsage = ''; CredentialEnd = ''
            EvidenceStatus = $coverage; PublicKeyOid = ''; SignatureOid = ''; KeySizeBits = ''
            CertificateSha256 = ''; CryptoClass = 'Unknown'; ReportAsOfUtc = $asOf.ToString('o')
        }
        foreach ($pair in @(@('ApplicationClientId','appId'),@('AppName','displayName'),@('ObjectType','@odata.type'))) {
            $value = Get-SwpField $record $pair[1]
            if ($value -is [string]) { $data[$pair[0]] = $value }
        }
        if (-not $coverage) {
            foreach ($pair in @(@('CredentialId','keyId'),@('KeyType','type'),@('KeyUsage','usage'))) {
                $value = Get-SwpField $key $pair[1]
                if ($value -is [string]) { $data[$pair[0]] = $value }
            }
            $end = Get-SwpField $key 'endDateTime'
            $parsed = [DateTimeOffset]::MinValue
            if ($end -is [DateTimeOffset] -or $end -is [datetime]) {
                $data.CredentialEnd = ([DateTimeOffset]$end).ToUniversalTime().ToString('o')
            }
            elseif ($end -is [string] -and $end -match '(Z|[+-]\d\d:\d\d)$' -and
                [DateTimeOffset]::TryParse($end, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
                $data.CredentialEnd = $parsed.ToUniversalTime().ToString('o')
            }
            if ($data.KeyType -cne 'AsymmetricX509Cert') {
                $data.EvidenceStatus = if ($data.KeyType) { 'NonX509KeyType' } else { 'KeyTypeUnavailable' }
                if ($data.KeyType -ceq 'Symmetric') { $data.CryptoClass = 'ConventionalSymmetricMetadata' }
            }
            else {
                $raw = Get-SwpField $key 'key'
                $data.EvidenceStatus = 'PublicCertificateUnavailable'
                if ($null -ne $raw) {
                    $cert = $null; $publicKey = $null; $bytes = $null
                    try {
                        if ($raw -is [string] -and $raw.Length -le 262144) { $bytes = [Convert]::FromBase64String($raw) }
                        elseif ($raw -is [byte[]] -and $raw.Length -le 196608) { $bytes = $raw }
                        else { throw 'Unexpected certificate representation' }
                        # Never import PFX/PKCS12 or any non-certificate content.
                        if ([Security.Cryptography.X509Certificates.X509Certificate2]::GetCertContentType($bytes) -ne
                            [Security.Cryptography.X509Certificates.X509ContentType]::Cert) { throw 'Not a public certificate' }
                        $cert = [Security.Cryptography.X509Certificates.X509Certificate2]::new($bytes)
                        if ($cert.HasPrivateKey) { throw 'Unexpected private key' }
                        $data.PublicKeyOid = $cert.PublicKey.Oid.Value
                        $data.SignatureOid = $cert.SignatureAlgorithm.Value
                        $data.CertificateSha256 = $cert.GetCertHashString([Security.Cryptography.HashAlgorithmName]::SHA256)
                        $data.EvidenceStatus = 'ParsedCertificate'
                        switch ($data.PublicKeyOid) {
                            '1.2.840.113549.1.1.1' {
                                $data.CryptoClass = 'ClassicalPublicKey'
                                $publicKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($cert)
                            }
                            '1.2.840.10045.2.1' {
                                $data.CryptoClass = 'ClassicalPublicKey'
                                $publicKey = [Security.Cryptography.X509Certificates.ECDsaCertificateExtensions]::GetECDsaPublicKey($cert)
                            }
                            '1.2.840.10040.4.1' { $data.CryptoClass = 'ClassicalPublicKey' }
                            '1.3.101.112' { $data.CryptoClass = 'ClassicalPublicKey' }
                            '1.3.101.113' { $data.CryptoClass = 'ClassicalPublicKey' }
                        }
                        if ($null -ne $publicKey) {
                            # PowerShell's adapter can expose a provider override as
                            # write-only (RSAOpenSsl). Invoke the public base getter
                            # instead; virtual dispatch still uses the actual key.
                            try {
                                $sizeProperty = [Security.Cryptography.AsymmetricAlgorithm].GetProperty('KeySize')
                                $data.KeySizeBits = $sizeProperty.GetValue($publicKey)
                            }
                            catch { Write-Verbose 'Public key size is not available from this runtime.' }
                        }
                    }
                    catch {
                        $data.EvidenceStatus = 'CertificateMalformedOrUnsupported'
                        $data.PublicKeyOid = ''; $data.SignatureOid = ''; $data.KeySizeBits = ''
                        $data.CertificateSha256 = ''; $data.CryptoClass = 'Unknown'
                    }
                    finally {
                        if ($null -ne $publicKey) { $publicKey.Dispose() }
                        if ($null -ne $cert) { $cert.Dispose() }
                    }
                }
            }
        }
        foreach ($column in @($data.Keys)) { $data[$column] = Protect-SwpCsvCell $data[$column] }
        $rows.Add([pscustomobject]$data)
    }
}
Write-Progress -Activity 'Entra certificate crypto review' -Completed

$stamp = $asOf.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
$csvPath = Join-Path $directory.FullName "Entra_AppCertificateCryptoReview-${stamp}.csv"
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
Write-Host "Applications: $($seen.Count); evidence rows: $($rows.Count); report: $csvPath"
[pscustomobject]@{ Rows = $rows.Count; CsvPath = $csvPath }
