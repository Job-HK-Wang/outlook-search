#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ZipPath,
    [Parameter(Mandatory)][string]$ExpectedSha256,
    [Parameter(Mandatory)][string]$ResultsDirectory,
    [string]$MagePath
)
$ErrorActionPreference = 'Stop'
$root = Split-Path (Split-Path $PSScriptRoot)
foreach ($helper in 'OlsPortablePackage','OlsPortableSigning','OlsLocalEnvironment','OlsLocalTransaction','OlsLocalPurge') {
    . (Join-Path $root "scripts\$helper.ps1")
}
Assert-OlsPowerShell
$zip = (Resolve-Path -LiteralPath $ZipPath).Path
$out = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ResultsDirectory)
if (Test-Path -LiteralPath $out) { throw 'test_output_exists' }
[void][IO.Directory]::CreateDirectory($out)
# Model the real per-user program directory on a regular local volume even when the repository is synced.
$fixture = Join-Path ([IO.Path]::GetTempPath()) ('ols-portable-check-' + [guid]::NewGuid().ToString('N'))
Assert-OlsPlainPath $fixture
[void][IO.Directory]::CreateDirectory($fixture)
$cases = [Collections.Generic.List[string]]::new()
function Confirm-Check([string]$Name,[bool]$Passed) {
    if (!$Passed) { throw "test_failed_$Name" }
    $cases.Add($Name)
}
function Expect-Failure([string]$Name,[string]$Reason,[scriptblock]$Work) {
    try { $null = & $Work }
    catch {
        if ($_.Exception.Message -cne $Reason) {
            throw [InvalidOperationException]::new("test_failed_$Name", $_.Exception)
        }
        Confirm-Check $Name $true
        return
    }
    throw "test_missing_failure_$Name"
}

# Exercise the actual child readback script with empty registry views after uninstall.
$readback = Join-Path $out 'registry-readback'
[void][IO.Directory]::CreateDirectory($readback)
Copy-Item -LiteralPath (Join-Path $root 'scripts\Read-OlsLocalRegistry.ps1') -Destination $readback
@'
$OlsAddinKey = 'Fixture\Addin'
$OlsSetupKey = 'Fixture\Setup'
$OlsInclusionKey = 'Fixture\Inclusion'
function Get-OlsRegValue {}
function Get-OlsHostRegValue {}
function Test-OlsKey { return $false }
'@ | Set-Content -LiteralPath (Join-Path $readback 'OlsLocalEnvironment.ps1') -Encoding UTF8
$emptyRegistration = & (Join-Path $readback 'Read-OlsLocalRegistry.ps1') -Id ([guid]::NewGuid().ToString('B')) | ConvertFrom-Json
$emptyValues = @('Manifest','Behavior','Mode','Id','Url','PublicKey' | Where-Object {
    $property = $emptyRegistration.PSObject.Properties[$_]
    $property -and $null -eq $property.Value
})
Confirm-Check registry_uninstall_null_readback ($emptyValues.Count -eq 6 -and
    $emptyRegistration.AddinExists -eq $false -and $emptyRegistration.InclusionExists -eq $false)

$payload = Join-Path $out 'payload'
$manifest = Expand-OlsVerifiedPackage $zip $ExpectedSha256 $payload
Confirm-Check package_21 (@(Get-ChildItem -LiteralPath $payload -File -Recurse).Count -eq 21)
Expect-Failure bad_zip_hash zip_hash_mismatch { Expand-OlsVerifiedPackage $zip ('0' * 64) (Join-Path $out 'bad') }
foreach ($name in '../escape.dll','OLS.AddIn.dll') {
    $bad = Join-Path $out ('malformed-' + [guid]::NewGuid().ToString('N') + '.zip')
    [IO.File]::Copy($zip,$bad)
    $file = [IO.File]::Open($bad,[IO.FileMode]::Open)
    try {
        $archive = [IO.Compression.ZipArchive]::new($file,[IO.Compression.ZipArchiveMode]::Update,$true)
        try {
            $archive.GetEntry('THIRD_PARTY_NOTICES.txt').Delete()
            $stream = $archive.CreateEntry($name).Open()
            try { $stream.WriteByte(1) } finally { $stream.Dispose() }
        } finally { $archive.Dispose() }
    } finally { $file.Dispose() }
    $case = if ($name.StartsWith('..')) { 'zip_traversal' } else { 'zip_duplicate_entry' }
    Expect-Failure $case zip_inventory_invalid { Expand-OlsVerifiedPackage $bad (Get-OlsSha256 $bad) (Join-Path $out 'bad') }
}
$workerFile = Join-Path $payload 'Worker\OLS.Worker.dll'
$saved = [IO.File]::ReadAllBytes($workerFile)
$metadata = Join-Path $payload 'version-manifest.json'
$metadataBytes = [IO.File]::ReadAllBytes($metadata)
try {
    $changed = [byte[]]$saved.Clone()
    $changed[$changed.Length-1] = $changed[$changed.Length-1] -bxor 1
    [IO.File]::WriteAllBytes($workerFile,$changed)
    Expect-Failure changed_worker payload_hash_mismatch { Assert-OlsPackageInventory $payload }
    $rehashed = [IO.File]::ReadAllText($metadata) | ConvertFrom-Json
    ($rehashed.Files | Where-Object Path -CEQ 'Worker/OLS.Worker.dll').Sha256 = Get-OlsSha256 $workerFile
    [IO.File]::WriteAllText($metadata,($rehashed | ConvertTo-Json -Depth 5),[Text.Encoding]::UTF8)
    Expect-Failure rehashed_worker worker_pin_mismatch { Assert-OlsPackageInventory $payload }
} finally {
    [IO.File]::WriteAllBytes($workerFile,$saved)
    [IO.File]::WriteAllBytes($metadata,$metadataBytes)
}

$setup = [Security.Cryptography.CspParameters]::new(24,$OlsCsp)
$setup.KeyNumber = 2
$setup.KeyContainerName = 'OLS-Synthetic-' + [guid]::NewGuid().ToString('N')
$setup.Flags = [Security.Cryptography.CspProviderFlags]::UseNonExportableKey
$key = [Security.Cryptography.RSACryptoServiceProvider]::new(2048,$setup)
$key.PersistKeyInCsp = $false
try {
    $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new(
        'CN=OLS Synthetic Manifest Check',$key,[Security.Cryptography.HashAlgorithmName]::SHA256,
        [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $eku = [Security.Cryptography.OidCollection]::new()
    [void]$eku.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.3'))
    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($eku,$true))
    $created = $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1),[DateTimeOffset]::Now.AddDays(2))
    try {
        $certificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new($created.RawData)
        $certificate.PrivateKey = $key
        # Exercise the same wrapper shape returned by the certificate provider.
        $certificate | Add-Member NoteProperty SyntheticProviderMetadata $true
    } finally { $created.Dispose() }
    try {
        $signature = Set-OlsLocalManifestSignatures $payload $manifest.Version $certificate
        Confirm-Check sha256_dual_manifest ($signature.AppChain -ceq 'local_self_signed' -and $signature.DeploymentChain -ceq 'local_self_signed')
        $application = Join-Path $payload 'OLS.AddIn.dll.manifest'
        $deployment = Join-Path $payload 'OLS.AddIn.vsto'
        $doc = Read-OlsManifest $deployment
        $dep = Get-OlsSingleXmlNode $doc "//*[@codebase and @dependencyType='install']"
        $bytes = [IO.File]::ReadAllBytes($application)
        $digester = [Security.Cryptography.SHA256]::Create()
        try { $expected = [Convert]::ToBase64String($digester.ComputeHash($bytes)) } finally { $digester.Dispose() }
        Confirm-Check signed_app_hash ($expected -ceq $dep.SelectSingleNode(".//*[local-name()='DigestValue']").InnerText)
        if (!$MagePath) {
            $sdk = Join-Path ([Environment]::GetEnvironmentVariable('ProgramFiles(x86)')) 'Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\mage.exe'
            if (Test-Path -LiteralPath $sdk -PathType Leaf) { $MagePath = $sdk }
        }
        if (!$MagePath) { throw 'test_mage_required' }
        foreach ($file in $application,$deployment) {
            $null = & $MagePath -Verify $file
            Confirm-Check ('mage_' + [IO.Path]::GetExtension($file).TrimStart('.')) ($LASTEXITCODE -eq 0)
        }
        $doc.DocumentElement.SetAttribute('changed','yes')
        Expect-Failure changed_signed_xml vsto_signature_invalid { Test-OlsSignedManifest (Get-OlsCmiApi) $doc $certificate }
        $owner = [pscustomobject]@{
            Schema=1;Id=[guid]::NewGuid().ToString('B');Version=$manifest.Version;PackageMvid=$manifest.PackageMvid
            ZipSha256=$ExpectedSha256;DeploymentSha256=(Get-OlsSha256 $deployment)
            PublisherThumbprint=$certificate.Thumbprint;PublicKey=$signature.PublicKey
        }
    } finally { $certificate.Dispose() }
} finally { $key.Dispose() }

Confirm-Check github_rate_limited ((Get-OlsReleaseFailure 403 @{'X-RateLimit-Remaining'='0'} '') -ceq 'github_rate_limited')
Confirm-Check github_forbidden ((Get-OlsReleaseFailure 403 $null 'Forbidden') -ceq 'github_access_denied')
Confirm-Check github_too_many_requests ((Get-OlsReleaseFailure 429 $null '') -ceq 'github_rate_limited')
Expect-Failure unsafe_download_host github_asset_invalid { Save-OlsGithubAsset 'https://example.invalid/resource' 'unused' 1 }

# Test the real transaction with real file moves and a private registry model.
$paths = [pscustomobject]@{State=(Join-Path $fixture 'state');Install=(Join-Path $fixture 'install');Data=(Join-Path $fixture 'data')}
[void][IO.Directory]::CreateDirectory($paths.State)
$dirs = Get-OlsTransactionPaths $paths $owner.Id
$script:registered = $null
$script:rejectReadback = $true
function Read-OlsSnapshot([string]$Id) {
    $url = Get-OlsDeploymentUri $paths
    $addin = @{}
    $mode = @{}
    $inclusion = @{}
    if ($script:registered) {
        $addin.Manifest = @{Value="$url|vstolocal";Kind='String'}
        $mode.InstallMode = @{Value='LocalScript';Kind='String'}
        $mode.LocalScriptInstallId = @{Value=$Id;Kind='String'}
        $inclusion.Url = @{Value=$url;Kind='String'}
        $inclusion.PublicKey = @{Value=$script:registered.PublicKey;Kind='String'}
    }
    foreach ($item in $addin,$mode,$inclusion) { [pscustomobject]@{Existed=($item.Count -gt 0);Values=$item} }
}
function Restore-OlsSnapshot([string]$Id,$Snapshot) {
    $script:registered = if ($Snapshot[2].Values.PublicKey) {
        [pscustomobject]@{PublicKey=$Snapshot[2].Values.PublicKey.Value}
    }
}
function Clear-OlsRegistryInstall([string]$Id) { $script:registered = $null }
function Set-OlsRegistryInstall($Paths,$Owner) { $script:registered = $Owner }
function Confirm-OlsRegistryInstall($Paths,$Owner,[switch]$Removed) {
    if ($script:rejectReadback) { throw 'registry_readback_failed' }
    if ($Removed -eq [bool]$script:registered) { throw 'registry_readback_failed' }
}

Copy-Item -LiteralPath $payload -Destination $dirs.Stage -Recurse
Expect-Failure first_install_rollback registry_readback_failed { Invoke-OlsLocalTransaction $paths $null $owner install -Synthetic }
Confirm-Check first_install_clean (!$script:registered -and !(Test-Path -LiteralPath $paths.Install) -and !(Test-Path -LiteralPath $dirs.Journal))
Copy-Item -LiteralPath $payload -Destination $dirs.Stage -Recurse
$script:rejectReadback = $false
Invoke-OlsLocalTransaction $paths $null $owner install -Synthetic
Confirm-Check local_owner_record ((Read-OlsLocalJson $dirs.Owner).ZipSha256 -ceq $ExpectedSha256)
Copy-Item -LiteralPath $payload -Destination $dirs.Stage -Recurse
$script:rejectReadback = $true
Expect-Failure repair_rollback registry_readback_failed { Invoke-OlsLocalTransaction $paths $owner $owner install -Synthetic }
Confirm-Check repair_preserves_program_and_registration ($null -ne $script:registered -and
    (Get-OlsSha256 (Join-Path $paths.Install 'OLS.AddIn.vsto')) -ceq $owner.DeploymentSha256 -and
    !(Test-Path -LiteralPath $dirs.Journal))
[void][IO.Directory]::CreateDirectory($paths.Data)
[IO.File]::WriteAllText((Join-Path $paths.Data 'label-policy.json'),'synthetic')
$recovery = Join-Path $paths.Data 'active-view-filters.json'
[IO.File]::WriteAllText($recovery,'invalid')
Confirm-Check pending_view_blocks_deletion (!(Test-OlsViewRecovery $recovery))
Add-Type -AssemblyName System.Security
foreach ($fixtureContent in '[]','[{}]') {
    $protected = [Security.Cryptography.ProtectedData]::Protect(
        [Text.Encoding]::UTF8.GetBytes($fixtureContent),$null,'CurrentUser')
    $json = @{Version=1;Ciphertext=[Convert]::ToBase64String($protected)} | ConvertTo-Json -Compress
    [IO.File]::WriteAllText($recovery,$json)
    if ($fixtureContent -eq '[]') { Confirm-Check encrypted_empty_journal_is_clear (Test-OlsViewRecovery $recovery) }
    else { Confirm-Check encrypted_pending_journal_blocks (!(Test-OlsViewRecovery $recovery)) }
}
[IO.File]::Delete($recovery)
Confirm-Check missing_view_journal_is_clear (Test-OlsViewRecovery $recovery)
$script:rejectReadback = $false
Invoke-OlsLocalTransaction $paths $owner $owner remove -Synthetic
Confirm-Check uninstall_keeps_data (!$script:registered -and !(Test-Path -LiteralPath $paths.Install) -and
    [IO.File]::ReadAllText((Join-Path $paths.Data 'label-policy.json')) -ceq 'synthetic')
Confirm-Check purge_allowlist (@(Get-OlsOwnedDataInventory $paths.Data).Count -eq 2)
$sentinel = Join-Path $paths.Data 'foreign.txt'
[IO.File]::WriteAllText($sentinel,'keep')
Expect-Failure purge_foreign_file unknown_data_file { Get-OlsOwnedDataInventory $paths.Data }
Confirm-Check purge_foreign_file_preserved ([IO.File]::Exists($sentinel))
function Test-OlsOfficeRunning { return $true }
Expect-Failure outlook_open outlook_or_worker_running { Assert-OlsIdle $paths }
function Test-OlsOfficeRunning { return $false }
$profileRoot = Join-Path $paths.Data ('Profiles\' + ('3' * 32))
[void][IO.Directory]::CreateDirectory($profileRoot)
$lockFile = Join-Path $profileRoot 'writer-session.lock'
$lease = [IO.File]::Open($lockFile,[IO.FileMode]::CreateNew,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
try { Expect-Failure live_writer_lock index_in_use { Assert-OlsIdle $paths } }
finally { $lease.Dispose(); [IO.File]::Delete($lockFile) }
$wal = Join-Path $profileRoot 'index.db-wal'
[IO.File]::WriteAllBytes($wal,[byte[]]@(1,2,3))
Expect-Failure preserve_nonzero_wal index_wal_not_empty { Assert-OlsIdle $paths -CleanWal }
[IO.File]::Delete($wal)
[IO.Directory]::Delete($profileRoot)
[IO.Directory]::Delete((Split-Path $profileRoot))
function Get-OlsRegValue { if ($args[2] -eq 'InstallerFamily') { 'synthetic-msi-family' } }
function Test-OlsKey { return $false }
Expect-Failure msi_conflict msi_managed { Assert-OlsNoMsi }
function Get-OlsRegValue { if ($args[2] -eq 'OLS.AddIn') { '0' } }
Expect-Failure outlook_policy_block office_policy_blocked { Assert-OlsPolicy }
[IO.File]::Delete($sentinel)
[IO.File]::Delete((Join-Path $paths.Data 'label-policy.json'))
[IO.Directory]::Delete($paths.Data)
[IO.Directory]::Delete($paths.State)
[IO.Directory]::Delete($fixture)

[ordered]@{
    Passed=$true; ZipSha256=$ExpectedSha256; Mvid=$manifest.PackageMvid; SourceCommit=$manifest.SourceCommit
    WindowsPowerShell=$PSVersionTable.PSVersion.ToString(); Cases=@($cases.ToArray())
    StoreWritePerformed=$false; RealRegistryWritePerformed=$false; LiveOutlookValidated=$false
    AppChain=$signature.AppChain; DeploymentChain=$signature.DeploymentChain
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $out 'portable-checks.json') -Encoding UTF8
