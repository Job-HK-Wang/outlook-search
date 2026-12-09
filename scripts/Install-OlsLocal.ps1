#Requires -Version 5.1
[CmdletBinding(SupportsShouldProcess,ConfirmImpact='High',DefaultParameterSetName='Inspect')]
param(
    [Parameter(Mandatory,ParameterSetName='Offline')][string]$ZipPath,
    [Parameter(Mandatory,ParameterSetName='Offline')][string]$ExpectedSha256,
    [Parameter(Mandatory,ParameterSetName='Online')][string]$ReleaseTag,
    [Parameter(Mandatory,ParameterSetName='Inspect')][switch]$Preflight,
    [Parameter(ParameterSetName='Offline')][Parameter(ParameterSetName='Online')][switch]$Repair
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'OlsPortablePackage.ps1')
. (Join-Path $PSScriptRoot 'OlsPortableSigning.ps1')
. (Join-Path $PSScriptRoot 'OlsLocalEnvironment.ps1')
. (Join-Path $PSScriptRoot 'OlsLocalTransaction.ps1')

$lock = $null
$downloads = $null
$stage = $null
$ownedStage = $false
$cert = $null
$commitAttempted = $false
$exitCode = 1
try {
    Assert-OlsPowerShell
    $null = Find-OlsClassicOutlook
    Assert-OlsPolicy
    $missing = @(Get-OlsMissingPrerequisites)
    if ($missing.Count) {
        $catalog = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\phase0\public-prerequisites.json') -Raw | ConvertFrom-Json
        foreach ($id in $missing) { Write-Output "$id $($catalog.$id.url)" }
        throw 'prerequisites_missing'
    }
    $null = Get-OlsCmiApi
    $paths = Get-OlsLocalPaths
    Assert-OlsNativeRegistration
    Assert-OlsNoMsi
    Assert-OlsIdle $paths
    if ($Preflight) {
        if ([IO.File]::Exists((Join-Path $paths.State 'transaction.json'))) { throw 'transaction_recovery_required' }
        $null = Get-OlsLocalScriptOwner $paths
        Write-Output 'preflight_passed'
        exit 0
    }
    if (!$PSCmdlet.ShouldProcess('OLS for your Windows user',
        'Verify the package, create or reuse a local certificate, and register the add-in and its scoped VSTO trust')) { exit 0 }

    $clock = [Diagnostics.Stopwatch]::StartNew()
    $lock = Enter-OlsLocalScriptLock $paths
    Repair-OlsInterruptedTransaction $paths
    $owner = Get-OlsLocalScriptOwner $paths
    if ($Repair -and !$owner) { throw 'repair_ownership_missing' }
    $tagVersion = $null
    if ($ReleaseTag) {
        $downloads = Join-Path $paths.State ('download-' + [guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory($downloads)
        $release = Get-OlsReleasePackage $ReleaseTag $downloads
        $ZipPath = $release.Path
        $ExpectedSha256 = $release.Sha256
        $tagVersion = $release.Version
    } else {
        Assert-OlsPlainPath ((Resolve-Path -LiteralPath $ZipPath).Path)
    }
    $id = if ($owner) { $owner.Id } else { [guid]::NewGuid().ToString('B') }
    $dirs = Get-OlsTransactionPaths $paths $id
    $stage = $dirs.Stage
    # A failed process before journaling can leave this path. Keep incomplete material for diagnosis.
    if (Test-Path -LiteralPath $stage) { throw 'transaction_recovery_required' }
    $ownedStage = $true
    $manifest = Expand-OlsVerifiedPackage $ZipPath $ExpectedSha256 $stage
    if ($tagVersion -and $manifest.Version -cne $tagVersion) { throw 'payload_manifest_invalid' }
    if ($owner -and [version]$manifest.Version -lt [version]$owner.Version) { throw 'downgrade_blocked' }
    if ($Repair -and ($manifest.Version -cne $owner.Version -or $manifest.PackageMvid -cne $owner.PackageMvid -or
        $ExpectedSha256 -ine $owner.ZipSha256)) { throw 'repair_payload_mismatch' }
    Assert-OlsPolicy
    Assert-OlsIdle $paths
    $cert = Get-OlsLocalCertificate $owner.PublisherThumbprint
    $signed = Set-OlsLocalManifestSignatures $stage $manifest.Version $cert.Certificate
    $target = [ordered]@{
        Schema=1;Id=$id;Version=$manifest.Version;PackageMvid=$manifest.PackageMvid
        ZipSha256=$ExpectedSha256.ToUpperInvariant();PublisherThumbprint=$cert.Certificate.Thumbprint
        PublicKey=$signed.PublicKey;DeploymentSha256=(Get-OlsSha256 (Join-Path $stage 'OLS.AddIn.vsto'))
    }
    Assert-OlsPolicy
    $commitAttempted = $true
    Invoke-OlsLocalTransaction $paths $owner ([pscustomobject]$target) install
    $exitCode = 0
    [pscustomobject]@{
        Result='installed'; Version=$manifest.Version; PackageMvid=$manifest.PackageMvid
        ChangeMilliseconds=[int]$clock.Elapsed.TotalMilliseconds
        ApplicationChain=$signed.AppChain; DeploymentChain=$signed.DeploymentChain
    } | ConvertTo-Json -Compress
} catch { Write-OlsSafeFailure $_ }
finally {
    if ($lock) {
        # Retain a journal and its backup when rollback itself could not complete.
        if ($ownedStage -and ![IO.File]::Exists((Join-Path $paths.State 'transaction.json'))) {
            try { Remove-OlsProgramInventory $stage } catch {}
        }
        if ($downloads -and [IO.Directory]::Exists($downloads)) {
            try {
                Assert-OlsPlainPath $downloads
                foreach ($file in Get-ChildItem -LiteralPath $downloads -File -Force) {
                    if ($file.Name -cmatch '^OLS-x64-[0-9.]+-portable-payload\.zip(?:\.sha256)?$') {
                        [IO.File]::Delete((Assert-OlsRegularFile $file.FullName).FullName)
                    }
                }
                [IO.Directory]::Delete($downloads)
            } catch {}
        }
        if ($exitCode -and !$commitAttempted -and $cert -and $cert.Created) {
            try { Remove-Item -LiteralPath "Cert:\CurrentUser\My\$($cert.Certificate.Thumbprint)" -DeleteKey -ErrorAction Stop } catch {}
        }
        $lock.Dispose()
    }
}
exit $exitCode
