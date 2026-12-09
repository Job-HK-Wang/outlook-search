#Requires -Version 5.1
[CmdletBinding(SupportsShouldProcess,ConfirmImpact='High')]
param([switch]$RemoveCert,[switch]$PurgeData)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'OlsPortablePackage.ps1')
. (Join-Path $PSScriptRoot 'OlsPortableSigning.ps1')
. (Join-Path $PSScriptRoot 'OlsLocalEnvironment.ps1')
. (Join-Path $PSScriptRoot 'OlsLocalTransaction.ps1')
. (Join-Path $PSScriptRoot 'OlsLocalPurge.ps1')

$lock = $null
try {
    Assert-OlsPowerShell
    $paths = Get-OlsLocalPaths
    Assert-OlsNativeRegistration
    Assert-OlsNoMsi
    Assert-OlsIdle $paths
    if (!$PSCmdlet.ShouldProcess('OLS for your Windows user','Remove only the local script installation and its scoped VSTO trust')) { exit 0 }
    $lock = Enter-OlsLocalScriptLock $paths
    Repair-OlsInterruptedTransaction $paths
    $owner = Get-OlsLocalScriptOwner $paths
    if (!$owner) { throw 'local_install_not_found' }
    if (!(Test-OlsViewRecovery (Join-Path $paths.Data 'active-view-filters.json'))) { throw 'view_recovery_pending' }
    if ($PurgeData) {
        Assert-OlsIdle $paths -CleanWal
        if (Test-Path -LiteralPath $paths.Data) { $null = @(Get-OlsOwnedDataInventory $paths.Data) }
        if (!$PSCmdlet.ShouldContinue('The encrypted index, source configuration, and approvals will be deleted.', 'Delete OLS data') -or
            !$PSCmdlet.ShouldContinue('This data removal is permanent. Confirm again to continue.', 'Confirm permanent deletion')) {
            throw 'purge_not_confirmed'
        }
    }
    Invoke-OlsLocalTransaction $paths $owner $owner remove
    if ($RemoveCert) {
        $path = "Cert:\CurrentUser\My\$($owner.PublisherThumbprint)"
        $cert = Get-Item -LiteralPath $path -ErrorAction SilentlyContinue
        if ($cert) {
            if ($cert.Subject -cne $OlsLocalSigner -or (ConvertTo-OlsRsaKeyXml $cert) -cne $owner.PublicKey) { throw 'certificate_owner_mismatch' }
            foreach ($entry in Get-ChildItem -LiteralPath "HKCU:\$OlsInclusionKey" -ErrorAction Stop) {
                if ($entry.GetValue('PublicKey') -ceq $owner.PublicKey) { throw 'certificate_still_in_use' }
            }
            Remove-Item -LiteralPath $path -DeleteKey -ErrorAction Stop
        }
    }
    if ($PurgeData) { Remove-OlsOwnedLocalData $paths }
    [pscustomobject]@{Result='removed';DataPreserved=!$PurgeData} | ConvertTo-Json -Compress
    exit 0
} catch { Write-OlsSafeFailure $_; exit 1 }
finally { if ($lock) { $lock.Dispose() } }
