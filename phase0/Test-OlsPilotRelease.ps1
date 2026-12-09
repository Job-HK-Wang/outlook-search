#Requires -Version 7.2
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$fixture = Join-Path $root ('.build\installer-checks\release-' + [guid]::NewGuid().ToString('N'))
foreach ($folder in 'phase0','candidate','public') {
    [void][IO.Directory]::CreateDirectory((Join-Path $fixture $folder))
}
. (Join-Path $PSScriptRoot 'OlsProbeRegistration.ps1')
$publisher = Join-Path $fixture 'phase0\Publish-OlsInstaller.ps1'
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Publish-OlsInstaller.ps1') -Destination $publisher
$candidate = Join-Path $fixture 'candidate'
$public = Join-Path $fixture 'public'
$version = '1.0.3'
$exe = Join-Path $candidate "OL-NPS-Setup-x64-$version-pilot.exe"
[IO.File]::WriteAllBytes($exe,[byte[]](0,1,2,3))
$hash = (Get-FileHash -LiteralPath $exe).Hash
$mvid = [guid]::NewGuid().ToString('N')
$report = Join-Path $candidate 'clean-vm-acceptance.json'
$auditPath = Join-Path $candidate 'artifact-audit.json'
$legacy = Join-Path $public 'OL-NPS-Pilot-1.0.2-x64-試用包.zip'
[IO.File]::WriteAllBytes($legacy,[byte[]](9,8,7))
$legacyHash = (Get-FileHash -LiteralPath $legacy).Hash
"$hash  $([IO.Path]::GetFileName($exe))" | Set-Content -LiteralPath "$exe.sha256" -Encoding ascii
$data = [ordered]@{ InstallerSha256=$hash; Version=$version; Channel='Pilot'; PackageMvid=$mvid; Passed=$true }
$data | ConvertTo-Json | Set-Content -LiteralPath $auditPath
$data | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $candidate 'build-receipt.json')
$evidence = [ordered]@{
    InstallerSha256=$hash; PackageMvid=$mvid
    Upgrades=@([ordered]@{ FromVersion='1.0.0'; Passed=$true },[ordered]@{ FromVersion='1.0.2'; Passed=$true })
    Shutdown=[ordered]@{ Passed=$true; WorkerExitCode=0; ExitDelayMs=900; WalBytes=0; RemainingSessionWorkers=0 }
    CentralFilterPerformance=[ordered]@{
        SameMachineAndData=$true; FirstApply=$true
        Cases=@(
            [ordered]@{ Displayed=19; BaselineMs=@(90,120,100,100,100); CandidateMs=@(81,80,75,80,69) },
            [ordered]@{ Displayed=50; BaselineMs=@(200,200,210,195,195); CandidateMs=@(158,152,145,150,159) }
        )
    }
}
foreach ($flag in 'OfflineCleanMachine','PrerequisitesPresent','PrerequisitesInstalled','ResumeAfterReboot',
    'Uninstall','RegistrationReadback','OutlookConnected','UpgradePreservedData','RollbackRestoredRegistration',
    'OutlookCompatibility','SearchAndApproval','Repair','PendingViewRecovery','MixedMoveReconciliation',
    'PolicyMigration','DeferredCentralCount') {
    $evidence[$flag]=$true
}
function Write-TestReceipt { $evidence | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $report }
function Expect-Rejection([string]$message) {
    try { & $publisher -InstallerPath $exe -CleanMachineReceipt $report -WhatIf }
    catch { if ($_.Exception.Message -like $message) { return }; throw }
    throw "Missing rejection for $message."
}

$evidence.OfflineCleanMachine='true'
Write-TestReceipt
Expect-Rejection '*incomplete (OfflineCleanMachine)*'
$evidence.OfflineCleanMachine=$true
$evidence.Upgrades[1].Passed=$false
Write-TestReceipt
Expect-Rejection '*in-place upgrade from 1.0.2*'
$evidence.Upgrades[1].Passed=$true
$evidence.CentralFilterPerformance.Cases[0].CandidateMs=@(81,81,81,77,72)
Write-TestReceipt
Expect-Rejection '*by 20% for 19 imports*'
$evidence.CentralFilterPerformance.Cases[0].CandidateMs=@(81,80,75,80,69)
$evidence.PackageMvid=[guid]::NewGuid().ToString('N')
Write-TestReceipt
Expect-Rejection '*reference this exact installer*'
$evidence.PackageMvid=$mvid
$evidence.Shutdown.WalBytes=1
Write-TestReceipt
Expect-Rejection '*WAL shutdown acceptance*'
$evidence.Shutdown.WalBytes=0
Write-TestReceipt
$target = Join-Path $public "OL-NPS-Pilot-$version-x64-試用包.zip"
& $publisher -InstallerPath $exe -CleanMachineReceipt $report -WhatIf
if (Test-Path -LiteralPath $target) { throw 'WhatIf wrote a release ZIP.' }
$published = & $publisher -InstallerPath $exe -CleanMachineReceipt $report -Confirm:$false
if ($published -ne $target -or !(Test-Path -LiteralPath $target) -or
    (Get-FileHash -LiteralPath $legacy).Hash -cne $legacyHash) { throw 'Pilot ZIP or legacy output mismatch.' }
try { & $publisher -InstallerPath $exe -CleanMachineReceipt $report -Confirm:$false; throw 'Publish allowed overwrite.' }
catch { if ($_.Exception.Message -notlike 'A Pilot ZIP already uses*') { throw } }

# No registry calls. Exercise the transaction with an injected verification failure.
$fake = [pscustomobject]@{ Manifest='prior'; Restored=$false }
try {
    Invoke-OlsRegistrationSwitch { $fake.Manifest='new' } { throw 'simulated verify failure' } {
        $fake.Manifest='prior'; $fake.Restored=$true
    }
    throw 'Failed verification did not propagate.'
}
catch { if ($_.Exception.Message -cne 'simulated verify failure') { throw } }
if (!$fake.Restored -or $fake.Manifest -cne 'prior') { throw 'Prior registration was not restored.' }

# Only encrypt fixed test values. The live journal and credentials are untouched.
$journal = Join-Path $fixture 'test-view-journal.json'
if (!(Test-OlsViewRecoveryClear $journal)) { throw 'Missing journal blocked removal.' }
foreach ($plaintext in '[]','[{}]') {
    $data=[Security.Cryptography.ProtectedData]::Protect([Text.Encoding]::UTF8.GetBytes($plaintext),$null,'CurrentUser')
    @{ Version=1; Ciphertext=[Convert]::ToBase64String($data) } | ConvertTo-Json | Set-Content -LiteralPath $journal
    if ((Test-OlsViewRecoveryClear $journal) -ne ($plaintext -eq '[]')) { throw 'Journal removal guard failed.' }
}
'{broken' | Set-Content -LiteralPath $journal
if (Test-OlsViewRecoveryClear $journal) { throw 'Unreadable journal did not block removal.' }

Write-Output 'PASS Pilot same-build publication, 1.0.0 and 1.0.2 gates, performance, WhatIf and no overwrite'
Write-Output 'PASS versioned registration rollback and DPAPI uninstall guard on synthetic files'

# A public archive requires the extra lifecycle evidence and a genuine timestamped signature.
$exe = Join-Path $candidate "OL-NPS-Setup-x64-$version.exe"
[IO.File]::WriteAllBytes($exe,[byte[]](0,1,2,3))
"$hash  $([IO.Path]::GetFileName($exe))" | Set-Content -LiteralPath "$exe.sha256" -Encoding ascii
$data = [ordered]@{InstallerSha256=$hash; Version=$version; Channel='Release'; PackageMvid=$mvid; Passed=$true
    WixVersion='5.0.2'; ReleaseSigningVerified=$true; PrerequisiteMode='External'
    PrerequisiteCatalogSha256=('A' * 64)
    ExternalPrerequisiteAudit=@{Verified=$true; CatalogSha256=('A' * 64); EmbeddedVendorFiles=0}}
$data | ConvertTo-Json | Set-Content -LiteralPath $auditPath
$data | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $candidate 'build-receipt.json')
Write-TestReceipt
Expect-Rejection '*Release lifecycle acceptance is incomplete*'
foreach ($gate in 'OnlinePrerequisiteDownloadVerified','OfflineSidecarVerified','AlteredSidecarRejected',
    'UnavailablePrerequisiteExplained','UpgradeFromPriorPublisher','DowngradeBlocked','LegacyRejectedRetainedV2',
    'UpgradeSnapshotVerified','MigrationInterruptionVerified','RepairRecoveredV2',
    'UninstallPreservedData','UninstallRemovedData','ReinstallReusedPreservedData',
    'CleanReinstallAfterPurge','SecondAccountIsolated','SilentUninstallPreservedData') {
    $evidence[$gate]=$true
}
Write-TestReceipt
Expect-Rejection '*Official timestamped Release signature has not been verified*'
if (Test-Path -LiteralPath (Join-Path $public "OL-NPS-$version-x64.zip")) { throw 'An unsigned public ZIP was published.' }
Write-Output 'PASS public lifecycle gates and fail-closed signature check'

# The fixture has its own source root and its own .build, with no valid signing material.
$scripts = Join-Path $fixture 'phase0'
foreach ($name in 'Freeze-OlsPilotBaseline.ps1','Build-OlsOfflineInstaller.ps1','Get-OlsSourcePins.ps1','OlsProbeRegistration.ps1') {
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot $name) -Destination $scripts
}
. (Join-Path $scripts 'Get-OlsSourcePins.ps1')
foreach ($project in 'OLS.AddIn','OLS.Core','OLS.Protocol','OLS.Storage','OLS.Worker','OLS.Installer') {
    $directory = Join-Path $fixture "src\$project"
    [void][IO.Directory]::CreateDirectory((Join-Path $directory 'obj'))
    '{}' | Set-Content -LiteralPath (Join-Path $directory 'obj\exclude.json')
    'synthetic source' | Set-Content -LiteralPath (Join-Path $directory 'fixture.cs')
}
foreach ($name in 'Directory.Build.props','global.json') {
    'synthetic source' | Set-Content -LiteralPath (Join-Path $fixture $name)
}
$stage = Join-Path $fixture '.build\local-probe\20261203T0000000000000Z'
$versioned = Join-Path $stage ('signed-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory((Join-Path $versioned 'Worker'))
$dummy = [System.Management.Automation.PSObject].Assembly
Copy-Item -LiteralPath $dummy.Location -Destination (Join-Path $versioned 'OLS.AddIn.dll')
foreach ($name in 'OLS.AddIn.dll.manifest','OLS.AddIn.vsto') {
    'synthetic template' | Set-Content -LiteralPath (Join-Path $versioned $name)
}
$pins = @(foreach ($name in @('OLS.Worker.dll') + @(1..10 | ForEach-Object { "SyntheticWorker$_.dll" })) {
    $file = Join-Path $versioned "Worker\$name"
    'synthetic worker' | Set-Content -LiteralPath $file
    [pscustomobject]@{ Name=$name; Sha256=(Get-FileHash -LiteralPath $file).Hash }
})
$stagePath = Join-Path $stage 'probe-manifest.json'
@{ StageDirectory=$stage; WorkerFiles=$pins; PilotSourceFiles=@(Get-OlsPilotSourcePins $fixture) } |
    ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $stagePath
$deploymentMvid = $dummy.ManifestModule.ModuleVersionId.ToString('N')
$registryPath = Join-Path $versioned 'OLS.AddIn.vsto'
$files = @(foreach ($name in 'OLS.AddIn.dll','OLS.AddIn.dll.manifest','OLS.AddIn.vsto') {
    [pscustomobject]@{ Name=$name; Sha256=(Get-FileHash -LiteralPath (Join-Path $versioned $name)).Hash }
})
$deploymentPath = Join-Path $stage "deployment-$deploymentMvid.json"
@{ ManifestPath=$registryPath; StageManifest=$stagePath; IndependentVerification=$true; ModuleVersionId=$deploymentMvid
    PayloadFiles=$files; RegistryManifest=([uri]::new($registryPath)).AbsoluteUri + '|vstolocal' } |
    ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $deploymentPath
$livePath = Join-Path $stage 'local-acceptance.json'
$workerPath = Join-Path $stage 'worker-checks.json'
@{ ModuleVersionId=$deploymentMvid; AddInConnected=$true; Shutdown=@{ Passed=$true } } |
    ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $livePath
@{ Passed=$true; WorkerAssemblySha256=$pins[0].Sha256 } | ConvertTo-Json | Set-Content -LiteralPath $workerPath
$freeze = & (Join-Path $scripts 'Freeze-OlsPilotBaseline.ps1') -DeploymentReceipt $deploymentPath -WorkerChecksReceipt $workerPath -LocalAcceptanceReceipt $livePath
$baselineBuilder = Join-Path $scripts 'Build-OlsOfflineInstaller.ps1'
& $baselineBuilder -BaselineManifest $freeze -ValidateBaselineOnly
$oldBaselineHash = (Get-FileHash -LiteralPath $freeze).Hash
$nativeHeader = Join-Path $fixture 'src\OLS.Installer\NativeFixture.h'
'synthetic native revision' | Set-Content -LiteralPath $nativeHeader
$freezeArgs = @{ DeploymentReceipt=$deploymentPath; WorkerChecksReceipt=$workerPath; LocalAcceptanceReceipt=$livePath }
try {
    & (Join-Path $scripts 'Freeze-OlsPilotBaseline.ps1') @freezeArgs
    throw 'Changed native sources were accepted without a native test receipt.'
} catch { if ($_.Exception.Message -notlike 'The current sources differ*') { throw } }
$nativeReceipt = Join-Path $stage 'native-checks.json'
$nativeChecks = [ordered]@{Passed=$true;UnsignedBootstrapperCompiled=$true;UnsignedMsiActionCompiled=$true;
    SyntheticLifecyclePassed=$true;ApplyAndVerificationPassed=$true;
    SourceFiles=@([pscustomobject]@{Name='NativeFixture.h';Sha256=(Get-FileHash -LiteralPath $nativeHeader).Hash})}
$nativeChecks.Passed='true'
$nativeChecks|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $nativeReceipt
try {
    & (Join-Path $scripts 'Freeze-OlsPilotBaseline.ps1') @freezeArgs -InstallerChecksReceipt $nativeReceipt
    throw 'A string was accepted as native test success.'
} catch { if ($_.Exception.Message -notlike 'Native installer checks are incomplete*') { throw } }
$nativeChecks.Passed=$true
$correctHash=$nativeChecks.SourceFiles[0].Sha256
$nativeChecks.SourceFiles[0].Sha256='0'*64
$nativeChecks|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $nativeReceipt
try {
    & (Join-Path $scripts 'Freeze-OlsPilotBaseline.ps1') @freezeArgs -InstallerChecksReceipt $nativeReceipt
    throw 'Wrong native source hashes were accepted.'
} catch { if ($_.Exception.Message -notlike 'Native installer checks do not match*') { throw } }
$nativeChecks.SourceFiles[0].Sha256=$correctHash
$nativeChecks|ConvertTo-Json -Depth 5|Set-Content -LiteralPath $nativeReceipt
$nativeFreeze = & (Join-Path $scripts 'Freeze-OlsPilotBaseline.ps1') @freezeArgs -InstallerChecksReceipt $nativeReceipt
if ($nativeFreeze -eq $freeze -or (Get-FileHash -LiteralPath $freeze).Hash -cne $oldBaselineHash) {
    throw 'A native revision replaced its accepted baseline.'
}
& $baselineBuilder -BaselineManifest $nativeFreeze -ValidateBaselineOnly
$coreFile=Join-Path $fixture 'src\OLS.Core\fixture.cs'
$coreBytes=[IO.File]::ReadAllBytes($coreFile)
try {
    'changed managed source'|Set-Content -LiteralPath $coreFile
    try {
        & (Join-Path $scripts 'Freeze-OlsPilotBaseline.ps1') @freezeArgs -InstallerChecksReceipt $nativeReceipt
        throw 'A native receipt allowed a managed source change.'
    } catch { if ($_.Exception.Message -notlike 'Only native installer sources may differ*') { throw } }
} finally {[IO.File]::WriteAllBytes($coreFile,$coreBytes)}
Write-Output 'PASS immutable native-only revisions, exact test/source hashes, typed proof and managed-source isolation'
$frozenSource = Join-Path (Split-Path $freeze) 'Source\src\OLS.Installer\fixture.cs'
'tampered synthetic source' | Set-Content -LiteralPath $frozenSource
try {
    & $baselineBuilder -BaselineManifest $freeze -ValidateBaselineOnly
    throw 'Tampered frozen input was accepted.'
}
catch { if ($_.Exception.Message -notlike 'SHA-256 mismatch*') { throw } }
Write-Output 'PASS frozen versioned baseline and changed-source rejection, without signing'
