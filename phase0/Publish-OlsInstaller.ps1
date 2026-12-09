#Requires -Version 7.2
[CmdletBinding(SupportsShouldProcess, ConfirmImpact='High')]
param(
    [Parameter(Mandatory)][string]$InstallerPath,
    [Parameter(Mandatory)][string]$CleanMachineReceipt
)

$ErrorActionPreference = 'Stop'
$exe = Get-Item -LiteralPath $InstallerPath
$audit = Get-Content -LiteralPath (Join-Path $exe.DirectoryName 'artifact-audit.json') -Raw | ConvertFrom-Json
$build = Get-Content -LiteralPath (Join-Path $exe.DirectoryName 'build-receipt.json') -Raw | ConvertFrom-Json
$clean = Get-Content -LiteralPath $CleanMachineReceipt -Raw | ConvertFrom-Json
$version = [string]$build.Version
$channel = [string]$build.Channel
$release = $channel -ceq 'Release'
$suffix = if ($release) { '' } else { '-pilot' }
if ($version -notmatch '^(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,4})$' -or
    [version]$version -lt [version]'1.0.3' -or $channel -cnotin 'Pilot','Release' -or $audit.Channel -cne $channel -or
    $audit.Version -cne $version -or $exe.Name -cne "OL-NPS-Setup-x64-$version$suffix.exe") {
    throw 'Unexpected installer version, filename or channel.'
}
$hash = (Get-FileHash -LiteralPath $exe.FullName).Hash
if ($build.InstallerSha256 -cne $hash -or $audit.Passed -isnot [bool] -or !$audit.Passed -or
    $audit.InstallerSha256 -cne $hash -or $clean.InstallerSha256 -cne $hash -or
    $build.PackageMvid -cnotmatch '^[a-f0-9]{32}$' -or $audit.PackageMvid -cne $build.PackageMvid -or
    $clean.PackageMvid -cne $build.PackageMvid) {
    throw 'Build, artifact audit and clean-machine receipts must reference this exact installer.'
}
foreach ($test in 'OfflineCleanMachine','PrerequisitesPresent','PrerequisitesInstalled','ResumeAfterReboot',
    'Uninstall','RegistrationReadback','OutlookConnected','UpgradePreservedData','RollbackRestoredRegistration',
    'OutlookCompatibility','SearchAndApproval','Repair','PendingViewRecovery','MixedMoveReconciliation',
    'PolicyMigration','DeferredCentralCount') {
    if ($clean.$test -isnot [bool] -or !$clean.$test) {
        throw "Clean-machine acceptance is incomplete ($test)."
    }
}
if ($release) {
    foreach ($gate in 'OnlinePrerequisiteDownloadVerified','OfflineSidecarVerified','AlteredSidecarRejected',
        'UnavailablePrerequisiteExplained','UpgradeFromPriorPublisher','DowngradeBlocked','LegacyRejectedRetainedV2',
        'UpgradeSnapshotVerified','MigrationInterruptionVerified','RepairRecoveredV2',
        'UninstallPreservedData','UninstallRemovedData','ReinstallReusedPreservedData',
        'CleanReinstallAfterPurge','SecondAccountIsolated','SilentUninstallPreservedData') {
        if ($clean.$gate -isnot [bool] -or !$clean.$gate) { throw "Release lifecycle acceptance is incomplete ($gate)." }
    }
    $signed = Get-AuthenticodeSignature -LiteralPath $exe.FullName
    if ($audit.ReleaseSigningVerified -isnot [bool] -or !$audit.ReleaseSigningVerified -or
        $build.WixVersion -cne '5.0.2' -or $build.PrerequisiteMode -cne 'External' -or
        $audit.ExternalPrerequisiteAudit.Verified -isnot [bool] -or !$audit.ExternalPrerequisiteAudit.Verified -or
        $audit.ExternalPrerequisiteAudit.CatalogSha256 -cne $build.PrerequisiteCatalogSha256 -or
        $audit.ExternalPrerequisiteAudit.EmbeddedVendorFiles -ne 0 -or $signed.Status -ne 'Valid' -or !$signed.TimeStamperCertificate -or
        $signed.SignerCertificate.Thumbprint -cne $build.CertificateThumbprint) {
        throw 'Official timestamped Release signature has not been verified.'
    }
}
foreach ($prior in '1.0.0','1.0.2') {
    $upgrade = @($clean.Upgrades | Where-Object FromVersion -CEQ $prior)
    if ($upgrade.Count -ne 1 -or $upgrade[0].Passed -isnot [bool] -or !$upgrade[0].Passed) {
        throw "Clean-machine in-place upgrade from $prior has not passed."
    }
}
$shutdown = $clean.Shutdown
foreach ($metric in 'WorkerExitCode','ExitDelayMs','WalBytes','RemainingSessionWorkers') {
    if ($null -eq $shutdown.$metric) { throw "Clean-machine shutdown evidence is incomplete ($metric)." }
}
if ($shutdown.Passed -isnot [bool] -or !$shutdown.Passed -or $shutdown.WorkerExitCode -ne 0 -or
    $shutdown.ExitDelayMs -lt 0 -or $shutdown.ExitDelayMs -gt 1500 -or $shutdown.WalBytes -ne 0 -or
    $shutdown.RemainingSessionWorkers -ne 0) {
    throw 'Clean-machine Worker and WAL shutdown acceptance has not passed.'
}

function Get-OlsMedian($samples) {
    $samples = @($samples)
    if ($samples.Count -lt 5) { throw 'Central filtering requires at least five observations per group.' }
    $times = @(foreach ($sample in $samples) {
        if ($sample -isnot [long] -and $sample -isnot [int] -and $sample -isnot [double] -and $sample -isnot [decimal]) {
            throw 'Invalid central filter timing observation.'
        }
        $ms = [double]$sample
        if ($ms -le 0 -or [double]::IsNaN($ms) -or [double]::IsInfinity($ms)) {
            throw 'Invalid central filter timing observation.'
        }
        $ms
    })
    $times = @($times | Sort-Object)
    $middle = [int][Math]::Floor($times.Count / 2)
    if ($times.Count % 2) { return $times[$middle] }
    return ($times[$middle-1] + $times[$middle]) / 2
}

$performance = $clean.CentralFilterPerformance
if ($performance.SameMachineAndData -isnot [bool] -or !$performance.SameMachineAndData -or
    $performance.FirstApply -isnot [bool] -or !$performance.FirstApply) {
    throw 'Central filtering baselines and first-apply conditions were not matched.'
}
$timings = foreach ($displayed in 19,50) {
    $cases = @($performance.Cases | Where-Object Displayed -EQ $displayed)
    if ($cases.Count -ne 1) { throw "Missing central filtering results for $displayed imports." }
    $case = $cases[0]
    $baseline = Get-OlsMedian $case.BaselineMs
    $candidate = Get-OlsMedian $case.CandidateMs
    if ($candidate -gt .8 * $baseline) { throw "Central filtering did not improve by 20% for $displayed imports." }
    [pscustomobject]@{ Displayed=$displayed; Baseline=$baseline; Candidate=$candidate }
}

$sidecar = "$($exe.FullName).sha256"
if ((Get-Content -LiteralPath $sidecar -Raw).Trim() -cne "$hash  $($exe.Name)") { throw 'SHA-256 sidecar changed.' }
$root = Split-Path $PSScriptRoot
$target = Join-Path $root $(if ($release) {
    "public\OL-NPS-$version-x64.zip"
} else { "public\OL-NPS-Pilot-$version-x64-試用包.zip" })
if (!$PSCmdlet.ShouldProcess($target,'Publish the audited and clean-machine-tested Pilot ZIP')) { return }

$noticeName = if ($release) { "OLS-$version-安裝與移除.txt" } else { "OLS-Pilot-$version-試用說明.txt" }
$verifyText = @(
    "OLS 本機搜尋 $channel $version"
    ''
    '在 Windows x64 個人帳號使用傳統 64 位元 Outlook。先關閉 Outlook，再解壓縮 ZIP。'
    '於 PowerShell 使用 Get-FileHash -Algorithm SHA256 核對 EXE 和旁附 .sha256，吻合後執行 EXE。'
    '同一份 EXE 支援全新安裝與 Pilot 1.0.0、1.0.2 原地升級。安裝程式會提示 Outlook 與執行環境需求。'
    '升級會保留索引、來源設定與核准資料，保護政策重分類完成後舊索引才會重新顯示。'
    '遇待還原提示，先回到該 Outlook 資料夾還原清單，再關閉 Outlook 後執行解除安裝。'
    '解除安裝保留本人索引、來源設定及共用執行環境。索引升級後，請使用此簽署版本或相容的新版本修復。'
    '一般移除可從 Windows 已安裝的應用程式進入，或執行同版安裝檔 /uninstall。靜默移除保留資料。'
    '互動卸載完成後可另行確認完全清除本機 OLS 資料。清除後重裝須重新建立索引。'
    '安裝期間無法完成的升級會回復舊程式。索引 v2 完成後請使用同版或更新的相容版修復。'
    if (!$release) { '安裝只適用信任 Pilot 發行者的測試帳號。安裝包不變更電腦憑證信任。' }
    ''
    '中央篩選首次套用實機中位數'
) + @($timings | ForEach-Object { '{0} 封　原版 {1:F1} ms → 此版 {2:F1} ms' -f $_.Displayed,$_.Baseline,$_.Candidate })

function Test-OlsReleaseZip([string]$path) {
    $archive = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $expected = @($exe.Name,"$($exe.Name).sha256",$noticeName)
        if ($archive.Entries.Count -ne 3 -or @(Compare-Object @($archive.Entries.FullName) $expected -CaseSensitive).Count) {
            throw 'Unexpected Pilot ZIP entries.'
        }
        $file = $archive.GetEntry($exe.Name).Open()
        try { $zippedHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($file)) }
        finally { $file.Dispose() }
        if ($zippedHash -cne $hash) { throw 'Pilot ZIP does not contain the tested EXE.' }
        $reader = [IO.StreamReader]::new($archive.GetEntry("$($exe.Name).sha256").Open())
        try { if ($reader.ReadToEnd().Trim() -cne "$hash  $($exe.Name)") { throw 'Pilot ZIP sidecar differs.' } }
        finally { $reader.Dispose() }
    }
    finally { $archive.Dispose() }
}

if (Test-Path -LiteralPath $target) { throw "A $channel ZIP already uses this version. Preserve the published file." }
if ($release -and (Test-Path -LiteralPath "$target.sha256")) { throw 'A Release checksum already exists.' }
$temporary = "$target.$([guid]::NewGuid().ToString('N')).tmp"
$temporaryChecksum = "$temporary.sha256"
$publishedArchive = $false
try {
    $zip = [IO.Compression.ZipFile]::Open($temporary,[IO.Compression.ZipArchiveMode]::Create)
    try {
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,$exe.FullName,$exe.Name)
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,$sidecar,"$($exe.Name).sha256")
        $writer = [IO.StreamWriter]::new($zip.CreateEntry($noticeName).Open())
        try { $writer.Write(($verifyText -join [Environment]::NewLine) + [Environment]::NewLine) }
        finally { $writer.Dispose() }
    }
    finally { $zip.Dispose() }
    Test-OlsReleaseZip $temporary
    $zipHash = (Get-FileHash -LiteralPath $temporary).Hash
    if ($release) {
        "$zipHash  $([IO.Path]::GetFileName($target))" | Out-File -LiteralPath $temporaryChecksum -Encoding ascii -NoClobber
    }
    [IO.File]::Move($temporary,$target)
    $publishedArchive = $true
    if ((Get-FileHash -LiteralPath $target).Hash -cne $zipHash) { throw 'Published ZIP hash differs.' }
    Test-OlsReleaseZip $target
    if ($release) { [IO.File]::Move($temporaryChecksum,"$target.sha256") }
}
catch {
    if ($publishedArchive -and (Test-Path -LiteralPath $target) -and (Get-FileHash -LiteralPath $target).Hash -ceq $zipHash) {
        [IO.File]::Delete($target)
    }
    throw
}
finally {
    foreach ($stagingFile in $temporary,$temporaryChecksum) {
        if (Test-Path -LiteralPath $stagingFile) { [IO.File]::Delete($stagingFile) }
    }
}
Write-Output $target
