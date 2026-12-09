#Requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DeploymentReceipt,
    [Parameter(Mandatory)][string]$WorkerChecksReceipt,
    [Parameter(Mandatory)][string]$LocalAcceptanceReceipt,
    [string]$InstallerChecksReceipt
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
. (Join-Path $PSScriptRoot 'Get-OlsSourcePins.ps1')
. (Join-Path $PSScriptRoot 'OlsProbeRegistration.ps1')
$receiptFile = (Resolve-Path -LiteralPath $DeploymentReceipt).Path
$deployment = Get-Content -LiteralPath $receiptFile -Raw | ConvertFrom-Json
$live = Get-Content -LiteralPath $LocalAcceptanceReceipt -Raw | ConvertFrom-Json
$worker = Get-Content -LiteralPath $WorkerChecksReceipt -Raw | ConvertFrom-Json
$stageFile = (Resolve-Path -LiteralPath $deployment.StageManifest).Path
$stage = Get-Content -LiteralPath $stageFile -Raw | ConvertFrom-Json
$template = Get-OlsLocalDeploymentPath $root $deployment.RegistryManifest
$baselineId = Split-Path $stage.StageDirectory -Leaf
if ($deployment.IndependentVerification -isnot [bool] -or !$deployment.IndependentVerification -or
    $deployment.ModuleVersionId -cnotmatch '^[a-f0-9]{32}$' -or $template -ne $deployment.ManifestPath -or
    (Split-Path (Split-Path $template)) -ne $stage.StageDirectory -or (Split-Path $receiptFile) -ne $stage.StageDirectory -or
    $stageFile -ne (Join-Path $stage.StageDirectory 'probe-manifest.json') -or $baselineId -cnotmatch '^[0-9]{8}T[0-9]{13}Z$' -or
    $live.ModuleVersionId -cne $deployment.ModuleVersionId -or $live.AddInConnected -isnot [bool] -or
    !$live.AddInConnected -or $live.Shutdown.Passed -isnot [bool] -or !$live.Shutdown.Passed) {
    throw 'The versioned local deployment and functional acceptance receipts do not match.'
}
$workerDll = @($stage.WorkerFiles | Where-Object Name -CEQ 'OLS.Worker.dll')
if ($worker.Passed -isnot [bool] -or !$worker.Passed -or $workerDll.Count -ne 1 -or
    $worker.WorkerAssemblySha256 -cne $workerDll[0].Sha256 -or $stage.WorkerFiles.Count -ne 11) {
    throw 'The Worker regression receipt does not match the signed baseline.'
}
$sources = @(Get-OlsPilotSourcePins $root)
$nativeRevision = $null
if (@(Compare-Object $sources @($stage.PilotSourceFiles) -Property Name,Sha256).Count) {
    if (!$InstallerChecksReceipt) {
        throw 'The current sources differ from the tested baseline. Restage and test them before freezing.'
    }
    $nativePattern = '^src\\OLS\.Installer\\[^\\]+\.(h|cpp)$'
    $managed = @($sources | Where-Object { $_.Name -cnotmatch $nativePattern })
    $priorManaged = @($stage.PilotSourceFiles | Where-Object { $_.Name -cnotmatch $nativePattern })
    if (@(Compare-Object $managed $priorManaged -Property Name,Sha256).Count) {
        throw 'Only native installer sources may differ from the accepted AddIn/Worker baseline.'
    }
    $checks = Get-Content -LiteralPath $InstallerChecksReceipt -Raw -Encoding utf8 | ConvertFrom-Json
    Assert-OlsInstallerChecks $checks $sources
    $nativeRevision = Get-OlsPilotSourceRevision $sources
}
$name = $deployment.ModuleVersionId + $(if ($nativeRevision) { '-native-' + $nativeRevision.Substring(0,16) })
$folder = Join-Path $root ('.build\pilot-baselines\' + $name)
if (Test-Path -LiteralPath $folder) { throw 'This baseline has already been frozen.' }
[void][IO.Directory]::CreateDirectory($folder)

function Copy-OlsFrozenFile([string]$source,[string]$name,[string]$hash) {
    $target = Join-Path $folder $name
    if ((Get-FileHash -LiteralPath $source).Hash -cne $hash) { throw "Baseline input hash changed: $name." }
    [void][IO.Directory]::CreateDirectory((Split-Path $target))
    Copy-Item -LiteralPath $source -Destination $target
    if ((Get-FileHash -LiteralPath $target).Hash -cne $hash) { throw "Frozen copy hash differs: $name." }
    [pscustomobject]@{ Name=$name; Sha256=$hash }
}

$files = @(foreach ($source in $sources) {
    Copy-OlsFrozenFile (Join-Path $root $source.Name) ("Source\" + $source.Name) $source.Sha256
})
foreach ($name in 'OLS.AddIn.dll','OLS.AddIn.dll.manifest','OLS.AddIn.vsto') {
    $pin = @($deployment.PayloadFiles | Where-Object Name -CEQ $name)
    if ($pin.Count -ne 1) { throw "Signed template metadata missing for $name." }
    $files += Copy-OlsFrozenFile (Join-Path (Split-Path $template) $name) "Template\$name" $pin[0].Sha256
}
foreach ($pin in $stage.WorkerFiles) {
    if ($pin.Name -cnotmatch '^[A-Za-z0-9_.-]+$') { throw 'Unexpected Worker filename.' }
    $files += Copy-OlsFrozenFile (Join-Path (Split-Path $template) "Worker\$($pin.Name)") "Worker\$($pin.Name)" $pin.Sha256
}
foreach ($entry in @{ 'deployment.json'=$receiptFile; 'worker-checks.json'=$WorkerChecksReceipt; 'local-acceptance.json'=$LocalAcceptanceReceipt }.GetEnumerator()) {
    $files += Copy-OlsFrozenFile $entry.Value "Receipts\$($entry.Key)" (Get-FileHash -LiteralPath $entry.Value).Hash
}
if ($nativeRevision) {
    $files += Copy-OlsFrozenFile $InstallerChecksReceipt 'Receipts\installer-checks.json' (Get-FileHash -LiteralPath $InstallerChecksReceipt).Hash
}

$manifest = Join-Path $folder 'baseline-manifest.json'
[pscustomobject]@{
    Baseline=$baselineId
    ModuleVersionId=$deployment.ModuleVersionId
    WorkerSha256=$workerDll[0].Sha256
    NativeSourceRevision=$nativeRevision
    Files=$files
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $manifest -Encoding utf8
Write-Output $manifest
