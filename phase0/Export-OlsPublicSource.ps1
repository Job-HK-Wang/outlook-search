#Requires -Version 7.2
[CmdletBinding()]
param(
 [switch]$SelfTest,
 [string]$BaselineDirectory,
 [string]$HandoffReceipt,
 [ValidatePattern('^[a-fA-F0-9]{64}$')][string]$HandoffSha256
)
$ErrorActionPreference='Stop'
$root=(Get-Item (Split-Path $PSScriptRoot)).FullName
. (Join-Path $PSScriptRoot 'PublicSourceScan.ps1')
if($SelfTest){ Test-OlsPublicScanner; return }

if (!$BaselineDirectory -or !$HandoffReceipt -or !$HandoffSha256) {
 throw 'Provide the frozen baseline directory, its matching handoff receipt, and the reviewed receipt SHA-256.'
}
$baseline=(Resolve-Path -LiteralPath $BaselineDirectory).Path
$receipts=(Resolve-Path -LiteralPath $HandoffReceipt).Path
function Digest([string]$path){ (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash }
function Must($cond,[string]$why){if(!$cond){throw $why}}
Must ((Digest $receipts) -ceq $HandoffSha256.ToUpperInvariant()) 'Unexpected handoff receipt.'
$proof=Get-Content -Raw -LiteralPath $receipts|ConvertFrom-Json
Must ($proof.Passed -and (Digest "$baseline/baseline-manifest.json") -ceq $proof.BaselineSha256) 'Frozen manifest mismatch.'
$manifest=Get-Content -LiteralPath "$baseline/baseline-manifest.json" -Raw|ConvertFrom-Json
Must ($manifest.SourceRevision -ceq $proof.SourceRevision) 'Source revision mismatch.'
$checked=@{}
function SafePath([string]$base,[string]$name){
 if($name -notmatch '^[A-Za-z0-9_.-]+([\\/][A-Za-z0-9_.-]+)*$' -or ($name -split '[\\/]' | Where-Object {$_ -in '.','..','.git','.build','bin','obj'})){throw "Unsafe relative path: $name"}
 $path=[IO.Path]::GetFullPath((Join-Path $base $name))
 for($item=Get-Item -LiteralPath $path;;$item=Get-Item -LiteralPath (Split-Path $item.FullName)){
  if(!$checked[$item.FullName]){
   if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){
    if($item.LinkType){throw "Unexpected link at $name"}
    $report=@(& "$env:SystemRoot\System32\fsutil.exe" reparsepoint query $item.FullName)
    if($LASTEXITCODE -ne 0 -or ($report -join ' ') -notmatch '(?i)\b0x9000[0-9a-f]01a\b'){throw "Unexpected reparse point at $name"}
   };$checked[$item.FullName]=$true
  }
  if($item.FullName -eq $root){break}
  if(!$item.FullName.StartsWith($root+'\',[StringComparison]::OrdinalIgnoreCase)){throw 'Path escaped workspace'}
 }; $path
}
$plan=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
function AddSource($base,$relative,$destination,$kind,$pin){
 $relative=$relative.Replace('\','/');$destination=$destination.Replace('\','/')
 $path=SafePath $base $relative;$hash=Digest $path
 if($pin -and $hash -cne $pin){throw "Receipt mismatch: $destination"}
 if($plan.ContainsKey($destination)){throw "Duplicate path: $destination"}
 $plan.Add($destination,[pscustomobject]@{Path=$destination;Input=$path;Sha256=$hash;Kind=$kind})
}
$products=@($manifest.Files | Where-Object Name -clike 'Source\*')
. (Join-Path $PSScriptRoot 'Get-OlsSourcePins.ps1')
$requiredProductFiles = @(Get-OlsPilotSourcePins $root | ForEach-Object Name)
$actualProductFiles = @($products | ForEach-Object { $_.Name.Substring(7) })
Must (!(Compare-Object $requiredProductFiles $actualProductFiles -CaseSensitive)) 'Frozen source inventory differs from the public source tree.'
foreach($f in $products){AddSource "$baseline/Source" $f.Name.Substring(7) $f.Name.Substring(7) 'Frozen' $f.Sha256}
$scripts=@(
 'Build-OlsLocalProbe','Build-OlsOfflineInstaller','Build-OlsSqlCipher','Export-OlsPublicSource','PublicSourceScan',
 'Fetch-OlsInstallerDeps','Freeze-OlsPilotBaseline','Freeze-OlsWorkerHandoffCandidate','Get-OlsSourcePins','OlsProbeRegistration',
 'Publish-OlsInstaller','Read-OlsRegistryView','Sign-OlsLocalProbe','Test-OlsAddInUi','Test-OlsDesktopManifest',
 'Test-OlsInstalledSystem','Test-OlsInstallerArtifact','InstallerPathAudit','Test-OlsInstallerPathAudit','Test-OlsInstallerNativeBuild','Test-OlsInstallerProgress',
 'Write-OlsPrerequisiteInputs','Test-OlsExternalPrerequisiteManifest','Invoke-OlsUnsignedCi',
 'Test-OlsPackagedWorkerHandoff','Test-OlsPilotRelease','Test-OlsProbeExit','Test-OlsProbeLabels','Test-OlsProbeRegistration','Test-OlsSqlCipher','Test-OlsWorker'
)
$locked=@{};foreach($f in $proof.VerifiedScripts){$locked[$f.Name]=$f.Sha256}
Must ($locked.Count -eq 5) 'Expected five receipt-pinned scripts.'
foreach($n in $scripts){$p="phase0/$n.ps1"; AddSource $root $p $p 'Tool' $locked["$n.ps1"]}
foreach($n in $locked.Keys){Must ($plan.ContainsKey("phase0/$n")) "Pinned script missing: $n"}
$tests=@{
 'OLS.AddIn.Checks'='PaneFilterCheck.cs SyncGovernorCheck.cs SyncPipelineCheck.cs'
 'OLS.Core.Checks'='OLS.Core.Checks.csproj packages.lock.json Program.cs SqlCipherCheck.cs SyncProgressCheck.cs TokenizerCheck.cs'
 'OLS.EvalCorpus'='ranking_eval_v1.json'
 'OLS.Installer.Checks'='EnvironmentChecks.cpp ProgressChecks.cpp PrerequisiteChecks.cpp ReleaseChecks.cpp VerificationChecks.cpp'
 'OLS.Storage.Checks'='CentralIndexComparison.cs LabelPolicyChecks.cs NoOpIngestChecks.cs OLS.Storage.Checks.csproj packages.lock.json Program.cs Step1aBenchmark.cs Step1aChecks.cs Step1bChecks.cs StoreClearChecks.cs WriterOptimizationChecks.cs'
 'OLS.Worker.Checks'='CentralFilterChecks.cs LabelPolicyChecks.cs ManualMailChecks.cs OLS.Worker.Checks.csproj packages.lock.json PipeDeadline.cs PipeReliability.cs Program.cs ReverseReconciliation.cs WriterHandoffChecks.cs'
}
foreach($area in $tests.Keys){foreach($name in $tests[$area].Split(' ')){$p="tests/$area/$name";AddSource $root $p $p 'Test' $null}}
foreach($p in 'tests/SqlCipherFixture.cs','phase0/INSTALLER-RECOVERY.md','phase0/public-prerequisites.json','.github/workflows/ci.yml'){AddSource $root $p $p 'Supplement' $null}
foreach($p in 'README.md','LICENSE','CODE_SIGNING.md','THIRD_PARTY_NOTICES.md','docs/PRIVACY.md','docs/PUBLIC-RELEASE.md','docs/SIGNING-HANDOFF.md','third-party/Microsoft.Data.Sqlite.Core-10.0.15-MIT.txt','third-party/SQLitePCLRaw-2.1.13-Apache-2.0.txt','third-party/WiX-5.0.2-MS-RL.txt','docs/BUILD.md','docs/PILOT.md','docs/REPORTING.md','docs/assets/README.md','docs/assets/ols-mark.svg','docs/assets/generate-icons.py','.gitattributes','.gitignore'){
 $base=if(Test-Path -LiteralPath "$PSScriptRoot/public-draft/$p"){"$PSScriptRoot/public-draft"}else{$root}
 AddSource $base $p $p 'Documentation' $null
}
Test-OlsPublicScanner | Out-Null
foreach($entry in $plan.Values){Test-OlsPublicFile $entry.Path $entry.Input $entry.Sha256}
$reviewBase=Join-Path $env:LOCALAPPDATA 'OLS-SourceReview'
$parent=Join-Path $reviewBase ([DateTime]::UtcNow.ToString('yyyyMMddTHHmmssfffffffZ'))
$output=Join-Path $parent 'outlook-local-search'
for($ancestor=$reviewBase;$ancestor;$ancestor=Split-Path $ancestor){
 if((Test-Path -LiteralPath $ancestor) -and ((Get-Item -LiteralPath $ancestor -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)){throw 'Linked output ancestor.'}
 if([IO.Path]::GetPathRoot($ancestor) -eq $ancestor){break}
}
Must (!(Test-Path -LiteralPath $parent)) 'Output batch already exists.'
$null=New-Item -ItemType Directory -Path $parent
foreach($entry in ($plan.Values|Sort-Object Path)){
 $dst=Join-Path $output $entry.Path
 [void][IO.Directory]::CreateDirectory((Split-Path $dst))
 [IO.File]::Copy($entry.Input,$dst,$false)
 Must ((Digest $dst) -ceq $entry.Sha256) "Copy mismatch: $($entry.Path)"
}
@($plan.Values|Sort-Object Path|Select-Object Path,Kind,Sha256)|ConvertTo-Json|Set-Content -LiteralPath "$parent/source-review-manifest.json" -Encoding utf8
Write-Output $output
