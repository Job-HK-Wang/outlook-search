#Requires -Version 7.2
[CmdletBinding()]
param([Parameter(Mandatory)][string]$ParentBaselineManifest,
      [Parameter(Mandatory)][string]$HandoffReceipt)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
. (Join-Path $PSScriptRoot 'Get-OlsSourcePins.ps1')
$parentFile = (Resolve-Path -LiteralPath $ParentBaselineManifest).Path
& (Join-Path $PSScriptRoot 'Build-OlsOfflineInstaller.ps1') -BaselineManifest $parentFile -ValidateBaselineOnly | Out-Host
$parent = Split-Path $parentFile
$proofFile = (Resolve-Path -LiteralPath $HandoffReceipt).Path
$run = Split-Path $proofFile
$proof = Get-Content -Raw -LiteralPath $proofFile | ConvertFrom-Json
if ($proof.Passed -isnot [bool] -or !$proof.Passed -or $proof.StartupBudgetMs -ne 1800 -or
    $proof.ShutdownLimitMs -ne 1500 -or $proof.SearchConnectMs -ne 4000) {throw 'Invalid handoff evidence.'}
$sources = @(Get-OlsPilotSourcePins $root)
$prior = @(Get-OlsPilotSourcePins (Join-Path $parent 'Source'))
$changed = @(Compare-Object $prior $sources -Property Name,Sha256)
if ($changed.Count -ne 2 -or @($changed | Where-Object Name -CNE 'src\OLS.Worker\Program.cs').Count) {
    throw 'Expected only the verified Worker startup change relative to the accepted sources.'
}
foreach ($path in 'src/OLS.Worker/Program.cs','tests/OLS.Worker.Checks/Program.cs','tests/OLS.Worker.Checks/WriterHandoffChecks.cs') {
    $pin = @($proof.SourceFiles | Where-Object Path -CEQ $path)
    if ($pin.Count -ne 1 -or (Get-FileHash (Join-Path $root $path)).Hash -cne $pin[0].Sha256) { throw "Handoff source differs: $path" }
}
foreach ($runtime in '10.0.9','10.0.15') {
    foreach ($mode in 'original','runtime') {
        $r = Get-Content -Raw -LiteralPath (Join-Path $run "$mode-$runtime.json") | ConvertFrom-Json
        if ($r.Runtime -cne $runtime -or $r.ExitCode -ne 0 -or $r.Restarts -ne 10 -or $r.WorkerSha256 -cne $proof.WorkerDllSha256) {
            throw 'Worker receipt does not cover both runtimes and the same binary.'
        }
    }
}
$id = [DateTime]::UtcNow.ToString('yyyyMMddTHHmmssfffffffZ')
$dir = Join-Path $root ".build\pilot-baselines\candidate-$id"
$obj = Join-Path $root ".build\candidate-compile\$id"
$files = [Collections.Generic.List[object]]::new()
function Copy-Pinned($src,$name,$hash) {
    $dest = Join-Path $dir $name
    [void][IO.Directory]::CreateDirectory((Split-Path $dest))
    [IO.File]::Copy($src,$dest,$false)
    if ((Get-FileHash -LiteralPath $dest).Hash -cne $hash) { throw "Frozen copy differs: $name" }
    $files.Add([pscustomobject]@{Name=$name;Sha256=$hash})
}
foreach ($pin in $sources) { Copy-Pinned (Join-Path $root $pin.Name) ("Source\"+$pin.Name) $pin.Sha256 }
foreach ($file in Get-ChildItem (Join-Path $root 'tests\OLS.Worker.Checks') -File | Where-Object Extension -in '.cs','.csproj','.json') {
    Copy-Pinned $file.FullName ("Checks\"+$file.Name) (Get-FileHash $file.FullName).Hash
}
foreach ($name in 'handoff-verification.json','runtime-10.0.9.json','runtime-10.0.15.json','original-10.0.9.json','original-10.0.15.json','isolated-worker-files.json') {
    $from = Join-Path $run $name
    Copy-Pinned $from ("Receipts\"+$name) (Get-FileHash $from).Hash
}
$parentData = Get-Content -Raw -LiteralPath $parentFile | ConvertFrom-Json
foreach ($pin in $parentData.Files | Where-Object Name -like 'Template\*') {
    Copy-Pinned (Join-Path $parent $pin.Name) $pin.Name $pin.Sha256
}
$native = 'Worker\ols_sqlcipher_x64.dll'
$nativePin = @($parentData.Files | Where-Object Name -ceq $native)
if ($nativePin.Count -ne 1) {throw 'Missing unsigned package input.'}
Copy-Pinned (Join-Path $parent $native) 'Inputs\ols_sqlcipher_x64.dll' $nativePin[0].Sha256
$worker = @(Get-Content -Raw -LiteralPath (Join-Path $run 'isolated-worker-files.json') | ConvertFrom-Json)
$expected = @($parentData.Files | Where-Object Name -clike 'Worker\*' | ForEach-Object { Split-Path $_.Name -Leaf })
if ($worker.Count -ne 11 -or @(Compare-Object $expected $worker.Name -CaseSensitive).Count -or
    ($worker | Where-Object Name -ceq 'OLS.Worker.dll').Sha256 -cne $proof.WorkerDllSha256) {throw 'Invalid tested Worker inventory.'}
foreach ($pin in $worker) {
    Copy-Pinned (Join-Path $run "isolated-candidate\Worker\$($pin.Name)") ("Worker\"+$pin.Name) $pin.Sha256
}
$lines = [string[]]@($worker | ForEach-Object { "$($_.Sha256) $($_.Name)" })
[void][IO.Directory]::CreateDirectory($obj)
$pinFile = Join-Path $obj 'worker-pins.txt'
[IO.File]::WriteAllLines($pinFile,$lines)
foreach ($lib in 'OLS.Core','OLS.Protocol','OLS.Storage') {
    $ref = Join-Path $obj "refs\$lib\release"
    [void][IO.Directory]::CreateDirectory($ref)
    Copy-Item (Join-Path $dir "Worker\$lib.dll") $ref
}
$vs = & (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe') -latest -products '*' -requires Microsoft.VisualStudio.Component.Sharepoint.Tools -property installationPath
if (!$vs) {throw 'VSTO build tools missing.'}
& (Join-Path $vs 'MSBuild\Current\Bin\MSBuild.exe') (Join-Path $dir 'Source\src\OLS.AddIn\OLS.AddIn.csproj') /t:CompileLocalProbe /p:Configuration=Release "/p:IntermediateOutputPath=$obj/obj/" "/p:OlsProbePinsPath=$pinFile" "/p:OlsLibraryDirectory=$obj/refs" /p:DebugType=None /p:DebugSymbols=false /warnaserror /nologo /v:minimal | Out-Host
if ($LASTEXITCODE -ne 0) {throw 'Isolated AddIn compilation failed.'}
$library = Join-Path $obj 'obj\OLS.AddIn.dll'
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($library))
$reader = [IO.StreamReader]::new($assembly.GetManifestResourceStream('OLS.Worker.Hashes'))
try { if ($reader.ReadToEnd().TrimEnd() -cne [IO.File]::ReadAllText($pinFile).TrimEnd()) {throw 'AddIn pins differ.'} } finally { $reader.Dispose() }
Copy-Pinned $library 'Reference\OLS.AddIn.dll' (Get-FileHash $library).Hash
Copy-Pinned $pinFile 'Reference\worker-pins.txt' (Get-FileHash $pinFile).Hash
Copy-Pinned $parentFile 'Receipts\parent-baseline.json' (Get-FileHash $parentFile).Hash
$manifest = Join-Path $dir 'baseline-manifest.json'
[ordered]@{
    Kind='WorkerHandoffPilotCandidate'; Baseline=$id; ModuleVersionId=$assembly.ManifestModule.ModuleVersionId.ToString('N')
    SourceRevision=Get-OlsPilotSourceRevision $sources; ParentManifestSha256=(Get-FileHash $parentFile).Hash
    TemplateMvid=$parentData.ModuleVersionId; WorkerSha256=$proof.WorkerDllSha256; Files=$files
    DeploymentTested=$false
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $manifest -Encoding utf8
Write-Output $manifest
