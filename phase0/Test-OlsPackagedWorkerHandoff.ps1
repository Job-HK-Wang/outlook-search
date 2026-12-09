#Requires -Version 7.2
[CmdletBinding()]
param([Parameter(Mandatory)][string]$InstallerPath,
      [Parameter(Mandatory)][string]$ReferenceRun,
      [Parameter(Mandatory)][ValidateSet('10.0.9','10.0.15')][string]$Runtime)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$exe = (Resolve-Path -LiteralPath $InstallerPath).Path
$stage = Split-Path $exe
$build = Get-Content -Raw -LiteralPath (Join-Path $stage 'build-receipt.json') | ConvertFrom-Json
$audit = Get-Content -Raw -LiteralPath (Join-Path $stage 'artifact-audit.json') | ConvertFrom-Json
$extract = (Resolve-Path -LiteralPath $audit.AuditDirectory).Path
if ((Split-Path $extract) -ne $stage -or (Split-Path $extract -Leaf) -cnotmatch '^audit-[a-f0-9]{32}$' -or
    $audit.Passed -isnot [bool] -or !$audit.Passed -or $audit.InstalledFiles -ne 21 -or $audit.WorkerFiles -ne 11 -or
    $audit.InstallerSha256 -cne (Get-FileHash -LiteralPath $exe).Hash -or $audit.InstallerSha256 -cne $build.InstallerSha256 -or
    $audit.PackageMvid -cne $build.PackageMvid -or $audit.MsiSha256 -cne (Get-FileHash (Join-Path $stage 'OLS-x64.msi')).Hash) {throw 'No matching audited EXE/MSI.'}
$ref = (Resolve-Path -LiteralPath $ReferenceRun).Path
$baseline = Join-Path $root ".build\pilot-baselines\candidate-$($build.Baseline)"
if ((Get-FileHash (Join-Path $baseline 'baseline-manifest.json')).Hash -cne $build.BaselineManifestSha256) {throw 'Frozen baseline changed.'}
$work = Join-Path $stage ("handoff-$Runtime-" + [guid]::NewGuid().ToString('N'))
$workerDir = Join-Path $work 'Worker'
[void][IO.Directory]::CreateDirectory($workerDir)
$files = @($build.Files | Where-Object Path -clike 'Worker/*')
function Assert-Files {
    foreach ($pin in $files) {
        $name = Split-Path $pin.Path -Leaf
        if ((Get-FileHash (Join-Path $extract "payload/Worker/$name")).Hash -cne $pin.Sha256 -or
            (Get-FileHash (Join-Path $workerDir $name)).Hash -cne $pin.Sha256) {throw "Worker file changed: $name"}
    }
}
foreach ($pin in $files) {
    if ($pin.Path -cnotmatch '^Worker/[A-Za-z0-9_.-]+$') {throw 'Invalid extracted Worker filename.'}
    Copy-Item -LiteralPath (Join-Path $extract "payload/$($pin.Path)") -Destination $workerDir
}
if ($files.Count -ne 11 -or (Get-FileHash (Join-Path $workerDir 'OLS.Worker.dll')).Hash -cne $audit.ExtractedWorkerSha256) {throw 'Incomplete Worker copy.'}
Assert-Files
$env:DOTNET_ROOT = $null
$env:DOTNET_ROOT_X64 = if ($Runtime -eq '10.0.15') { Join-Path $root '.build\sdk-10.0.404' } else { $null }
$workerExe = Join-Path $workerDir 'OLS.Worker.exe'
$runs = @()
$order = if ($Runtime -eq '10.0.9') { 'runtime','original' } else { 'original','runtime' }
foreach ($mode in $order) {
    $dir = if ($mode -eq 'runtime') { 'artifacts\bin\OLS.Worker.Checks\release' } else { 'isolated-candidate\OriginalRunner' }
    $runner = Join-Path $ref "$dir\OLS.Worker.Checks.exe"
    $prior = Get-Content -Raw -LiteralPath (Join-Path $baseline "Receipts\$mode-$Runtime.json") | ConvertFrom-Json
    $runnerSha = (Get-FileHash ([IO.Path]::ChangeExtension($runner,'.dll'))).Hash
    if ($runnerSha -cne $prior.RunnerSha256) {throw 'Runner differs from the handoff regression.'}
    $log = Join-Path $work "$mode.log"
    & $runner $workerExe $Runtime 10 1> $log 2> (Join-Path $work "$mode.stderr.log")
    $code = $LASTEXITCODE
    $lines = @(Get-Content -LiteralPath $log)
    $rest = @($lines -like 'PASS restart * WAL=0')
    $ok = $code -eq 0 -and $rest.Count -eq 10 -and $lines -ccontains 'PASS worker IPC, indexing, search, cancellation, checkpoint, host termination and immediate restart'
    foreach ($i in 1..10) { $ok = $ok -and ($rest -ccontains "PASS restart $i WAL=0") }
    $rounds = @($lines -like 'HANDOFF *' | ForEach-Object { $_.Substring(8) | ConvertFrom-Json })
    $locks = @($lines -like 'PASS writer lock *')
    if ($mode -eq 'runtime') {
        $ok = $ok -and $rounds.Count -eq 10 -and $locks.Count -eq 7
        foreach ($i in 1..10) {
            $r = @($rounds | Where-Object round -eq $i)
            $ok = $ok -and $r.Count -eq 1 -and $r[0].hits -eq 1 -and $r[0].walBytes -eq 0 -and
                $r[0].previousExitCode -eq 0 -and $r[0].nextExitCode -eq 0 -and $r[0].oldWithin1500Ms -eq $true -and
                $r[0].nextExitMs -le 1500 -and $r[0].firstSearchMs -gt 0
        }
    }
    $runs += [pscustomobject]@{Mode=$mode;Passed=$ok;RunnerSha256=$runnerSha;ExitCode=$code;Restarts=$rest.Count;Rounds=$rounds;LockChecks=$locks}
    [ordered]@{Passed=($runs.Count -eq 2 -and $false -notin $runs.Passed);Runtime=$Runtime;Runs=$runs;PackageMvid=$audit.PackageMvid
        InstallerSha256=$audit.InstallerSha256;MsiSha256=$audit.MsiSha256;WorkerSha256=$audit.ExtractedWorkerSha256
        ExtractedPayload=(Join-Path $extract 'payload');Utc=[DateTime]::UtcNow.ToString('o')} |
        ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $work 'results.json') -Encoding utf8
    if (!$ok) {throw "$mode $Runtime failed, see $work"}
    Write-Host "$mode $Runtime passed 10 immediate restarts with WAL=0."
}
Assert-Files
Write-Output (Join-Path $work 'results.json')
