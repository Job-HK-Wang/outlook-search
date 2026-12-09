#Requires -Version 5.1
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$build = Join-Path $root '.build'
$env:DOTNET_ROOT_X64 = Join-Path $build 'sdk-10.0.404'
$env:DOTNET_CLI_HOME = $build
$env:NUGET_PACKAGES = Join-Path $build 'nuget-packages'
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
$sdk = Join-Path $env:DOTNET_ROOT_X64 'dotnet.exe'
$checks = Join-Path $root 'tests\OLS.Worker.Checks\OLS.Worker.Checks.csproj'
& $sdk restore $checks --locked-mode --source $env:NUGET_PACKAGES -p:NuGetAudit=false
if ($LASTEXITCODE -ne 0) { throw 'Worker checks restore failed.' }
& $sdk build $checks -c Release --no-restore -warnaserror
if ($LASTEXITCODE -ne 0) { throw 'Worker checks build failed.' }
$worker = Join-Path $build 'bin\OLS.Worker\release\OLS.Worker.exe'
$runner = Join-Path $build 'bin\OLS.Worker.Checks\release\OLS.Worker.Checks.exe'
$results = foreach ($version in '10.0.9','10.0.15') {
    $env:DOTNET_ROOT = $null
    $env:DOTNET_ROOT_X64 = $null
    if ($version -eq '10.0.15') { $env:DOTNET_ROOT_X64 = Split-Path $sdk }
    $output = @(& $runner $worker $version 10)
    [pscustomobject]@{ Runtime=$version; ExitCode=$LASTEXITCODE; Restarts=@($output -like 'PASS restart *').Count; Checks=$output }
}
$passed = @($results | Where-Object { $_.ExitCode -ne 0 -or $_.Restarts -ne 10 }).Count -eq 0
$time = [DateTime]::UtcNow
$report = Join-Path $build ('worker-checks-' + $time.ToString('yyyyMMddTHHmmssfffZ') + '.json')
[pscustomobject]@{
    Utc = $time.ToString('o')
    Passed = $passed
    WorkerAssemblySha256 = (Get-FileHash (Join-Path (Split-Path $worker) 'OLS.Worker.dll')).Hash
    Fixture = 'synthetic'
    Runtimes = $results
} | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $report -Encoding UTF8
Write-Host $report
if (!$passed) { throw "Dual runtime checks failed." }
