#Requires -Version 5.1
[CmdletBinding()]
param([string]$WorkerPath,[switch]$OlsOnly,[switch]$Require150ms)
$ErrorActionPreference = 'Stop'
$exe = if ($WorkerPath) { (Resolve-Path -LiteralPath $WorkerPath).Path }
    else { Join-Path (Split-Path $PSScriptRoot) 'src\OLS.AddIn\bin\Release\Worker\OLS.Worker.exe' }
$session = [Diagnostics.Process]::GetCurrentProcess().SessionId
$workers = @(Get-CimInstance Win32_Process -Filter "Name='OLS.Worker.exe'" |
    Where-Object { $_.ExecutablePath -eq $exe -and $_.SessionId -eq $session })
if ($workers.Count -ne 1) { throw 'Start the signed local probe and run the inbox probe first.' }
$row = $workers[0]
if ($row.CommandLine -notmatch '\s([0-9a-fA-F]{32})\s+(\d+)(\s+--pane-benchmark)?\s*$') { throw 'Unexpected Worker arguments.' }
$profile = $Matches[1]
$parentId = [int]$Matches[2]
$directory = if($Matches[3]){'Benchmarks'}else{'Profiles'}
if ($parentId -ne $row.ParentProcessId) { throw 'Host identity mismatch.' }
$worker = Get-Process -Id $row.ProcessId
$outlook = Get-Process -Id $row.ParentProcessId
try {
    if ($outlook.ProcessName -ne 'OUTLOOK' -or $outlook.SessionId -ne $session) { throw 'Expected classic Outlook host.' }
    $null = $worker.Handle
    $null = $outlook.Handle
    $profileDirectory = Join-Path $env:LOCALAPPDATA "OutlookLocalSearch\$directory\$profile"
    $armed = [DateTime]::UtcNow
    if ($OlsOnly) {
        $receipt=Join-Path $env:LOCALAPPDATA ("OutlookLocalSearch\Diagnostics\session-exit-" + $worker.Id + ".json")
        Write-Host 'Monitoring this probe. Exit OLS from its floating menu while keeping Outlook open.'
        if (!$worker.WaitForExit(120000)) { throw 'Worker did not exit during the observation period.' }
        $deadline=[DateTime]::UtcNow.AddSeconds(3)
        do {
            $file=Get-Item -LiteralPath $receipt -ErrorAction SilentlyContinue
            if ($file -and $file.LastWriteTimeUtc -ge $armed) { break }
            Start-Sleep -Milliseconds 50
        } while ([DateTime]::UtcNow -lt $deadline)
        if (!$file -or $file.LastWriteTimeUtc -lt $armed) { throw 'Missing session exit receipt.' }
        $reported=Get-Content -Raw -LiteralPath $receipt | ConvertFrom-Json
        if ($reported.workerPid -ne $worker.Id -or $reported.exitCode -ne $worker.ExitCode -or $outlook.HasExited) {
            throw 'Session exit identity or Outlook survival check failed.'
        }
        $delay=[double]$reported.elapsedMs
    } else {
        Write-Host 'Monitoring this probe. Close Outlook normally.'
        $outlook.WaitForExit()
        if (!$worker.WaitForExit(1500)) { throw 'Worker exit exceeded 1500 ms.' }
        $delay = [Math]::Max(0,($worker.ExitTime.ToUniversalTime() - $outlook.ExitTime.ToUniversalTime()).TotalMilliseconds)
    }
    $wal = Get-Item -LiteralPath (Join-Path $profileDirectory 'index.db-wal')
    $timeout = Get-Item -LiteralPath (Join-Path $profileDirectory 'shutdown-timeout.txt') -ErrorAction SilentlyContinue
    $timedOut = $null -ne $timeout -and $timeout.LastWriteTimeUtc -ge $armed
    $phases = Get-Item -LiteralPath (Join-Path $profileDirectory 'worker-shutdown.json') -ErrorAction SilentlyContinue
    $shutdown = if ($phases -and $phases.LastWriteTimeUtc -ge $armed) {
        try {
            $measured = Get-Content -Raw -LiteralPath $phases.FullName | ConvertFrom-Json
            if ($measured.WorkerPid -eq $worker.Id) { $measured }
        }
        catch { Write-Warning 'The optional Worker timing receipt could not be read.' }
    }
    $passed = $worker.ExitCode -eq 0 -and $delay -le 1500 -and $wal.Length -eq 0 -and !$timedOut
    $remaining=@(Get-CimInstance Win32_Process -Filter "Name='OLS.Worker.exe'" |
        Where-Object { $_.ExecutablePath -eq $exe -and $_.SessionId -eq $session }).Count
    $passed = $passed -and $remaining -eq 0
    $within150Ms = $passed -and $delay -le 150
    $result = [pscustomobject]@{
        RemainingSessionWorkers = $remaining
        Passed = $passed -and (!$Require150ms -or $within150Ms)
        WorkerExitCode = $worker.ExitCode
        ExitDelayMs = $delay
        MeetsExitTarget = $passed -and $delay -le 800
        MeetsExit150msTarget = $within150Ms
        WalBytes = $wal.Length
        ShutdownTimedOut = $timedOut
        WorkerShutdown = $shutdown
    }
    $result
    if (!$result.Passed) { throw 'Probe shutdown acceptance failed.' }
}
finally { $worker.Dispose(); $outlook.Dispose() }
