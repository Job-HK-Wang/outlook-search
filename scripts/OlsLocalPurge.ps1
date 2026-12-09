#Requires -Version 5.1
function Test-OlsViewRecovery([string]$Path) {
    Assert-OlsPlainPath $Path
    if (!(Test-Path -LiteralPath $Path)) { return $true }
    try {
        if ((Assert-OlsRegularFile $Path).Length -gt 4MB) { return $false }
        $journal = [IO.File]::ReadAllText($Path) | ConvertFrom-Json
        if ($journal.Version -ne 1 -or $journal.Ciphertext -isnot [string]) { return $false }
        Add-Type -AssemblyName System.Security
        $plain = [Security.Cryptography.ProtectedData]::Unprotect(
            [Convert]::FromBase64String($journal.Ciphertext),$null,'CurrentUser')
        try { return $plain.Length -eq 2 -and $plain[0] -eq 91 -and $plain[1] -eq 93 }
        finally { [Array]::Clear($plain,0,$plain.Length) }
    } catch { return $false }
}

function Test-OlsOwnedDataName([string]$Area,[string]$Name) {
    switch ($Area) {
        'Root' { return $Name -cin 'active-view-filters.json','label-policy.json' }
        'Profile' {
            return $Name -cin 'index.db','index.db-wal','index.db-shm','key.dpapi','sources.json','pending-store-clears.json',
                'search-folder-scope.json','floating-search-position.txt','open_gate.lock','writer-session.lock',
                'clean_shutdown.state','worker-shutdown.json','worker-shutdown.json.tmp','shutdown-timeout.txt'
        }
        'Snapshot' { return $Name -cin 'index.db','key.dpapi','sources.json','snapshot.json' }
        'Runtime' {
            return $Name -ceq 'next-session.txt' -or $Name -cmatch (
                '^(?:[A-Fa-f0-9]{32}\.json|startup-[A-Fa-f0-9]{32}\.json' +
                '(?:\.lock|\.corrupt|\.corrupt-[0-9]{8}T[0-9]{13}Z-[A-Fa-f0-9]{32}|\.[A-Fa-f0-9]{32}\.tmp)?)$')
        }
        'Diagnostics' {
            return $Name -cmatch '^(?:denied-[A-Fa-f0-9]{32}|session-exit-[0-9]+)\.json$' -or $Name -cin @(
                'sync-errors.jsonl','sync-errors.previous.jsonl','sync-slice-timing.jsonl','navigation-timing.jsonl',
                'navigation-failures.jsonl','view-filter-timing.jsonl','sync-cadence-timing.jsonl',
                'header-probe-timing.jsonl','sync-folder-recheck.jsonl','focus-trace.jsonl',
                'sync-folder-recheck.enabled','sync-cadence-timing.enabled','cold-preview-select.enabled',
                'focus-trace.enabled','sync-slice-timing.enabled','view-filter-batch-verify.enabled',
                'navigation-timing.enabled','idle-memory-trial.txt','idle-reader-cache-trial.txt'
            )
        }
        'Measurements' { return $Name -ceq 'active.txt' -or $Name -cmatch '^[A-Fa-f0-9]{32}\.json$' }
        default { return $false }
    }
}

function Get-OlsOwnedDataInventory([string]$Directory,[string]$Area='Root') {
    Assert-OlsPlainPath $Directory
    foreach ($item in Get-ChildItem -LiteralPath $Directory -Force -ErrorAction Stop) {
        if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'unsafe_data_path' }
        if (!$item.PSIsContainer) {
            if (!(Test-OlsOwnedDataName $Area $item.Name)) { throw 'unknown_data_file' }
            $item
            continue
        }
        $next = switch ($Area) {
            'Root' {
                if ($item.Name -cin 'Profiles','Runtime','Diagnostics') { $item.Name }
                elseif ($item.Name -ceq 'PaneMeasurements') { 'Measurements' }
            }
            'Profiles' { if ($item.Name -cmatch '^[A-Fa-f0-9]{32}$') { 'Profile' } }
            'Profile' { if ($item.Name -ceq 'UpgradeRecovery') { 'Recovery' } }
            'Recovery' { if ($item.Name -cmatch '^v1-[A-Fa-f0-9]{32}(?:\.tmp)?$') { 'Snapshot' } }
        }
        if (!$next) { throw 'unknown_data_file' }
        Get-OlsOwnedDataInventory $item.FullName $next
    }
    Get-Item -LiteralPath $Directory -Force
}

function Remove-OlsOwnedLocalData($Paths) {
    Assert-OlsIdle $Paths -CleanWal
    Assert-OlsNoMsi
    if ((Test-OlsKey CurrentUser $OlsAddinKey) -or !(Test-OlsViewRecovery (Join-Path $Paths.Data 'active-view-filters.json'))) {
        throw 'data_cleanup_blocked'
    }
    Assert-OlsPlainPath $Paths.Data
    if (!(Test-Path -LiteralPath $Paths.Data)) { return }
    $plan = @(Get-OlsOwnedDataInventory $Paths.Data)
    foreach ($entry in $plan | Where-Object Extension -CEQ '.lock') {
        $held = Open-OlsIdleFile $entry.FullName
        if ($held) { $held.Dispose() }
    }
    foreach ($entry in $plan) {
        Assert-OlsPlainPath $entry.FullName
        if ($entry.PSIsContainer) { [IO.Directory]::Delete($entry.FullName,$false) }
        else { [IO.File]::Delete($entry.FullName) }
    }
}
