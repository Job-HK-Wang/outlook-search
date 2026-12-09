#Requires -Version 5.1

[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$artifacts = Join-Path $root '.build\sqlcipher'
$env:DOTNET_ROOT_X64 = Join-Path $root '.build\sdk-10.0.404'
$env:DOTNET_CLI_HOME = Join-Path $root '.build'
$env:DOTNET_NOLOGO = '1'
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH = 'false'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:NUGET_PACKAGES = Join-Path $root '.build\nuget-packages'
$env:NUGET_HTTP_CACHE_PATH = Join-Path $root '.build\nuget-http'
$sdk = Join-Path $env:DOTNET_ROOT_X64 'dotnet.exe'
$tempDirectory = Get-Item -LiteralPath ([IO.Path]::GetTempPath())
# Match the installed layout: keep live databases and the files the probes load
# on local storage. Reports and the original pinned inputs stay in the checkout.
$testRun = Join-Path $tempDirectory.FullName ('OLS.SqlCipherChecks.' + [Guid]::NewGuid().ToString('N'))
$fixtureRoot = Join-Path $testRun 'fixtures'
$testInputs = Join-Path $testRun 'inputs'
$previousFixtureRoot = $env:OLS_SQLCIPHER_FIXTURE_ROOT
$fixtureIds = [Collections.Generic.List[string]]::new()
$culture = [Globalization.CultureInfo]::InvariantCulture

function Get-NativeBinaryEvidence {
    $env:VSLANG = '1033'
    $programFilesX86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    $vswhere = Join-Path $programFilesX86 'Microsoft Visual Studio\Installer\vswhere.exe'
    $vsDirectory = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
    if ($LASTEXITCODE -ne 0 -or -not $vsDirectory) { throw 'Visual Studio C++ tools were not found.' }
    $version = [IO.File]::ReadAllText((Join-Path $vsDirectory 'VC\Auxiliary\Build\Microsoft.VCToolsVersion.default.txt')).Trim()
    $dumpbin = Join-Path $vsDirectory "VC\Tools\MSVC\$version\bin\Hostx64\x64\dumpbin.exe"
    $expectedDependencies = @('ADVAPI32.dll', 'CRYPT32.dll', 'KERNEL32.dll', 'USER32.dll', 'WS2_32.dll')
    $requiredExports = @('sqlite3_column_database_name', 'sqlite3_column_origin_name', 'sqlite3_column_table_name')

    foreach ($architecture in 'x64', 'x86') {
        $dll = Join-Path $artifacts "bin\ols_sqlcipher_$architecture.dll"
        $collision = Join-Path $artifacts "collision-fixture\$architecture\e_sqlite3.dll"
        if (-not (Test-Path -LiteralPath $dll -PathType Leaf) -or -not (Test-Path -LiteralPath $collision -PathType Leaf)) {
            throw ('Build both native SQLCipher DLLs and their collision fixtures before testing. Missing {0} output.' -f $architecture)
        }

        $details = & $dumpbin /headers /loadconfig /exports /dependents $dll
        if ($LASTEXITCODE -ne 0) { throw "dumpbin failed for $architecture." }
        $details = $details -join [char]10
        $flags = [regex]::Match($details, '(?im)^\s*([0-9a-f]+) DLL characteristics\s*$')
        $guard = [regex]::Match($details, '(?im)^\s*(0*[1-9a-f][0-9a-f]*) Guard CF function count\s*$')
        $cookie = [regex]::Match($details, '(?im)^\s*(0*[1-9a-f][0-9a-f]*) Security Cookie\s*$')
        $safeSeh = [regex]::Match($details, '(?im)^\s*(0*[1-9a-f][0-9a-f]*) Safe Exception Handler Count\s*$')
        $machine = if ($architecture -eq 'x64') { '8664' } else { '14C' }
        $expectedFlags = if ($architecture -eq 'x64') { 0x4160 } else { 0x4140 }
        $dependencies = @([regex]::Matches($details, '(?im)^\s*([A-Za-z0-9_]+\.dll)\s*$') | ForEach-Object { $_.Groups[1].Value })
        $exports = @($requiredExports | Where-Object { $details -match ('(?m)\s' + $_ + '\s*$') })

        if ($details -notmatch ('(?im)^\s*' + $machine + ' machine') -or -not $flags.Success -or
            ([Convert]::ToInt32($flags.Groups[1].Value, 16) -band $expectedFlags) -ne $expectedFlags -or
            -not $guard.Success -or -not $cookie.Success -or ($architecture -eq 'x86' -and -not $safeSeh.Success) -or
            $exports.Count -ne $requiredExports.Count -or
            @(Compare-Object $dependencies $expectedDependencies).Count -ne 0) {
            throw "Native PE hardening, exports or dependencies failed for $architecture."
        }
        [pscustomobject]@{
            Architecture = $architecture
            Sha256 = (Get-FileHash -LiteralPath $dll -Algorithm SHA256).Hash
            DllCharacteristics = '0x' + $flags.Groups[1].Value
            GuardFunctionCount = [Convert]::ToInt32($guard.Groups[1].Value, 16)
            SecurityCookiePresent = $cookie.Success
            HighEntropyVa = $architecture -eq 'x64'
            SafeSehHandlerCount = if ($safeSeh.Success) { [Convert]::ToInt32($safeSeh.Groups[1].Value, 16) } else { $null }
            ColumnMetadataExports = $exports
            Dependencies = $dependencies
        }
    }
}

function Build-Check {
    param($Runtime, [string] $ProjectName)

    $path = Join-Path $root "tests\$ProjectName\$ProjectName.csproj"
    $output = Join-Path $testRun ("build\" + $Runtime.Id)
    $properties = @()
    if ($Runtime.Framework -eq 'net48') {
        # No RID-specific dependencies are used. On x64 Windows, AnyCPU with Prefer32Bit=false runs as x64.
        $properties += '-p:UseAppHost=false', '-p:Prefer32Bit=false'
        if ($Runtime.Architecture -eq 'x86') { $properties += '-p:PlatformTarget=x86' }
    }
    & $sdk restore $path --locked-mode --artifacts-path $output --source $env:NUGET_PACKAGES -p:NuGetAudit=false @properties | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Locked restore failed for $ProjectName / $($Runtime.Id)." }
    & $sdk build $path --configuration Release --framework $Runtime.Framework --artifacts-path $output --no-restore -warnaserror @properties | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Check build failed for $ProjectName / $($Runtime.Id)." }
    Join-Path $output "bin\$ProjectName\release_$($Runtime.Framework)\$ProjectName.exe"
}

function Save-CheckOutputs {
    param($Runtimes)

    # Keep the existing diagnostic tools' assembly location available. Copy only
    # after the timed checks so synchronization cannot overlap the cold opens.
    foreach ($runtime in $Runtimes) {
        foreach ($projectName in 'OLS.Core.Checks','OLS.Storage.Checks') {
            $relative = Join-Path $runtime.Id "bin\$projectName\release_$($runtime.Framework)"
            $source = Join-Path $testRun "build\$relative"
            $destination = Join-Path $artifacts "check-v4\$relative"
            [IO.Directory]::CreateDirectory($destination) | Out-Null
            Get-ChildItem -LiteralPath $source -File | Copy-Item -Destination $destination
        }
    }
}

function Invoke-Probe {
    param([string] $Executable, [string] $Mode, [string] $Architecture, [string] $Id, [string] $FixtureKey,
        [string] $ExpectedDllHash)

    $start = [Diagnostics.ProcessStartInfo]::new()
    $start.FileName = $Executable
    $start.Arguments = '--sqlcipher {0} "{1}" {2}' -f $Mode, $testInputs, $Id
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    $start.EnvironmentVariables['OLS_SQLCIPHER_FIXTURE_KEY'] = $FixtureKey
    $start.EnvironmentVariables['OLS_SQLCIPHER_EXPECTED_DLL_SHA256'] = $ExpectedDllHash
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $process = [Diagnostics.Process]::Start($start)
    try {
        $stderr = $process.StandardError.ReadToEndAsync()
        $ready = $process.StandardOutput.ReadLineAsync()
        if (-not $ready.Wait(15000)) {
            $process.Kill()
            throw 'A SQLCipher fixture did not start within 15 seconds.'
        }
        $startup = $clock.Elapsed.TotalMilliseconds
        $stdout = $process.StandardOutput.ReadToEndAsync()
        if (-not $process.WaitForExit(15000)) {
            $process.Kill()
            throw 'A SQLCipher fixture step exceeded 15 seconds.'
        }

        $line = $stdout.GetAwaiter().GetResult().Split([char]10) |
            Where-Object { $_ -match '^SQLCIPHER_(PASS|FAIL)\|' } | Select-Object -Last 1
        if ($ready.GetAwaiter().GetResult() -ne 'SQLCIPHER_READY' -or -not $line) {
            $errorLine = $stderr.GetAwaiter().GetResult().Split([char]10) | Select-Object -First 1
            throw ('SQLCipher {0}/{1} fixture {2} exited {3}. {4}' -f $Mode, $Architecture, $Id, $process.ExitCode, $errorLine)
        }

        $parts = $line.Trim().Split('|')
        if ($parts[1] -ne $Mode -or $parts[2] -ne $Architecture) {
            throw 'Probe architecture or mode does not match the fixture.'
        }
        if ($parts[0] -ne 'SQLCIPHER_PASS' -or $process.ExitCode -ne 0) {
            throw ('SQLCipher {0}/{1} fixture {2} failed with {3} during {4}.' -f $Mode, $Architecture, $Id, $parts[3], $parts[4])
        }
        [pscustomobject]@{
            Passed = $true
            ProcessStartupMilliseconds = [Math]::Round($startup, 3)
            ProviderInitializationMilliseconds = [double]::Parse($parts[4], $culture)
            OpenMilliseconds = [double]::Parse($parts[3], $culture)
            ActiveWalBytesScanned = [long]::Parse($parts[5], $culture)
            ManagedAssemblyVersions = if ($parts.Length -gt 6 -and $parts[6]) { $parts[6].Split(',') } else { $null }
            OpenThreadCpuMilliseconds = if ($parts.Length -gt 7 -and $parts[7]) {
                [double]::Parse($parts[7], $culture)
            } else { $null }
        }
    }
    finally { $process.Dispose() }
}

function Get-FixtureSnapshot {
    param([string] $Directory)

    Get-ChildItem -LiteralPath $Directory -File | Sort-Object Name | ForEach-Object {
        '{0}|{1}|{2}|{3}' -f $_.Name, $_.Length, $_.LastWriteTimeUtc.Ticks,
            (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
    }
}

function Invoke-DatabaseMatrixCase {
    param([string] $Layer, $Writer, $Reader, [hashtable] $NativeHashes)

    $id = [Guid]::NewGuid().ToString('N')
    $fixtureIds.Add($id)
    $fixture = Join-Path $fixtureRoot $id
    $bytes = [byte[]]::new(32)
    $random = [Security.Cryptography.RandomNumberGenerator]::Create()
    try { $random.GetBytes($bytes) }
    finally { $random.Dispose() }
    $key = [BitConverter]::ToString($bytes).Replace('-', '')
    [Array]::Clear($bytes, 0, $bytes.Length)

    $writerHash = $NativeHashes[$Writer.Architecture]
    $readerHash = $NativeHashes[$Reader.Architecture]
    $initial = Invoke-Probe $Writer[$Layer] 'create' $Writer.Architecture $id $key $writerHash
    $walLength = (Get-Item -LiteralPath (Join-Path $fixture 'index.db-wal')).Length
    $shmLength = (Get-Item -LiteralPath (Join-Path $fixture 'index.db-shm')).Length
    $before = @(Get-FixtureSnapshot $fixture)
    $offline = @(for ($sample = 0; $sample -lt 5; $sample++) {
        Invoke-Probe $Reader[$Layer] 'offline' $Reader.Architecture $id $key $readerHash
    })

    $attributes = @{}
    try {
        foreach ($file in 'index.db', 'index.db-wal', 'index.db-shm') {
            $path = Join-Path $fixture $file
            $original = [IO.File]::GetAttributes($path)
            $attributes[$path] = $original
            [IO.File]::SetAttributes($path, $original -bor [IO.FileAttributes]::ReadOnly)
        }
        $mode = if ($Layer -eq 'Managed') { 'offline-collision' } else { 'offline' }
        $readOnlyFiles = Invoke-Probe $Reader[$Layer] $mode $Reader.Architecture $id $key $readerHash
    }
    finally {
        foreach ($path in $attributes.Keys) { [IO.File]::SetAttributes($path, $attributes[$path]) }
    }
    $after = @(Get-FixtureSnapshot $fixture)

    $handoffs = @(for ($sample = 0; $sample -lt 5; $sample++) {
        Invoke-Probe $Reader[$Layer] 'verify' $Reader.Architecture $id $key $readerHash
    })
    $key = $null
    Write-Host ("{0} {1} -> {2} passed offline reads and writer handoffs." -f $Layer, $Writer.Id, $Reader.Id)

    [pscustomobject]@{
        Layer = $Layer
        Writer = $Writer.Id
        Reader = $Reader.Id
        Created = $initial
        PlaintextScan = [pscustomobject]@{
            CheckedBeforeAndAfterCheckpoint = $true
            Encodings = @('UTF-8', 'UTF-16LE', 'UTF-16BE')
            Files = @('index.db', 'index.db-wal', 'index.db-shm')
            ActiveWalBytes = $initial.ActiveWalBytesScanned
        }
        WalBytesAfterCheckpoint = $walLength
        ShmBytesAfterCheckpoint = $shmLength
        OfflineFilesUnchanged = @(Compare-Object $before $after).Count -eq 0
        OfflineReadOnReadOnlyFiles = $readOnlyFiles
        PreloadedUnencryptedSqliteForReadOnlyFiles = $Layer -eq 'Managed'
        OfflineReadSamples = $offline
        WriterHandoffSamples = $handoffs
    }
}

function Remove-PassedFixtures {
    # Only clean the directory owned by this run and its direct GUID children.
    $run = Get-Item -LiteralPath $testRun
    $fixtures = Get-Item -LiteralPath $fixtureRoot
    if (!$run.PSIsContainer -or $run.Parent.FullName -ine $tempDirectory.FullName.TrimEnd('\') -or
        ($run.Attributes -band [IO.FileAttributes]::ReparsePoint) -or !$fixtures.PSIsContainer -or
        $fixtures.Parent.FullName -ine $run.FullName -or ($fixtures.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw 'Unexpected fixture run directory.'
    }
    $names = @('index.db', 'index.db-wal', 'index.db-shm', 'open_gate.lock', 'clean_shutdown.state', 'key.dpapi')
    foreach ($id in $fixtureIds) {
        if ($id -notmatch '^[a-f0-9]{32}$') { throw 'Unexpected synthetic fixture ID.' }
        $item = Get-Item -LiteralPath (Join-Path $fixtureRoot $id)
        if (-not $item.PSIsContainer -or $item.Parent.FullName -ine $fixtures.FullName -or
            ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Unexpected fixture path.' }
        $contents = @(Get-ChildItem -LiteralPath $item.FullName -Force)
        if (@($contents | Where-Object {
            $_.PSIsContainer -or $_.Name -cnotin $names -or ($_.Attributes -band [IO.FileAttributes]::ReparsePoint)
        }).Count -gt 0) { throw 'Unexpected content in a fixture directory.' }
        foreach ($file in $contents) { [IO.File]::Delete($file.FullName) }
        [IO.Directory]::Delete($item.FullName, $false)
    }
    [IO.Directory]::Delete($fixtures.FullName, $false)
}

$runtimes = @(
    @{ Id = 'net48-x86'; Framework = 'net48'; Architecture = 'x86'; Culture = 'tr-TR' },
    @{ Id = 'net48-x64'; Framework = 'net48'; Architecture = 'x64'; Culture = 'zh-TW' },
    @{ Id = 'net10-x64'; Framework = 'net10.0'; Architecture = 'x64'; Culture = 'en-US' }
)
$stamp = [DateTime]::UtcNow.ToString("yyyyMMddTHHmmssfffffff'Z'", $culture)
$report = Join-Path $artifacts "verification-step1a-$stamp.json"
$benchmark = Join-Path $artifacts "step1a-benchmark-$stamp.json"
$results = [ordered]@{
    ReportVersion = 6
    SqlCipher = '4.20.0'
    OpenSsl = '3.5.9'
    ColdOpenTargetMilliseconds = 30
    FixtureLocation = 'LocalTemporaryDirectory'
    FixtureRun = Split-Path $testRun -Leaf
    ProbeLocation = 'LocalTemporaryDirectory'
    ColdOpenWorstMilliseconds = $null
    ColdOpenFailures = @()
    Passed = $false
    Failure = $null
    NativeBinaries = @()
    GoldenReferenceSha256 = '538CFA26226F6316C22AAA985AF04F4D87653098D70EB11936A2873900A20A40'
    GoldenChecks = @()
    Scenarios = @()
    Step1aChecks = @()
    BenchmarkFile = $null
    CleanedSuccessfulFixtures = $false
}
function Write-VerificationReport {
    [IO.File]::WriteAllText($report, ($results | ConvertTo-Json -Depth 10) + [Environment]::NewLine,
        [Text.UTF8Encoding]::new($false))
}

Push-Location -LiteralPath $root
try {
    for ($ancestor = $tempDirectory; $ancestor; $ancestor = $ancestor.Parent) {
        if ($ancestor.Attributes -band [IO.FileAttributes]::ReparsePoint) {
            throw 'The temporary fixture directory must use a local path without redirection.'
        }
    }
    if (Test-Path -LiteralPath $testRun) { throw 'Unexpected existing fixture run directory.' }
    New-Item -ItemType Directory -Path $fixtureRoot -ErrorAction Stop | Out-Null
    $env:OLS_SQLCIPHER_FIXTURE_ROOT = $fixtureRoot
    $results.NativeBinaries = @(Get-NativeBinaryEvidence)
    $nativeHashes = @{}
    foreach ($binary in $results.NativeBinaries) {
        $arch = $binary.Architecture
        $nativeHashes[$arch] = $binary.Sha256
        foreach ($relative in "bin\ols_sqlcipher_$arch.dll","collision-fixture\$arch\e_sqlite3.dll") {
            $input = Join-Path $artifacts $relative
            $staged = Join-Path $testInputs $relative
            New-Item -ItemType Directory -Path (Split-Path $staged) -Force | Out-Null
            Copy-Item -LiteralPath $input -Destination $staged
            $expected = if ($relative.StartsWith('bin\')) { $binary.Sha256 } else {
                (Get-FileHash -LiteralPath $input).Hash
            }
            if ((Get-FileHash -LiteralPath $staged).Hash -ne $expected) {
                throw "Local test input does not match its source ($relative)."
            }
        }
    }
    foreach ($runtime in $runtimes) {
        $runtime.Native = Build-Check $runtime 'OLS.Core.Checks'
        $runtime.Managed = Build-Check $runtime 'OLS.Storage.Checks'

        & $runtime.Native | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "Core checks failed for $($runtime.Id)." }
        $line = & $runtime.Native --tokenizer-check $runtime.Culture
        if ($LASTEXITCODE -ne 0 -or $line -notmatch '^TOKENIZER_PASS\|') { throw "Tokenizer failed for $($runtime.Id)." }
        $parts = $line.Split('|')
        $is64Bit = $runtime.Architecture -eq 'x64'
        if ($parts[1] -ne '1' -or $parts[2] -ne '2000' -or $parts[4] -ne $is64Bit.ToString() -or
            $parts[5] -ne $runtime.Culture -or $parts[3] -cne $results.GoldenReferenceSha256) {
            throw "Unexpected golden sample evidence for $($runtime.Id)."
        }
        $results.GoldenChecks += [pscustomobject]@{
            Runtime = $runtime.Id
            Culture = $parts[5]
            TokenizerVersion = [int]$parts[1]
            SampleCount = [int]$parts[2]
            SHA256 = $parts[3]
        }
        Write-Host ("{0} passed 2,000 tokenizer samples." -f $runtime.Id)
    }
    $results.Scenarios += Invoke-DatabaseMatrixCase 'Native' $runtimes[0] $runtimes[2] $nativeHashes
    $results.Scenarios += Invoke-DatabaseMatrixCase 'Native' $runtimes[2] $runtimes[0] $nativeHashes
    foreach ($writer in $runtimes) {
        foreach ($reader in $runtimes) {
            if ($writer.Id -ne $reader.Id) {
                $results.Scenarios += Invoke-DatabaseMatrixCase 'Managed' $writer $reader $nativeHashes
            }
        }
    }

    $worst = 0.0
    foreach ($scenario in $results.Scenarios) {
        if (-not $scenario.OfflineFilesUnchanged -or $scenario.WalBytesAfterCheckpoint -ne 0 -or
            $scenario.ShmBytesAfterCheckpoint -le 0 -or $scenario.PlaintextScan.ActiveWalBytes -le 32) {
            throw ('Read-only integrity or WAL check failed for {0} {1} -> {2}.' -f $scenario.Layer, $scenario.Writer, $scenario.Reader)
        }
        foreach ($phase in 'Created','OfflineReadSamples','OfflineReadOnReadOnlyFiles','WriterHandoffSamples') {
            foreach ($sample in $scenario.$phase) {
                $worst = [Math]::Max($worst, $sample.OpenMilliseconds)
                if ($sample.OpenMilliseconds -ge $results.ColdOpenTargetMilliseconds) {
                    $results.ColdOpenFailures += [pscustomobject]@{
                        Layer = $scenario.Layer; Writer = $scenario.Writer; Reader = $scenario.Reader; Phase = $phase
                        OpenMilliseconds = $sample.OpenMilliseconds
                        OpenThreadCpuMilliseconds = $sample.OpenThreadCpuMilliseconds
                    }
                }
            }
        }
    }
    $results.ColdOpenWorstMilliseconds = $worst
    Write-Host ("Cold opens max {0:F3} ms; {1} samples reached the {2} ms limit." -f
        $worst, $results.ColdOpenFailures.Count, $results.ColdOpenTargetMilliseconds)

    $corpus = Join-Path $root 'tests\OLS.EvalCorpus\ranking_eval_v1.json'
    foreach ($runtime in $runtimes) {
        $id = [Guid]::NewGuid().ToString('N')
        $fixtureIds.Add($id)
        $line = & $runtime.Managed --step1a $testInputs $id $nativeHashes[$runtime.Architecture] $corpus
        if ($LASTEXITCODE -ne 0 -or $line -notmatch '^STEP1A_PASS\|(x64|x86)\|(\d+)$' -or
            $Matches[1] -cne $runtime.Architecture -or [long]$Matches[2] -le 32) {
            throw "Step 1A correctness failed for $($runtime.Id)."
        }
        $results.Step1aChecks += [pscustomobject]@{
            Runtime = $runtime.Id; Passed = $true; ActiveWalBytesScanned = [long]$Matches[2]
            CleanWalBytes = 0; OfflineFilesUnchanged = $true
        }
        Write-Host ("Step 1A correctness passed on " + $runtime.Id)
    }
    $benchRuntime = $runtimes | Where-Object { $_.Id -eq 'net10-x64' }
    $id = [Guid]::NewGuid().ToString('N')
    $fixtureIds.Add($id)
    $results.BenchmarkFile = [IO.Path]::GetFileName($benchmark)
    Write-Host 'Benchmarking 50,000 encrypted synthetic emails on net10-x64 Release.'
    $line = & $benchRuntime.Managed --step1a-bench $testInputs $id $nativeHashes['x64'] $benchmark
    if ($LASTEXITCODE -ne 0 -or $line -notmatch '^STEP1A_PASS\|x64\|(\d+)$' -or [long]$Matches[1] -le 32) {
        throw 'Step 1A benchmark failed.'
    }
    $results.BenchmarkPlaintextScan = [ordered]@{
        Files = @('index.db','index.db-wal','index.db-shm'); Encodings = @('UTF-8','UTF-16LE','UTF-16BE')
        ActiveWalBytesScanned = [long]$Matches[1]; CleanWalBytes = 0; Passed = $true
    }
    Save-CheckOutputs $runtimes
    if ($results.ColdOpenFailures.Count) {
        throw ("Cold-open limit exceeded in {0} sample(s); max {1:F3} ms." -f $results.ColdOpenFailures.Count, $worst)
    }
    $results.Passed = $true
    Write-VerificationReport
    Remove-PassedFixtures
    $results.CleanedSuccessfulFixtures = $true
}
catch {
    $results.Passed = $false
    $results.Failure = $_.Exception.Message
    throw
}
finally {
    $env:OLS_SQLCIPHER_FIXTURE_ROOT = $previousFixtureRoot
    $results.FixtureIds = $fixtureIds.ToArray()
    Write-VerificationReport
    Write-Host ('SQLCipher report: .build\sqlcipher\{0}' -f [IO.Path]::GetFileName($report))
    Pop-Location
}
