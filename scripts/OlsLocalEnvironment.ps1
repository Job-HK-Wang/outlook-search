#Requires -Version 5.1
$OlsAddinKey = 'Software\Microsoft\Office\Outlook\Addins\OLS.AddIn'
$OlsSetupKey = 'Software\OutlookLocalSearch\Setup'
$OlsInclusionKey = 'Software\Microsoft\VSTO\Security\Inclusion'
$OlsMsiFamily = '{49CD2721-716E-4BBB-99C2-F473EF73D3ED}'

function Get-OlsLocalPaths {
    $local = [Environment]::GetFolderPath([Environment+SpecialFolder]::LocalApplicationData)
    if (!$local -or ([uri]::new($local)).IsUnc) { throw 'unsupported_local_path' }
    $programs = Join-Path $local 'Programs'
    [pscustomobject]@{
        Local=$local; Programs=$programs; Install=(Join-Path $programs 'OutlookLocalSearch')
        State=(Join-Path $programs 'OutlookLocalSearch.LocalScript')
        Data=(Join-Path $local 'OutlookLocalSearch')
    }
}

function Assert-OlsPlainPath([string]$Path) {
    $resolved = [IO.Path]::GetFullPath($Path)
    while ($resolved) {
        try { $node = Get-Item -LiteralPath $resolved -Force -ErrorAction Stop }
        catch [Management.Automation.ItemNotFoundException] { $node = $null }
        if ($node -and ($node.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'unsafe_path' }
        $resolved = [IO.Path]::GetDirectoryName($resolved)
    }
}

function Assert-OlsPowerShell {
    if ($PSVersionTable.PSEdition -ne 'Desktop' -or ![Environment]::Is64BitProcess -or
        $ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage' -or $env:PROCESSOR_ARCHITECTURE -ne 'AMD64') {
        throw 'unsupported_powershell'
    }
}

function Open-OlsRegistry([Microsoft.Win32.RegistryHive]$Hive,[string]$Key,[bool]$Writable=$false,
    [Microsoft.Win32.RegistryView]$View=[Microsoft.Win32.RegistryView]::Registry64) {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($Hive,$View)
    try { return $base.OpenSubKey($Key,$Writable) } finally { $base.Dispose() }
}

function Get-OlsRegValue($Hive,[string]$Key,[string]$Name,
    [Microsoft.Win32.RegistryView]$View=[Microsoft.Win32.RegistryView]::Registry64) {
    $opened = Open-OlsRegistry $Hive $Key $false $View
    if (!$opened) { return }
    try { $opened.GetValue($Name,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) }
    finally { $opened.Dispose() }
}

function Test-OlsKey($Hive,[string]$Key,$View=[Microsoft.Win32.RegistryView]::Registry64) {
    $opened = Open-OlsRegistry $Hive $Key $false $View
    if (!$opened) { return $false }
    $opened.Dispose()
    return $true
}

function Get-OlsHostRegValue([string]$Sid,[string]$Key,[string]$Name,[switch]$Dword) {
    # Use the local Windows registry provider to detect a projected application hive.
    $method = if ($Dword) { 'GetDWORDValue' } else { 'GetStringValue' }
    try {
        $provider = @{ Namespace='root/default';ClassName='StdRegProv';OperationTimeoutSec=5;ErrorAction='Stop' }
        $keyArgs = @{hDefKey=[uint32]2147483651;sSubKeyName="$Sid\$Key"}
        $response = Invoke-CimMethod @provider -MethodName $method -Arguments ($keyArgs + @{sValueName=$Name})
        if ($response.ReturnValue -eq 2) { return }
        if ($response.ReturnValue -eq 1) {
            # Some provider versions return 1 for a missing value under an existing key.
            $names = Invoke-CimMethod @provider -MethodName EnumValues -Arguments $keyArgs
            if ($names.ReturnValue -eq 2 -or ($names.ReturnValue -eq 0 -and $Name -notin @($names.sNames))) { return }
        }
    } catch { throw 'native_registry_unavailable' }
    if ($response.ReturnValue -ne 0) { throw 'native_registry_unavailable' }
    if ($Dword) { return $response.uValue }
    return $response.sValue
}

function Assert-OlsNativeRegistration {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    try { $sid = $identity.User.Value } finally { $identity.Dispose() }
    $checks = @(
        @{Key=$OlsAddinKey;Name='Manifest'},
        @{Key=$OlsSetupKey;Name='InstallerFamily'},
        @{Key=$OlsSetupKey;Name='InstallMode'},
        @{Key=$OlsSetupKey;Name='LocalScriptInstallId'}
    )
    foreach ($check in $checks) {
        $current = Get-OlsRegValue CurrentUser $check.Key $check.Name
        if ($current -cne (Get-OlsRegValue Users "$sid\$($check.Key)" $check.Name) -or
            $current -cne (Get-OlsHostRegValue $sid $check.Key $check.Name)) {
            throw 'registry_views_differ'
        }
    }
}

function Assert-OlsNoMsi {
    foreach ($view in 'Registry64','Registry32') {
        if (Test-OlsKey LocalMachine $OlsAddinKey $view) { throw 'machine_registration_present' }
        if ($null -ne (Get-OlsRegValue CurrentUser $OlsSetupKey InstallerFamily $view)) { throw 'msi_managed' }
    }
    # RelatedProducts queries Windows Installer's product inventory without invoking repair.
    $installer = New-Object -ComObject WindowsInstaller.Installer -ErrorAction Stop
    try {
        $products = $installer.RelatedProducts($OlsMsiFamily)
        try {
            if ($products.Count -gt 0) { throw 'msi_managed' }
        } finally { if ($products -and [Runtime.InteropServices.Marshal]::IsComObject($products)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($products) } }
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($installer) }
}

function Assert-OlsPolicy {
    foreach ($hive in 'LocalMachine','CurrentUser') {
        foreach ($view in 'Registry64','Registry32') {
            foreach ($version in '16.0','15.0') {
                $base = "Software\Policies\Microsoft\Office\$version\Outlook"
                $resiliency = "$base\Resiliency"
                $rule = [string](Get-OlsRegValue $hive "$resiliency\AddinList" 'OLS.AddIn' $view)
                if ($rule -eq '0' -or ((Get-OlsRegValue $hive $resiliency RestrictToList $view) -and $rule -notin '1','2') -or
                    (Get-OlsRegValue $hive "$base\Security" RequireAddinSig $view) -or
                    (Get-OlsRegValue $hive "$base\Security" DisableAllAddins $view)) { throw 'office_policy_blocked' }
            }
            $clickOnce = 'Software\Microsoft\.NETFramework\Security\TrustManager\PromptingLevel'
            if ((Get-OlsRegValue $hive $clickOnce MyComputer $view) -in 'Disabled','AuthenticodeRequired') {
                throw 'office_policy_blocked'
            }
        }
    }
}

function Get-OlsPeMachine([string]$Path) {
    if (!(Test-Path -LiteralPath $Path -PathType Leaf)) { return 0 }
    $stream = [IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::ReadWrite)
    $reader = [IO.BinaryReader]::new($stream)
    try {
        if ($stream.Length -lt 70 -or $reader.ReadUInt16() -ne 0x5A4D) { return 0 }
        $stream.Position = 60
        $offset = $reader.ReadInt32()
        if ($offset -lt 64 -or $offset -gt $stream.Length-6) { return 0 }
        $stream.Position = $offset
        if ($reader.ReadUInt32() -ne 0x4550) { return 0 }
        return $reader.ReadUInt16()
    } finally { $reader.Dispose() }
}

function Find-OlsClassicOutlook {
    $appKey = 'Software\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE'
    $candidates = @(
        foreach ($hive in 'LocalMachine','CurrentUser') {
            foreach ($view in 'Registry64','Registry32') { Get-OlsRegValue $hive $appKey '' $view }
        }
        foreach ($programs in $env:ProgramW6432,([Environment]::GetEnvironmentVariable('ProgramFiles(x86)'))) {
            if ($programs) {
                foreach ($suffix in 'root\Office16\OUTLOOK.EXE','Office16\OUTLOOK.EXE','Office15\OUTLOOK.EXE') {
                    Join-Path $programs "Microsoft Office\$suffix"
                }
            }
        }
    )
    foreach ($candidate in $candidates) {
        if ($candidate -and [IO.Path]::GetFileName($candidate.Trim('"')) -ieq 'OUTLOOK.EXE' -and
            (Get-OlsPeMachine $candidate.Trim('"')) -eq 0x8664) { return $candidate.Trim('"') }
    }
    throw 'classic_outlook_x64_required'
}

function Get-OlsMissingPrerequisites {
    $release = [int](Get-OlsRegValue LocalMachine 'Software\Microsoft\NET Framework Setup\NDP\v4\Full' Release)
    if ($release -lt 528040) { 'Framework48' }
    $vsto = $false
    foreach ($view in 'Registry64','Registry32') {
        foreach ($edition in 'v4R','v4') {
            $value = [string](Get-OlsRegValue LocalMachine "Software\Microsoft\VSTO Runtime Setup\$edition" Version $view)
            $parsed = $null
            if ([version]::TryParse($value,[ref]$parsed) -and $parsed -ge [version]'10.0.60828') { $vsto = $true }
        }
    }
    $shared = Join-Path $env:CommonProgramW6432 'Microsoft Shared\VSTO'
    if (!$vsto -or (Get-OlsPeMachine (Join-Path $shared 'VSTOEE.dll')) -ne 0x8664 -or
        (Get-OlsPeMachine (Join-Path $shared '10.0\VSTOLoader.dll')) -ne 0x8664) { 'VstoRuntime' }
    $dotnet = Join-Path $env:ProgramW6432 'dotnet'
    $versions = @(Get-ChildItem -LiteralPath (Join-Path $dotnet 'shared\Microsoft.NETCore.App') -Directory -ErrorAction SilentlyContinue |
        Where-Object {
            $_.Name -cmatch '^10\.0\.[0-9]+$' -and (Test-Path -LiteralPath (Join-Path $_.FullName 'System.Private.CoreLib.dll')) -and
            (Get-OlsPeMachine (Join-Path $_.FullName 'coreclr.dll')) -eq 0x8664
        })
    if (!$versions.Count -or (Get-OlsPeMachine (Join-Path $dotnet 'dotnet.exe')) -ne 0x8664) { 'NetRuntime10' }
}

function Open-OlsIdleFile([string]$Path) {
    Assert-OlsPlainPath $Path
    try { [IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::None) }
    catch [IO.FileNotFoundException] {}
    catch [IO.DirectoryNotFoundException] {}
    catch { throw 'index_in_use' }
}

function Test-OlsOfficeRunning {
    foreach ($name in 'OUTLOOK','OLS.Worker') {
        $instances = [Diagnostics.Process]::GetProcessesByName($name)
        try { if ($instances.Length) { return $true } }
        finally { foreach ($instance in $instances) { $instance.Dispose() } }
    }
    return $false
}

function Assert-OlsIdle($Paths,[switch]$CleanWal) {
    if (Test-OlsOfficeRunning) { throw 'outlook_or_worker_running' }
    $root = Join-Path $Paths.Data 'Profiles'
    Assert-OlsPlainPath $root
    if (!(Test-Path -LiteralPath $root)) { return }
    foreach ($profile in Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction Stop) {
        Assert-OlsPlainPath $profile.FullName
        foreach ($lock in 'writer-session.lock','open_gate.lock') {
            $handle = Open-OlsIdleFile (Join-Path $profile.FullName $lock)
            if ($handle) { $handle.Dispose() }
        }
        if ($CleanWal) {
            $wal = Open-OlsIdleFile (Join-Path $profile.FullName 'index.db-wal')
            if ($wal) {
                try { if ($wal.Length -ne 0) { throw 'index_wal_not_empty' } }
                finally { $wal.Dispose() }
            }
        }
    }
}

function Enter-OlsLocalScriptLock($Paths) {
    Assert-OlsPlainPath $Paths.State
    [void][IO.Directory]::CreateDirectory($Paths.State)
    $lock = Join-Path $Paths.State 'installation.lock'
    Assert-OlsPlainPath $lock
    try { [IO.File]::Open($lock,[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None) }
    catch { throw 'installer_in_use' }
}

function Write-OlsSafeFailure($Record) {
    $code = $Record.Exception.Message
    if ($code -cnotmatch '^[a-z][a-z0-9]*(?:_[a-z0-9]+){1,6}$' -or $code.Length -gt 64) { $code = 'local_install_failed' }
    Write-Output $code
    if ($code -eq 'github_rate_limited') {
        Write-Output 'GitHub API rate limit. Download the ZIP and checksum at https://github.com/Job-HK-Wang/outlook-search/releases and use -ZipPath with -ExpectedSha256.'
    } elseif ($code -eq 'msi_managed') {
        Write-Output 'Use the existing OLS installer to uninstall while keeping data before using this script.'
    }
}
