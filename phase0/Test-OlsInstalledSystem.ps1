#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateSet('Installed','Removed','Purged')][string]$State = 'Installed',
    [switch]$CheckOutlook,
    [switch]$MonitorExit,
    [switch]$MeasureDataSnapshot,
    [ValidatePattern('^[A-Fa-f0-9]{64}$')][string]$PreservedDataSha256
)

$ErrorActionPreference = 'Stop'
$path = Join-Path $env:LOCALAPPDATA 'Programs\OutlookLocalSearch'
$worker = Join-Path $path 'Worker\OLS.Worker.exe'
$dataRoot = Join-Path $env:LOCALAPPDATA 'OutlookLocalSearch'
. (Join-Path $PSScriptRoot 'OlsProbeRegistration.ps1')
$views = Get-OlsRegistrationViews -FirstInstall
$machine = Invoke-CimMethod -Namespace root\default -ClassName StdRegProv -MethodName EnumKey -Arguments @{
    hDefKey=[uint32]2147483650; sSubKeyName=$olsKey
}
if ($machine.ReturnValue -ne 2) { throw "Expected no HKLM registration ($($machine.ReturnValue))." }
$result = [ordered]@{State=$State; RegistrationReadback=$false; OutlookConnected=$null; Shutdown=$null; PackageMvid=$null}
function Read-OlsProfileDigest {
    $session = (Get-Process -Id $PID).SessionId
    if (Get-Process OUTLOOK,OLS.Worker -ErrorAction SilentlyContinue | Where-Object SessionId -eq $session) {
        throw 'Close Outlook and wait for the Worker before verifying an offline profile snapshot.'
    }
    $profiles = Join-Path $dataRoot 'Profiles'
    $digests = @(if (Test-Path -LiteralPath $profiles) {
        foreach ($profile in (Get-ChildItem -LiteralPath $profiles -Directory | Sort-Object Name)) {
            if ($profile.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Unexpected profile reparse point.' }
            $wal = Get-Item -LiteralPath (Join-Path $profile.FullName 'index.db-wal') -ErrorAction SilentlyContinue
            if ($wal -and $wal.Length -ne 0) { throw 'Cannot inspect a profile with a nonempty WAL.' }
            foreach ($name in 'index.db','key.dpapi','sources.json') {
                $file = Get-Item -LiteralPath (Join-Path $profile.FullName $name) -ErrorAction SilentlyContinue
                if (!$file) { continue }
                if ($file.PSIsContainer -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
                    throw 'Unexpected profile file type.'
                }
                '{0}/{1} {2}' -f $profile.Name,$name,(Get-FileHash -LiteralPath $file.FullName).Hash
            }
        }
    })
    $stream=[IO.MemoryStream]::new([Text.Encoding]::UTF8.GetBytes($digests -join [char]10))
    try { (Get-FileHash -InputStream $stream).Hash }
    finally { $stream.Dispose() }
}
if ($State -in 'Removed','Purged') {
    Assert-OlsRegistration $views Removed ''
    if ((Test-Path -LiteralPath $path) -and @(Get-ChildItem -LiteralPath $path -Force -Recurse -File).Count) {
        throw 'Installed program files still exist.'
    }
    $entries = @(Get-ChildItem -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall' -ErrorAction SilentlyContinue |
        ForEach-Object { Get-ItemProperty -LiteralPath $_.PSPath } |
        Where-Object { $_.DisplayName -like 'OLS 本機搜尋*' -or $_.BundleUpgradeCode -eq '{7090141E-5B18-479A-85AE-42EA77FD8B43}' })
    if ($entries.Count) { throw 'OLS installation listing still exists.' }
    if ($State -eq 'Purged' -and (Test-Path -LiteralPath $dataRoot)) { throw 'Local OLS data remains.' }
    if ($PreservedDataSha256 -and (Read-OlsProfileDigest) -ne $PreservedDataSha256) {
        throw 'Preserved profile data differs from the pre-uninstall snapshot.'
    }
    if ($PreservedDataSha256) { $result['ProfileSnapshotPreserved'] = $true }
    if ($MeasureDataSnapshot) { $result['ProfileSnapshotSha256'] = Read-OlsProfileDigest }
    $result.RegistrationReadback = $true
    [pscustomobject]$result
    return
}

Assert-OlsRegistration $views Installed (Join-Path $path 'OLS.AddIn.vsto')
$manifest = Get-Content -LiteralPath (Join-Path $path 'version-manifest.json') -Raw | ConvertFrom-Json
foreach ($entry in $manifest.Files) {
    if ($entry.Path -match '^[/\\]|:|\.\.' -or (Get-FileHash -LiteralPath (Join-Path $path $entry.Path)).Hash -cne $entry.Sha256) {
        throw 'Installed payload hash mismatch.'
    }
}
if ([version]$manifest.Version -ge [version]'1.0.3') {
    $packageMvid = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes(
        (Join-Path $path 'OLS.AddIn.dll'))).ManifestModule.ModuleVersionId.ToString('N')
    if ($packageMvid -cne $manifest.PackageMvid) { throw 'Installed AddIn does not match the signed package identity.' }
    $result.PackageMvid = $packageMvid
}
if ($MeasureDataSnapshot) { $result['ProfileSnapshotSha256'] = Read-OlsProfileDigest }
$result.RegistrationReadback = $true
if ($CheckOutlook -or $MonitorExit) {
    $outlook = $addons = $addin = $null
    try {
        $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
        $addons = $outlook.COMAddIns
        $addin = $addons.Item('OLS.AddIn')
        if (!$addin.Connect) { throw 'Outlook has not connected to OLS.AddIn.' }
        $result.OutlookConnected = $true
    } finally {
        foreach ($object in @($addin,$addons,$outlook)) {
            if ($null -ne $object) { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
        }
    }
}
if ($MonitorExit) {
    $result.Shutdown = & (Join-Path $PSScriptRoot 'Test-OlsProbeExit.ps1') -WorkerPath $worker
}
[pscustomobject]$result
