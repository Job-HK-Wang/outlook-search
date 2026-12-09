#Requires -Version 5.1
[CmdletBinding(DefaultParameterSetName='Verify')]
param(
    [Parameter(Mandatory)][string]$StageManifest,
    [Parameter(ParameterSetName='Verify')][switch]$VerifyOnly,
    [Parameter(ParameterSetName='Sign')][switch]$PreflightOnly,
    [Parameter(Mandatory,ParameterSetName='Sign')][ValidatePattern('^[A-Fa-f0-9]{40}$')][string]$CertificateThumbprint
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$StageManifest = (Resolve-Path -LiteralPath $StageManifest).Path
$stage = Split-Path $StageManifest
$manifest = Get-Content -LiteralPath $StageManifest -Raw | ConvertFrom-Json
$stagingRoot = Join-Path $root '.build\local-probe'
if ((Split-Path $stage) -ne $stagingRoot -or $manifest.StageDirectory -ne $stage -or
    $manifest.WorkerDirectory -ne (Join-Path $stage 'Worker') -or $manifest.ProbePinsPath -ne (Join-Path $stage 'probe-pins.txt')) {
    throw 'Unexpected stage paths.'
}

function Read-EmbeddedPins([string]$assemblyPath) {
    $assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($assemblyPath))
    $reader = [IO.StreamReader]::new($assembly.GetManifestResourceStream('OLS.Worker.Hashes'))
    try { [pscustomobject]@{Mvid=$assembly.ManifestModule.ModuleVersionId.ToString('N'); Pins=$reader.ReadToEnd().TrimEnd()} }
    finally { $reader.Dispose() }
}
function Confirm-Worker([string]$directory) {
    $files = @(Get-ChildItem -LiteralPath $directory -Force)
    if ($files.Count -ne 11 -or @(Compare-Object $files.Name @($manifest.WorkerFiles.Name)).Count) {
        throw 'Expected exactly the 11 staged Worker files.'
    }
    foreach ($file in $files) {
        $expected = @($manifest.WorkerFiles | Where-Object Name -eq $file.Name)
        if ($file.PSIsContainer -or $expected.Count -ne 1 -or
            (Get-FileHash -LiteralPath $file.FullName).Hash -ne $expected[0].Sha256) { throw 'Worker file hash mismatch.' }
    }
}
$embedded = Read-EmbeddedPins (Join-Path $stage 'OLS.AddIn.dll')
$expectedPins = ($manifest.WorkerFiles | ForEach-Object { $_.Sha256 + ' ' + $_.Name }) -join [Environment]::NewLine
if ($embedded.Mvid -ne $manifest.AddInModuleVersionId -or $embedded.Pins -cne $expectedPins -or
    $embedded.Pins -cne [IO.File]::ReadAllText($manifest.ProbePinsPath).TrimEnd()) { throw 'Stage identity or pins mismatch.' }
Confirm-Worker $manifest.WorkerDirectory
if ($PSCmdlet.ParameterSetName -eq 'Verify') { Write-Output "Verified stage $stage (11 pins, MVID $($embedded.Mvid))."; return }

. (Join-Path $PSScriptRoot 'OlsProbeRegistration.ps1')
# Verify the per-user changes in a second native 64-bit process. StdRegProv can
# expose an older service-side registry view than the desktop processes here.
$script:OlsUseStandaloneRegistryReader = $true
$priorRegistration = Get-OlsRegistrationViews -FirstInstall
Assert-OlsRegistration $priorRegistration Before
$machineRegistration = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($olsKey,$false)
if ($machineRegistration) {
    $machineRegistration.Dispose()
    throw 'Another machine registration owns this ProgID.'
}

$cert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$CertificateThumbprint"
$eku = @($cert.Extensions | Where-Object { $_.Oid.Value -eq '2.5.29.37' } | ForEach-Object { $_.EnhancedKeyUsages } | ForEach-Object { $_.Value })
if (!$cert.HasPrivateKey -or $cert.NotAfter -le (Get-Date) -or $cert.NotBefore -gt (Get-Date) -or
    '1.3.6.1.5.5.7.3.3' -notin $eku) { throw 'A valid code-signing key is required.' }
$priorManifest = $priorRegistration.Local.Manifest
$previousDeployment = $null
if ($priorManifest) {
    $previousPath = Get-OlsLocalDeploymentPath $root $priorManifest
    $previousMvid = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes(
        (Join-Path (Split-Path $previousPath) 'OLS.AddIn.dll'))).ManifestModule.ModuleVersionId.ToString('N')
    $priorReceipts = @(Get-ChildItem -LiteralPath $stagingRoot -Directory | ForEach-Object {
        Get-Item -LiteralPath (Join-Path $_.FullName "deployment-$previousMvid.json") -ErrorAction SilentlyContinue
    })
    foreach ($candidate in $priorReceipts) {
        $previous = Get-Content -LiteralPath $candidate.FullName -Raw | ConvertFrom-Json
        if ($previous.IndependentVerification -eq $true -and $previous.ModuleVersionId -ceq $previousMvid -and
            $previous.ManifestPath -eq $previousPath -and $previous.RegistryManifest -ceq $priorManifest) {
            $previousDeployment = $candidate.FullName
            break
        }
    }
    if (!$previousDeployment) { throw 'The registered local probe has no matching deployment receipt.' }
}
$source = Join-Path $root 'src\OLS.AddIn'
. (Join-Path $PSScriptRoot 'Get-OlsSourcePins.ps1')
$current = @(Get-OlsSourcePins $source)
if (@(Compare-Object $current $manifest.SourceFiles -Property Name,Sha256).Count) { throw 'Restage the modified add-in sources.' }
foreach ($name in 'OLS.Protocol','OLS.Core','OLS.Storage') {
    $reference = Join-Path $root ".build\bin\$name\release\$name.dll"
    if ((Get-FileHash -LiteralPath $reference).Hash -ne (Get-FileHash -LiteralPath (Join-Path $stage "$name.dll")).Hash) {
        throw 'An add-in dependency changed since staging.'
    }
}
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.Sharepoint.Tools -property installationPath
$msbuild = Join-Path $vs 'MSBuild\Current\Bin\MSBuild.exe'
$mage = Join-Path ${env:ProgramFiles(x86)} 'Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\mage.exe'
if (!(Test-Path -LiteralPath $mage)) { throw 'NETFX 4.8 mage.exe is required.' }
if ($PreflightOnly) {
    $privateKey=[Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
    try {
        $null=$privateKey.SignData([Guid]::NewGuid().ToByteArray(),[Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1)
    } finally { if ($privateKey) { $privateKey.Dispose() } }
    Write-Output 'Preflight passed: registry views, source pins and original signing key.'
    return
}
if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { throw 'Close classic Outlook before signing and registration.' }
# VSTO's normal PrepareForRun also registers the project. Limit it to copying files
# and signing the manifests; the ProgID changes only after the staged bundle verifies.
$buildName = 'signed-' + [guid]::NewGuid().ToString('N')
$obj = Join-Path $root ".build\obj\OLS.AddIn\$buildName"
$out = Join-Path $stage $buildName
[IO.Directory]::CreateDirectory($out) | Out-Null
[IO.Directory]::CreateDirectory($obj) | Out-Null
$deployment = Join-Path $out 'OLS.AddIn.vsto'
$destination = Join-Path $out 'Worker'
# Preserve the quoted MSBuild property value across Windows PowerShell's argument passing.
$buildOptions = Join-Path $obj 'signed-build.rsp'
[IO.File]::WriteAllLines($buildOptions, [string[]]@('/p:PrepareForRunDependsOn="CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild"'))
& $msbuild (Join-Path $root 'src\OLS.AddIn\OLS.AddIn.csproj') "@$buildOptions" /t:Build /p:Configuration=Release /p:SignManifests=true "/p:ManifestCertificateThumbprint=$CertificateThumbprint" "/p:IntermediateOutputPath=$obj/" "/p:OutDir=$out/" "/p:OlsProbePinsPath=$($manifest.ProbePinsPath)" /warnaserror /nologo
if ($LASTEXITCODE) { throw "Signed build failed ($LASTEXITCODE)." }
$signed = Read-EmbeddedPins (Join-Path $out 'OLS.AddIn.dll')
if ($signed.Pins -cne $embedded.Pins) { throw 'Signed DLL pins differ from stage.' }
[IO.Directory]::CreateDirectory($destination) | Out-Null
foreach ($file in $manifest.WorkerFiles) {
    Copy-Item -LiteralPath (Join-Path $manifest.WorkerDirectory $file.Name) -Destination $destination
}
Confirm-Worker $destination
foreach ($path in (Join-Path $out 'OLS.AddIn.dll.manifest'),$deployment) {
    & $mage -Verify $path
    if ($LASTEXITCODE) { throw "mage verification failed ($LASTEXITCODE)." }
}
$inclusionId=Confirm-OlsInclusion $deployment $cert
$payloadFiles = @(Get-ChildItem -LiteralPath $out -Recurse -File | Where-Object Extension -in '.dll','.manifest','.vsto','.exe','.json' |
    Sort-Object FullName | ForEach-Object {
        [pscustomobject]@{ Name=$_.FullName.Substring($out.Length+1); Sha256=(Get-FileHash -LiteralPath $_.FullName).Hash }
    })
$registeredManifest = ([uri]::new($deployment)).AbsoluteUri + '|vstolocal'
$lock = Enter-OlsLocalDeploymentLock
try {
    $before = Get-OlsRegistrationViews -FirstInstall
    Assert-OlsRegistration $before Before
    if ($before.Local.Manifest -cne $priorManifest -or $before.Local.Behavior -ne $priorRegistration.Local.Behavior -or
        (Get-Process OUTLOOK -ErrorAction SilentlyContinue)) {
        throw 'Outlook or its registration changed during staging. The active version was not switched.'
    }
    $snapshot = Get-OlsRegistrationSnapshot
    $previous = Join-Path $out 'registration-before.json'
    $snapshot | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $previous -Encoding UTF8
    $receipt = Join-Path $stage ('deployment-' + $signed.Mvid + '.json')
    Invoke-OlsRegistrationSwitch {
        $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($olsKey)
        try {
            $key.SetValue('FriendlyName','OLS 本機搜尋',[Microsoft.Win32.RegistryValueKind]::String)
            $key.SetValue('Description','Outlook Local Search',[Microsoft.Win32.RegistryValueKind]::String)
            $key.SetValue('LoadBehavior',3,[Microsoft.Win32.RegistryValueKind]::DWord)
            $key.SetValue('Manifest',$registeredManifest,[Microsoft.Win32.RegistryValueKind]::String)
        }
        finally { $key.Dispose() }
    } {
        Assert-OlsRegistration (Get-OlsRegistrationViews) Installed $deployment
        # Outlook must see the same registration in the host registry view.
        $script:OlsUseStandaloneRegistryReader = $false
        try { Assert-OlsRegistration (Get-OlsRegistrationViews) Installed $deployment }
        finally { $script:OlsUseStandaloneRegistryReader = $true }
        [pscustomobject]@{ManifestPath=$deployment; RegistryManifest=$registeredManifest; ModuleVersionId=$signed.Mvid;
            CertThumbprint=$cert.Thumbprint; StageManifest=$StageManifest; IndependentVerification=$true; InclusionId=$inclusionId;
            IndependentRegistryReader='WindowsPowerShell64';
            PayloadFiles=$payloadFiles; PreviousDeploymentReceipt=$previousDeployment; PreviousRegistration=$previous} |
            ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $receipt -Encoding UTF8
    } {
        $currentKey = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($olsKey,$false)
        try { $currentManifest = if ($currentKey) { $currentKey.GetValue('Manifest') } }
        finally { if ($currentKey) { $currentKey.Dispose() } }
        if ($currentManifest -cne $registeredManifest -and $currentManifest -cne $priorManifest) {
            throw 'Registration ownership changed during the switch. Restore only after verifying registration-before.json.'
        }
        Restore-OlsRegistrationSnapshot $snapshot
        $rolledBack = Get-OlsRegistrationViews -FirstInstall
        Assert-OlsRegistration $rolledBack Before
        if ($rolledBack.Local.Manifest -cne $priorManifest -or $rolledBack.Local.Behavior -ne $priorRegistration.Local.Behavior) {
            throw 'Previous registration failed independent read-back. Restore from registration-before.json.'
        }
    }
}
finally { $lock.ReleaseMutex(); $lock.Dispose() }
Write-Output "Verified deployment receipt: $receipt"
