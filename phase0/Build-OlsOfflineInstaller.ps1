#Requires -Version 7.2
[CmdletBinding(DefaultParameterSetName='Package')]
param(
    [Parameter(Mandatory)][string]$BaselineManifest,
    [string]$PilotCandidateBaseline,
    [Parameter(Mandatory,ParameterSetName='Package')][ValidatePattern('^[a-fA-F0-9]{40}$')][string]$CertificateThumbprint,
    [Parameter(Mandatory,ParameterSetName='Validate')][switch]$ValidateBaselineOnly,
    [ValidateSet('Pilot','Release')][string]$Channel = 'Pilot',
    [uri]$TimestampUrl,
    [string]$PilotCertificateSubject = $env:OLS_PILOT_CERTIFICATE_SUBJECT,
    [ValidatePattern('^(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,4})$')][string]$Version = '1.0.3'
)

$ErrorActionPreference = 'Stop'
$installerVersion = [version]$Version
if ($installerVersion.Major -gt 255 -or $installerVersion.Minor -gt 255 -or $installerVersion.Build -gt 65535) {
    throw 'The installer version exceeds the Windows Installer version bounds.'
}
$root = Split-Path $PSScriptRoot
$build = Join-Path $root '.build'
$release = $Channel -eq 'Release'
$wixRelease = '5.0.2'
$tools = Join-Path $build 'installer-tools'
$cache = Join-Path $build 'installer-cache'
$stage = Join-Path $build ("installer\$($Channel.ToLowerInvariant())-$Version-" + [DateTime]::UtcNow.ToString('yyyyMMddTHHmmssfffffffZ'))
$payload = Join-Path $stage 'Payload'
$worker = Join-Path $payload 'Worker'
$workerBuild = Join-Path $stage 'WorkerBuild'

function Invoke-Checked([string]$File, [string[]]$Arguments) {
    & $File @Arguments | Out-Host
    if ($LASTEXITCODE) { throw "$([IO.Path]::GetFileName($File)) exited with $LASTEXITCODE." }
}

function Confirm-Hash([string]$Path, [string]$ExpectedHash) {
    if ((Get-FileHash -LiteralPath $Path).Hash -cne $ExpectedHash) {
        throw "SHA-256 mismatch for $([IO.Path]::GetFileName($Path))."
    }
}

$BaselineManifest = (Resolve-Path -LiteralPath $BaselineManifest).Path
$frozen = Get-Content -LiteralPath $BaselineManifest -Raw | ConvertFrom-Json
$baseline = Split-Path $BaselineManifest
$baselineId = $frozen.Baseline
$baselineMvid = $frozen.ModuleVersionId
$nativeRevision = $frozen.NativeSourceRevision
$baselineName = $baselineMvid
if ($nativeRevision) {
    if ($nativeRevision -cnotmatch '^[A-F0-9]{64}$') { throw 'Invalid native source revision.' }
    $baselineName += '-native-' + $nativeRevision.Substring(0,16)
}
if ($baselineId -cnotmatch '^[0-9]{8}T[0-9]{13}Z$' -or $baselineMvid -cnotmatch '^[a-f0-9]{32}$' -or
    (Split-Path $BaselineManifest -Leaf) -cne 'baseline-manifest.json' -or
    $baseline -ne (Join-Path $build "pilot-baselines\$baselineName")) {
    throw 'Expected a frozen versioned local baseline manifest.'
}
$frozenNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($pin in $frozen.Files) {
    if ($pin.Name -cnotmatch '^(Source|Template|Worker|Receipts)\\[A-Za-z0-9_.\-\\]+$' -or
        $pin.Name -match '(^|\\)\.{1,2}(\\|$)' -or $pin.Sha256 -cnotmatch '^[A-F0-9]{64}$' -or
        !$frozenNames.Add($pin.Name)) { throw 'Invalid frozen baseline inventory.' }
    Confirm-Hash (Join-Path $baseline $pin.Name) $pin.Sha256
}
. (Join-Path $PSScriptRoot 'Get-OlsSourcePins.ps1')
$frozenSource = Join-Path $baseline 'Source'
$expectedSource = @($frozen.Files | Where-Object { $_.Name -clike 'Source\*' } | ForEach-Object {
    [pscustomobject]@{ Name=$_.Name.Substring('Source\'.Length); Sha256=$_.Sha256 }
})
if (@(Compare-Object $expectedSource @(Get-OlsPilotSourcePins $frozenSource) -Property Name,Sha256).Count) {
    throw 'Unexpected source files in the frozen baseline.'
}
if ($nativeRevision) {
    if (!$frozenNames.Contains('Receipts\installer-checks.json') -or
        (Get-OlsPilotSourceRevision $expectedSource) -cne $nativeRevision) { throw 'Native revision proof differs.' }
    $checks = Get-Content -LiteralPath (Join-Path $baseline 'Receipts\installer-checks.json') -Raw -Encoding utf8 | ConvertFrom-Json
    Assert-OlsInstallerChecks $checks $expectedSource
}
foreach ($name in 'Template\OLS.AddIn.dll','Template\OLS.AddIn.dll.manifest','Template\OLS.AddIn.vsto',
    'Receipts\deployment.json','Receipts\worker-checks.json','Receipts\local-acceptance.json') {
    if (!$frozenNames.Contains($name)) { throw "Baseline inventory is missing $name." }
}
$live = Get-Content -LiteralPath (Join-Path $baseline 'Receipts\local-acceptance.json') -Raw | ConvertFrom-Json
$deployment = Get-Content -LiteralPath (Join-Path $baseline 'Receipts\deployment.json') -Raw | ConvertFrom-Json
$testedWorker = Get-Content -LiteralPath (Join-Path $baseline 'Receipts\worker-checks.json') -Raw | ConvertFrom-Json
if ($live.ModuleVersionId -cne $baselineMvid -or $live.AddInConnected -isnot [bool] -or !$live.AddInConnected -or
    $live.Shutdown.Passed -isnot [bool] -or !$live.Shutdown.Passed -or $deployment.ModuleVersionId -cne $baselineMvid -or
    $deployment.IndependentVerification -isnot [bool] -or !$deployment.IndependentVerification -or
    $testedWorker.Passed -isnot [bool] -or !$testedWorker.Passed -or $testedWorker.WorkerAssemblySha256 -cne $frozen.WorkerSha256 -or
    @($frozen.Files | Where-Object { $_.Name -clike 'Worker\*' }).Count -ne 11 -or !$frozenNames.Contains('Worker\OLS.Worker.dll')) {
    throw 'The signed baseline receipts are inconsistent.'
}
Confirm-Hash (Join-Path $baseline 'Worker\OLS.Worker.dll') $frozen.WorkerSha256
$templateDeployment = Join-Path $baseline 'Template\OLS.AddIn.vsto'
$templateApplication = Join-Path $baseline 'Template\OLS.AddIn.dll.manifest'
$baselineAddIn = Join-Path $baseline 'Template\OLS.AddIn.dll'
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($baselineAddIn))
if ($assembly.ManifestModule.ModuleVersionId.ToString('N') -cne $baselineMvid) {
    throw 'The frozen VSTO template differs from the accepted baseline.'
}
$nativeInput = Join-Path $baseline 'Worker\ols_sqlcipher_x64.dll'
$parentHash = (Get-FileHash -LiteralPath $BaselineManifest).Hash
$sourceRevision = Get-OlsPilotSourceRevision $expectedSource
if ($PilotCandidateBaseline) {
    # Preserve the original deployment/acceptance evidence for the VSTO template.
    # A package-only Pilot has separate source and synthetic evidence, never a live receipt.
    if ($release -or $Version -cne '1.0.3') {throw 'This handoff baseline is for the 1.0.3 Pilot candidate only.'}
    $candidateFile = (Resolve-Path -LiteralPath $PilotCandidateBaseline).Path
    $candidate = Get-Content -Raw -LiteralPath $candidateFile | ConvertFrom-Json
    $cd = Split-Path $candidateFile
    if ($candidate.Kind -cne 'WorkerHandoffPilotCandidate' -or $candidate.Baseline -cnotmatch '^[0-9]{8}T[0-9]{13}Z$' -or
        $candidateFile -ne (Join-Path $build "pilot-baselines\candidate-$($candidate.Baseline)\baseline-manifest.json") -or
        $candidate.ParentManifestSha256 -cne $parentHash -or $candidate.TemplateMvid -cne $baselineMvid -or
        $candidate.DeploymentTested -isnot [bool] -or $candidate.DeploymentTested) {throw 'Unexpected candidate baseline or template parent.'}
    $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($pin in $candidate.Files) {
        if ($pin.Name -cnotmatch '^(Source|Checks|Inputs|Template|Worker|Reference|Receipts)\\[A-Za-z0-9_.\\-]+$' -or
            $pin.Name -match '(^|\\)\.{1,2}(\\|$)' -or !$names.Add($pin.Name)) {throw 'Invalid candidate input name.'}
        Confirm-Hash (Join-Path $cd $pin.Name) $pin.Sha256
    }
    $frozenSource = Join-Path $cd 'Source'
    $newSources = @(Get-OlsPilotSourcePins $frozenSource)
    $changed = @(Compare-Object $expectedSource $newSources -Property Name,Sha256)
    $newInventory = @($candidate.Files | Where-Object Name -clike 'Source\*' |
        ForEach-Object {[pscustomobject]@{Name=$_.Name.Substring(7);Sha256=$_.Sha256}})
    if (@(Compare-Object $newSources $newInventory -Property Name,Sha256).Count -or
        $changed.Count -ne 2 -or @($changed | Where-Object Name -cne 'src\OLS.Worker\Program.cs').Count -or
        (Get-OlsPilotSourceRevision $newSources) -cne $candidate.SourceRevision) {throw 'Unexpected full candidate source revision.'}
    $proof = Get-Content -Raw -LiteralPath (Join-Path $cd 'Receipts\handoff-verification.json') | ConvertFrom-Json
    if ($proof.Passed -isnot [bool] -or !$proof.Passed -or $proof.WorkerDllSha256 -cne $candidate.WorkerSha256 -or
        $proof.StartupBudgetMs -ne 1800 -or $proof.ShutdownLimitMs -ne 1500 -or $proof.SearchConnectMs -ne 4000) {throw 'Invalid handoff evidence.'}
    $codePin = @($proof.SourceFiles | Where-Object Path -ceq 'src/OLS.Worker/Program.cs')
    if ($codePin.Count -ne 1) {throw 'Missing tested source identity.'}
    Confirm-Hash (Join-Path $frozenSource 'src\OLS.Worker\Program.cs') $codePin[0].Sha256
    foreach ($v in '10.0.9','10.0.15') {
        foreach ($mode in 'original','runtime') {
            $record = Get-Content -Raw -LiteralPath (Join-Path $cd "Receipts\$mode-$v.json") | ConvertFrom-Json
            if ($record.Runtime -cne $v -or $record.WorkerSha256 -cne $candidate.WorkerSha256 -or $record.ExitCode -ne 0 -or $record.Restarts -ne 10) {throw 'Invalid dual-runtime receipt.'}
        }
    }
    $refs = @($candidate.Files | Where-Object Name -clike 'Worker\*')
    if (@(Compare-Object @($frozen.Files | Where-Object Name -clike 'Worker\*' | ForEach-Object Name) $refs.Name -CaseSensitive).Count) {throw 'Worker file set differs.'}
    Confirm-Hash (Join-Path $cd 'Worker\OLS.Worker.dll') $candidate.WorkerSha256
    $refAddIn = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Join-Path $cd 'Reference\OLS.AddIn.dll')))
    $reader = [IO.StreamReader]::new($refAddIn.GetManifestResourceStream('OLS.Worker.Hashes'))
    try {$lines = $reader.ReadToEnd().TrimEnd() -split '\r?\n'} finally {$reader.Dispose()}
    if ($refAddIn.ManifestModule.ModuleVersionId.ToString('N') -cne $candidate.ModuleVersionId -or
        @(Compare-Object $lines @($refs | ForEach-Object {"$($_.Sha256) $(Split-Path $_.Name -Leaf)"}) -CaseSensitive).Count) {throw 'Reference AddIn identity or Worker pins differ.'}
    foreach ($pin in $frozen.Files | Where-Object Name -clike 'Template\*') {Confirm-Hash (Join-Path $cd $pin.Name) $pin.Sha256}
    $templateDeployment = Join-Path $cd 'Template\OLS.AddIn.vsto'
    $templateApplication = Join-Path $cd 'Template\OLS.AddIn.dll.manifest'
    $baselineAddIn = Join-Path $cd 'Template\OLS.AddIn.dll'
    $nativeInput = Join-Path $cd 'Inputs\ols_sqlcipher_x64.dll'
    $expectedSource = $newSources
    $baselineId = $candidate.Baseline
    $baselineMvid = $candidate.ModuleVersionId
    $sourceRevision = $candidate.SourceRevision
    $nativeRevision = $null
    $BaselineManifest = $candidateFile
}
if ($ValidateBaselineOnly) { Write-Output "Verified frozen Pilot baseline $baselineMvid."; return }

$prerequisiteCatalog = Join-Path $PSScriptRoot 'public-prerequisites.json'
$prerequisiteMode = if ($release) { 'External' } else { 'Embedded' }

$redists = [ordered]@{}
$catalog = Get-Content -LiteralPath $prerequisiteCatalog -Raw | ConvertFrom-Json -AsHashtable
foreach ($pin in $catalog.Values) { $redists[$pin.name] = $pin.sha256 }
foreach ($name in $redists.Keys) {
    $file = Join-Path $cache $name
    Confirm-Hash $file $redists[$name]
    $signature = Get-AuthenticodeSignature -LiteralPath $file
    if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch '(^|, )O=Microsoft Corporation,') {
        throw "Microsoft signature verification failed for $name."
    }
}
$wixPins = [ordered]@{
    'wixtoolset.sdk' = 'E0F1F6003BABB38772E5791B0F41705DD324C74DCED9DA5F6E67D20A411867D8'
    'wixtoolset.bal.wixext' = '22422B50A925477E33C2B5F78D2965A9A09C6622D17BA5AA5365B20EC662B7C8'
    'wixtoolset.netfx.wixext' = 'A9D9E115E791CB9CFE867B5842C39EBE11536593505953E3FB94A916DEF1648C'
    'wixtoolset.bootstrapperapplicationapi' = '6E0D3C68A68DCEDDE4A3A68DE896F124A7B19C4A823FAC49856E2EE77CB16256'
    'wixtoolset.dutil' = 'AA4F0668044318820E6C31FFEF9F4141830C9FD8EBBE038281329423916547FE'
}
$wixToolHash = 'F30EF0C74E2A986126539C5780BE93AC24E8136EAF723B1937B26272703AE173'
if ($release) {
    if (!$TimestampUrl -or !$TimestampUrl.IsAbsoluteUri -or $TimestampUrl.Scheme -ne 'https' -or $TimestampUrl.UserInfo) {
        throw 'Release requires an approved HTTPS timestamp service.'
    }
}
foreach ($name in $wixPins.Keys) {
    Confirm-Hash (Join-Path $tools "$name.$wixRelease.nupkg") $wixPins[$name]
}
if (!$release -and [string]::IsNullOrWhiteSpace($PilotCertificateSubject)) {
    throw 'Supply the exact Pilot certificate subject via -PilotCertificateSubject or OLS_PILOT_CERTIFICATE_SUBJECT.'
}
$cert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$CertificateThumbprint"
if (!$cert.HasPrivateKey -or $cert.NotAfter -le (Get-Date) -or
    ($release -and $cert.Subject -eq $cert.Issuer) -or (!$release -and $cert.Subject -cne $PilotCertificateSubject)) {
    throw 'A current code-signing key for the selected channel is required.'
}
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vstoVs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.Sharepoint.Tools -property installationPath
$nativeVs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (!$vstoVs -or !$nativeVs) { throw 'Visual Studio VSTO and x64 C++ build tools are required.' }
$msbuild = Join-Path $vstoVs 'MSBuild\Current\Bin\MSBuild.exe'
$sdk = Join-Path $build 'sdk-10.0.404\dotnet.exe'
$wix = Join-Path $tools 'wix\wix.exe'
$wixPackage = Get-ChildItem -LiteralPath (Join-Path $tools "wix\.store\wix\$wixRelease") -Recurse -File -Filter "wix.$wixRelease.nupkg" | Select-Object -First 1
Confirm-Hash $wixPackage.FullName $wixToolHash
$bal = Join-Path $tools "wixtoolset.bal.wixext\wixext$($wixRelease[0])\WixToolset.BootstrapperApplications.wixext.dll"
$sign = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits\10\bin\10.0.22000.0\x64\signtool.exe'
$mage = Join-Path ${env:ProgramFiles(x86)} 'Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\mage.exe'
$wixVersion = & $wix --version
if ($LASTEXITCODE -or ($wixVersion -ne $wixRelease -and $wixVersion -notlike "$wixRelease+*")) { throw "WiX $wixRelease is required." }

function Sign-OlsFile([string]$path) {
    $arguments = @('sign','/fd','SHA256','/sha1',$CertificateThumbprint)
    if ($release) { $arguments += @('/tr',$TimestampUrl.AbsoluteUri,'/td','SHA256') }
    Invoke-Checked $sign ($arguments + $path)
    $signature = Get-AuthenticodeSignature -LiteralPath $path
    if ($signature.SignerCertificate.Thumbprint -ne $CertificateThumbprint -or
        $signature.Status -in 'HashMismatch','NotSigned','NotSupportedFileFormat' -or
        ($release -and ($signature.Status -ne 'Valid' -or !$signature.TimeStamperCertificate))) {
        throw "Installer signature verification failed for $([IO.Path]::GetFileName($path))."
    }
}

Invoke-Checked $mage @('-Verify',$templateApplication)
Invoke-Checked $mage @('-Verify',$templateDeployment)

New-Item -ItemType Directory -Path $worker,$workerBuild -Force | Out-Null
Write-Host "Staging OLS $Channel at $stage"
$buildSource = Join-Path $stage 'Source'
foreach ($pin in $expectedSource) {
    $target = Join-Path $buildSource $pin.Name
    [void][IO.Directory]::CreateDirectory((Split-Path $target))
    Copy-Item -LiteralPath (Join-Path $frozenSource $pin.Name) -Destination $target
    Confirm-Hash $target $pin.Sha256
}
$source = Join-Path $buildSource 'src\OLS.Installer'
$native = Join-Path $stage 'ols_sqlcipher_x64.dll'
if (!$frozenNames.Contains('Worker\ols_sqlcipher_x64.dll')) { throw 'The baseline has no native SQLCipher file.' }
Copy-Item -LiteralPath $nativeInput -Destination $native
Confirm-Hash $native '1100CE065015A1CCBD53FE2B7FD24DE4041F5D8CA1A7C400D011C1483E513031'
Sign-OlsFile $native
$nativeHash = (Get-FileHash -LiteralPath $native).Hash
$env:DOTNET_CLI_HOME = $tools
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:NUGET_PACKAGES = Join-Path $build 'nuget-packages'
$project = Join-Path $buildSource 'src\OLS.Worker\OLS.Worker.csproj'
$workerOptions = @("-p:ArtifactsPath=$workerBuild","-p:OlsNativeSqlCipherPath=$native",
    "-p:OlsNativeSqlCipherSha256=$nativeHash",'-p:NuGetAudit=false',
    '-p:DebugType=None','-p:DebugSymbols=false',"-p:Version=$Version","-p:PathMap=$buildSource=/_/OLS")
Invoke-Checked $sdk (@('restore',$project,'--locked-mode','--source',$env:NUGET_PACKAGES) + $workerOptions)
Invoke-Checked $sdk (@('build',$project,'-c','Release','--no-restore','-warnaserror') + $workerOptions)

$workerNames = @('Microsoft.Data.Sqlite.dll','ols_sqlcipher_x64.dll','OLS.Core.dll','OLS.Protocol.dll',
    'OLS.Storage.dll','OLS.Worker.deps.json','OLS.Worker.dll','OLS.Worker.exe','OLS.Worker.runtimeconfig.json',
    'SQLitePCLRaw.core.dll','SQLitePCLRaw.provider.dynamic_cdecl.dll')
$workerOutput = Join-Path $workerBuild 'bin\OLS.Worker\release'
$actualNames = @(Get-ChildItem -LiteralPath $workerOutput -File | ForEach-Object Name)
if (@(Compare-Object $workerNames $actualNames).Count) { throw 'Unexpected Worker build inventory.' }
$workerPins = foreach ($name in $workerNames) {
    $file = Join-Path $worker $name
    Copy-Item -LiteralPath (Join-Path $workerOutput $name) -Destination $file
    if ($name -like 'OLS.*.dll' -or $name -eq 'OLS.Worker.exe') { Sign-OlsFile $file }
    [pscustomobject]@{Path="Worker/$name"; Sha256=(Get-FileHash -LiteralPath $file).Hash}
}
Confirm-Hash (Join-Path $worker 'ols_sqlcipher_x64.dll') $nativeHash
$pins = Join-Path $stage 'worker-pins.txt'
[IO.File]::WriteAllLines($pins,@($workerPins | ForEach-Object { "$($_.Sha256) $([IO.Path]::GetFileName($_.Path))" }))
$addinObj = Join-Path $stage 'AddInObj'
Invoke-Checked $msbuild @((Join-Path $buildSource 'src\OLS.AddIn\OLS.AddIn.csproj'),'/t:CompileLocalProbe',
    '/p:Configuration=Release',"/p:IntermediateOutputPath=$addinObj/", "/p:OlsProbePinsPath=$pins",
    "/p:OlsLibraryDirectory=$workerBuild\bin",'/p:DebugType=None','/p:DebugSymbols=false',
    "/p:PathMap=$buildSource=/_/OLS",'/warnaserror','/nologo','/v:minimal')
$managed = @('OLS.AddIn.dll','OLS.Core.dll','OLS.Protocol.dll','OLS.Storage.dll',
    'Microsoft.Office.Tools.Common.v4.0.Utilities.dll','Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll')
foreach ($name in $managed) {
    $file = Join-Path $payload $name
    $from = if ($name -eq 'OLS.AddIn.dll') { Join-Path $addinObj $name }
        elseif ($name -like 'OLS.*') { Join-Path $worker $name }
        else { Join-Path $addinObj "probe-dependencies\$name" }
    Copy-Item -LiteralPath $from -Destination $file
    if ($name -eq 'OLS.AddIn.dll') { Sign-OlsFile $file }
}

function Reset-Manifest([string]$template) {
    $xml = [Xml.XmlDocument]::new()
    $xml.PreserveWhitespace = $true
    $xml.Load($template)
    foreach ($node in @($xml.SelectNodes('/*/*[local-name()="Signature" or local-name()="publisherIdentity"]'))) {
        $null = $node.ParentNode.RemoveChild($node)
    }
    # A fresh signature supplies the new publisher and public key token.
    $identity = $xml.SelectSingleNode('/*/*[local-name()="assemblyIdentity"]')
    $identity.SetAttribute('publicKeyToken','0000000000000000')
    $identity.SetAttribute('version',"$Version.0")
    return ,$xml
}

function Set-ManifestHash($entry, [string]$file) {
    $digest = $entry.SelectSingleNode('.//*[local-name()="DigestValue"]')
    $method = $entry.SelectSingleNode('.//*[local-name()="DigestMethod"]')
    $transform = $entry.SelectSingleNode('.//*[local-name()="Transform"]')
    if (!$digest -or $method.GetAttribute('Algorithm') -ne 'http://www.w3.org/2000/09/xmldsig#sha256' -or
        $transform.GetAttribute('Algorithm') -ne 'urn:schemas-microsoft-com:HashTransforms.Identity') {
        throw 'Unsupported ClickOnce dependency hash transform.'
    }
    $digest.InnerText = [Convert]::ToBase64String([Convert]::FromHexString((Get-FileHash -LiteralPath $file).Hash))
    $entry.SetAttribute('size', [string](Get-Item -LiteralPath $file).Length)
}
$app = Reset-Manifest $templateApplication
$installDependencies = @($app.SelectNodes('//*[@codebase][*[local-name()="hash"]]'))
if (@(Compare-Object $managed @($installDependencies | ForEach-Object codebase)).Count) {
    throw 'VSTO application dependency inventory differs from the approved payload.'
}
foreach ($entry in $installDependencies) {
    $dependency = Join-Path $payload $entry.codebase
    $identity = $entry.SelectSingleNode('*[local-name()="assemblyIdentity"]')
    if (!$identity) { throw 'Missing VSTO application dependency identity.' }
    $identity.SetAttribute('version',[Reflection.AssemblyName]::GetAssemblyName($dependency).Version.ToString())
    Set-ManifestHash $entry $dependency
}
$appPath = Join-Path $payload 'OLS.AddIn.dll.manifest'
$app.Save($appPath)
$manifestTimestamp = if ($release) { @('-TimestampUri',$TimestampUrl.AbsoluteUri) } else { @() }
Invoke-Checked $mage (@('-Sign',$appPath,'-CertHash',$CertificateThumbprint,'-Algorithm','sha256RSA') + $manifestTimestamp)
$deploy = Reset-Manifest $templateDeployment
foreach ($node in @($deploy.SelectNodes('//*[local-name()="subscription" or local-name()="deploymentProvider"]'))) {
    $null = $node.ParentNode.RemoveChild($node)
}
$entry = $deploy.SelectSingleNode('//*[@codebase="OLS.AddIn.dll.manifest"]')
$identity = ([xml](Get-Content -Raw -LiteralPath $appPath)).SelectSingleNode('/*/*[local-name()="assemblyIdentity"]')
$dependentIdentity = $entry.SelectSingleNode('*[local-name()="assemblyIdentity"]')
foreach ($attribute in 'version','publicKeyToken') {
    $dependentIdentity.SetAttribute($attribute,$identity.GetAttribute($attribute))
}
Set-ManifestHash $entry $appPath
$vstoPath = Join-Path $payload 'OLS.AddIn.vsto'
$deploy.Save($vstoPath)
Invoke-Checked $mage (@('-Sign',$vstoPath,'-CertHash',$CertificateThumbprint,'-Algorithm','sha256RSA') + $manifestTimestamp)
Invoke-Checked $mage @('-Verify',$appPath)
Invoke-Checked $mage @('-Verify',$vstoPath)

$licenses = [ordered]@{
    'SQLCipher 4.20.0' = '.build\sqlcipher\sqlcipher-src-v4.20.0\LICENSE'
    'SQLite' = '.build\sqlcipher\sqlcipher-src-v4.20.0\SQLITE_LICENSE.md'
    'OpenSSL 3.5.9' = '.build\sqlcipher\openssl-3.5.9\LICENSE.txt'
    'Unicode 17.0' = 'src\OLS.Core\SearchData\Unicode-LICENSE.txt'
    'Microsoft.Data.Sqlite 10.0.15' = 'third-party\Microsoft.Data.Sqlite.Core-10.0.15-MIT.txt'
    'SQLitePCLRaw 2.1.13' = 'third-party\SQLitePCLRaw-2.1.13-Apache-2.0.txt'
    'WiX Toolset 5.0.2' = 'third-party\WiX-5.0.2-MS-RL.txt'
}
$notices = foreach ($name in $licenses.Keys) {
    $license = $licenses[$name]
    $path = Join-Path $(if ($license -clike 'src\*') { $buildSource } else { $root }) $license
    if ($name -eq 'SQLCipher 4.20.0') {
        $path += '.txt'
        if (!(Test-Path -LiteralPath $path)) { $path = [IO.Path]::ChangeExtension($path,'md') }
    }
    $name
    Get-Content -Raw -LiteralPath $path
    ''
}
$notices += 'SQLitePCLRaw core and dynamic_cdecl provider, Copyright Eric Sink and SourceGear, LLC.'
$notices += 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll and Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll are Microsoft VSTO redistributables.'
$notices += 'Microsoft Visual Studio redistribution terms and exact file list: https://learn.microsoft.com/en-us/visualstudio/releases/2022/redistribution'
$notices += "WiX original Build source, including the Burn engine, dutil and balutil: https://github.com/wixtoolset/wix/tree/v$wixRelease"
$notices += "WiX source and license: https://github.com/wixtoolset/wix/tree/v$wixRelease"
$notices | Set-Content -LiteralPath (Join-Path $payload 'THIRD_PARTY_NOTICES.txt') -Encoding utf8
$rootNames = $managed + @('OLS.AddIn.dll.manifest','OLS.AddIn.vsto','THIRD_PARTY_NOTICES.txt')
$inventory = @(foreach ($name in $rootNames) {
    [pscustomobject]@{Path=$name; Sha256=(Get-FileHash -LiteralPath (Join-Path $payload $name)).Hash}
}) + $workerPins
$packageMvid = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes(
    (Join-Path $payload 'OLS.AddIn.dll'))).ManifestModule.ModuleVersionId.ToString('N')
[pscustomobject]@{
    Version=$Version; Channel=$Channel; Baseline=$baselineId; BaselineMvid=$baselineMvid; PackageMvid=$packageMvid; Files=$inventory
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $payload 'version-manifest.json') -Encoding utf8
$inventory += [pscustomobject]@{
    Path='version-manifest.json'; Sha256=(Get-FileHash -LiteralPath (Join-Path $payload 'version-manifest.json')).Hash
}

$header = @(
    '#pragma once'
    ('constexpr auto AcceptedDevelopmentManifest = L"{0}";' -f (Get-FileHash -LiteralPath $templateDeployment).Hash)
    ('constexpr auto AcceptedDevelopmentAddIn = L"{0}";' -f (Get-FileHash -LiteralPath $baselineAddIn).Hash)
    'struct PayloadHash { const wchar_t* file; const wchar_t* digest; };'
    'constexpr PayloadHash PayloadHashes[] = {'
    $inventory | ForEach-Object { '    {{L"{0}", L"{1}"}},' -f $_.Path,$_.Sha256 }
    '};'
)
$header | Set-Content -LiteralPath (Join-Path $stage 'PayloadHashes.h') -Encoding ascii
('#define OLS_PILOT_VERSION L"{0}"' -f $Version) |
    Set-Content -LiteralPath (Join-Path $stage 'InstallerVersion.h') -Encoding ascii

$api = Join-Path $tools 'wixtoolset.bootstrapperapplicationapi\build\native'
$dutil = Join-Path $tools 'wixtoolset.dutil\build\native'
$compiler = Join-Path $nativeVs 'VC\Auxiliary\Build\vcvars64.bat'
if ($release) {
    Add-Content -LiteralPath (Join-Path $stage "InstallerVersion.h") -Value "#define OLS_EXTERNAL_PREREQUISITES 1" -Encoding ascii
}
& (Join-Path $PSScriptRoot "Write-OlsPrerequisiteInputs.ps1") -OutputDirectory $stage -VerifyMicrosoftCache $cache
# Keep path quoting in the command file. Build intermediates remain in the staging directory.
$compile = Join-Path $stage 'compile-native.cmd'
@(
    '@echo off'
    ('call "{0}" >nul' -f $compiler)
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl /nologo /std:c++17 /MT /EHsc /W3 /WX /utf-8 /O2 /LD /DUNICODE /D_UNICODE /I"{0}" "{1}" /link /OUT:OlsActions.dll advapi32.lib shell32.lib shlwapi.lib ole32.lib wintrust.lib crypt32.lib msi.lib bcrypt.lib version.lib' -f $stage,(Join-Path $source 'Actions.cpp'))
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl /nologo /std:c++17 /MT /EHsc /W3 /WX /utf-8 /O2 /DUNICODE /D_UNICODE /I"{0}" /I"{1}" /I"{2}" "{3}" /link /OUT:OlsBootstrapper.exe /SUBSYSTEM:WINDOWS /MANIFEST:EMBED "{4}" "{5}" advapi32.lib shell32.lib shlwapi.lib ole32.lib oleaut32.lib user32.lib gdi32.lib comctl32.lib wintrust.lib crypt32.lib msi.lib bcrypt.lib version.lib' -f $stage,(Join-Path $api 'include'),(Join-Path $dutil 'include'),(Join-Path $source 'Bootstrapper.cpp'),(Join-Path $api 'v14\x64\balutil.lib'),(Join-Path $dutil 'v14\x64\dutil.lib'))
    'exit /b %errorlevel%'
) | Set-Content -LiteralPath $compile -Encoding oem
Push-Location $stage
try { Invoke-Checked $env:ComSpec @('/d','/c','compile-native.cmd') } finally { Pop-Location }
Sign-OlsFile (Join-Path $stage 'OlsActions.dll')
Sign-OlsFile (Join-Path $stage 'OlsBootstrapper.exe')

$wxs = Join-Path $stage 'Payload.wxs'
$components = for ($i = 0; $i -lt $inventory.Count; $i++) {
    $file = $inventory[$i].Path
    $directory = if ($file.StartsWith('Worker/')) { 'WorkerFolder' } else { 'INSTALLFOLDER' }
    $id = ($file -replace '[^A-Za-z0-9_.]','_')
    $guid = [Guid]::new([Convert]::FromHexString((Get-FileHash -InputStream (
        [IO.MemoryStream]::new([Text.Encoding]::UTF8.GetBytes("OLS/Pilot/$file")))).Hash.Substring(0,32)))
    '<Component Id="C_{0}" Directory="{1}" Guid="{2}" Bitness="always64"><File Source="$(var.Stage)\Payload\{3}"/><RegistryValue Root="HKCU" Key="Software\OutlookLocalSearch\Setup\Components" Name="{0}" Value="1" Type="integer" KeyPath="yes"/></Component>' -f $id,$directory,$guid,$file.Replace('/','\')
}
@('<Wix xmlns="http://wixtoolset.org/schemas/v4/wxs"><Fragment><ComponentGroup Id="OlsPayload">',
    $components, '</ComponentGroup></Fragment></Wix>') | Set-Content -LiteralPath $wxs -Encoding utf8
$msi = Join-Path $stage 'OLS-x64.msi'
[string[]]$wixBuildArguments = @('build')
Invoke-Checked $wix ($wixBuildArguments + @('-arch','x64','-d',"Stage=$stage",'-d',"Version=$Version",'-intermediateFolder',$stage,
    '-d',"ExternalPrerequisites=$(if ($release) { 'yes' } else { 'no' })",
    '-o',$msi,(Join-Path $source 'Package.wxs'),$wxs))
Sign-OlsFile $msi
$unsigned = Join-Path $stage 'unsigned-bundle.exe'
Invoke-Checked $wix ($wixBuildArguments + @('-arch','x64','-ext',$bal,'-d',"Stage=$stage",'-d',"Cache=$cache",'-d',"Version=$Version",
    '-d',"ExternalPrerequisites=$(if ($release) { 'yes' } else { 'no' })",
    '-d',('Icon='+(Join-Path $buildSource 'src\OLS.AddIn\UI\OLS.ico')),'-intermediateFolder',$stage,
    '-o',$unsigned,(Join-Path $source 'Bundle.wxs')))
$engine = Join-Path $stage 'burn-engine.exe'
Invoke-Checked $wix @('burn','detach',$unsigned,'-engine',$engine)
Sign-OlsFile $engine
$channelSuffix = if ($release) { '' } else { '-pilot' }
$exe = Join-Path $stage "OL-NPS-Setup-x64-$Version$channelSuffix.exe"
Invoke-Checked $wix @('burn','reattach',$unsigned,'-engine',$engine,'-o',$exe)
Sign-OlsFile $exe
$sha256 = (Get-FileHash -LiteralPath $exe).Hash
"$sha256  $([IO.Path]::GetFileName($exe))" | Set-Content -LiteralPath "$exe.sha256" -Encoding ascii
[pscustomobject]@{
    Version=$Version; Channel=$Channel; Baseline=$baselineId; BaselineMvid=$baselineMvid; PackageMvid=$packageMvid;
    BaselineManifestSha256=(Get-FileHash -LiteralPath $BaselineManifest).Hash;
    PackageOnlyCandidate=[bool]$PilotCandidateBaseline; SourceRevision=$sourceRevision; TemplateBaselineSha256=$parentHash;
    NativeSourceRevision=$nativeRevision;
    PackagingScriptSha256=(Get-FileHash -LiteralPath $PSCommandPath).Hash;
    CertificateThumbprint=$CertificateThumbprint; InstallerSha256=$sha256;
    MicrosoftRedistributables=$redists; WixVersion=$wixRelease; PrerequisiteMode=$prerequisiteMode
    PrerequisiteCatalogSha256=(Get-FileHash -LiteralPath $prerequisiteCatalog).Hash; WixPackages=$wixPins; Files=$inventory
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $stage 'build-receipt.json') -Encoding utf8
Write-Output $exe
