#Requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$InstallerPath,
    [string[]]$PrivatePathMarker = @($env:OLS_PRIVATE_PATH_MARKER)
)

$ErrorActionPreference = 'Stop'
$pathAudit = Join-Path $PSScriptRoot 'InstallerPathAudit.ps1'
# Bind the helper to this receipt-pinned script before loading it.
if ((Get-FileHash -LiteralPath $pathAudit -Algorithm SHA256).Hash -cne '956F136037ED54E61D167DBD29F0EB391F87142F921D67B3C1E99470F08FFD41') {
    throw 'Installer path audit helper does not match the reviewed source.'
}
. $pathAudit
$installer = Get-Item -LiteralPath $InstallerPath
$stage = $installer.DirectoryName
$receipt = Get-Content -LiteralPath (Join-Path $stage 'build-receipt.json') -Raw | ConvertFrom-Json
$hash = (Get-FileHash -LiteralPath $installer.FullName).Hash
if ($hash -cne $receipt.InstallerSha256 -or
    (Get-Content -Raw -LiteralPath ($installer.FullName + '.sha256')).Trim() -cne "$hash  $($installer.Name)") {
    throw 'Candidate does not match the signed build receipt.'
}
$release = $receipt.Channel -ceq 'Release'
if ($release -and $receipt.WixVersion -cne '5.0.2') { throw 'Unexpected public WiX version.' }
$wix = Join-Path (Split-Path $PSScriptRoot) $(if ($release) {
    '.build\installer-tools\wix\wix.exe'
} else { '.build\installer-tools\wix\wix.exe' })
$mage = Join-Path ${env:ProgramFiles(x86)} 'Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\mage.exe'
$extract = Join-Path $stage ('audit-' + [guid]::NewGuid().ToString('N'))
$container = Join-Path $extract 'chain'
$bootstrapper = Join-Path $extract 'bootstrapper'
New-Item -ItemType Directory -Path $extract | Out-Null

function Invoke-AuditCommand([string]$file, [string[]]$arguments) {
    & $file @arguments | Out-Host
    if ($LASTEXITCODE) { throw "$([IO.Path]::GetFileName($file)) failed ($LASTEXITCODE)." }
}

# Self-signed Pilot certificates can have an untrusted root during offline signature checks.
# Return codes other than untrusted root or success do not pass.
if (-not ('OlsPilotAudit' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class OlsPilotAudit
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct FileInfo {
        internal uint Size; internal string Path; internal IntPtr Handle; internal IntPtr Subject;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct TrustData {
        internal uint Size; internal IntPtr Callback, Client;
        internal uint UiChoice, RevocationChecks, UnionChoice;
        internal IntPtr File;
        internal uint StateAction;
        internal IntPtr State, Url;
        internal uint Flags, UiContext;
        internal IntPtr Settings;
    }
    [DllImport("wintrust.dll", ExactSpelling = true)]
    static extern uint WinVerifyTrust(IntPtr window, ref Guid policy, ref TrustData data);
    public static uint Verify(string path)
    {
        var policy = new Guid("00AAC56B-CD44-11d0-8CC2-00C04FC295EE");
        var file = new FileInfo { Size = (uint)Marshal.SizeOf<FileInfo>(), Path = path };
        IntPtr allocated = Marshal.AllocHGlobal(Marshal.SizeOf<FileInfo>());
        try {
            Marshal.StructureToPtr(file, allocated, false);
            var data = new TrustData {
                Size = (uint)Marshal.SizeOf<TrustData>(), UiChoice = 2, UnionChoice = 1,
                File = allocated, StateAction = 1, Flags = 0x1000
            };
            uint code = WinVerifyTrust(new IntPtr(-1), ref policy, ref data);
            data.StateAction = 2;
            WinVerifyTrust(new IntPtr(-1), ref policy, ref data);
            return code;
        } finally {
            Marshal.DestroyStructure<FileInfo>(allocated);
            Marshal.FreeHGlobal(allocated);
        }
    }
}
'@
}

function Confirm-PilotSignature([string]$file) {
    $signed = Get-AuthenticodeSignature -LiteralPath $file
    $code = [OlsPilotAudit]::Verify($file)
    if ($signed.SignerCertificate.Thumbprint -ne $receipt.CertificateThumbprint -or
        ($code -ne 0 -and ($release -or $code -ne [uint32]2148204809)) -or
        ($release -and ($signed.Status -ne 'Valid' -or !$signed.TimeStamperCertificate))) {
        throw "Installer signature rejected ($code) for $([IO.Path]::GetFileName($file))."
    }
}

Confirm-PilotSignature $installer.FullName
$detached = Join-Path $extract 'engine.exe'
Invoke-AuditCommand $wix @('burn','detach',$installer.FullName,'-engine',$detached)
# WiX 5.0.2 detaches the original engine bytes with the outer PE signing fields still
# in place. Burn stores the inner values in its .wixburn section for cache extraction.
$engineBytes = [IO.File]::ReadAllBytes($detached)
$pe = [BitConverter]::ToInt32($engineBytes,60)
$optional = $pe + 24
$size = [BitConverter]::ToUInt16($engineBytes,$pe + 20)
$sections = [BitConverter]::ToUInt16($engineBytes,$pe + 6)
$burnSection = 0
for ($i=0; $i -lt $sections; $i++) {
    $section = $optional + $size + 40 * $i
    if ([Text.Encoding]::ASCII.GetString($engineBytes,$section,8) -eq '.wixburn') {
        $burnSection = [BitConverter]::ToInt32($engineBytes,$section + 20)
        break
    }
}
if (!$burnSection) { throw 'Missing .wixburn signing metadata.' }
$innerOffset = [BitConverter]::ToUInt32($engineBytes,$burnSection + 32)
$innerLength = [BitConverter]::ToUInt32($engineBytes,$burnSection + 36)
if (!$innerLength -or ([long]$innerOffset + $innerLength) -ne $engineBytes.Length) {
    throw 'Inner Burn signature does not match the detached engine length.'
}
[Array]::Copy($engineBytes,$burnSection + 28,$engineBytes,$optional + 64,4)
[Array]::Copy($engineBytes,$burnSection + 32,$engineBytes,$optional + $size - 96,8)
[Array]::Clear($engineBytes,$burnSection + 28,12)
[IO.File]::WriteAllBytes($detached,$engineBytes)
Confirm-PilotSignature $detached
Invoke-AuditCommand $wix @('burn','extract',$installer.FullName,'-o',$container,'-oba',$bootstrapper,
    '-intermediateFolder',$extract)
$files = @(Get-ChildItem -LiteralPath $container -File -Recurse)

$names = @('OLS-x64.msi')
if (!$release) { $names += @($receipt.MicrosoftRedistributables.PSObject.Properties.Name) }
if (@(Compare-Object $names $files.Name).Count) { throw 'Burn contains an unexpected package inventory.' }
$ba = @(Get-ChildItem -LiteralPath $bootstrapper -Recurse -File -Filter 'OlsBootstrapper.exe')
if ($ba.Count -ne 1) { throw 'Expected one native bootstrapper.' }
Confirm-PilotSignature $ba[0].FullName
$commonControlsVersion = $null
if ([version]$receipt.Version -ge [version]'1.0.1') {
    $mt = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits\10\bin\10.0.22000.0\x64\mt.exe'
    $controlManifest = Join-Path $extract 'bootstrapper.win32.manifest'
    Invoke-AuditCommand $mt @('-nologo',"-inputresource:$($ba[0].FullName);#1","-out:$controlManifest")
    $controlXml = [xml](Get-Content -LiteralPath $controlManifest -Raw)
    $commonControls = $controlXml.SelectSingleNode(
        '//*[local-name()="assemblyIdentity" and @name="Microsoft.Windows.Common-Controls"]')
    $commonControlsVersion = $commonControls.version
    if ($commonControlsVersion -cne '6.0.0.0') {
        throw 'The signed native bootstrapper is missing embedded Common Controls v6.'
    }
}
$bundleManifest = [xml](Get-Content -LiteralPath (Join-Path $bootstrapper 'manifest.xml') -Raw)
$bundleRegistration = $bundleManifest.SelectSingleNode('/*/*[local-name()="Registration"]')
$bundleUpgrade = $bundleManifest.SelectSingleNode('/*/*[local-name()="RelatedBundle" and @Action="Upgrade"]')
if ($bundleRegistration.Version -cne $receipt.Version -or $bundleRegistration.PerMachine -ne 'no' -or
    $bundleUpgrade.Id -ne '{7090141E-5B18-479A-85AE-42EA77FD8B43}') {
    throw 'Bundle version, scope or upgrade family differs from the Pilot receipt.'
}
$externalAudit = $null
if ($release) {
    $externalAudit = & (Join-Path $PSScriptRoot 'Test-OlsExternalPrerequisiteManifest.ps1') `
        -ManifestPath (Join-Path $bootstrapper 'manifest.xml') -AttachedContainer $container
    if ($receipt.PrerequisiteMode -cne 'External' -or $receipt.PrerequisiteCatalogSha256 -cne $externalAudit.CatalogSha256) {
        throw 'External prerequisite catalog differs from the build receipt.'
    }
}
foreach ($entry in $receipt.MicrosoftRedistributables.PSObject.Properties) {
    if ($release) { break }
    $file = $files | Where-Object Name -EQ $entry.Name
    if ((Get-FileHash -LiteralPath $file.FullName).Hash -cne $entry.Value -or
        (Get-AuthenticodeSignature -LiteralPath $file.FullName).Status -ne 'Valid') {
        throw "Embedded vendor redistributable failed validation ($($entry.Name))."
    }
}
$msi = ($files | Where-Object Name -EQ 'OLS-x64.msi').FullName
Confirm-PilotSignature $msi
$msiSha256 = (Get-FileHash -LiteralPath $msi).Hash
if ($msiSha256 -cne (Get-FileHash -LiteralPath (Join-Path $stage 'OLS-x64.msi')).Hash) {
    throw 'The standalone MSI differs from the MSI inside the signed EXE.'
}
$msiExport = Join-Path $extract 'msi-export'
$msiXml = Join-Path $extract 'msi.wxs'
Invoke-AuditCommand $wix @('msi','decompile',$msi,'-out',$msiXml,'-x',$msiExport,'-intermediateFolder',$extract)
$xml = [xml](Get-Content -LiteralPath $msiXml -Raw)
$package = $xml.SelectSingleNode('/*/*[local-name()="Package"]')
if ($package.Version -cne $receipt.Version -or $package.Scope -ne 'perUser' -or
    $package.UpgradeCode -ne '{49CD2721-716E-4BBB-99C2-F473EF73D3ED}') {
    throw 'MSI version, scope or upgrade family differs from the Pilot receipt.'
}
$embeddedMsiFiles = @($xml.SelectNodes('//*[local-name()="File"]'))
if ($embeddedMsiFiles.Count -ne 21) { throw 'Expected 21 installed MSI files.' }
$msiFileNames = @($embeddedMsiFiles | ForEach-Object {
    if ($_.GetAttribute('Name')) { $_.GetAttribute('Name').Split('|')[-1] }
    else { [IO.Path]::GetFileName($_.GetAttribute('Source')) }
})
if (@(Compare-Object $msiFileNames @($receipt.Files | ForEach-Object { [IO.Path]::GetFileName($_.Path) })).Count) {
    throw 'MSI file table differs from the allowlist.'
}

$sealed = Join-Path $extract 'payload'
New-Item -ItemType Directory -Path (Join-Path $sealed 'Worker') -Force | Out-Null
foreach ($entry in $embeddedMsiFiles) {
    $name = $entry.GetAttribute('Name').Split('|')[-1]
    $dir = $entry.SelectSingleNode('ancestor::*[local-name()="Directory"][1]').GetAttribute('Id')
    $relative = if ($dir -eq 'WorkerFolder') { "Worker/$name" }
        elseif ($dir -eq 'INSTALLFOLDER') { $name }
        else { throw "Unexpected MSI target directory: $dir." }
    $expected = @($receipt.Files | Where-Object Path -CEQ $relative)
    $member = @(Get-ChildItem -LiteralPath $msiExport -File -Recurse -Filter $entry.GetAttribute('Id'))
    if ($expected.Count -ne 1 -or $member.Count -ne 1 -or
        (Get-FileHash -LiteralPath $member[0].FullName).Hash -cne $expected[0].Sha256) {
        throw "Missing or changed MSI payload $relative."
    }
    Copy-Item -LiteralPath $member[0].FullName -Destination (Join-Path $sealed $relative)
}
$actions = @(Get-ChildItem -LiteralPath $msiExport -Recurse -File -Filter 'OlsActions')
if ($actions.Count -ne 1) { throw 'Missing native MSI verification action.' }
$auditAction = Join-Path $extract 'OlsActions.dll'
Copy-Item -LiteralPath $actions[0].FullName -Destination $auditAction
Confirm-PilotSignature $auditAction
$exported = @(Get-ChildItem -LiteralPath $sealed -Recurse -File)
$app = ($exported | Where-Object Name -EQ 'OLS.AddIn.dll' | Select-Object -First 1).FullName
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($app))
$packageMvid = $assembly.ManifestModule.ModuleVersionId.ToString('N')
if ([version]$receipt.Version -ge [version]'1.0.3') {
    $installedManifest = Get-Content -LiteralPath (Join-Path $sealed 'version-manifest.json') -Raw | ConvertFrom-Json
    if ($receipt.PackageMvid -cne $packageMvid -or $installedManifest.PackageMvid -cne $packageMvid -or
        $installedManifest.Version -cne $receipt.Version -or $installedManifest.BaselineMvid -cne $receipt.BaselineMvid -or
        $receipt.BaselineManifestSha256 -cnotmatch '^[A-F0-9]{64}$') {
        throw 'The sealed MSI payload does not match the signed package build identity.'
    }
}
$stream = $assembly.GetManifestResourceStream('OLS.Worker.Hashes')
if (!$stream) { throw 'Missing embedded Worker hash inventory.' }
$reader = [IO.StreamReader]::new($stream)
try { $workerPins = $reader.ReadToEnd().Trim() -split '\r?\n' } finally { $reader.Dispose() }
$expectedPins = @($receipt.Files | Where-Object Path -like 'Worker/*' | ForEach-Object {
    "$($_.Sha256) $([IO.Path]::GetFileName($_.Path))"
})
if ($expectedPins.Count -ne 11 -or @(Compare-Object $workerPins $expectedPins -CaseSensitive).Count) {
    throw 'Worker hash list does not match the sealed MSI payload.'
}
$workerStream = [IO.File]::OpenRead((Join-Path $sealed 'Worker/OLS.Worker.dll'))
$peReader = [System.Reflection.PortableExecutable.PEReader]::new($workerStream)
try {
    $metadata = [System.Reflection.Metadata.PEReaderExtensions]::GetMetadataReader($peReader)
    $nativePin = @(foreach ($handle in $metadata.GetAssemblyDefinition().GetCustomAttributes()) {
        $attribute = $metadata.GetCustomAttribute($handle)
        if ($attribute.Constructor.Kind -ne 'MemberReference') { continue }
        $member = $metadata.GetMemberReference([System.Reflection.Metadata.MemberReferenceHandle]::op_Explicit($attribute.Constructor))
        if ($member.Parent.Kind -ne 'TypeReference') { continue }
        $type = $metadata.GetTypeReference([System.Reflection.Metadata.TypeReferenceHandle]::op_Explicit($member.Parent))
        if ($metadata.GetString($type.Name) -ne 'AssemblyMetadataAttribute') { continue }
        $blob = $metadata.GetBlobReader($attribute.Value)
        if ($blob.ReadUInt16() -eq 1 -and $blob.ReadSerializedString() -eq 'OlsNativeSha256') {
            $blob.ReadSerializedString()
        }
    })
} finally { $peReader.Dispose(); $workerStream.Dispose() }
if ($nativePin.Count -ne 1 -or
    $nativePin[0] -cne ($receipt.Files | Where-Object Path -EQ 'Worker/ols_sqlcipher_x64.dll').Sha256) {
    throw 'Embedded native SQLCipher hash is inconsistent.'
}
foreach ($file in $exported) {
    if ($file.Name -match '^(OLS\..*\.dll|OLS\.Worker\.exe|ols_sqlcipher_x64\.dll|OlsActions\.dll)$') {
        Confirm-PilotSignature $file.FullName
    }
    if ($file.Name -match '\.(manifest|vsto)$') {
        Invoke-AuditCommand $mage @('-Verify',$file.FullName)
        $manifest = [xml](Get-Content -LiteralPath $file.FullName -Raw)
        if ($manifest.SelectNodes('//*[local-name()="deploymentProvider" or local-name()="subscription"]').Count -or
            @($manifest.SelectNodes('//@codebase') | Where-Object Value -match '^[/\\]|:|\.\.').Count) {
            throw 'Manifest contains a remote, absolute or parent dependency.'
        }
    }
    $bytes = [IO.File]::ReadAllBytes($file.FullName)
    foreach ($decoded in @([Text.Encoding]::Latin1.GetString($bytes), [Text.Encoding]::Unicode.GetString($bytes))) {
        if (Test-OlsInstallerDevelopmentPath $file.Name $decoded $PrivatePathMarker) {
            throw "Development path found inside $($file.Name)."
        }
        foreach ($symbol in [regex]::Matches($decoded,'(?i)[A-Z]:\\[^\x00\r\n]{0,240}\.pdb')) {
            # Preserve vendor-supplied PDB references. No PDB files are installed.
            $officeSymbol = $file.Name -match '^Microsoft\.Office\.Tools\.(Common|Outlook)\.v4\.0\.Utilities\.dll$' -and
                $symbol.Value -match '^f:\\dd\\trinity\\appnet\\fx\\office\\nopia\\utilities\\'
            $appHostSymbol = $file.Name -eq 'OLS.Worker.exe' -and
                $symbol.Value -eq 'D:\a\_work\1\s\src\runtime\artifacts\obj\win-x64.Release\corehost\apphost\standalone\apphost.pdb'
            if (!$officeSymbol -and !$appHostSymbol) {
                throw "Absolute debug symbol path found inside $($file.Name)."
            }
        }
    }
}
[pscustomobject]@{
    Passed=$true; InstallerSha256=$hash; Version=$receipt.Version; Channel=$receipt.Channel
    InstalledFiles=21; WorkerFiles=11; VendorRedistributables=($files.Count - 1)
    ExternalPrerequisiteAudit=$externalAudit
    EmbeddedCommonControlsVersion=$commonControlsVersion; PackageMvid=$packageMvid; ReleaseSigningVerified=$release
    MsiSha256=$msiSha256; AuditDirectory=$extract; ExtractedWorkerSha256=($receipt.Files | Where-Object Path -CEQ 'Worker/OLS.Worker.dll').Sha256
} | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $stage 'artifact-audit.json') -Encoding utf8
Write-Output (Join-Path $stage 'artifact-audit.json')
