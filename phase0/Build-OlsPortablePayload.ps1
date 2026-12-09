#Requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$StageDirectory,
    [Parameter(Mandatory)][string]$OutputDirectory,
    [Parameter(Mandatory)][ValidatePattern('^[a-f0-9]{40}$')][string]$SourceCommit,
    [ValidatePattern('^[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,5}$')][string]$Version = '1.0.3'
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
. (Join-Path $root 'scripts\OlsPortablePackage.ps1')
. (Join-Path $root 'scripts\OlsPortableSigning.ps1')
$stage = (Resolve-Path -LiteralPath $StageDirectory).Path
$probe = Get-Content -LiteralPath (Join-Path $stage 'probe-manifest.json') -Raw | ConvertFrom-Json
if ($probe.AddInModuleVersionId -cnotmatch '^[a-f0-9]{32}$') { throw 'payload_manifest_invalid' }
$actualCommit = & git -C $root rev-parse HEAD
if ($LASTEXITCODE -ne 0 -or $actualCommit -cne $SourceCommit) { throw 'source_commit_mismatch' }
$sourceChanges = @(& git -C $root status --porcelain --untracked-files=all)
if ($LASTEXITCODE -ne 0 -or $sourceChanges.Count) { throw 'source_tree_not_clean' }
. (Join-Path $PSScriptRoot 'Get-OlsSourcePins.ps1')
if (Compare-Object (Get-OlsPilotSourcePins $root) @($probe.PilotSourceFiles) -Property Name,Sha256) {
    throw 'probe_source_mismatch'
}
$target = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $target) { throw 'output_already_exists' }
function Get-BuildInput([string]$Path,[long]$MaxBytes = 16MB) {
    # Frozen build inputs may be backed by a cloud placeholder in a local source tree.
    $item = Get-Item -LiteralPath $Path -Force
    if ($item.PSIsContainer -or $item.LinkType -or $item.Length -le 0 -or $item.Length -gt $MaxBytes) {
        throw 'build_input_invalid'
    }
    return $item
}

function Copy-BuildInput([string]$Source,[string]$Destination) {
    $input = [IO.File]::OpenRead((Get-BuildInput $Source).FullName)
    try {
        $file = [IO.File]::Open($Destination,[IO.FileMode]::CreateNew)
        try { $input.CopyTo($file) } finally { $file.Dispose() }
    } finally { $input.Dispose() }
}

$payload = Join-Path $target 'payload'
[void][IO.Directory]::CreateDirectory((Join-Path $payload 'Worker'))
foreach ($name in $OlsLibraries) {
    Copy-BuildInput (Join-Path $stage $name) (Join-Path $payload $name)
}
foreach ($name in $OlsWorkerNames) {
    $from = (Get-BuildInput (Join-Path $stage "Worker/$name")).FullName
    $pin = @($probe.WorkerFiles | Where-Object Name -CEQ $name)
    if ($pin.Count -ne 1 -or (Get-OlsSha256 $from) -cne $pin[0].Sha256) { throw 'worker_pin_mismatch' }
    Copy-BuildInput $from (Join-Path $payload "Worker/$name")
}
foreach ($vendor in $OlsLibraries | Where-Object { $_.StartsWith('Microsoft.') }) {
    $file = Join-Path $payload $vendor
    $identity = [Reflection.AssemblyName]::GetAssemblyName($file)
    $sig = Get-AuthenticodeSignature -LiteralPath $file
    if ($identity.Name -cne [IO.Path]::GetFileNameWithoutExtension($vendor) -or
        $identity.Version -ne [version]'10.0.0.0' -or
        [BitConverter]::ToString($identity.GetPublicKeyToken()).Replace('-','') -cne 'B03F5F7F11D50A3A' -or
        (Get-OlsSha256 $file) -cne @{
            'Microsoft.Office.Tools.Common.v4.0.Utilities.dll'='8CB09317C326E9B0F83C337EAE7CCDEAAD3E45E5DA3603E1EBC90C5A06AD1702'
            'Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll'='018F5FE2880C5419CDA8D2AF19CD0AA3C5375EC20378B854FDCE63932EF1D997'
        }[$vendor]) { throw 'vsto_vendor_identity_mismatch' }
    if ($sig.Status -in 'HashMismatch','NotTrusted') { throw 'vsto_vendor_signature_invalid' }
}
foreach ($name in 'OLS.AddIn.dll.manifest','OLS.AddIn.vsto') {
    Copy-BuildInput (Join-Path $PSScriptRoot "portable-templates/$name") (Join-Path $payload $name)
}
$pair = Get-OlsUnsignedManifests $payload $Version
$app = Join-Path $payload 'OLS.AddIn.dll.manifest'
Save-OlsManifest $pair.App $app
Update-OlsDeploymentDependency $pair $app
Save-OlsManifest $pair.Deployment (Join-Path $payload 'OLS.AddIn.vsto')

$sqlRoot = Join-Path $root '.build/sqlcipher'
$sqlLicense = if (Test-Path -LiteralPath (Join-Path $sqlRoot 'sqlcipher-src-v4.20.0/LICENSE.txt')) {
    'sqlcipher-src-v4.20.0/LICENSE.txt'
} else { 'sqlcipher-src-v4.20.0/LICENSE.md' }
$licenses = @(
    @('SQLCipher 4.20.0', (Join-Path $sqlRoot $sqlLicense)),
    @('SQLite', (Join-Path $sqlRoot 'sqlcipher-src-v4.20.0/SQLITE_LICENSE.md')),
    @('OpenSSL 3.5.9', (Join-Path $sqlRoot 'openssl-3.5.9/LICENSE.txt')),
    @('Unicode 17.0', (Join-Path $root 'src/OLS.Core/SearchData/Unicode-LICENSE.txt')),
    @('Microsoft.Data.Sqlite.Core 10.0.15', (Join-Path $root 'third-party/Microsoft.Data.Sqlite.Core-10.0.15-MIT.txt')),
    @('SQLitePCLRaw core and dynamic_cdecl provider 2.1.13', (Join-Path $root 'third-party/SQLitePCLRaw-2.1.13-Apache-2.0.txt'))
)
$notices = foreach ($entry in $licenses) {
    $entry[0]
    [IO.File]::ReadAllText((Get-BuildInput $entry[1] 128KB).FullName)
    ''
}
$notices += 'Microsoft VSTO Utilities are provided unmodified under the Microsoft Visual Studio redistribution terms.'
$notices += 'https://learn.microsoft.com/en-us/visualstudio/releases/2022/redistribution'
$notices += 'SQLitePCLRaw core and dynamic_cdecl provider, Copyright Eric Sink and SourceGear, LLC.'
$notices | Set-Content -LiteralPath (Join-Path $payload 'THIRD_PARTY_NOTICES.txt') -Encoding utf8
[ordered]@{
    Schema=1; Version=$Version; SourceCommit=$SourceCommit; PackageMvid=$probe.AddInModuleVersionId
    Files=@($OlsPayloadContents | ForEach-Object {
        [ordered]@{Path=$_;Sha256=(Get-OlsSha256 (Join-Path $payload $_))}
    })
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $payload 'version-manifest.json') -Encoding utf8

Add-Type -AssemblyName System.IO.Compression
$asset = Join-Path $target "OLS-x64-$Version-portable-payload.zip"
$destination = [IO.File]::Open($asset,[IO.FileMode]::CreateNew)
try {
    $zip = [IO.Compression.ZipArchive]::new($destination,[IO.Compression.ZipArchiveMode]::Create,$true)
    try {
        foreach ($name in $OlsPayloadInventory) {
            $entry = $zip.CreateEntry($name,[IO.Compression.CompressionLevel]::Optimal)
            $entry.LastWriteTime = [DateTimeOffset]'2020-01-01T00:00:00Z'
            $bytes = $entry.Open()
            try {
                $source = [IO.File]::OpenRead((Join-Path $payload $name))
                try { $source.CopyTo($bytes) } finally { $source.Dispose() }
            } finally { $bytes.Dispose() }
        }
    } finally { $zip.Dispose() }
} finally { $destination.Dispose() }
$hash = Get-OlsSha256 $asset
$verified = Expand-OlsVerifiedPackage $asset $hash (Join-Path $target 'verified')
if ($verified.PackageMvid -cne $probe.AddInModuleVersionId) { throw 'payload_mvid_mismatch' }
"$hash  $([IO.Path]::GetFileName($asset))" | Set-Content -LiteralPath "$asset.sha256" -Encoding ascii
[pscustomobject]@{Path=$asset;Sha256=$hash;Files=21;PackageMvid=$probe.AddInModuleVersionId;SourceCommit=$SourceCommit}
