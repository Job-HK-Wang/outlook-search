#Requires -Version 5.1
# The installer and the packager use the same allowlist and package validation.
$OlsLibraries = @(
    'OLS.AddIn.dll','OLS.Core.dll','OLS.Protocol.dll','OLS.Storage.dll',
    'Microsoft.Office.Tools.Common.v4.0.Utilities.dll','Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll'
)
$OlsWorkerNames = @(
    'Microsoft.Data.Sqlite.dll','ols_sqlcipher_x64.dll','OLS.Core.dll','OLS.Protocol.dll',
    'OLS.Storage.dll','OLS.Worker.deps.json','OLS.Worker.dll','OLS.Worker.exe',
    'OLS.Worker.runtimeconfig.json','SQLitePCLRaw.core.dll','SQLitePCLRaw.provider.dynamic_cdecl.dll'
)
$OlsPayloadContents = $OlsLibraries + @('OLS.AddIn.dll.manifest','OLS.AddIn.vsto','THIRD_PARTY_NOTICES.txt') +
    @($OlsWorkerNames | ForEach-Object { "Worker/$_" })
$OlsPayloadInventory = $OlsPayloadContents + 'version-manifest.json'
$OlsMaxZip = 32MB
$OlsMaxPayload = 64MB
$OlsRepository = 'Job-HK-Wang/outlook-search'
$OlsAddInProof = @{}

function Get-OlsSha256([string]$Path) {
    (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash
}

function Assert-OlsRegularFile([string]$Path) {
    $item = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
    if ($item.PSIsContainer -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw 'unsafe_file'
    }
    return $item
}

function Get-OlsReleaseFailure([int]$Status, $Headers, [string]$Details) {
    if ($null -eq $Headers) { $Headers = @{} }
    if ($Status -eq 429 -or ($Status -eq 403 -and (
        $Headers['X-RateLimit-Remaining'] -eq '0' -or $Headers['Retry-After'] -or
        $Details -match '(?i)rate limit'))) { return 'github_rate_limited' }
    if ($Status -eq 404) { return 'github_release_not_found' }
    if ($Status -eq 403) { return 'github_access_denied' }
    return 'github_download_failed'
}

function Save-OlsGithubAsset([uri]$Uri,[string]$OutputFile,[long]$ExpectedLength) {
    for ($redirects = 0; $redirects -le 4; $redirects++) {
        if ($Uri.Scheme -cne 'https' -or $Uri.UserInfo -or !$Uri.IsDefaultPort -or
            $Uri.Host -cnotin 'github.com','release-assets.githubusercontent.com','objects.githubusercontent.com') {
            throw 'github_asset_invalid'
        }
        # Windows PowerShell does not reliably expose redirects through Invoke-WebRequest.
        $request = [Net.WebRequest]::CreateHttp($Uri)
        $request.AllowAutoRedirect = $false
        $request.UserAgent = 'OLS-LocalInstaller/1.0'
        $request.Timeout = 30000
        $request.ReadWriteTimeout = 15000
        try { $response = $request.GetResponse() }
        catch {
            $cause = $_.Exception.GetBaseException()
            if ($cause -isnot [Net.WebException] -or !$cause.Response) { throw 'github_download_failed' }
            $response = $cause.Response
            try { throw (Get-OlsReleaseFailure ([int]$response.StatusCode) $response.Headers '') }
            finally { $response.Dispose() }
        }
        try {
            $status = [int]$response.StatusCode
            if ($status -in 301,302,303,307,308 -and $response.Headers['Location']) {
                $Uri = [uri]::new($Uri,[string]$response.Headers['Location'])
                continue
            }
            if ($status -ne 200 -or ($response.ContentLength -ne -1 -and $response.ContentLength -ne $ExpectedLength)) {
                throw 'github_asset_invalid'
            }
            $from = $response.GetResponseStream()
            try {
                $out = [IO.File]::Open($OutputFile,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
                try {
                    $remaining = $ExpectedLength
                    $buffer = New-Object byte[] 65536
                    while ($remaining -gt 0) {
                        $count = $from.Read($buffer,0,[int][Math]::Min($remaining,$buffer.Length))
                        if ($count -eq 0) { throw 'github_asset_invalid' }
                        $out.Write($buffer,0,$count)
                        $remaining -= $count
                    }
                    if ($from.ReadByte() -ne -1) { throw 'github_asset_invalid' }
                } finally { $out.Dispose() }
            } finally { $from.Dispose() }
            return
        } finally { $response.Dispose() }
    }
    throw 'github_download_failed'
}
function Get-OlsReleasePackage([string]$Tag,[string]$Directory) {
    $tagMatch = [regex]::Match($Tag,'^v([0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,5})-portable\.[1-9][0-9]{0,5}$')
    if (!$tagMatch.Success) {
        throw 'release_tag_invalid'
    }
    $version = $tagMatch.Groups[1].Value
    $name = "OLS-x64-$version-portable-payload.zip"
    $previousTls = [Net.ServicePointManager]::SecurityProtocol
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        try {
            $request = @{
                Uri="https://api.github.com/repos/$OlsRepository/releases/tags/$Tag"
                UseBasicParsing=$true; Headers=@{'User-Agent'='OLS-LocalInstaller/1.0';Accept='application/vnd.github+json'}
                MaximumRedirection=0; TimeoutSec=30; ErrorAction='Stop'
            }
            $response = Invoke-WebRequest @request
        } catch {
            $failure = $_.Exception.Response
            if (!$failure) { throw 'github_download_failed' }
            try { throw (Get-OlsReleaseFailure ([int]$failure.StatusCode) $failure.Headers $_.ErrorDetails.Message) }
            finally { $failure.Dispose() }
        }
        $release = $response.Content | ConvertFrom-Json
        if ($release.tag_name -cne $Tag -or $release.draft -ne $false -or $release.prerelease -ne $true) {
            throw 'github_asset_invalid'
        }
        $verified = @{}
        foreach ($expected in $name, "$name.sha256") {
            $asset = @($release.assets | Where-Object name -CEQ $expected)
            $limit = if ($expected.EndsWith('.sha256')) { 512 } else { $OlsMaxZip }
            if ($asset.Count -ne 1 -or $asset[0].state -cne 'uploaded' -or $asset[0].size -le 0 -or
                $asset[0].size -gt $limit -or $asset[0].digest -cnotmatch '^sha256:([a-f0-9]{64})$' -or
                $asset[0].browser_download_url -cne "https://github.com/$OlsRepository/releases/download/$Tag/$expected") {
                throw 'github_asset_invalid'
            }
            $digest = $asset[0].digest.Substring(7)
            $file = Join-Path $Directory $expected
            Save-OlsGithubAsset $asset[0].browser_download_url $file $asset[0].size
            if ((Assert-OlsRegularFile $file).Length -ne $asset[0].size -or (Get-OlsSha256 $file) -ine $digest) {
                throw 'zip_hash_mismatch'
            }
            $verified[$expected] = $digest
        }
        $line = [IO.File]::ReadAllText((Join-Path $Directory "$name.sha256")).TrimEnd("`r","`n")
        if ($line -cnotmatch ('^([A-Fa-f0-9]{64})  ' + [regex]::Escape($name) + '$') -or
            $line.Substring(0,64) -ine $verified[$name]) { throw 'zip_hash_mismatch' }
        [pscustomobject]@{Path=(Join-Path $Directory $name);Sha256=$verified[$name];Version=$version}
    }
    finally { [Net.ServicePointManager]::SecurityProtocol = $previousTls }
}

function Assert-OlsPackageInventory([string]$Directory) {
    $metadata = Assert-OlsRegularFile (Join-Path $Directory 'version-manifest.json')
    if ($metadata.Length -gt 8192) { throw 'payload_manifest_invalid' }
    $manifest = [IO.File]::ReadAllText($metadata.FullName) | ConvertFrom-Json
    if ($manifest.Schema -ne 1 -or $manifest.PackageMvid -cnotmatch '^[0-9a-f]{32}$' -or
        $manifest.SourceCommit -cnotmatch '^[0-9a-f]{40}$' -or
        $manifest.Version -cnotmatch '^[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,5}$' -or
        @($manifest.Files).Count -ne $OlsPayloadContents.Count) { throw 'payload_manifest_invalid' }
    foreach ($name in $OlsPayloadContents) {
        $entry = @($manifest.Files | Where-Object Path -CEQ $name)
        if ($entry.Count -ne 1 -or $entry[0].Sha256 -cnotmatch '^[A-F0-9]{64}$' -or
            (Get-OlsSha256 (Assert-OlsRegularFile (Join-Path $Directory $name)).FullName) -cne $entry[0].Sha256) {
            throw 'payload_hash_mismatch'
        }
    }
    $assemblyFile = Join-Path $Directory 'OLS.AddIn.dll'
    $assemblySha = Get-OlsSha256 $assemblyFile
    if (!$OlsAddInProof.ContainsKey($assemblySha)) {
        # Reflection-only loading on .NET Framework can load a given assembly identity once.
        # Cache the immutable proof by its file hash while rechecking the Worker files every time.
        $bytes = [IO.File]::ReadAllBytes($assemblyFile)
        $assembly = try {
            if ($PSVersionTable.PSEdition -eq 'Desktop') { [Reflection.Assembly]::ReflectionOnlyLoad($bytes) }
            else { [Reflection.Assembly]::Load($bytes) }
        } catch { throw 'payload_assembly_invalid' }
        if ($assembly.GetName().Name -cne 'OLS.AddIn') { throw 'payload_mvid_mismatch' }
        $resource = $assembly.GetManifestResourceStream('OLS.Worker.Hashes')
        if (!$resource -or $resource.Length -gt 4096) { throw 'worker_pin_mismatch' }
        $reader = [IO.StreamReader]::new($resource)
        try {
            $OlsAddInProof[$assemblySha] = @{
                Mvid=$assembly.ManifestModule.ModuleVersionId.ToString('N')
                Pins=@($reader.ReadToEnd().TrimEnd() -split '\r?\n')
            }
        } finally { $reader.Dispose() }
    }
    $proof = $OlsAddInProof[$assemblySha]
    if ($proof.Mvid -cne $manifest.PackageMvid) { throw 'payload_mvid_mismatch' }
    $pins = $proof.Pins
    $expected = @($OlsWorkerNames | ForEach-Object {
        $hash = (Get-OlsSha256 (Join-Path $Directory "Worker/$_"))
        "$hash $_"
    })
    if ($pins.Count -ne $expected.Count -or @(Compare-Object $expected $pins -CaseSensitive).Count) {
        throw 'worker_pin_mismatch'
    }
    return $manifest
}

function Expand-OlsVerifiedPackage([string]$Zip,[string]$ExpectedSha256,[string]$Destination) {
    if ($ExpectedSha256 -notmatch '^[0-9A-Fa-f]{64}$') { throw 'zip_hash_required' }
    $item = Assert-OlsRegularFile $Zip
    if ($item.Length -le 0 -or $item.Length -gt $OlsMaxZip) { throw 'zip_size_invalid' }
    Add-Type -AssemblyName System.IO.Compression
    $source = [IO.File]::Open($item.FullName,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)
    try {
        $sha = [Security.Cryptography.SHA256]::Create()
        try { $actual = [BitConverter]::ToString($sha.ComputeHash($source)).Replace('-','') }
        finally { $sha.Dispose() }
        if ($actual -ine $ExpectedSha256) { throw 'zip_hash_mismatch' }
        $source.Position = 0
        $archive = [IO.Compression.ZipArchive]::new($source,[IO.Compression.ZipArchiveMode]::Read,$true)
        try {
            if ($archive.Entries.Count -ne $OlsPayloadInventory.Count) { throw 'zip_inventory_invalid' }
            $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            $size = [long]0
            foreach ($entry in $archive.Entries) {
                $dos = $entry.ExternalAttributes -band 0xFFFF
                $unixType = ($entry.ExternalAttributes -shr 16) -band 0xF000
                if ($entry.FullName -cnotin $OlsPayloadInventory -or !$seen.Add($entry.FullName) -or
                    ($dos -band 0x410) -or ($unixType -notin 0,0x8000) -or $entry.Length -le 0 -or
                    $entry.Length -gt $OlsMaxPayload - $size) { throw 'zip_inventory_invalid' }
                $size += $entry.Length
            }
            if ((Get-Item -LiteralPath $Destination -Force -ErrorAction SilentlyContinue) -or
                !(Test-Path -LiteralPath (Split-Path $Destination) -PathType Container)) { throw 'unsafe_stage' }
            [void][IO.Directory]::CreateDirectory((Join-Path $Destination 'Worker'))
            foreach ($entry in $archive.Entries) {
                $target = Join-Path $Destination $entry.FullName
                $input = $entry.Open()
                try {
                    $output = [IO.File]::Open($target,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
                    try {
                        $remaining = $entry.Length
                        $buffer = New-Object byte[] 65536
                        while ($remaining -gt 0) {
                            $read = $input.Read($buffer,0,[int][Math]::Min($remaining,$buffer.Length))
                            if (!$read) { throw 'zip_inventory_invalid' }
                            $output.Write($buffer,0,$read)
                            $remaining -= $read
                        }
                        if ($input.ReadByte() -ne -1) { throw 'zip_inventory_invalid' }
                    }
                    finally { $output.Dispose() }
                }
                finally { $input.Dispose() }
            }
        }
        finally { $archive.Dispose() }
    }
    finally { $source.Dispose() }
    Assert-OlsPackageInventory $Destination
}
