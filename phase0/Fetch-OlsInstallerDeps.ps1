#Requires -Version 7.2
[CmdletBinding()]
param(
    [ValidateSet('Pilot','Release')][string]$Channel = 'Pilot',
    [switch]$ReleaseDownloadApproved
)

$ErrorActionPreference = 'Stop'
$build = Join-Path (Split-Path $PSScriptRoot) '.build'
$release = $Channel -ceq 'Release'
if ($release -and !$ReleaseDownloadApproved) { throw 'Release dependencies require download approval.' }
$wixVersion = '5.0.2'
$tools = Join-Path $build 'installer-tools'
$cache = Join-Path $build 'installer-cache'
$sdk = Join-Path $build 'sdk-10.0.404\dotnet.exe'
New-Item -ItemType Directory -Path $tools,$cache -Force | Out-Null
$env:DOTNET_CLI_HOME = $tools
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:NUGET_PACKAGES = Join-Path $build 'nuget-packages'

function Get-PinnedFile([string]$url, [string]$destination, [string]$sha256) {
    if (!(Test-Path -LiteralPath $destination)) {
        $pending = "$destination.$([guid]::NewGuid().ToString('N')).download"
        Invoke-WebRequest $url -OutFile $pending
        if ((Get-FileHash -LiteralPath $pending).Hash -cne $sha256) {
            throw "Downloaded file failed SHA-256 verification ($([IO.Path]::GetFileName($destination)))."
        }
        [IO.File]::Move($pending,$destination)
    }
    if ((Get-FileHash -LiteralPath $destination).Hash -cne $sha256) {
        throw "Cached file failed SHA-256 verification ($([IO.Path]::GetFileName($destination)))."
    }
}

$catalog = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'public-prerequisites.json') -Raw | ConvertFrom-Json -AsHashtable
foreach ($pin in $catalog.Values) {
    Get-PinnedFile $pin.url (Join-Path $cache $pin.name) $pin.sha256
}
& (Join-Path $PSScriptRoot 'Write-OlsPrerequisiteInputs.ps1') -OutputDirectory $cache -VerifyMicrosoftCache $cache
$pins = [ordered]@{
    'wixtoolset.sdk' = 'E0F1F6003BABB38772E5791B0F41705DD324C74DCED9DA5F6E67D20A411867D8'
    'wixtoolset.bal.wixext' = '22422B50A925477E33C2B5F78D2965A9A09C6622D17BA5AA5365B20EC662B7C8'
    'wixtoolset.netfx.wixext' = 'A9D9E115E791CB9CFE867B5842C39EBE11536593505953E3FB94A916DEF1648C'
    'wixtoolset.bootstrapperapplicationapi' = '6E0D3C68A68DCEDDE4A3A68DE896F124A7B19C4A823FAC49856E2EE77CB16256'
    'wixtoolset.dutil' = 'AA4F0668044318820E6C31FFEF9F4141830C9FD8EBBE038281329423916547FE'
}
foreach ($name in $pins.Keys) {
    $file = "$name.$wixVersion.nupkg"
    $path = Join-Path $tools $file
    Get-PinnedFile "https://api.nuget.org/v3-flatcontainer/$name/$wixVersion/$file" $path $pins[$name]
    & $sdk nuget verify --all $path
    if ($LASTEXITCODE) { throw "NuGet signature verification failed for $name." }
    $directory = Join-Path $tools $name
    if (!(Test-Path -LiteralPath $directory)) {
        $unpacking = "$directory.$([guid]::NewGuid().ToString('N')).extracting"
        [IO.Compression.ZipFile]::ExtractToDirectory($path,$unpacking)
        [IO.Directory]::Move($unpacking,$directory)
    }
}

$toolPath = Join-Path $tools 'wix'
$feed = Join-Path $tools 'tool-feed'
New-Item -ItemType Directory -Path $feed -Force | Out-Null
$package = Join-Path $feed "wix.$wixVersion.nupkg"
Get-PinnedFile 'https://api.nuget.org/v3-flatcontainer/wix/5.0.2/wix.5.0.2.nupkg' $package 'F30EF0C74E2A986126539C5780BE93AC24E8136EAF723B1937B26272703AE173'
& $sdk nuget verify --all $package
if ($LASTEXITCODE) { throw 'WiX CLI signature verification failed.' }
if (!(Test-Path -LiteralPath (Join-Path $toolPath 'wix.exe'))) {
    & $sdk tool install wix --version $wixVersion --tool-path $toolPath --source $feed
    if ($LASTEXITCODE) { throw 'WiX CLI install into the project cache failed.' }
}