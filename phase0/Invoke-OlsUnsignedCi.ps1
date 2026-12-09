#Requires -Version 7.2
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$build = Join-Path $root '.build'
$native = Join-Path $build 'sqlcipher'
$sdk = Join-Path $build 'sdk-10.0.404\dotnet.exe'
$env:NUGET_PACKAGES = Join-Path $build 'nuget-packages'
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vsto = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.Sharepoint.Tools -property installationPath
$vc = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (!$vsto -or !$vc) { throw 'The runner must supply Visual Studio VSTO and x64 C++ build tools.' }
if ((& $sdk --version) -cne '10.0.404' -or $LASTEXITCODE) { throw 'The pinned .NET SDK is required.' }
[void][IO.Directory]::CreateDirectory($native)
$revision = '355d4db92d3404e71faa8088d071a71d767807f4'
$checkout = Join-Path $native 'sqlcipher-src-v4.20.0'
if (!(Test-Path -LiteralPath (Join-Path $checkout '.git'))) {
    git init --quiet $checkout
    if ($LASTEXITCODE) { throw 'SQLCipher source initialization failed.' }
    # Match the isolated Git configuration used by Build-OlsSqlCipher during source verification.
    git -C $checkout config --local core.autocrlf false
    if ($LASTEXITCODE) { throw 'Could not configure the pinned SQLCipher checkout.' }
    git -C $checkout fetch --quiet --no-tags --depth 1 https://github.com/sqlcipher/sqlcipher.git $revision
    if ($LASTEXITCODE) { throw 'Pinned SQLCipher fetch failed.' }
    git -C $checkout checkout --quiet --detach FETCH_HEAD
    if ($LASTEXITCODE) { throw 'Pinned SQLCipher checkout failed.' }
}
$archives = @(
    @{ Name='openssl-3.5.9.tar.gz'; Url='https://github.com/openssl/openssl/releases/download/openssl-3.5.9/openssl-3.5.9.tar.gz' },
    @{ Name='strawberry-perl-5.42.3.1-64bit-portable.zip'; Url='https://github.com/StrawberryPerl/Perl-Dist-Strawberry/releases/download/SP_54231_64bit/strawberry-perl-5.42.3.1-64bit-portable.zip' }
)
foreach ($archive in $archives) {
    $path = Join-Path $native $archive.Name
    if (!(Test-Path -LiteralPath $path)) { Invoke-WebRequest $archive.Url -OutFile $path }
}
# Prepare verifies the exact commit and archive digests before any upstream tool runs.
& (Join-Path $PSScriptRoot 'Build-OlsSqlCipher.ps1') -Stage Prepare
& (Join-Path $PSScriptRoot 'Build-OlsSqlCipher.ps1') -Stage x64
$library = Join-Path $native 'bin\ols_sqlcipher_x64.dll'
$workerProject = Join-Path $root 'src\OLS.Worker\OLS.Worker.csproj'
& $sdk restore $workerProject --locked-mode --source 'https://api.nuget.org/v3/index.json'
if ($LASTEXITCODE) { throw 'CI locked NuGet restore failed.' }
& (Join-Path $PSScriptRoot 'Build-OlsLocalProbe.ps1') -NativeSqlCipherPath $library
$probe = Get-ChildItem -LiteralPath (Join-Path $build 'local-probe') -Directory | Sort-Object Name -Descending | Select-Object -First 1
$fixtureRoot = if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { [IO.Path]::GetTempPath() }
$fixture = Join-Path $fixtureRoot ('ols-ui-' + [guid]::NewGuid().ToString('N').Substring(0,12))
[void][IO.Directory]::CreateDirectory($fixture)
Get-ChildItem -LiteralPath $probe.FullName -File -Filter '*.dll' | Copy-Item -Destination $fixture
& (Join-Path $PSScriptRoot 'Test-OlsAddInUi.ps1') -StageDirectory $fixture
[ordered]@{
    Passed = $true; Mode = 'Unsigned'; Sdk = '10.0.404'; SqlCipherSource = $revision
    Commit = $env:GITHUB_SHA; AddInCompiled = $true; WorkerCompiled = $true
    WpfAndSyncChecks = $true; LabelAndDenialChecks = $true
    SqlCipherSha256 = (Get-FileHash -LiteralPath $library).Hash
} | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $build 'unsigned-ci.json') -Encoding utf8
