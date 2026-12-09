#Requires -Version 5.1
[CmdletBinding()]
param([string]$NativeSqlCipherPath)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$build = Join-Path $root '.build'
. (Join-Path $PSScriptRoot 'Get-OlsSourcePins.ps1')
$pilotSources = @(Get-OlsPilotSourcePins $root)
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.Sharepoint.Tools -property installationPath
if (!$vs -or $LASTEXITCODE) { throw 'VSTO build tools are required.' }
$msbuild = Join-Path $vs 'MSBuild\Current\Bin\MSBuild.exe'
$env:DOTNET_CLI_HOME = $build
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
$env:NUGET_PACKAGES = Join-Path $build 'nuget-packages'
$sdk = Join-Path $build 'sdk-10.0.404\dotnet.exe'
$workerProject = Join-Path $root 'src\OLS.Worker\OLS.Worker.csproj'
& $sdk restore $workerProject --locked-mode --source $env:NUGET_PACKAGES -p:NuGetAudit=false
if ($LASTEXITCODE -ne 0) { throw 'Locked worker restore failed.' }
$nativeOptions = @()
if ($NativeSqlCipherPath) {
    $native = (Resolve-Path -LiteralPath $NativeSqlCipherPath).Path
    $nativeOptions = @("-p:OlsNativeSqlCipherPath=$native",
        "-p:OlsNativeSqlCipherSha256=$((Get-FileHash -LiteralPath $native).Hash)")
}
& $sdk build $workerProject -c Release --no-restore -warnaserror @nativeOptions
if ($LASTEXITCODE -ne 0) { throw 'Worker build failed.' }
$worker = Join-Path $build 'bin\OLS.Worker\release'
$files = @(Get-ChildItem -LiteralPath $worker -File | Where-Object Extension -in '.exe','.dll','.json')
$expected = @('Microsoft.Data.Sqlite.dll','ols_sqlcipher_x64.dll','OLS.Core.dll','OLS.Protocol.dll',
    'OLS.Storage.dll','OLS.Worker.deps.json','OLS.Worker.dll','OLS.Worker.exe','OLS.Worker.runtimeconfig.json',
    'SQLitePCLRaw.core.dll','SQLitePCLRaw.provider.dynamic_cdecl.dll')
if (@(Compare-Object $expected $files.Name).Count) { throw 'Unexpected Worker release file set.' }
$stage = Join-Path $build ('local-probe\' + [DateTime]::UtcNow.ToString('yyyyMMddTHHmmssfffffffZ'))
$workerStage = Join-Path $stage 'Worker'
[IO.Directory]::CreateDirectory($workerStage) | Out-Null
$inventory = foreach ($name in $expected) {
    $dest = Join-Path $workerStage $name
    Copy-Item -LiteralPath (Join-Path $worker $name) -Destination $dest
    [pscustomobject]@{Name=$name; Sha256=(Get-FileHash -LiteralPath $dest).Hash}
}
$pins = @($inventory | ForEach-Object { $_.Sha256 + ' ' + $_.Name })
$pinFile = Join-Path $stage 'probe-pins.txt'
[IO.File]::WriteAllLines($pinFile,[string[]]$pins)
[IO.File]::WriteAllLines((Join-Path $build 'probe-pins.txt'),[string[]]$pins)
$project = Join-Path $root 'src\OLS.AddIn\OLS.AddIn.csproj'
$intermediate = Join-Path $build ('obj\OLS.AddIn\' + (Split-Path $stage -Leaf))
# Compile only. Standard VSTO Build also registers the add-in and changes the user's trust state.
& $msbuild $project /t:CompileLocalProbe /p:Configuration=Release "/p:IntermediateOutputPath=$intermediate/" "/p:OlsProbePinsPath=$pinFile" /warnaserror /v:minimal /nologo
if ($LASTEXITCODE -ne 0) { throw 'VSTO compilation failed.' }
$library = Join-Path $intermediate 'OLS.AddIn.dll'
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($library))
$stream = $assembly.GetManifestResourceStream('OLS.Worker.Hashes')
if (!$stream) { throw 'Worker hash manifest missing from VSTO assembly.' }
$reader = [IO.StreamReader]::new($stream)
try {
    $embedded = $reader.ReadToEnd().TrimEnd()
    if ($embedded -cne ([IO.File]::ReadAllText($pinFile)).TrimEnd()) {
        throw 'Embedded worker hashes differ from staged artifacts.'
    }
}
finally { $reader.Dispose() }
Copy-Item -LiteralPath (Join-Path $intermediate 'OLS.AddIn.dll') -Destination $stage
Get-ChildItem -LiteralPath (Join-Path $intermediate 'probe-dependencies') -File -Filter '*.dll' | ForEach-Object {
    Copy-Item -LiteralPath $_.FullName -Destination $stage
}
if (@(Compare-Object $pilotSources @(Get-OlsPilotSourcePins $root) -Property Name,Sha256).Count) {
    throw 'Build inputs changed while staging. Rebuild without editing sources.'
}
[pscustomobject]@{
    StageDirectory=$stage
    WorkerDirectory=$workerStage
    ProbePinsPath=$pinFile
    BuildPinsPath=(Join-Path $build 'probe-pins.txt')
    AddInModuleVersionId=$assembly.ManifestModule.ModuleVersionId.ToString('N')
    WorkerFiles=$inventory
    SourceFiles=@(Get-OlsSourcePins (Split-Path $project))
    PilotSourceFiles=$pilotSources
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $stage 'probe-manifest.json') -Encoding UTF8
& (Join-Path $PSScriptRoot 'Test-OlsProbeLabels.ps1') -StageDirectory $stage
& (Join-Path $PSScriptRoot 'Sign-OlsLocalProbe.ps1') -StageManifest (Join-Path $stage 'probe-manifest.json') -VerifyOnly
Write-Host "Unsigned local probe staging directory: $stage"
