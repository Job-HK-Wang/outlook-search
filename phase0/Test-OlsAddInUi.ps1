#Requires -Version 5.1
[CmdletBinding()]
param([Parameter(Mandatory)][string]$StageDirectory,[switch]$SyncPipelineOnly)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$stage = (Resolve-Path -LiteralPath $StageDirectory).Path
$fixture = Join-Path $root 'tests\OLS.AddIn.Checks\PaneFilterCheck.cs'
$syncFixture = Join-Path $root 'tests\OLS.AddIn.Checks\SyncPipelineCheck.cs'
$governorFixture = Join-Path $root 'tests\OLS.AddIn.Checks\SyncGovernorCheck.cs'
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.Sharepoint.Tools -property installationPath
if (!$vs) { throw 'VSTO build tools are required.' }
$csc = Join-Path $vs 'MSBuild\Current\Bin\Roslyn\csc.exe'
$referenceDirectory = Join-Path ${env:ProgramFiles(x86)} 'Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8'
$references = @(
    'mscorlib.dll', 'System.dll', 'System.Core.dll', 'System.Drawing.dll', 'System.Windows.Forms.dll',
    'WindowsBase.dll', 'PresentationCore.dll', 'PresentationFramework.dll', 'System.Xaml.dll', 'System.Xml.dll',
    'Facades\netstandard.dll' | ForEach-Object { '/reference:' + (Join-Path $referenceDirectory $_) }
)
$references += @(
    'OLS.AddIn.dll', 'OLS.Core.dll', 'OLS.Protocol.dll', 'OLS.Storage.dll' |
        ForEach-Object { '/reference:' + (Join-Path $stage $_) }
)
$exe = Join-Path $stage 'PaneFilterCheck.exe'
& $csc /nologo /noconfig /nostdlib+ /warnaserror+ /target:exe /platform:x64 /codepage:65001 "/out:$exe" @references $fixture $syncFixture $governorFixture
if ($LASTEXITCODE -ne 0) { throw 'WPF synthetic check compilation failed.' }
if ($SyncPipelineOnly) {
    & $exe --sync-pipeline
    if ($LASTEXITCODE -ne 0) { throw "Sync pipeline fixture failed ($LASTEXITCODE)." }
    return
}
$diagnostics = Join-Path $stage ('ui-checks-' + [Guid]::NewGuid().ToString('N'))
& $exe (Join-Path $root 'src\OLS.AddIn\UI\OlsRibbon32.bmp') $diagnostics
if ($LASTEXITCODE -ne 0) { throw "WPF synthetic checks failed ($LASTEXITCODE)." }
