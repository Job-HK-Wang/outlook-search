#Requires -Version 7.2
[CmdletBinding()]
param([string]$FixtureRoot = [IO.Path]::GetTempPath(), [switch]$ExternalPrerequisites)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$build = Join-Path $root '.build'
$stage = Join-Path $build ('installer-checks\native-' + [guid]::NewGuid().ToString('N'))
$tools = Join-Path $build 'installer-tools'
$api = Join-Path $tools 'wixtoolset.bootstrapperapplicationapi\build\native'
$dutil = Join-Path $tools 'wixtoolset.dutil\build\native'
$source = Join-Path $root 'src\OLS.Installer'
$tests = Join-Path $root 'tests\OLS.Installer.Checks'
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (!$vs) { throw 'The installed Visual Studio x64 compiler is required.' }
[void][IO.Directory]::CreateDirectory($stage)
@'
#pragma once
constexpr auto AcceptedDevelopmentManifest = L"test-fixture";
constexpr auto AcceptedDevelopmentAddIn = L"test-fixture";
struct PayloadHash { const wchar_t* file; const wchar_t* digest; };
constexpr PayloadHash PayloadHashes[] = {{L"OLS.AddIn.dll",L"test-fixture"}};
'@ | Set-Content -LiteralPath (Join-Path $stage 'PayloadHashes.h') -Encoding ascii
@('#define OLS_PILOT_VERSION L"1.0.3"',
    "#define OLS_EXTERNAL_PREREQUISITES $([int]$ExternalPrerequisites.IsPresent)") | Set-Content -LiteralPath (Join-Path $stage 'InstallerVersion.h') -Encoding ascii
& (Join-Path $PSScriptRoot "Write-OlsPrerequisiteInputs.ps1") -OutputDirectory $stage
$compiler = Join-Path $vs 'VC\Auxiliary\Build\vcvars64.bat'
$libs='advapi32.lib shell32.lib shlwapi.lib ole32.lib wintrust.lib crypt32.lib msi.lib bcrypt.lib version.lib'
$common='/nologo /std:c++17 /MT /EHsc /W3 /WX /utf-8 /DUNICODE /D_UNICODE'
$job = @(
    '@echo off'
    ('call "{0}" >nul' -f $compiler)
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl {0} /LD /I"{1}" "{2}" /link /OUT:OlsActions.dll {3}' -f $common,$stage,(Join-Path $source 'Actions.cpp'),$libs)
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl {0} /I"{1}" /I"{2}" /I"{3}" "{4}" /link /OUT:OlsBootstrapper.exe /SUBSYSTEM:WINDOWS /MANIFEST:EMBED "{5}" "{6}" {7} oleaut32.lib user32.lib gdi32.lib comctl32.lib' -f $common,$stage,(Join-Path $api 'include'),(Join-Path $dutil 'include'),(Join-Path $source 'Bootstrapper.cpp'),(Join-Path $api 'v14\x64\balutil.lib'),(Join-Path $dutil 'v14\x64\dutil.lib'),$libs)
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl {0} /I"{1}" /I"{2}" "{3}" /link /OUT:ReleaseChecks.exe {4}' -f $common,$stage,$source,(Join-Path $tests 'ReleaseChecks.cpp'),$libs)
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl {0} /I"{1}" /I"{2}" "{3}" /link /OUT:PrerequisiteChecks.exe' -f $common,$stage,$source,(Join-Path $tests 'PrerequisiteChecks.cpp'))
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl {0} "{1}" /link /OUT:VerificationChecks.exe {2} user32.lib' -f $common,(Join-Path $tests 'VerificationChecks.cpp'),$libs)
    'exit /b %errorlevel%'
)
$job | Set-Content -LiteralPath (Join-Path $stage 'compile.cmd') -Encoding oem
Push-Location $stage
try {
    & $env:ComSpec /d /c compile.cmd
    if ($LASTEXITCODE) { throw "Unsigned installer compilation failed ($LASTEXITCODE)." }
}
finally { Pop-Location }
$fixture = Join-Path $FixtureRoot ('ols-native-' + [guid]::NewGuid().ToString('N').Substring(0,12))
[void][IO.Directory]::CreateDirectory($fixture)
Push-Location -LiteralPath $fixture
try {
    # Run only the synthetic fixtures, never the unsigned bootstrapper or custom action.
    foreach ($check in 'ReleaseChecks.exe','VerificationChecks.exe','PrerequisiteChecks.exe') {
        & (Join-Path $stage $check)
        if ($LASTEXITCODE -ne 0) { throw "$check failed ($LASTEXITCODE)." }
    }
}
finally { Pop-Location }
Write-Output "Unsigned installer native compilation passed: $stage"
[ordered]@{Utc=[DateTime]::UtcNow.ToString('o');Passed=$true;UnsignedBootstrapperCompiled=$true;
    UnsignedMsiActionCompiled=$true;SyntheticLifecyclePassed=$true;ApplyAndVerificationPassed=$true;
    InstallerExecuted=$false;SigningPerformed=$false;LiveRegistryWritten=$false;PublicUpdated=$false;
    SourceFiles=@(Get-ChildItem -LiteralPath $source -File | Where-Object Extension -in '.h','.cpp' | ForEach-Object {
        [pscustomobject]@{Name=$_.Name;Sha256=(Get-FileHash -LiteralPath $_.FullName).Hash}
    })}|ConvertTo-Json -Depth 5|Set-Content -LiteralPath (Join-Path $stage 'native-checks.json') -Encoding utf8
