#Requires -Version 7.2
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (!$vs) { throw 'The installed Visual Studio x64 compiler is required.' }
$source = Join-Path $root 'tests\OLS.Installer.Checks\ProgressChecks.cpp'
$stage = Join-Path $root ('.build\installer-checks\progress-' + [Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($stage) | Out-Null
$job = @(
    '@echo off'
    ('call "{0}\VC\Auxiliary\Build\vcvars64.bat" >nul' -f $vs)
    'if errorlevel 1 exit /b %errorlevel%'
    ('cl /nologo /std:c++17 /MT /EHsc /W3 /WX /utf-8 /DUNICODE /D_UNICODE "{0}" /link /MANIFEST:EMBED user32.lib gdi32.lib comctl32.lib' -f $source)
    'exit /b %errorlevel%'
)
$job | Set-Content -LiteralPath (Join-Path $stage 'compile-progress-checks.cmd') -Encoding oem
Push-Location -LiteralPath $stage
try {
    & $env:ComSpec /d /c compile-progress-checks.cmd
    if ($LASTEXITCODE) { throw "Win32 progress check build failed ($LASTEXITCODE)." }
    & .\ProgressChecks.exe
    if ($LASTEXITCODE) { throw "Win32 progress checks failed ($LASTEXITCODE)." }
} finally { Pop-Location }
