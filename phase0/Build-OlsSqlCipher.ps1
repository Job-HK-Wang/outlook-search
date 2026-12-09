#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateSet('Prepare', 'x64', 'x86')]
    [string] $Stage
)

$ErrorActionPreference = 'Stop'
$physicalRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\.build\sqlcipher'))
$sqlCipherCommit = '355d4db92d3404e71faa8088d071a71d767807f4'
$env:LC_ALL = 'C'

function Invoke-CompilerTool {
    param([string] $Tool, [string[]] $Arguments)

    & $Tool @Arguments
    if ($LASTEXITCODE -ne 0) { throw ('{0} exited with code {1}.' -f $Tool, $LASTEXITCODE) }
}

function Enter-NativeBuildEnvironment {
    param([string] $Architecture)

    $programFilesX86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    if (-not $programFilesX86) { $programFilesX86 = $env:ProgramFiles }
    $vswhere = Join-Path $programFilesX86 'Microsoft Visual Studio\Installer\vswhere.exe'
    $vsDirectory = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
    if ($LASTEXITCODE -ne 0 -or -not $vsDirectory) { throw 'Visual Studio x86/x64 C++ tools were not found.' }
    $devShell = Join-Path $vsDirectory 'Common7\Tools\Microsoft.VisualStudio.DevShell.dll'
    Import-Module $devShell
    Enter-VsDevShell -VsInstallPath $vsDirectory -Arch $Architecture -HostArch amd64 -SkipAutomaticLocation
    $actualArchitecture = $env:VSCMD_ARG_TGT_ARCH
    if ($actualArchitecture -eq 'x64') { $actualArchitecture = 'amd64' }
    if ($actualArchitecture -ne $Architecture) {
        throw ('Visual Studio selected "{0}" for target "{1}".' -f $actualArchitecture, $Architecture)
    }
}

function Invoke-BuildStage {
    param([string] $BuildRoot)

    $sqlCipher = Join-Path $BuildRoot 'sqlcipher-src-v4.20.0'
    $openSsl = Join-Path $BuildRoot 'openssl-3.5.9'
    $perl = Join-Path $BuildRoot 'strawberry-perl\perl\bin\perl.exe'
    if ($Stage -eq 'Prepare') {
        $openSslArchive = Join-Path $BuildRoot 'openssl-3.5.9.tar.gz'
        $perlArchive = Join-Path $BuildRoot 'strawberry-perl-5.42.3.1-64bit-portable.zip'
        $approvedHashes = @{
            $openSslArchive = '603f5602e2eef00d77fbd429d34dcd5822bb301757a1bc9cdb24c670f1eb859a'
            $perlArchive = '6a081a811781c30aca51dbc036afd93092af91e3297901f02c17043795a10690'
        }
        foreach ($archive in $approvedHashes.Keys) {
            if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash -ine $approvedHashes[$archive]) {
                throw ('Archive SHA-256 mismatch for {0}.' -f [IO.Path]::GetFileName($archive))
            }
        }

        $checkout = Join-Path $physicalRoot 'sqlcipher-src-v4.20.0'
        $env:GIT_CONFIG_GLOBAL = Join-Path $physicalRoot 'upstream-git-config'
        $env:GIT_CONFIG_NOSYSTEM = '1'
        $revision = & git.exe -C $checkout rev-parse HEAD
        if ($LASTEXITCODE -ne 0 -or $revision -ne $sqlCipherCommit) { throw 'SQLCipher source commit mismatch.' }
        Invoke-CompilerTool 'git.exe' @('-C', $checkout, 'diff', '--exit-code', 'HEAD', '--')

        if (-not (Test-Path -LiteralPath (Join-Path $openSsl 'Configure') -PathType Leaf)) {
            Invoke-CompilerTool 'tar.exe' @('-xf', $openSslArchive, '-C', $BuildRoot)
        }
        if (-not (Test-Path -LiteralPath $perl -PathType Leaf)) {
            $perlDirectory = Join-Path $BuildRoot 'strawberry-perl'
            [void][IO.Directory]::CreateDirectory($perlDirectory)
            Invoke-CompilerTool 'tar.exe' @('-xf', $perlArchive, '-C', $perlDirectory)
        }
        $platform = & $perl -V:osname
        if ($LASTEXITCODE -ne 0 -or $platform -notmatch 'MSWin32') { throw 'The Windows-native Perl executable could not run.' }

        Enter-NativeBuildEnvironment 'amd64'
        Push-Location -LiteralPath $sqlCipher
        try { Invoke-CompilerTool 'nmake.exe' @('/nologo', '/a', '/f', 'Makefile.msc', 'NO_TCL=1', 'sqlite3.c') }
        finally { Pop-Location }
        return
    }

    $amalgamation = Join-Path $sqlCipher 'sqlite3.c'
    if (-not (Test-Path -LiteralPath $amalgamation -PathType Leaf)) { throw 'Run the Prepare stage before compiling the DLL.' }

    $toolArchitecture = if ($Stage -eq 'x64') { 'amd64' } else { 'x86' }
    $openSslTarget = if ($Stage -eq 'x64') { 'VC-WIN64A' } else { 'VC-WIN32' }
    $working = Join-Path $BuildRoot "work-$Stage"
    $cryptoBuild = Join-Path $working 'openssl'
    $output = Join-Path $BuildRoot 'bin'
    [void][IO.Directory]::CreateDirectory($cryptoBuild)
    [void][IO.Directory]::CreateDirectory($output)

    Enter-NativeBuildEnvironment $toolArchitecture
    $env:PATH = (Split-Path -Parent $perl) + [IO.Path]::PathSeparator + $env:PATH
    Push-Location -LiteralPath $cryptoBuild
    try {
        $pathStamp = Join-Path $cryptoBuild '.ols-source-path'
        if (-not (Test-Path -LiteralPath 'makefile' -PathType Leaf) -or
            -not (Test-Path -LiteralPath $pathStamp -PathType Leaf) -or
            [IO.File]::ReadAllText($pathStamp) -ne $openSsl) {
            Invoke-CompilerTool $perl @(
                (Join-Path $openSsl 'Configure'), $openSslTarget, 'no-shared', 'no-module', 'no-dso',
                'no-tests', 'no-apps', 'no-docs', 'no-asm'
            )
            [IO.File]::WriteAllText($pathStamp, $openSsl)
        }
        Invoke-CompilerTool 'nmake.exe' @('/nologo', 'build_libs')
    }
    finally { Pop-Location }

    $dll = Join-Path $output "ols_sqlcipher_$Stage.dll"
    $compileFlags = @(
        '/nologo', '/LD', '/O2', '/MT', '/GS', '/guard:cf',
        '/DSQLITE_API=__declspec(dllexport)', '/DSQLITE_TEMP_STORE=3', '/DSQLITE_THREADSAFE=1',
        '/DSQLITE_ENABLE_FTS5', '/DSQLITE_ENABLE_COLUMN_METADATA', '/DSQLITE_DQS=0',
        '/DSQLITE_USE_URI=1', '/DSQLITE_OMIT_LOAD_EXTENSION'
    )
    $linkFlags = @('/link', ('/MACHINE:' + $Stage), '/DYNAMICBASE', '/NXCOMPAT', '/GUARD:CF')
    $linkFlags += if ($Stage -eq 'x64') { '/HIGHENTROPYVA' } else { '/SAFESEH' }
    Push-Location -LiteralPath $working
    try {
        Invoke-CompilerTool 'cl.exe' ($compileFlags + @(
            ('/I' + (Join-Path $cryptoBuild 'include')),
            ('/I' + (Join-Path $openSsl 'include')),
            '/DSQLITE_HAS_CODEC', '/DSQLCIPHER_CRYPTO_OPENSSL',
            '/DSQLITE_EXTRA_INIT=sqlcipher_extra_init', '/DSQLITE_EXTRA_SHUTDOWN=sqlcipher_extra_shutdown',
            $amalgamation, (Join-Path $cryptoBuild 'libcrypto.lib'), ('/Fe:' + $dll)
        ) + $linkFlags + @('bcrypt.lib', 'crypt32.lib', 'advapi32.lib', 'gdi32.lib', 'user32.lib', 'ws2_32.lib'))
        Invoke-CompilerTool 'dumpbin.exe' @('/headers', '/loadconfig', '/exports', '/dependents', $dll)

        # Build a real, unencrypted SQLite DLL under the commonly used name for the loader test.
        $collisionDirectory = Join-Path $BuildRoot "collision-fixture\$Stage"
        [void][IO.Directory]::CreateDirectory($collisionDirectory)
        $collision = Join-Path $collisionDirectory 'e_sqlite3.dll'
        Invoke-CompilerTool 'cl.exe' ($compileFlags + @('/Foold_sqlite.obj', $amalgamation, ('/Fe:' + $collision)) + $linkFlags)
    }
    finally { Pop-Location }
}

if ($physicalRoot -notmatch '\s') {
    Invoke-BuildStage $physicalRoot
    return
}

# Upstream Windows Tcl generators split paths containing spaces. Map the same build
# directory temporarily, so all intermediate and final files remain under the repository root.
$subst = Join-Path $env:windir 'System32\subst.exe'
$letters = if ($Stage -eq 'x86') { @('Y', 'X', 'W') } else { @('Z', 'V', 'U') }
$drive = $null
foreach ($letter in $letters) {
    $candidate = '{0}:' -f $letter
    if (Test-Path -LiteralPath ($candidate + '\')) { continue }
    & $subst $candidate $physicalRoot
    if ($LASTEXITCODE -eq 0) {
        $drive = $candidate
        break
    }
}
if ($null -eq $drive) { throw 'No free drive letter was available for the temporary build path.' }

try { Invoke-BuildStage ($drive + '\') }
finally {
    & $subst $drive /D
    if ($LASTEXITCODE -ne 0) { Write-Warning ('Could not remove the temporary build alias {0}.' -f $drive) }
}
