function Get-OlsSourcePins([string]$source) {
    $prefix = (Resolve-Path -LiteralPath $source).Path.TrimEnd('\') + '\'
    Get-ChildItem -LiteralPath $source -Recurse -File | Where-Object {
        $_.Extension -in '.cs','.csproj','.xml','.xaml','.ico','.bmp' -and
        $_.FullName.Substring($prefix.Length) -notmatch '(^|[\\/])(bin|obj)[\\/]'
    } | Sort-Object FullName | ForEach-Object {
        [pscustomobject]@{ Name=$_.FullName.Substring($prefix.Length); Sha256=(Get-FileHash -LiteralPath $_.FullName).Hash }
    }
}

function Get-OlsPilotSourcePins([string]$root) {
    $root = (Resolve-Path -LiteralPath $root).Path.TrimEnd('\')
    $names = @('Directory.Build.props','global.json')
    foreach ($project in 'OLS.AddIn','OLS.Core','OLS.Protocol','OLS.Storage','OLS.Worker','OLS.Installer') {
        $directory = Join-Path $root "src\$project"
        $prefix = $directory + '\'
        $names += @(Get-ChildItem -LiteralPath $directory -Recurse -File | ForEach-Object {
            $relative = $_.FullName.Substring($prefix.Length)
            if ($relative -notmatch '(^|[\\/])(bin|obj)[\\/]' -and $_.Extension -in
                '.cs','.csproj','.xml','.json','.ico','.bmp','.png','.txt','.md','.h','.cpp','.wxs','.props','.targets','.xaml') {
                "src\$project\$relative"
            }
        })
    }
    $names | Sort-Object | ForEach-Object {
        [pscustomobject]@{ Name=$_; Sha256=(Get-FileHash -LiteralPath (Join-Path $root $_)).Hash }
    }
}

function Get-OlsPilotSourceRevision($pins) {
    $lines = @($pins | Sort-Object Name | ForEach-Object { "$($_.Sha256) $($_.Name)" })
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [Convert]::ToHexString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($lines -join "`n") + "`n"))) }
    finally { $sha.Dispose() }
}

function Assert-OlsInstallerChecks($checks, $sourcePins) {
    foreach ($flag in 'Passed','UnsignedBootstrapperCompiled','UnsignedMsiActionCompiled',
        'SyntheticLifecyclePassed','ApplyAndVerificationPassed') {
        if ($checks.$flag -isnot [bool] -or !$checks.$flag) { throw 'Native installer checks are incomplete.' }
    }
    $native = @($sourcePins | Where-Object { $_.Name -cmatch '^src\\OLS\.Installer\\[^\\]+\.(h|cpp)$' } |
        ForEach-Object { [pscustomobject]@{Name=($_.Name -replace '^src\\OLS\.Installer\\','');Sha256=$_.Sha256} })
    if (!$native.Count -or @($checks.SourceFiles).Count -ne $native.Count -or
        @(Compare-Object $native @($checks.SourceFiles) -Property Name,Sha256).Count) {
        throw 'Native installer checks do not match the frozen sources.'
    }
}
