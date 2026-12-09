#Requires -Version 7.2

function Test-OlsInstallerDevelopmentPath {
    param(
        [Parameter(Mandatory)][string]$FileName,
        [AllowEmptyString()][string]$Decoded,
        [string[]]$PrivatePathMarker = @()
    )

    $text = $Decoded.Replace('/', '\')
    foreach ($marker in $PrivatePathMarker) {
        if (![string]::IsNullOrWhiteSpace($marker) -and
            $text.Contains($marker.Trim().Replace('/', '\'), [StringComparison]::OrdinalIgnoreCase)) {
            return $true
        }
    }
    if ($text -match '(?i)OneDrive\s*-\s*[^\x00\r\n\\]{1,128}\\|[a-z]:\\Users\\[^\\\x00\r\n]+\\') {
        return $true
    }

    # Drive and UNC paths embedded in a binary have at least a directory and a final segment.
    $windowsPath = '(?i)(?<![\p{L}\p{N}_])(?:[a-z]:\\|(?<!http:)(?<!https:)\\\\[a-z0-9][a-z0-9.-]{1,62}\\)[\p{L}\p{N}_.%$() -]+\\[\p{L}\p{N}_.%$() \\-]+'
    foreach ($match in [regex]::Matches($text, $windowsPath)) {
        $path = $match.Value.TrimEnd()
        if ($FileName -match '^Microsoft\.Office\.Tools\.(Common|Outlook)\.v4\.0\.Utilities\.dll$') {
            if ($path -ieq 'f:\dd\tools\devdiv\FinalPublicKey.snk' -or
                $path -match '(?i)^f:\\dd\\trinity\\appnet\\fx\\office\\nopia\\utilities\\(?:common|outlook)\\objr\\i386\\Microsoft\.Office\.Tools\.(?:Common|Outlook)\.v4\.0\.Utilities\.pdb$') {
                continue
            }
        }
        if ($FileName -ieq 'OLS.Worker.exe' -and
            $path -ieq 'D:\a\_work\1\s\src\runtime\artifacts\obj\win-x64.Release\corehost\apphost\standalone\apphost.pdb') {
            continue
        }
        if ($FileName -ieq 'ols_sqlcipher_x64.dll' -and
            ($path -iin @('C:\Program Files\Common Files\SSL', 'C:\Program Files\OpenSSL\lib\engines-3',
                         'C:\Program Files\OpenSSL\lib\ossl-modules') -or
             $path -match '(?i)^Z:\\openssl-3\.5\.9\\(?:crypto|engines|providers)\\[\w.\\-]+\.(?:c|h|inc)$')) {
            continue
        }
        return $true
    }
    return $false
}
