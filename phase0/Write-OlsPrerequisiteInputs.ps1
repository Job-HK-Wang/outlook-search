#Requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OutputDirectory,
    [string]$VerifyMicrosoftCache
)

$ErrorActionPreference = 'Stop'
$spec = Get-Content -LiteralPath "$PSScriptRoot/public-prerequisites.json" -Raw | ConvertFrom-Json -AsHashtable
$ids = 'Framework48', 'VstoRuntime', 'NetRuntime10'
if (@(Compare-Object $ids @($spec.Keys) -CaseSensitive).Count) { throw 'Unexpected prerequisite IDs.' }
$null = New-Item -ItemType Directory -Path $OutputDirectory -Force
$header = @(
    '#pragma once',
    '// Generated from public-prerequisites.json. Review that catalog before changing pins.',
    'namespace ols {',
    'struct Prerequisite { const wchar_t* id; const wchar_t* file; const wchar_t* url; };',
    'inline constexpr Prerequisite prerequisites[] = {'
)
$include = @('<Include>')
foreach ($id in $ids) {
    $pkg = $spec[$id]
    $uri = [uri]$pkg.url
    if ($pkg.name -cnotmatch '^[a-z0-9][a-z0-9._-]+\.exe$' -or
        $pkg.url -cnotmatch '^https://(?:download\.microsoft\.com|builds\.dotnet\.microsoft\.com)/[A-Za-z0-9._/-]+\.exe$' -or
        (Split-Path $uri.AbsolutePath -Leaf) -ine $pkg.name -or
        $pkg.size -isnot [long] -or $pkg.size -le 0 -or
        $pkg.sha256 -cnotmatch '^[A-F0-9]{64}$' -or $pkg.sha512 -cnotmatch '^[A-F0-9]{128}$') {
        throw "Invalid version-pinned prerequisite: $id"
    }
    if ($VerifyMicrosoftCache) {
        $file = Get-Item -LiteralPath (Join-Path $VerifyMicrosoftCache $pkg.name)
        if ($file.Length -ne $pkg.size -or
            (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash -cne $pkg.sha256 -or
            (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA512).Hash -cne $pkg.sha512) {
            throw "Microsoft prerequisite bytes differ: $id"
        }
        $sig = Get-AuthenticodeSignature -LiteralPath $file.FullName
        if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch '(^|,\s*)O=Microsoft Corporation(,|$)') {
            throw "Microsoft Authenticode verification failed: $id"
        }
    }
    $header += '    {{L"{0}", L"{1}", L"{2}"}},' -f $id,$pkg.name,$pkg.url
    $include += '<?define {0}Name = "{1}" ?>' -f $id,$pkg.name
    $include += '<?define {0}Url = "{1}" ?>' -f $id,$pkg.url
    $include += '<?define {0}Hash = "{1}" ?>' -f $id,$pkg.sha512
    $include += '<?define {0}Size = "{1}" ?>' -f $id,$pkg.size
}
$header += @('};', '}')
$include += '</Include>'
$header | Set-Content -LiteralPath (Join-Path $OutputDirectory 'PrerequisitePins.h') -Encoding ascii
$include | Set-Content -LiteralPath (Join-Path $OutputDirectory 'PrerequisitePins.wxi') -Encoding ascii
