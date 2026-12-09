#Requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ManifestPath,
    [Parameter(Mandatory)][string]$AttachedContainer,
    [string]$CatalogPath = (Join-Path $PSScriptRoot 'public-prerequisites.json')
)
$ErrorActionPreference = 'Stop'
$catalog = Get-Content -LiteralPath $CatalogPath -Raw | ConvertFrom-Json -AsHashtable
[xml]$manifest = Get-Content -LiteralPath $ManifestPath -Raw
$ns = [Xml.XmlNamespaceManager]::new($manifest.NameTable)
$ns.AddNamespace('burn','http://wixtoolset.org/schemas/v4/2008/Burn')
$burn = $manifest.SelectSingleNode('/burn:BurnManifest',$ns)
if (!$burn -or $burn.EngineVersion -cne '5.0.2.0') { throw 'Unexpected Burn engine.' }
$expected = @('Framework48','VstoRuntime','NetRuntime10')
$chain = @($burn.SelectNodes('burn:Chain/*',$ns))
if (($chain.Id -join ',') -cne (($expected + 'OlsMainMsi') -join ',') -or
    ($chain.LocalName -join ',') -cne 'ExePackage,ExePackage,ExePackage,MsiPackage') {
    throw 'Unexpected package chain or prerequisite order.'
}
$payloads = @($burn.SelectNodes('burn:Payload',$ns))
if ($payloads.Count -ne 4 -or @($catalog.Keys).Count -ne 3) { throw 'Unexpected payload inventory.' }
foreach ($id in $expected) {
    $pin = $catalog[$id]
    $entry = @($payloads | Where-Object Id -CEQ $id)
    $package = $chain | Where-Object Id -CEQ $id
    $references = @($package.SelectNodes('burn:PayloadRef',$ns))
    if ($entry.Count -ne 1 -or $references.Count -ne 1 -or $references[0].Id -cne $id -or
        $package.Vital -cne 'yes' -or $package.Permanent -cne 'yes' -or
        $entry[0].Packaging -cne 'external' -or $entry[0].HasAttribute('Container') -or
        $entry[0].FilePath -cne $pin.name -or $entry[0].SourcePath -cne $pin.name -or
        $entry[0].Hash -cne $pin.sha512 -or $entry[0].FileSize -cne [string]$pin.size -or
        $entry[0].DownloadUrl -cne $pin.url) { throw "External prerequisite manifest mismatch for $id." }
}
$msi = $payloads | Where-Object Id -CEQ OlsMainMsi
$members = @(Get-ChildItem -LiteralPath $AttachedContainer -Recurse -File)
if ($members.Count -ne 1 -or $members[0].Name -cne 'OLS-x64.msi' -or
    $msi.Packaging -cne 'embedded' -or $msi.FilePath -cne 'OLS-x64.msi' -or
    $msi.Hash -cne (Get-FileHash -LiteralPath $members[0].FullName -Algorithm SHA512).Hash) {
    throw 'The attached Burn container must contain only the matching OLS MSI.'
}
[pscustomobject]@{ Verified = $true; PrerequisiteMode = 'External'; EmbeddedVendorFiles = 0
    CatalogSha256 = (Get-FileHash -LiteralPath $CatalogPath).Hash; ExternalPrerequisites = $expected }
