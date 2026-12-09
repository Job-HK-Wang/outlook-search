#Requires -Version 5.1
param([Parameter(Mandatory)][string]$Id)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'OlsLocalEnvironment.ps1')
if (![Environment]::Is64BitProcess) { exit 1 }
$parsed = [guid]::Empty
if (![guid]::TryParseExact($Id,'B',[ref]$parsed) -or $parsed -eq [guid]::Empty) { exit 1 }
$sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
function Get-View([string]$Key,[string]$Name,[switch]$Dword) {
    $userView = Get-OlsRegValue Users "$sid\$Key" $Name
    if ($userView -cne (Get-OlsHostRegValue $sid $Key $Name -Dword:$Dword)) { throw 'registry_views_differ' }
    # Emit an explicit null so Windows PowerShell 5.1 serializes a missing value as JSON null.
    if ($null -eq $userView) { return $null }
    return $userView
}
$inclusion = "$OlsInclusionKey\$Id"
[ordered]@{
    Manifest=(Get-View $OlsAddinKey Manifest);Behavior=(Get-View $OlsAddinKey LoadBehavior -Dword)
    Mode=(Get-View $OlsSetupKey InstallMode);Id=(Get-View $OlsSetupKey LocalScriptInstallId)
    Url=(Get-View $inclusion Url);PublicKey=(Get-View $inclusion PublicKey)
    AddinExists=(Test-OlsKey Users "$sid\$OlsAddinKey")
    InclusionExists=(Test-OlsKey Users "$sid\$inclusion")
} | ConvertTo-Json -Compress
