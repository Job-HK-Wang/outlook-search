#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('EnumKey','GetStringValue','GetDWORDValue')][string]$Method,
    [Parameter(Mandatory)][string]$Key,
    [string]$Name
)

$ErrorActionPreference = 'Stop'
if (![Environment]::Is64BitProcess) { throw 'The independent registry reader requires 64-bit PowerShell.' }
$sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey('Users','Registry64')
try {
    $target = $root.OpenSubKey("$sid\$Key",$false)
    if (!$target) { [pscustomobject]@{ReturnValue=2} | ConvertTo-Json -Compress; return }
    try {
        if ($Method -eq 'EnumKey') {
            [pscustomobject]@{ReturnValue=0; sNames=@($target.GetSubKeyNames())} | ConvertTo-Json -Compress
            return
        }
        if ($Name -notin $target.GetValueNames()) {
            [pscustomobject]@{ReturnValue=2} | ConvertTo-Json -Compress
            return
        }
        $value = $target.GetValue($Name,$null,'DoNotExpandEnvironmentNames')
        $kind = $target.GetValueKind($Name)
        if ($Method -eq 'GetStringValue' -and $kind -eq 'String') {
            [pscustomobject]@{ReturnValue=0; sValue=$value} | ConvertTo-Json -Compress
        } elseif ($Method -eq 'GetDWORDValue' -and $kind -eq 'DWord') {
            [pscustomobject]@{ReturnValue=0; uValue=[uint32]$value} | ConvertTo-Json -Compress
        } else {
            throw 'Unexpected registry value type.'
        }
    } finally { $target.Dispose() }
} finally { $root.Dispose() }
