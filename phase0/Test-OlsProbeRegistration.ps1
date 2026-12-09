$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'OlsProbeRegistration.ps1')
function Expect-Failure([string]$message,[scriptblock]$action) {
    try { & $action } catch { if ($_.Exception.Message -eq $message) {return}; throw }
    throw "Missing expected failure: $message"
}
$path='C:\OLS test\OLS.AddIn.vsto'
$url='file:///C:/OLS%20test/OLS.AddIn.vsto'
$valid=[pscustomobject]@{Behavior=3;Manifest="$url|vstolocal"}
function Views($local,$remote,$code) { [pscustomobject]@{Local=$local;External=$remote;ExternalCode=$code} }
Assert-OlsRegistration (Views $null $null 2) Before
Expect-Failure 'registry_views_differ' { Assert-OlsRegistration (Views $valid $null 2) Installed $path }
Expect-Failure 'registry_views_differ' { Assert-OlsRegistration (Views $null $valid 0) Removed }
Expect-Failure 'registration_still_present' { Assert-OlsRegistration (Views $valid $valid 0) Removed }
Assert-OlsRegistration (Views $valid $valid 0) Installed $path
Assert-OlsRegistration (Views $null $null 2) Removed
$wrong=[pscustomobject]@{Behavior=3;Manifest=$url}
Expect-Failure 'registration_missing_or_invalid' { Assert-OlsRegistration (Views $wrong $wrong 0) Installed $path }
$key='<RSAKeyValue><Modulus>AQID</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'
if (!(Test-OlsInclusionEntry $url $key $path 'AQID.AQAB')) {throw 'valid inclusion rejected'}
if (Test-OlsInclusionEntry "$url|vstolocal" $key $path 'AQID.AQAB') {throw 'invalid inclusion URL accepted'}
if (Test-OlsInclusionEntry $url $key $path 'AgID.AQAB') {throw 'invalid inclusion key accepted'}
Write-Output 'PASS registration checks (10 scenarios)'

