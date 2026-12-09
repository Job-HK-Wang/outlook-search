# Shared read-only checks for the current user's classic Outlook registration.
$olsKey = 'Software\Microsoft\Office\Outlook\Addins\OLS.AddIn'
$olsInclusion = 'Software\Microsoft\VSTO\Security\Inclusion'
function Read-OlsIndependentKey([string]$method,[string]$key,[string]$name,[switch]$AllowMissing) {
    if (Get-Variable OlsUseStandaloneRegistryReader -Scope Script -ValueOnly -ErrorAction SilentlyContinue) {
        $powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $arguments = @('-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',
            (Join-Path $PSScriptRoot 'Read-OlsRegistryView.ps1'),'-Method',$method,'-Key',$key)
        if ($name) { $arguments += @('-Name',$name) }
        $output = & $powershell @arguments
        if ($LASTEXITCODE) { throw 'The standalone registry read-back failed.' }
        $r = $output | ConvertFrom-Json
        if ($null -eq $r.ReturnValue -or ($r.ReturnValue -ne 0 -and !($AllowMissing -and $r.ReturnValue -eq 2))) {
            throw "Independent registry read-back failed ($($r.ReturnValue)) for $key."
        }
        return $r
    }
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $argsIn = @{hDefKey=[uint32]2147483651; sSubKeyName="$sid\$key"}
    if ($name) { $argsIn.sValueName=$name }
    $r = Invoke-CimMethod -Namespace root\default -ClassName StdRegProv -MethodName $method -Arguments $argsIn -ErrorAction Stop
    if ($null -eq $r.ReturnValue -or ($r.ReturnValue -ne 0 -and !($AllowMissing -and $r.ReturnValue -eq 2))) {
        throw "StdRegProv $method failed ($($r.ReturnValue)) for $key."
    }
    return $r
}
function Get-OlsRegistrationViews([switch]$FirstInstall) {
    if (![Environment]::Is64BitProcess) { throw 'Use 64-bit PowerShell for this local deployment.' }
    $parent=Read-OlsIndependentKey EnumKey (Split-Path $olsKey) -AllowMissing:$FirstInstall
    if ($parent.ReturnValue -eq 2) { $null=Read-OlsIndependentKey EnumKey 'Software' }
    $external = Read-OlsIndependentKey EnumKey $olsKey -AllowMissing
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($olsKey,$false)
    $local=$remote=$null
    if ($key) {
        try {
            if ($key.GetValueKind('LoadBehavior') -ne 'DWord' -or $key.GetValueKind('Manifest') -ne 'String') { throw 'Unexpected registration value type.' }
            $local=[pscustomobject]@{Behavior=$key.GetValue('LoadBehavior');Manifest=$key.GetValue('Manifest')}
        } finally { $key.Dispose() }
    }
    if ($external.ReturnValue -eq 0) {
        $remote=[pscustomobject]@{Behavior=(Read-OlsIndependentKey GetDWORDValue $olsKey LoadBehavior).uValue;
            Manifest=(Read-OlsIndependentKey GetStringValue $olsKey Manifest).sValue}
    }
    [pscustomobject]@{Local=$local;External=$remote;ExternalCode=$external.ReturnValue}
}
function Assert-OlsRegistration($views,[ValidateSet('Before','Installed','Removed')]$phase,[string]$deployment) {
    if (($null -eq $views.Local) -ne ($null -eq $views.External) -or $views.Local.Behavior -ne $views.External.Behavior -or
        $views.Local.Manifest -cne $views.External.Manifest) { throw 'registry_views_differ' }
    if ($phase -eq 'Installed') {
        $raw=[string]$views.External.Manifest
        if ($views.ExternalCode -ne 0 -or $views.External.Behavior -ne 3 -or !$raw.EndsWith('|vstolocal')) { throw 'registration_missing_or_invalid' }
        $uri=[uri]$raw.Substring(0,$raw.Length-'|vstolocal'.Length)
        if (!$uri.IsAbsoluteUri -or !$uri.IsFile -or $uri.LocalPath -ne $deployment) { throw 'registration_path_mismatch' }
    }
    if ($phase -eq 'Removed' -and ($views.ExternalCode -ne 2 -or $null -ne $views.Local)) { throw 'registration_still_present' }
}
function Get-OlsLocalDeploymentPath([string]$root,[string]$manifest) {
    $suffix='|vstolocal'
    if (!$manifest.EndsWith($suffix,[StringComparison]::Ordinal)) { throw 'Another add-in registration owns this ProgID.' }
    $uri = [uri]::new($manifest.Substring(0,$manifest.Length-$suffix.Length),[UriKind]::Absolute)
    if (!$uri.IsFile -or $uri.IsUnc -or $uri.Query -or $uri.Fragment) { throw 'Unexpected local deployment URI.' }
    $path = [IO.Path]::GetFullPath($uri.LocalPath)
    $legacy = Join-Path $root 'src\OLS.AddIn\bin\Release\OLS.AddIn.vsto'
    $folder = Split-Path $path
    $stage = Split-Path $folder
    if ($path -ne $legacy -and ((Split-Path $path -Leaf) -cne 'OLS.AddIn.vsto' -or
        (Split-Path $folder -Leaf) -cnotmatch '^signed-[a-f0-9]{32}$' -or
        (Split-Path $stage -Leaf) -cnotmatch '^[0-9]{8}T[0-9]{13}Z$' -or
        (Split-Path $stage) -ne (Join-Path $root '.build\local-probe'))) {
        throw 'Another add-in registration owns this ProgID.'
    }
    return $path
}

function Get-OlsRegistrationSnapshot {
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($olsKey,$false)
    try {
        $values = [ordered]@{}
        if ($key) {
            foreach ($name in 'FriendlyName','Description','LoadBehavior','Manifest') {
                if ($name -in $key.GetValueNames()) {
                    $values[$name] = [pscustomobject]@{
                        Kind=[string]$key.GetValueKind($name)
                        Data=$key.GetValue($name,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                    }
                }
            }
        }
        [pscustomobject]@{ Existed=$null -ne $key; Values=$values }
    }
    finally { if ($key) { $key.Dispose() } }
}

function Restore-OlsRegistrationSnapshot($snapshot) {
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($olsKey)
    try {
        foreach ($name in 'FriendlyName','Description','LoadBehavior','Manifest') {
            if ($snapshot.Values.Contains($name)) {
                $value = $snapshot.Values[$name]
                $key.SetValue($name,$value.Data,[Microsoft.Win32.RegistryValueKind]$value.Kind)
            }
            else { $key.DeleteValue($name,$false) }
        }
        $removeEmptyKey = !$snapshot.Existed -and !$key.ValueCount -and !$key.SubKeyCount
    }
    finally { $key.Dispose() }
    if ($removeEmptyKey) { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKey($olsKey,$false) }
}

function Invoke-OlsRegistrationSwitch([scriptblock]$write,[scriptblock]$validate,[scriptblock]$restore) {
    try { & $write; & $validate }
    catch { & $restore; throw }
}

function Enter-OlsLocalDeploymentLock {
    $lock = [Threading.Mutex]::new($false,'Local\OLS.LocalProbe.Deployment.v2')
    $acquired = $false
    try {
        try { $acquired = $lock.WaitOne(10000) }
        catch [Threading.AbandonedMutexException] { $acquired = $true }
        if (!$acquired) { throw 'Another local probe deployment is changing Outlook registration.' }
        return $lock
    }
    finally { if (!$acquired) { $lock.Dispose() } }
}

function Test-OlsViewRecoveryClear([string]$path) {
    try {
        $file = Get-Item -LiteralPath $path -ErrorAction Stop
        if ($file.PSIsContainer -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
            $file.Length -le 0 -or $file.Length -gt 4MB) { return $false }
        $journal = [IO.File]::ReadAllText($path) | ConvertFrom-Json -ErrorAction Stop
        if ($journal.Version -ne 1 -or $journal.Ciphertext -isnot [string]) { return $false }
        $ciphertext = [Convert]::FromBase64String($journal.Ciphertext)
        if ($PSVersionTable.PSEdition -eq 'Desktop') { Add-Type -AssemblyName System.Security }
        $plain = [Security.Cryptography.ProtectedData]::Unprotect($ciphertext,$null,'CurrentUser')
        try { return $plain.Length -eq 2 -and $plain[0] -eq 91 -and $plain[1] -eq 93 }
        finally { [Array]::Clear($plain,0,$plain.Length) }
    }
    catch [System.Management.Automation.ItemNotFoundException] { return $true }
    catch { return $false }
}

function ConvertTo-OlsRsaPair($node) {
    $pair=foreach ($name in 'Modulus','Exponent') {
        $children=@($node.SelectNodes("./*[local-name()='$name']"))
        if ($children.Count -ne 1) { throw 'invalid_rsa_key' }
        $bytes=[Convert]::FromBase64String($children[0].InnerText)
        if (!$bytes.Length) { throw 'invalid_rsa_key' }
        [Convert]::ToBase64String($bytes)
    }
    return $pair -join '.'
}
function Test-OlsInclusionEntry([string]$url,[string]$publicXml,[string]$deployment,[string]$expectedPair) {
    $uri=$null
    if (!$url.StartsWith('file:///',[StringComparison]::OrdinalIgnoreCase) -or !$url.EndsWith('.vsto',[StringComparison]::OrdinalIgnoreCase) -or
        ![uri]::TryCreate($url,[UriKind]::Absolute,[ref]$uri) -or $uri.LocalPath -ne $deployment -or $uri.Query -or $uri.Fragment) { return $false }
    $doc=[xml]::new()
    $doc.XmlResolver=$null
    $doc.LoadXml($publicXml)
    return $doc.DocumentElement.LocalName -ceq 'RSAKeyValue' -and (ConvertTo-OlsRsaPair $doc.DocumentElement) -ceq $expectedPair
}
function Confirm-OlsInclusion([string]$deployment,$cert) {
    $doc=[xml](Get-Content -LiteralPath $deployment -Raw)
    $ns=[Xml.XmlNamespaceManager]::new($doc.NameTable)
    $ns.AddNamespace('ds','http://www.w3.org/2000/09/xmldsig#')
    $nodes=@($doc.DocumentElement.SelectNodes("ds:Signature/ds:KeyInfo/*[local-name()='RelData']//*[local-name()='issuer']/ds:Signature/ds:KeyInfo/ds:KeyValue/ds:RSAKeyValue",$ns))
    if ($nodes.Count -ne 1) { throw 'publisher_key_missing' }
    $expected=ConvertTo-OlsRsaPair $nodes[0]
    $rsa=[Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($cert)
    try { $p=$rsa.ExportParameters($false) } finally { $rsa.Dispose() }
    if ($expected -cne ([Convert]::ToBase64String($p.Modulus)+'.'+[Convert]::ToBase64String($p.Exponent))) { throw 'publisher_key_mismatch' }
    foreach ($id in (Read-OlsIndependentKey EnumKey $olsInclusion).sNames) {
        $sub="$olsInclusion\$id"
        $url=(Read-OlsIndependentKey GetStringValue $sub Url -AllowMissing).sValue
        if (!$url -or !([uri]::IsWellFormedUriString($url,'Absolute') -or $url.StartsWith('file:///'))) {continue}
        if (([uri]$url).LocalPath -ne $deployment) {continue}
        $key=(Read-OlsIndependentKey GetStringValue $sub PublicKey).sValue
        if (Test-OlsInclusionEntry $url $key $deployment $expected) { return $id }
        throw 'inclusion_entry_mismatch'
    }
    throw 'independent_inclusion_missing'
}

