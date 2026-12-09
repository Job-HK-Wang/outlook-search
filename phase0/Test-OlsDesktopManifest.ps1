#Requires -Version 5.1
[CmdletBinding()]
param([string]$ReceiptPath, [switch]$SelfTest)
$ErrorActionPreference = 'Stop'

function Get-ManifestTarget([string]$path) {
    $s = $path.Replace('\','/')
    if ($s -cnotmatch '^[A-Za-z]:/') { throw 'Expected an absolute drive path.' }
    $result = [Text.StringBuilder]::new('file:///')
    foreach ($b in [Text.Encoding]::UTF8.GetBytes($s)) {
        $c = [char]$b
        if ($c -cmatch '^[a-zA-Z0-9._~:/-]$') { [void]$result.Append($c) }
        else { [void]$result.Append('%' + $b.ToString('X2')) }
    }
    $result.ToString() + '|vstolocal'
}
function Get-Digest([string]$s) {
    $h = [Security.Cryptography.SHA256]::Create()
    try { [BitConverter]::ToString($h.ComputeHash([Text.Encoding]::UTF8.GetBytes($s))).Replace('-','') }
    finally { $h.Dispose() }
}
function Test-Value([string]$name,[int]$code,[string]$s,[string]$expected) {
    [pscustomobject]@{
        View=$name; ReadCode=$code; Length=if ($code -eq 0) { $s.Length }; Sha256=if ($code -eq 0) { Get-Digest $s }
        Matches=($code -eq 0 -and [string]::Equals($s,$expected,[StringComparison]::Ordinal))
    }
}
if ($SelfTest) {
    $expected = Get-ManifestTarget ('C:\A B\'+[char]0x4FE1+'\OLS.AddIn.vsto')
    if ($expected -cne 'file:///C:/A%20B/%E4%BF%A1/OLS.AddIn.vsto|vstolocal') { throw 'URI encoding failed.' }
    $good = Test-Value 'fixture' 0 $expected $expected
    if (!$good.Matches -or $good.Sha256.Length -ne 64) { throw 'Exact match failed.' }
    foreach ($other in $expected.ToLowerInvariant(),($expected+' '),$expected.Replace('|vstolocal',''),$expected.Replace('%20',' '),'installed') {
        if ((Test-Value 'fixture' 0 $other $expected).Matches) { throw 'Non-identical manifest accepted.' }
    }
    if ((Test-Value 'fixture' 2 $expected $expected).Matches) { throw 'Read failure accepted.' }
    'PASS manifest ordinal comparison, URI escaping, read errors and incomplete labels'
    return
}
if (![Environment]::Is64BitProcess) { throw 'Use 64-bit desktop PowerShell.' }
if ($ReceiptPath -and (Test-Path -LiteralPath $ReceiptPath)) { throw 'Use a new receipt name.' }
if (!('OlsDesktopManifestReader' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class OlsDesktopManifestReader {
    [DllImport("advapi32.dll",CharSet=CharSet.Unicode)] static extern int RegGetValue(IntPtr root,string sub,string name,uint flags,out uint type,StringBuilder buffer,ref uint size);
    [DllImport("advapi32.dll")] static extern int RegOpenCurrentUser(uint access,out IntPtr root);
    [DllImport("advapi32.dll",CharSet=CharSet.Unicode)] static extern int RegOpenKeyEx(IntPtr root,string sub,uint options,uint access,out IntPtr opened);
    [DllImport("advapi32.dll")] static extern int RegCloseKey(IntPtr root);
    public static int Read(int mode,string sid,string sub,out string value) {
        IntPtr root=new IntPtr(unchecked((int)0x80000001)), owned=IntPtr.Zero;
        value=null; int rc=0;
        if(mode==1) { rc=RegOpenCurrentUser(0x20119,out owned); root=owned; }
        if(mode==2) { rc=RegOpenKeyEx(new IntPtr(unchecked((int)0x80000003)),sid,0,0x20119,out owned); root=owned; }
        if(rc!=0) return rc;
        try {
            var data=new StringBuilder(32768); uint bytes=65536,type;
            rc=RegGetValue(root,sub,"Manifest",0x20010002,out type,data,ref bytes);
            if(rc!=0 || type!=1) return rc!=0 ? rc : 13;
            value=data.ToString();
            return bytes==2*(value.Length+1) ? 0 : 13;
        } finally { if(owned!=IntPtr.Zero) RegCloseKey(owned); }
    }
}
'@
}
$target=Get-ManifestTarget (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Programs\OutlookLocalSearch\OLS.AddIn.vsto')
$sid=[Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$sub='Software\Microsoft\Office\Outlook\Addins\OLS.AddIn'
$names=@('CachedHkcu','ExplicitCurrentUser','ExplicitUsersSid')
$checks=@(for($i=0;$i -lt $names.Count;$i++) {
    [string]$value=''
    $rc=[OlsDesktopManifestReader]::Read($i,$sid,$sub,[ref]$value)
    Test-Value $names[$i] $rc $value $target
}
try {
    $r=Invoke-CimMethod -Namespace root\default -ClassName StdRegProv -MethodName GetStringValue -Arguments @{
        hDefKey=[uint32]2147483651; sSubKeyName=$sid+'\'+$sub; sValueName='Manifest'
    }
    Test-Value 'HostProvider' $r.ReturnValue $r.sValue $target
} catch { Test-Value 'HostProvider' $_.Exception.HResult '' $target })
$ok=($checks.Count -eq 4 -and @($checks | Where-Object { !$_.Matches }).Count -eq 0)
$json=[ordered]@{Utc=[datetime]::UtcNow.ToString('o'); ExpectedSha256=(Get-Digest $target); DigestEncoding='UTF-8'; Comparison='Ordinal'; Views=$checks; Passed=$ok} | ConvertTo-Json -Depth 4
if($ReceiptPath) {
    $bytes=[Text.UTF8Encoding]::new($false).GetBytes($json)
    $stream=[IO.File]::Open($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ReceiptPath),'CreateNew','Write','None')
    try { $stream.Write($bytes,0,$bytes.Length) } finally { $stream.Dispose() }
}
$json
if(!$ok) { throw 'Desktop manifest acceptance did not pass. Leave registration unchanged.' }
