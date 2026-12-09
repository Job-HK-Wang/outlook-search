#Requires -Version 5.1
[CmdletBinding()]
param([Parameter(Mandatory)][string]$StageDirectory)
$ErrorActionPreference = 'Stop'
$null = [Reflection.Assembly]::LoadFrom((Join-Path $StageDirectory 'OLS.Core.dll'))
$assembly = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Join-Path $StageDirectory 'OLS.AddIn.dll')))
$type = $assembly.GetType('OLS.AddIn.ProbeLabelPolicy',$true)
$load = $type.GetMethod('Load',[Reflection.BindingFlags]'NonPublic,Static')
$classify = $type.GetMethod('Classify',[Reflection.BindingFlags]'NonPublic,Instance')
$tenant = 'c41b8800-521a-40e9-af21-1c4e548fb518'
$allowed = 'b5a27740-4503-448d-8153-1770867f5643'
$restricted = 'b5a27740-4503-448d-8153-1770867f5644'
$unknown = 'b5a27740-4503-448d-8153-1770867f5645'
$prefix = "MSIP_Label_${allowed}_"
$active = "${prefix}Enabled=true; ${prefix}SiteId=$tenant"
$dir = Join-Path (Split-Path (Split-Path $StageDirectory)) ('probe-label-checks\' + [guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($dir) | Out-Null
$file = Join-Path $dir 'synthetic.json'
function Check($policy,[string]$named,[string]$alternate,[string]$headers,[string]$expected) {
    $result = $classify.Invoke($policy,@($named.psobject.BaseObject,$alternate.psobject.BaseObject,$headers.psobject.BaseObject))
    if ($result -ne $expected) { throw "Label case failed ($expected, got $result)." }
}
$policy = $load.Invoke($null,@($file.psobject.BaseObject))
Check $policy '' '' '' 'ALLOWED'
Check $policy $active '' '' 'PENDING'
$json = @{Allowed=@(@{TenantId=$tenant;LabelId=$allowed}); Restricted=@(@{TenantId=$tenant;LabelId=$restricted})} |
    ConvertTo-Json -Depth 4
[IO.File]::WriteAllText($file, $json, [Text.UTF8Encoding]::new($false))
$policy = $load.Invoke($null,@($file.psobject.BaseObject))
Check $policy $active '' '' 'ALLOWED'
Check $policy '' '' ("Subject: Synthetic" + [char]10 + "MSIP_Labels: ${prefix}Enabled=true;" + [char]10 + " ${prefix}SiteId=$tenant") 'ALLOWED'
Check $policy ($active.Replace($tenant,$unknown)) '' '' 'PENDING'
Check $policy ($active.Replace($allowed,$unknown)) $active '' 'PENDING'
Check $policy ($active.Replace($allowed,$unknown)) ($active.Replace($allowed,$restricted)) '' 'RESTRICTED'
Check $policy ($active + "; ${prefix}ContentBits=8") '' '' 'RESTRICTED'
Check $policy ($active.Replace('true','false').Replace($allowed,$unknown)) '' '' 'ALLOWED'
Check $policy 'malformed' '' '' 'PENDING'
Check $policy '' '' 'MSIP_Labels:' 'PENDING'
$detail = $type.GetMethod('ClassifyDetail',[Reflection.BindingFlags]'NonPublic,Instance')
function CheckDetail([string]$named,[string]$alternate,[string]$headers,[string]$expected) {
    $actual = $detail.Invoke($policy,@($named.psobject.BaseObject,$alternate.psobject.BaseObject,$headers.psobject.BaseObject))
    if ($actual.ToString() -ne $expected) { throw "Expected $expected, received $actual" }
}
$unlisted = $active.Replace($allowed,$unknown)
$bitsPrefix = "MSIP_Label_${unknown}_ContentBits="
$plain = $unlisted + ';' + $bitsPrefix + '0'
CheckDetail '' '' 'MSIP_Labels:' 'PendingEmptyHeader'
CheckDetail $plain '' '' 'PendingUnlistedLabel'
CheckDetail $unlisted '' '' 'PendingUnknownProtection'
CheckDetail $plain ($plain.Replace('Bits=0','Bits=4')) '' 'PendingContradictory'
CheckDetail $plain ($plain.Replace('Bits=0','Bits=8')) '' 'Restricted'
CheckDetail ($plain + "; MSIP_Label_${unknown}_TenantId=$unknown") '' '' 'PendingContradictory'
CheckDetail '' $plain 'MSIP_Labels:' 'PendingContradictory'
$fingerprint = $type.GetMethod('ComputeFingerprint',[Reflection.BindingFlags]'NonPublic,Static')
function Finger([string]$metadata,[string]$headers) {
    $fingerprint.Invoke($null,@('IPM.Note',0,0,$metadata.psobject.BaseObject,'',$headers.psobject.BaseObject))
}
$a = Finger $plain 'Subject: first'
$b = Finger $plain 'Subject: second'
if ($a -cnotmatch '^v1:[a-f0-9]{64}$' -or $a -cne $b -or
    $a -ceq (Finger ($plain.Replace('Bits=0','Bits=8')) '') -or
    $a -ceq (Finger $plain 'MSIP_Labels:')) { throw 'Protection fingerprint mismatch' }
[IO.File]::WriteAllText($file,'{')
$policy = $load.Invoke($null,@($file.psobject.BaseObject))
Check $policy '' '' '' 'PENDING'
CheckDetail $plain '' '' 'PendingPolicyInvalid'
Write-Output 'PASS label classification, conflicting sources, unknown protection and versioned fingerprints'

$extractor=$assembly.GetType('OLS.AddIn.MailExtractor',$true)
$denied=$extractor.GetMethod('Denied',[Reflection.BindingFlags]'NonPublic,Static')
foreach($hr in '80004004','80070005','80040102') {
    if(!$denied.Invoke($null,@([Convert]::ToInt32($hr,16)))) {throw 'Outlook denial classification failed.'}
}
Write-Output 'PASS Outlook denial codes'
