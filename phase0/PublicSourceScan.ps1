#Requires -Version 7.2
# All exemptions bind the exact version of a file and a single reviewed literal.
function Get-OlsReviewedLiterals {
 $uri='file:'+'///'
 @{
  'tests/OLS.Installer.Checks/VerificationChecks.cpp'=@('B5DF28E0BE658FB3C7581F48397397F92A32D066638683705749416309828C7D',($uri+'C:/OLS/OLS.AddIn.vsto|vstolocal'),($uri+'D:/old/OLS.AddIn.vsto|vstolocal'))
  'phase0/Test-OlsDesktopManifest.ps1'=@('2C9077DDBADD0F29226D888C022B4D43FBDDFFADF5FF89F699987C6CB30ED158',($uri+'C:/A%20B/%E4%BF%A1/OLS.AddIn.vsto|vstolocal'))
  'phase0/Test-OlsProbeRegistration.ps1'=@('214F19A73A6281E0E9F578D7D94951C5F644012084BE89C56459C4BFD604B344',($uri+'C:/OLS%20test/OLS.AddIn.vsto'))
  'tests/OLS.Installer.Checks/EnvironmentChecks.cpp'=@('34D4207E26EED3ACFB0B646E179F603CCB959CBD0CEC50B99C6BCC8C4833F822',($uri+'D:/%E9%83%B5%E4%BB%B6%201%23%25/OLS/OLS.AddIn.vsto|vstolocal'))
 }
}
function Test-OlsPublicText([string]$relative,[string]$content,[string]$hash) {
 $ex=(Get-OlsReviewedLiterals)[$relative]
 if($ex -and $ex[0] -ceq $hash){
  foreach($lit in $ex[1..($ex.Count-1)]){
   $at=$content.IndexOf($lit,[StringComparison]::Ordinal)
   if($at -lt 0 -or $content.IndexOf($lit,$at+$lit.Length,[StringComparison]::Ordinal) -ge 0){throw "Reviewed literal missing or repeated: $relative"}
   $content=$content.Remove($at,$lit.Length)
  }
 }
 $deny=@(
  'file:/{2,3}[a-z]:[/\\]','[a-z]:[\\/]+Users[\\/]','OneDrive\s*-\s*[\p{L}\p{N}][^\\/\r\n]{0,100}[\\/]',
  ('-----BEGIN '+'(?:[A-Z0-9]+ )*PRIVATE KEY-----'),'gh[pousr]_[a-z0-9]{20,}','github_pat_[a-z0-9_]{20,}',
  'AKIA[A-Z0-9]{16}','sk-(?:proj-)?[a-z0-9_-]{24,}','https?://[^/\s:@]+:[^/\s@]+@'
 )
 if($env:USERNAME -and $env:USERNAME.Length -ge 5 -and $env:USERNAME -match '[.]'){$deny+=[regex]::Escape($env:USERNAME)}
 foreach($pattern in $deny){if([regex]::IsMatch($content,$pattern,[Text.RegularExpressions.RegexOptions]::IgnoreCase)){throw "Review private path, identity or credential in $relative"}}
 foreach($m in [regex]::Matches($content,'(?i)[a-z0-9._%+-]+@([a-z0-9.-]+\.[a-z]{2,})')){
  if($m.Groups[1].Value -notmatch '(?i)(?:^|\.)(?:test|invalid|example)$|^example\.(?:com|net|org)$'){throw "Review non-fixture email in $relative"}
 }
}
function Test-OlsPublicFile([string]$relative,[string]$file,[string]$hash) {
 if((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -cne $hash){throw "Unexpected file bytes: $relative"}
 if($relative -match '(?:^|/)(?:\.git|\.build|bin|obj|public|Diagnostics|Profiles|Runtime|Backups)(?:/|$)|\.(?:pfx|p12|key|pem|db(?:-wal|-shm)?|dpapi|pst|ost|reg|jsonl|log|dmp|zip|exe|msi|dll)$'){throw "Disallowed path: $relative"}
 if($relative -match '\.(png|bmp|ico)$'){
  $ok=@{
  'src/OLS.AddIn/UI/OLS.ico'='3A3A3885D0BD2E68BBE24FFAF5ED260F438A12F8345524037AE00F04F7801EE1'
  'src/OLS.AddIn/UI/OlsIcon.png'='6789E360E92ACA9422950F6F3EFBCB665A6EE383557BB67318364EC00170912A'
  'src/OLS.AddIn/UI/OlsRibbon32.bmp'='047C0DCC9F887A162722BAEAA31A1E03EFE855DCD3E34B8937EE6D212C7CDA3A'
  }
  if($hash -cne $ok[$relative]){throw "Image needs visual review: $relative"}
  return
 }
 $s=[IO.File]::ReadAllText($file,[Text.UTF8Encoding]::new($false,$true))
 if($s.Contains([char]0)){throw "Unexpected binary content: $relative"}
 Test-OlsPublicText $relative $s $hash
}
function Test-OlsPublicScanner {
 $r='phase0/Test-OlsDesktopManifest.ps1';$ex=(Get-OlsReviewedLiterals)[$r]
 Test-OlsPublicText $r $ex[1] $ex[0]
 $realpath=('C:'+'/Users/'+'fixture/Documents/mail')
 $email=('person'+'@'+'private.'+'corp')
 $token=('github_'+'pat_'+('Q'*36))
 $outside=('D:'+'/Users/'+'fixture/Workspace/source.cs')
 $cases=@(
  @{f=$r;t=$ex[1];h='changed'},@{f='elsewhere.ps1';t=$ex[1];h=$ex[0]},
  @{f=$r;t=($ex[1]+' '+$realpath);h=$ex[0]},@{f=$r;t=($ex[1]+' '+$email);h=$ex[0]},
  @{f=$r;t=($ex[1]+' '+$token);h=$ex[0]},@{f=$r;t=($ex[1]+' '+$ex[1]);h=$ex[0]},
  @{f='test';t=$outside;h='none'}
 )
 foreach($case in $cases){$rejected=$false;try{Test-OlsPublicText $case.f $case.t $case.h}catch{$rejected=$true};if(!$rejected){throw 'Privacy negative control failed.'}}
 foreach($n in 'PublicSourceScan','Export-OlsPublicSource'){
  $f=Join-Path $PSScriptRoot "$n.ps1";Test-OlsPublicFile "phase0/$n.ps1" $f (Get-FileHash -LiteralPath $f).Hash
 }
 'PASS privacy scanner: both tools, scoped exception and seven negative controls'
}
