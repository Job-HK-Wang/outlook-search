#Requires -Version 5.1
function Read-OlsLocalJson([string]$Path) {
    Assert-OlsPlainPath $Path
    if (!(Test-Path -LiteralPath $Path)) { return }
    if ((Assert-OlsRegularFile $Path).Length -gt 128KB) { throw 'local_state_invalid' }
    [IO.File]::ReadAllText($Path) | ConvertFrom-Json
}

function Write-OlsLocalJson([string]$Path,$Value) {
    Assert-OlsPlainPath $Path
    $temp = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    $bytes = [Text.Encoding]::UTF8.GetBytes(($Value | ConvertTo-Json -Depth 8 -Compress))
    $file = [IO.File]::Open($temp,[IO.FileMode]::CreateNew)
    try { $file.Write($bytes,0,$bytes.Length); $file.Flush($true) } finally { $file.Dispose() }
    if ([IO.File]::Exists($Path)) { [IO.File]::Replace($temp,$Path,[NullString]::Value) }
    else { [IO.File]::Move($temp,$Path) }
}

function Assert-OlsGuid([string]$Id) {
    $parsed = [guid]::Empty
    if (![guid]::TryParseExact($Id,'B',[ref]$parsed) -or $parsed -eq [guid]::Empty) { throw 'local_state_invalid' }
}

function Assert-OlsOwner($Owner) {
    if (!$Owner -or $Owner.Schema -ne 1 -or $Owner.PublisherThumbprint -cnotmatch '^[A-F0-9]{40}$' -or
        $Owner.PackageMvid -cnotmatch '^[a-f0-9]{32}$' -or $Owner.DeploymentSha256 -cnotmatch '^[A-F0-9]{64}$' -or
        $Owner.PublicKey -cnotmatch '^<RSAKeyValue><Modulus>[A-Za-z0-9+/]{342}==</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>$' -or
        $Owner.ZipSha256 -cnotmatch '^[A-Fa-f0-9]{64}$' -or $Owner.Version -cnotmatch '^[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,5}$') {
        throw 'local_state_invalid'
    }
    Assert-OlsGuid $Owner.Id
}

function Get-OlsDeploymentUri($Paths) {
    ([uri]::new((Join-Path $Paths.Install 'OLS.AddIn.vsto'))).AbsoluteUri
}

function Assert-OlsProgramInventory([string]$Directory) {
    Assert-OlsPlainPath $Directory
    if (!(Test-Path -LiteralPath $Directory)) { return }
    foreach ($item in Get-ChildItem -LiteralPath $Directory -Force -ErrorAction Stop) {
        if ($item.PSIsContainer) {
            if ($item.Name -cne 'Worker') { throw 'unexpected_program_file' }
            Assert-OlsPlainPath $item.FullName
            foreach ($payload in Get-ChildItem -LiteralPath $item.FullName -Force -ErrorAction Stop) {
                if ($payload.Name -cnotin $OlsWorkerNames) { throw 'unexpected_program_file' }
                $null = Assert-OlsRegularFile $payload.FullName
            }
        } else {
            if ($item.Name -cnotin $OlsPayloadInventory) { throw 'unexpected_program_file' }
            $null = Assert-OlsRegularFile $item.FullName
        }
    }
}

function Remove-OlsProgramInventory([string]$Directory) {
    Assert-OlsProgramInventory $Directory
    if (!(Test-Path -LiteralPath $Directory)) { return }
    foreach ($name in $OlsPayloadInventory) {
        $path = Join-Path $Directory $name
        Assert-OlsPlainPath $path
        [IO.File]::Delete($path)
    }
    $worker = Join-Path $Directory 'Worker'
    if ([IO.Directory]::Exists($worker)) { [IO.Directory]::Delete($worker) }
    [IO.Directory]::Delete($Directory)
}

function Get-OlsLocalScriptOwner($Paths) {
    $owner = Read-OlsLocalJson (Join-Path $Paths.State 'owner.json')
    $mode = Get-OlsRegValue CurrentUser $OlsSetupKey InstallMode
    $marker = Get-OlsRegValue CurrentUser $OlsSetupKey LocalScriptInstallId
    $manifest = Get-OlsRegValue CurrentUser $OlsAddinKey Manifest
    $url = Get-OlsDeploymentUri $Paths
    if ($owner) {
        Assert-OlsOwner $owner
        $entry = "$OlsInclusionKey\$($owner.Id)"
        # A missing key can be repaired, but an existing conflicting value has another owner.
        if (($null -ne $mode -and $mode -cne 'LocalScript') -or
            ($null -ne $marker -and $marker -cne $owner.Id) -or
            ((Test-OlsKey CurrentUser $OlsAddinKey) -and $manifest -cne "$url|vstolocal") -or
            ((Test-OlsKey CurrentUser $entry) -and ((Get-OlsRegValue CurrentUser $entry Url) -cne $url -or
                (Get-OlsRegValue CurrentUser $entry PublicKey) -cne $owner.PublicKey))) {
            throw 'foreign_registration'
        }
        Assert-OlsProgramInventory $Paths.Install
    } elseif ($null -ne $mode -or $null -ne $marker -or
        (Test-OlsKey CurrentUser $OlsAddinKey) -or (Test-Path -LiteralPath $Paths.Install)) {
        throw 'foreign_registration'
    }
    # A URL-specific duplicate from an older installer cannot be taken over.
    $inclusions = Open-OlsRegistry CurrentUser $OlsInclusionKey
    if ($inclusions) {
        try {
            foreach ($id in $inclusions.GetSubKeyNames()) {
                $child = $inclusions.OpenSubKey($id)
                if (!$child) { throw 'foreign_inclusion_entry' }
                try {
                    if ($child.GetValue('Url') -ieq $url -and (!$owner -or $id -ine $owner.Id)) { throw 'foreign_inclusion_entry' }
                } finally { $child.Dispose() }
            }
        } finally { $inclusions.Dispose() }
    }
    return $owner
}

function Get-OlsRegistryPlan([string]$Id) {
    Assert-OlsGuid $Id
    @(
        @{Key=$OlsAddinKey;Names=@('Manifest','LoadBehavior','FriendlyName','Description');DeleteEmpty=$true},
        @{Key=$OlsSetupKey;Names=@('InstallMode','LocalScriptInstallId');DeleteEmpty=$false},
        @{Key="$OlsInclusionKey\$Id";Names=@('Url','PublicKey');DeleteEmpty=$true}
    )
}

function Read-OlsSnapshot([string]$Id) {
    foreach ($part in Get-OlsRegistryPlan $Id) {
        $key = Open-OlsRegistry CurrentUser $part.Key
        $values = [ordered]@{}
        try {
            if ($key) {
                foreach ($name in $part.Names) {
                    if ($name -in $key.GetValueNames()) {
                        $kind = $key.GetValueKind($name)
                        if ($kind -notin 'String','DWord') { throw 'registry_value_invalid' }
                        $values[$name] = @{Value=$key.GetValue($name);Kind=[string]$kind}
                    }
                }
            }
            [pscustomobject]@{Existed=[bool]$key;Values=$values}
        } finally { if ($key) { $key.Dispose() } }
    }
}

function Write-OlsRegistryPart($Part,$Values,[bool]$KeepKey) {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser','Registry64')
    try {
        $key = if (@($Values.PSObject.Properties | Where-Object MemberType -EQ NoteProperty).Count -or
            ($Values -is [Collections.IDictionary] -and $Values.Count) -or $KeepKey) {
            $base.CreateSubKey($Part.Key)
        } else { $base.OpenSubKey($Part.Key,$true) }
        if (!$key) { return }
        try {
            foreach ($name in $Part.Names) {
                $record = if ($Values -is [Collections.IDictionary]) { $Values[$name] } else { $Values.$name }
                if ($record) {
                    if ($record.Kind -cnotin 'String','DWord') { throw 'registry_value_invalid' }
                    $key.SetValue($name,$record.Value,[Microsoft.Win32.RegistryValueKind]$record.Kind)
                } else { $key.DeleteValue($name,$false) }
            }
            $remove = $Part.DeleteEmpty -and !$KeepKey -and !$key.ValueCount -and !$key.SubKeyCount
        } finally { $key.Dispose() }
        if ($remove) { $base.DeleteSubKey($Part.Key,$false) }
    } finally { $base.Dispose() }
}

function Restore-OlsSnapshot([string]$Id,$Snapshot) {
    $parts = @(Get-OlsRegistryPlan $Id)
    if (@($Snapshot).Count -ne $parts.Count) { throw 'local_state_invalid' }
    # Establish the scoped inclusion before restoring the Outlook entry.
    for ($i=$parts.Count-1;$i -ge 0;$i--) {
        Write-OlsRegistryPart $parts[$i] $Snapshot[$i].Values ([bool]$Snapshot[$i].Existed)
    }
}

function Set-OlsRegistryInstall($Paths,$Owner) {
    $parts = @(Get-OlsRegistryPlan $Owner.Id)
    $uri = Get-OlsDeploymentUri $Paths
    Write-OlsRegistryPart $parts[2] @{Url=@{Value=$uri;Kind='String'};PublicKey=@{Value=$Owner.PublicKey;Kind='String'}} $true
    Write-OlsRegistryPart $parts[1] @{InstallMode=@{Value='LocalScript';Kind='String'};LocalScriptInstallId=@{Value=$Owner.Id;Kind='String'}} $true
    Write-OlsRegistryPart $parts[0] @{
        Manifest=@{Value="$uri|vstolocal";Kind='String'}; LoadBehavior=@{Value=3;Kind='DWord'}
        FriendlyName=@{Value='OLS 本機搜尋';Kind='String'}; Description=@{Value='Outlook Local Search';Kind='String'}
    } $true
}

function Clear-OlsRegistryInstall([string]$Id) {
    foreach ($part in Get-OlsRegistryPlan $Id) { Write-OlsRegistryPart $part @{} $false }
}

function Confirm-OlsRegistryInstall($Paths,$Owner,[switch]$Removed) {
    $exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script = Join-Path $PSScriptRoot 'Read-OlsLocalRegistry.ps1'
    $result = & $exe -NoProfile -NonInteractive -File $script -Id $Owner.Id
    if ($LASTEXITCODE) { throw 'registry_readback_failed' }
    $row = $result | ConvertFrom-Json
    $here = @(Read-OlsSnapshot $Owner.Id)
    $local = [pscustomobject]@{
        Manifest=$here[0].Values.Manifest.Value; Behavior=$here[0].Values.LoadBehavior.Value
        Mode=$here[1].Values.InstallMode.Value; Id=$here[1].Values.LocalScriptInstallId.Value
        Url=$here[2].Values.Url.Value; PublicKey=$here[2].Values.PublicKey.Value
        AddinExists=$here[0].Existed; InclusionExists=$here[2].Existed
    }
    foreach ($name in 'Manifest','Behavior','Mode','Id','Url','PublicKey','AddinExists','InclusionExists') {
        if ($row.$name -cne $local.$name) { throw 'registry_views_differ' }
    }
    if ($Removed) {
        if ($row.AddinExists -or $row.InclusionExists -or $null -ne $row.Mode -or $null -ne $row.Id) { throw 'registry_readback_failed' }
    } else {
        $url = Get-OlsDeploymentUri $Paths
        if (!$row.AddinExists -or !$row.InclusionExists -or $row.Manifest -cne "$url|vstolocal" -or
            $row.Behavior -ne 3 -or $row.Mode -cne 'LocalScript' -or $row.Id -cne $Owner.Id -or
            $row.Url -cne $url -or $row.PublicKey -cne $Owner.PublicKey) { throw 'registry_readback_failed' }
    }
}

function Get-OlsTransactionPaths($Paths,[string]$Id) {
    Assert-OlsGuid $Id
    $tag = ([guid]$Id).ToString('N')
    [pscustomobject]@{
        Journal=(Join-Path $Paths.State 'transaction.json')
        Owner=(Join-Path $Paths.State 'owner.json')
        Stage=(Join-Path $Paths.State "stage-$tag")
        Backup=(Join-Path $Paths.State "backup-$tag")
    }
}

function Assert-OlsRecoveryRegistration($Paths,$Journal) {
    $url = Get-OlsDeploymentUri $Paths
    $snapshot = @($Journal.Registry)
    if ($snapshot.Count -ne 3) { throw 'local_state_invalid' }
    foreach ($part in $snapshot) {
        if ($part.Existed -isnot [bool] -or $null -eq $part.Values) { throw 'local_state_invalid' }
    }
    $oldKey = if ($Journal.Previous) { $Journal.Previous.PublicKey }
    $current = @(Read-OlsSnapshot $Journal.Target.Id)
    foreach ($set in @($snapshot,$current)) {
        if (($set[0].Values.Manifest -and $set[0].Values.Manifest.Value -cne "$url|vstolocal") -or
            ($set[1].Values.InstallMode -and $set[1].Values.InstallMode.Value -cne 'LocalScript') -or
            ($set[1].Values.LocalScriptInstallId -and $set[1].Values.LocalScriptInstallId.Value -cne $Journal.Target.Id) -or
            ($set[2].Values.Url -and $set[2].Values.Url.Value -cne $url) -or
            ($set[2].Values.PublicKey -and $set[2].Values.PublicKey.Value -cnotin @($oldKey,$Journal.Target.PublicKey))) {
            throw 'foreign_registration'
        }
    }
}

function Repair-OlsInterruptedTransaction($Paths,[switch]$Synthetic) {
    $journal = Read-OlsLocalJson (Join-Path $Paths.State 'transaction.json')
    if (!$journal) { return }
    if ($journal.Schema -ne 1 -or $journal.Operation -cnotin 'install','remove' -or
        $journal.Phase -cnotin 'applying','committed' -or $journal.HadProgramDirectory -isnot [bool]) { throw 'local_state_invalid' }
    Assert-OlsOwner $journal.Target
    if ($journal.Previous) {
        Assert-OlsOwner $journal.Previous
        if ($journal.Previous.Id -cne $journal.Target.Id) { throw 'local_state_invalid' }
    }
    $dirs = Get-OlsTransactionPaths $Paths $journal.Target.Id
    if (!$Synthetic) { Assert-OlsIdle $Paths; Assert-OlsNativeRegistration; Assert-OlsNoMsi }
    if ($journal.Phase -ceq 'applying') {
        Assert-OlsRecoveryRegistration $Paths $journal
        $restoreBackup = [IO.Directory]::Exists($dirs.Backup)
        if ([IO.Directory]::Exists($Paths.Install) -and ($restoreBackup -or !$journal.HadProgramDirectory)) {
            $staged = Join-Path $Paths.Install 'OLS.AddIn.vsto'
            if ($journal.Operation -cne 'install' -or (Get-OlsSha256 (Assert-OlsRegularFile $staged).FullName) -cne
                $journal.Target.DeploymentSha256) { throw 'transaction_recovery_required' }
            Remove-OlsProgramInventory $Paths.Install
        }
        if ($restoreBackup) {
            Assert-OlsProgramInventory $dirs.Backup
            [IO.Directory]::Move($dirs.Backup,$Paths.Install)
        } elseif ($journal.HadProgramDirectory -and ![IO.Directory]::Exists($Paths.Install)) { throw 'transaction_recovery_required' }
        Restore-OlsSnapshot $journal.Target.Id $journal.Registry
        if ($journal.Previous) { Write-OlsLocalJson $dirs.Owner $journal.Previous }
        else { [IO.File]::Delete($dirs.Owner) }
    }
    Remove-OlsProgramInventory $dirs.Backup
    Remove-OlsProgramInventory $dirs.Stage
    [IO.File]::Delete($dirs.Journal)
}

function Invoke-OlsLocalTransaction($Paths,$Previous,$Target,[ValidateSet('install','remove')][string]$Operation,
    [switch]$Synthetic) {
    Assert-OlsOwner $Target
    $dirs = Get-OlsTransactionPaths $Paths $Target.Id
    if ([IO.File]::Exists($dirs.Journal) -or [IO.Directory]::Exists($dirs.Backup)) { throw 'transaction_recovery_required' }
    Assert-OlsProgramInventory $Paths.Install
    if ($Operation -eq 'install') {
        Assert-OlsProgramInventory $dirs.Stage
        if ((Get-OlsSha256 (Assert-OlsRegularFile (Join-Path $dirs.Stage 'OLS.AddIn.vsto')).FullName) -cne $Target.DeploymentSha256) {
            throw 'payload_hash_mismatch'
        }
    }
    if (!$Synthetic) { Assert-OlsIdle $Paths; Assert-OlsNativeRegistration; Assert-OlsNoMsi }
    $journal = [ordered]@{
        Schema=1;Phase='applying';Operation=$Operation;Target=$Target;Previous=$Previous
        HadProgramDirectory=[IO.Directory]::Exists($Paths.Install)
        Registry=@(Read-OlsSnapshot $Target.Id)
    }
    Write-OlsLocalJson $dirs.Journal $journal
    try {
        Clear-OlsRegistryInstall $Target.Id
        if (!$Synthetic) { Assert-OlsIdle $Paths }
        if ($journal.HadProgramDirectory) { [IO.Directory]::Move($Paths.Install,$dirs.Backup) }
        if ($Operation -eq 'install') {
            [IO.Directory]::Move($dirs.Stage,$Paths.Install)
            Set-OlsRegistryInstall $Paths $Target
            Confirm-OlsRegistryInstall $Paths $Target
            Write-OlsLocalJson $dirs.Owner $Target
        } else {
            Confirm-OlsRegistryInstall $Paths $Target -Removed
            [IO.File]::Delete($dirs.Owner)
        }
        $journal.Phase = 'committed'
        Write-OlsLocalJson $dirs.Journal $journal
    }
    catch {
        Repair-OlsInterruptedTransaction $Paths -Synthetic:$Synthetic
        throw
    }
    Repair-OlsInterruptedTransaction $Paths -Synthetic:$Synthetic
}
