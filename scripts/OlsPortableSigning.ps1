#Requires -Version 5.1
$OlsDsig = 'http://www.w3.org/2000/09/xmldsig#'
$OlsCsp = 'Microsoft Enhanced RSA and AES Cryptographic Provider'
$OlsLocalSigner = 'CN=OLS Local User Signing'

function Read-OlsManifest([string]$Path) {
    if ((Assert-OlsRegularFile $Path).Length -gt 256KB) { throw 'vsto_manifest_invalid' }
    $settings = [Xml.XmlReaderSettings]::new()
    $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $settings.MaxCharactersInDocument = 262144
    $reader = [Xml.XmlReader]::Create($Path,$settings)
    try {
        $doc = [Xml.XmlDocument]::new()
        $doc.PreserveWhitespace = $true
        $doc.XmlResolver = $null
        $doc.Load($reader)
        return ,$doc
    } finally { $reader.Dispose() }
}

function Get-OlsSingleXmlNode($Parent,[string]$XPath) {
    $nodes = @($Parent.SelectNodes($XPath))
    if ($nodes.Count -ne 1) { throw 'vsto_manifest_invalid' }
    return ,$nodes[0]
}

function Save-OlsManifest($Document,[string]$Path) {
    $settings = [Xml.XmlWriterSettings]::new()
    $settings.Encoding = [Text.UTF8Encoding]::new($false)
    $settings.NewLineHandling = [Xml.NewLineHandling]::None
    $writer = [Xml.XmlWriter]::Create($Path,$settings)
    try { $Document.Save($writer) } finally { $writer.Dispose() }
}

function Set-OlsDependencyHash($Entry,[string]$Path) {
    $hash = Get-OlsSingleXmlNode $Entry "./*[local-name()='hash']"
    $method = Get-OlsSingleXmlNode $hash "./*[local-name()='DigestMethod']"
    $transform = Get-OlsSingleXmlNode $hash "./*[local-name()='Transforms']/*[local-name()='Transform']"
    if ($method.NamespaceURI -cne $OlsDsig -or $method.Algorithm -cne ($OlsDsig+'sha256') -or
        $transform.NamespaceURI -cne $OlsDsig -or $transform.Algorithm -cne 'urn:schemas-microsoft-com:HashTransforms.Identity') {
        throw 'vsto_manifest_invalid'
    }
    $value = Get-OlsSingleXmlNode $hash "./*[local-name()='DigestValue']"
    if ($value.NamespaceURI -cne $OlsDsig) { throw 'vsto_manifest_invalid' }
    $stream = [IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)
    $sha256 = [Security.Cryptography.SHA256]::Create()
    try {
        $value.InnerText = [Convert]::ToBase64String($sha256.ComputeHash($stream))
        $Entry.SetAttribute('size',$stream.Length.ToString([Globalization.CultureInfo]::InvariantCulture))
    }
    finally { $sha256.Dispose(); $stream.Dispose() }
}

function Get-OlsUnsignedManifests([string]$Directory,[string]$Version) {
    $app = Read-OlsManifest (Join-Path $Directory 'OLS.AddIn.dll.manifest')
    $vsto = Read-OlsManifest (Join-Path $Directory 'OLS.AddIn.vsto')
    foreach ($doc in $app,$vsto) {
        if ($doc.DocumentElement.LocalName -cne 'assembly' -or
            $doc.DocumentElement.NamespaceURI -cne 'urn:schemas-microsoft-com:asm.v1' -or
            $doc.SelectSingleNode("//*[local-name()='Signature' or local-name()='publisherIdentity' or local-name()='deploymentProvider' or local-name()='subscription' or local-name()='file']")) {
            throw 'vsto_manifest_invalid'
        }
        $id = Get-OlsSingleXmlNode $doc "/*/*[local-name()='assemblyIdentity']"
        $id.SetAttribute('version',"$Version.0")
        $id.SetAttribute('publicKeyToken','0000000000000000')
    }
    $appId = Get-OlsSingleXmlNode $app "/*/*[local-name()='assemblyIdentity']"
    $vstoId = Get-OlsSingleXmlNode $vsto "/*/*[local-name()='assemblyIdentity']"
    $extension = Get-OlsSingleXmlNode $app "//*[local-name()='appAddIn']"
    $entryPoint = Get-OlsSingleXmlNode $app "//*[local-name()='entryPoint' and @class]"
    $deployment = Get-OlsSingleXmlNode $vsto "/*/*[local-name()='deployment']"
    if ($appId.name -cne 'OLS.AddIn.dll' -or $vstoId.name -cne 'OLS.AddIn.vsto' -or
        $extension.NamespaceURI -cne 'urn:schemas-microsoft-com:vsto.v4' -or $extension.keyName -cne 'OLS.AddIn' -or
        $extension.application -cne 'Outlook' -or $entryPoint.class -cne 'OLS.AddIn.ThisAddIn' -or
        $deployment.install -cne 'false') { throw 'vsto_manifest_invalid' }
    $deps = @($app.SelectNodes('//*[@codebase]'))
    if ($deps.Count -ne $OlsLibraries.Count -or @(Compare-Object $OlsLibraries @($deps | ForEach-Object codebase) -CaseSensitive).Count) {
        throw 'vsto_manifest_invalid'
    }
    foreach ($dep in $deps) {
        if ($dep.dependencyType -cne 'install') { throw 'vsto_manifest_invalid' }
        $file = Join-Path $Directory $dep.codebase
        $id = Get-OlsSingleXmlNode $dep "./*[local-name()='assemblyIdentity']"
        $assembly = [Reflection.AssemblyName]::GetAssemblyName($file)
        if ($id.name -cne $assembly.Name) { throw 'vsto_manifest_invalid' }
        $id.SetAttribute('version',$assembly.Version.ToString())
        $token = $assembly.GetPublicKeyToken()
        if ($token.Length) {
            $id.SetAttribute('publicKeyToken',[BitConverter]::ToString($token).Replace('-',''))
        } else { $id.RemoveAttribute('publicKeyToken') }
        if ($dep.codebase -ceq 'OLS.AddIn.dll') {
            $entryId = Get-OlsSingleXmlNode $entryPoint "./*[local-name()='assemblyIdentity']"
            $entryId.SetAttribute('version',$assembly.Version.ToString())
        }
        Set-OlsDependencyHash $dep $file
    }
    $vstoEntry = Get-OlsSingleXmlNode $vsto "//*[@codebase]"
    if ($vstoEntry.codebase -cne 'OLS.AddIn.dll.manifest' -or $vstoEntry.dependencyType -cne 'install') {
        throw 'vsto_manifest_invalid'
    }
    [pscustomobject]@{App=$app;Deployment=$vsto;DeploymentEntry=$vstoEntry}
}

function Update-OlsDeploymentDependency($Pair,[string]$ApplicationFile) {
    $identity = Get-OlsSingleXmlNode $Pair.App "/*/*[local-name()='assemblyIdentity']"
    $dependent = Get-OlsSingleXmlNode $Pair.DeploymentEntry "./*[local-name()='assemblyIdentity']"
    foreach ($name in 'name','version','publicKeyToken','language','processorArchitecture','type') {
        if (!$identity.HasAttribute($name)) { throw 'vsto_manifest_invalid' }
        $dependent.SetAttribute($name,$identity.GetAttribute($name))
    }
    Set-OlsDependencyHash $Pair.DeploymentEntry $ApplicationFile
}

function Get-OlsCmiApi {
    try {
        $native = [Reflection.Assembly]::LoadFrom((Join-Path ([Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()) 'System.Deployment.dll'))
        $name = 'System.Deployment.Internal.CodeSigning.'
        $manifest = $native.GetType($name+'SignedCmiManifest2',$true)
        $signer = $native.GetType($name+'CmiManifestSigner2',$true)
        $flags = $native.GetType($name+'CmiManifestVerifyFlags',$true)
        $binding = [Reflection.BindingFlags]'Instance,NonPublic,Public'
        $api = [pscustomobject]@{
            Manifest=$manifest.GetConstructor($binding,$null,[type[]]@([Xml.XmlDocument],[bool]),$null)
            Signer=$signer.GetConstructor($binding,$null,[type[]]@([Security.Cryptography.AsymmetricAlgorithm],[Security.Cryptography.X509Certificates.X509Certificate2],[bool]),$null)
            Sign=$manifest.GetMethod('Sign',$binding,$null,[type[]]@($signer),$null)
            Verify=$manifest.GetMethod('Verify',$binding,$null,[type[]]@($flags),$null)
            StrongOnly=[Enum]::Parse($flags,'StrongNameOnly')
            Full=[Enum]::Parse($flags,'None')
        }
        if (!$api.Manifest -or !$api.Signer -or !$api.Sign -or !$api.Verify) { throw 'missing_signer' }
        return $api
    } catch { throw 'vsto_signer_unsupported' }
}

function Get-OlsRsaIdentity([Security.Cryptography.RSA]$Key) {
    $parts = $Key.ExportParameters($false)
    [Convert]::ToBase64String($parts.Modulus) + '.' + [Convert]::ToBase64String($parts.Exponent)
}

function ConvertTo-OlsRsaKeyXml($Certificate) {
    $key = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Certificate)
    try {
        $parts = $key.ExportParameters($false)
        '<RSAKeyValue><Modulus>' + [Convert]::ToBase64String($parts.Modulus) +
            '</Modulus><Exponent>' + [Convert]::ToBase64String($parts.Exponent) + '</Exponent></RSAKeyValue>'
    } finally { $key.Dispose() }
}

function Assert-OlsCapiKey($Key) {
    if ($Key -isnot [Security.Cryptography.RSACryptoServiceProvider] -or $Key.PublicOnly -or $Key.KeySize -ne 2048 -or
        $Key.CspKeyContainerInfo.ProviderType -ne 24 -or $Key.CspKeyContainerInfo.ProviderName -cne $OlsCsp -or
        $Key.CspKeyContainerInfo.KeyNumber -ne [Security.Cryptography.KeyNumber]::Signature -or
        $Key.CspKeyContainerInfo.Exportable) { throw 'vsto_key_backend_invalid' }
}

function Get-OlsLocalCertificate([string]$OwnedThumbprint) {
    if ($OwnedThumbprint -match '^[A-F0-9]{40}$') {
        $prior = Get-Item -LiteralPath "Cert:\CurrentUser\My\$OwnedThumbprint" -ErrorAction SilentlyContinue
        if ($prior -and $prior.Subject -ceq $OlsLocalSigner -and $prior.NotBefore -le [DateTime]::Now -and
            $prior.NotAfter -gt [DateTime]::Now.AddDays(14) -and $prior.HasPrivateKey -and
            @($prior.EnhancedKeyUsageList | Where-Object ObjectId -EQ '1.3.6.1.5.5.7.3.3').Count -eq 1) {
            # The framework extension API can wrap a legacy CSP key in an RSACng object.
            $key = $prior.PrivateKey
            try {
                Assert-OlsCapiKey $key
                return [pscustomobject]@{Certificate=$prior;Created=$false}
            } catch {} finally { if ($key) { $key.Dispose() } }
        }
    }
    $cert = New-SelfSignedCertificate -Subject $OlsLocalSigner -FriendlyName 'OLS Local Script signing' `
        -Type CodeSigningCert -Provider $OlsCsp -KeyAlgorithm RSA -KeySpec Signature -KeyLength 2048 `
        -HashAlgorithm SHA256 -KeyExportPolicy NonExportable -CertStoreLocation 'Cert:\CurrentUser\My' -ErrorAction Stop
    [pscustomobject]@{Certificate=$cert;Created=$true}
}

function Test-OlsSignedManifest($Api,$Document,$Certificate) {
    try {
        $signed = $Api.Manifest.Invoke([object[]]@($Document,$true))
        $null = $Api.Verify.Invoke($signed,[object[]]@($Api.StrongOnly))
        $outer = Get-OlsSingleXmlNode $Document "/*/*[local-name()='Signature' and @Id='StrongNameSignature']"
        $license = Get-OlsSingleXmlNode $outer "./*[local-name()='KeyInfo']/*[local-name()='RelData']/*[local-name()='license']"
        $issuer = Get-OlsSingleXmlNode $license "./*[local-name()='issuer']/*[local-name()='Signature' and @Id='AuthenticodeSignature']"
        foreach ($signature in $outer,$issuer) {
            $method = Get-OlsSingleXmlNode $signature "./*[local-name()='SignedInfo']/*[local-name()='SignatureMethod']"
            if ($signature.NamespaceURI -cne $OlsDsig -or $method.Algorithm -cne ($OlsDsig+'rsa-sha256')) { throw 'wrong_algorithm' }
            $public = Get-OlsSingleXmlNode $signature "./*[local-name()='KeyInfo']/*[local-name()='KeyValue']/*[local-name()='RSAKeyValue']"
            $keyXml = ConvertTo-OlsRsaKeyXml $Certificate
            $expected = ([xml]$keyXml).DocumentElement
            if ($public.Modulus -cne $expected.Modulus -or $public.Exponent -cne $expected.Exponent) {
                throw 'wrong_publisher_key'
            }
        }
        $embeddedCert = Get-OlsSingleXmlNode $issuer "./*[local-name()='KeyInfo']/*[local-name()='X509Data']/*[local-name()='X509Certificate']"
        if ($embeddedCert.InnerText -cne [Convert]::ToBase64String($Certificate.RawData)) { throw 'wrong_publisher_certificate' }
        # Independently authenticate the license even when WinTrust reports an untrusted publisher.
        Add-Type -AssemblyName System.Security
        $licenseDocument = [Xml.XmlDocument]::new()
        $licenseDocument.XmlResolver = $null
        $licenseDocument.PreserveWhitespace = $true
        $licenseDocument.LoadXml($license.OuterXml)
        $licenseSignature = [System.Security.Cryptography.Xml.SignedXml]::new($licenseDocument)
        $licenseSignature.LoadXml((Get-OlsSingleXmlNode $licenseDocument "/*/*[local-name()='issuer']/*[local-name()='Signature']"))
        if (!$licenseSignature.CheckSignature($Certificate,$true)) { throw 'publisher_license_invalid' }
        # Full verification also checks Windows publisher trust.
        # A self-signed certificate in My can report an untrusted root. Other errors are fatal.
        try { $null = $Api.Verify.Invoke($signed,[object[]]@($Api.Full)); return 'trusted' }
        catch {
            $cause = $_.Exception.GetBaseException()
            if ($cause -is [Security.Cryptography.CryptographicException] -and
                ('{0:X8}' -f $cause.HResult) -cin '800B0109','800B0004' -and
                $Certificate.Subject -ceq $Certificate.Issuer) {
                $chain = [Security.Cryptography.X509Certificates.X509Chain]::new()
                try {
                    $chain.ChainPolicy.RevocationMode = 'NoCheck'
                    $null = $chain.ChainPolicy.ApplicationPolicy.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.3'))
                    $null = $chain.Build($Certificate)
                    $invalid = @($chain.ChainStatus | Where-Object Status -NE 'UntrustedRoot')
                    if ($chain.ChainElements.Count -eq 1 -and !$invalid.Count) { return 'local_self_signed' }
                } finally { $chain.Dispose() }
            }
            throw
        }
    } catch { throw 'vsto_signature_invalid' }
}

function Set-OlsLocalManifestSignatures([string]$Directory,[string]$Version,$Certificate) {
    $api = Get-OlsCmiApi
    # SignedCmiManifest2 requires the original CSP key, not the extension API's CNG facade.
    $key = $Certificate.PrivateKey
    try {
        Assert-OlsCapiKey $key
        # Certificates returned by the PowerShell provider carry ETS metadata.
        $signer = $api.Signer.Invoke([object[]]@($key.PSObject.BaseObject,$Certificate.PSObject.BaseObject,$true))
        $pair = Get-OlsUnsignedManifests $Directory $Version
        $app = Join-Path $Directory 'OLS.AddIn.dll.manifest'
        $deployment = Join-Path $Directory 'OLS.AddIn.vsto'
        $first = $api.Manifest.Invoke([object[]]@($pair.App,$true))
        $null = $api.Sign.Invoke($first,[object[]]@($signer))
        Save-OlsManifest $pair.App $app
        Update-OlsDeploymentDependency $pair $app
        $second = $api.Manifest.Invoke([object[]]@($pair.Deployment,$true))
        $null = $api.Sign.Invoke($second,[object[]]@($signer))
        Save-OlsManifest $pair.Deployment $deployment
        $appChain = Test-OlsSignedManifest $api (Read-OlsManifest $app) $Certificate
        $deploymentChain = Test-OlsSignedManifest $api (Read-OlsManifest $deployment) $Certificate
        [pscustomobject]@{AppChain=$appChain;DeploymentChain=$deploymentChain;PublicKey=(ConvertTo-OlsRsaKeyXml $Certificate)}
    }
    finally { if ($key) { $key.Dispose() } }
}
