#Requires -Version 7.2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'InstallerPathAudit.ps1')

$cases = @(
    @{ Name='Generic absolute path'; File='OLS.Core.dll'; Text='E:\TempProject\Source\Compile.cs'; Expected=$true }
    @{ Name='Forward slash path'; File='OLS.Core.dll'; Text='Q:/SampleBuild/Sources/Compile.cs'; Expected=$true }
    @{ Name='Personal directory'; File='OLS.Core.dll'; Text=('T:'+'\Users\fixture\'); Expected=$true }
    @{ Name='UNC path'; File='OLS.Core.dll'; Text='\\sample-host\share\stage\candidate.dll'; Expected=$true }
    @{ Name='Relative OneDrive'; File='OLS.Core.dll'; Text=('OneDrive'+' - Example Team\docs\source'); Expected=$true }
    @{ Name='Custom marker'; File='OLS.Core.dll'; Text='payload Contains_PrivateFixture'; Marker='PrivateFixture'; Expected=$true }
    @{ Name='Custom normalized marker'; File='OLS.Core.dll'; Text='prefix sample\marker end'; Marker='sample/marker'; Expected=$true }
    @{ Name='Office PDB'; File='Microsoft.Office.Tools.Common.v4.0.Utilities.dll'; Text='f:\dd\trinity\appnet\fx\office\nopia\utilities\common\objr\i386\Microsoft.Office.Tools.Common.v4.0.Utilities.pdb'; Expected=$false }
    @{ Name='Office build reference'; File='Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll'; Text='f:\dd\tools\devdiv\FinalPublicKey.snk'; Expected=$false }
    @{ Name='Wrong owner for vendor path'; File='OLS.Core.dll'; Text='f:\dd\tools\devdiv\FinalPublicKey.snk'; Expected=$true }
    @{ Name='OpenSSL source path'; File='ols_sqlcipher_x64.dll'; Text='Z:\openssl-3.5.9\crypto\err\err_local.h'; Expected=$false }
    @{ Name='Unexpected OpenSSL path'; File='ols_sqlcipher_x64.dll'; Text='Y:\fixture\OpenSSL\private.c'; Expected=$true }
    @{ Name='Authenticode URL'; File='OLS.Worker.exe'; Text='https://example.test/runtime/launch'; Expected=$false }
    @{ Name='File URI'; File='OLS.Core.dll'; Text='file://sample-host/share/stage/fixture.dll'; Expected=$true }
    @{ Name='Relative path'; File='OLS.Core.dll'; Text='src\OLS.Core\Compiler.cs'; Expected=$false }
    @{ Name='Assembly identity'; File='OLS.Core.dll'; Text='OLS.Core, Version=1.0.0.0'; Expected=$false }
)
foreach ($case in $cases) {
    if ((Test-OlsInstallerDevelopmentPath $case.File $case.Text @($case.Marker)) -ne $case.Expected) {
        throw "Path case failed: $($case.Name)"
    }
}
Write-Output "PASS $($cases.Count) installer path cases"
