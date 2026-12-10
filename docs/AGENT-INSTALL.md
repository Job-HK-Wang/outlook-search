# Install OLS with Windows PowerShell

The portable package requires Windows x64, classic Outlook x64, .NET Framework 4.8 or later, the x64 VSTO Runtime 10.0.60828 or later, and the x64 .NET 10 runtime. With these already installed, the setup runs for the current Windows account using 64-bit Windows PowerShell 5.1. It uses framework signing APIs and a local code-signing certificate.

## Install

For the verified 1.0.3 preview, sign in to GitHub and download **ols-portable-1.0.3-Windows-x64** from [the Windows Actions run](https://github.com/Job-HK-Wang/outlook-search/actions/runs/48231204321). Extract the outer ZIP, and keep the inner payload ZIP and its .sha256 file together in the source directory that contains scripts. Use [the matching source snapshot](https://github.com/Job-HK-Wang/outlook-search/archive/ebc580f7bc95a05eda503e36b08ef4f469184579.zip). Run the commands from the source directory in a regular 64-bit Windows PowerShell window. Save drafts and close Outlook and OLS normally. Substitute the verified digest from the publisher's release metadata or another trusted channel. On Windows the file hash itself can be read without opening the ZIP.

```powershell
.\scripts\Install-OlsLocal.ps1 -Preflight
Get-FileHash .\OLS-x64-1.0.3-portable-payload.zip -Algorithm SHA256
.\scripts\Install-OlsLocal.ps1 -ZipPath .\OLS-x64-1.0.3-portable-payload.zip -ExpectedSha256 '<verified SHA-256>'
```

If a portable Pre-release exists, `-ReleaseTag v1.0.3-portable.1` can fetch the matching public assets and verify both against GitHub release metadata. In case of GitHub rate limiting, use the browser and the local ZIP command above. Preflight lists official download locations for missing prerequisites. The scripts honor PowerShell and Outlook policies. If policy blocks local signing or scoped VSTO trust, contact your IT administrator or use a compatible officially signed installer when available.

An existing MSI installation owns the same program directory. In that case, use its uninstall option that keeps data before switching to the scripts. Open Outlook after installation and press the OLS search button from the ribbon. Stop if Outlook shows a security or access prompt.

After opening the OLS pane, follow the [Traditional Chinese operation video and guide](USAGE.md) to search, filter, locate a message and restore the Outlook list.

## Repair, remove or switch installers

Use the same verified ZIP and add `-Repair` to replace and re-sign the program files. The installer reads back the Outlook registration and scoped VSTO trust in a separate 64-bit PowerShell process, using the local Windows registry provider to catch projected views. If preflight reports `registry_views_differ`, use a PowerShell window opened from your normal Windows desktop. It restores the prior program and registry values if the change fails.

The installer manages these current-user keys and the program directory at `%LOCALAPPDATA%\Programs\OutlookLocalSearch`.

| Key | Values |
|---|---|
| `HKCU\Software\Microsoft\Office\Outlook\Addins\OLS.AddIn` | Manifest URL, load behavior, name and description |
| `HKCU\Software\Microsoft\VSTO\Security\Inclusion\{guid}` | Exact manifest URL and the local signer's public key |
| `HKCU\Software\OutlookLocalSearch\Setup` | `InstallMode` and the script installation ID |

The local certificate is stored in `CurrentUser\My`. Both VSTO manifests are signed with its SHA-256 key. The expected chain status for a locally created signer is `local_self_signed`. The certificate is trusted for the exact manifest through the scoped VSTO inclusion. The installer leaves the Windows Root stores alone.

In OLS, select **還原清單** first if central filtering is active. Close Outlook normally, then run `.\scripts\Uninstall-OlsLocal.ps1` to remove the program files, add-in registration, and scoped trust. To also remove the matching local certificate, add `-RemoveCert` on the same command. The encrypted index and settings remain in `%LOCALAPPDATA%\OutlookLocalSearch` for a future install. `-PurgeData` permanently removes recognized OLS data after a clean shutdown, a view recovery check and two confirmations.

## Ask your Agent

> Use the OLS [installation skill](../.agents/skills/install-ols/SKILL.md) to check my classic Outlook x64 prerequisites and verify the portable ZIP. Ask me to close Outlook and approve the local installation before making changes. Leave corporate policy and my mailbox data alone.
