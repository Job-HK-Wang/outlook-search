---
name: install-ols
description: Install, repair, or remove the Outlook Local Search portable package on Windows with classic Outlook x64 under the current Windows account.
---

# Install OLS

Use the scripts from the OLS project and the matching release as described in the [installation guide](../../../docs/AGENT-INSTALL.md). Run the preflight in 64-bit Windows PowerShell 5.1. Verify the ZIP SHA-256 against the publisher's release metadata or the expected digest the user obtained through a trusted channel.

Before changing the installation, ask the user to save drafts and close Outlook normally. Check that Outlook and the Worker have exited. Obtain approval for the scoped local signing certificate, Outlook registration, and VSTO trust. Leave the system root stores and Windows or Office policy alone. If a policy or a security prompt blocks the operation, stop and report the fixed reason. For missing prerequisites, point to the official Microsoft links from preflight.

Keep the mailbox and index unopened. For removal, ask the user to restore the central Outlook view first if the script reports `view_recovery_pending`. Keep OLS data by default. Only use `-PurgeData` for explicitly requested permanent removal. Preserve its two confirmations. After installation, have the user reopen Outlook and report the ribbon add-in result. Share fixed reason codes and measured times without mailbox contents, paths, or certificate details.
