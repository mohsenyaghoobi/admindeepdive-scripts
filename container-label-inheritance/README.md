# Emulated container label inheritance for Microsoft Teams

Scripts from the Admin Deep Dive article
[Your Team Is Labeled. Your Files Aren't. Here's the Fix.](https://admindeepdive.com/2026/12/07/your-team-is-labeled-your-files-arent/)

An Azure Automation runbook reads the sensitivity label of every team site and private or shared channel site
and sets it as the default sensitivity label on each document library of that site.

| File | Purpose |
|---|---|
| `Test-LabelInheritancePrereqs.ps1` | Read-only check of the tenant, label and label policy prerequisites |
| `Grant-ManagedIdentitySharePoint.ps1` | One-time grant of SharePoint `Sites.FullControl.All` to the Automation account's managed identity |
| `Invoke-LibraryLabelSync.ps1` | The runbook (PowerShell 7.4 runtime environment with PnP.PowerShell 3.x) |

Start with `DryRun = $true` and read the output before you let it change anything.
Tested in a lab tenant in December 2026. Use at your own risk and test in your own environment first.

Author: Mohsen Yaghoobi, https://admindeepdive.com | License: MIT
