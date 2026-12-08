<#
.SYNOPSIS
  Azure Automation runbook: sets the team/site sensitivity label as the default
  sensitivity label on the document libraries of Teams sites and Teams channel sites
  ("emulated label inheritance").

.DESCRIPTION
  - Authenticates with the Automation Account's system-assigned managed identity
    (needs SharePoint application permission Sites.FullControl.All).
  - Covers team sites (GROUP#0) and private/shared channel sites (TEAMCHANNEL#0/#1).
  - Incremental mode (default): only sites whose content changed in the last
    LookbackMinutes (new teams, new channels, new libraries).
  - Full mode (FullSync = $true): all sites, e.g. weekly. To pick up team label changes,
    run it with EnforceMatch = $true (otherwise an existing, outdated default is kept).
  - DryRun = $true: only reports what would change.

.PARAMETER TenantName
  "contoso" for contoso.onmicrosoft.com

.PARAMETER LookbackMinutes
  Incremental window. Use a value larger than the schedule interval (30 min -> 90).

.PARAMETER FullSync
  Process all team/channel sites regardless of last change.

.PARAMETER EnforceMatch
  Also overwrite library defaults that differ from the site label.
  $false = only fill libraries without a default (respects owner choices).

.PARAMETER DryRun
  Report only, change nothing.

.NOTES
  Runtime: PowerShell 7.4 runtime environment with PnP.PowerShell (3.x).
  Read-only test first: DryRun = $true.
#>

param(
    [Parameter(Mandatory = $true)] [string] $TenantName,
    [int]  $LookbackMinutes = 90,
    [bool] $FullSync        = $false,
    [bool] $EnforceMatch    = $false,
    [bool] $DryRun          = $true
)

$ErrorActionPreference = "Stop"

$adminUrl  = "https://$TenantName-admin.sharepoint.com"
$templates = @("GROUP#0", "TEAMCHANNEL#0", "TEAMCHANNEL#1")
$excludedLibraries = @("Site Assets", "Style Library", "Form Templates", "Site Pages",
                       "Preservation Hold Library", "Teams Wiki Data")

$stats = [ordered]@{ SitesChecked = 0; SitesSkippedNoLabel = 0; LibrariesSet = 0; LibrariesOk = 0;
                     LibrariesSkippedDifferent = 0; LibrariesIrm = 0; Errors = 0 }

Write-Output "Mode: $(if ($FullSync) {'FULL'} else {"INCREMENTAL ($LookbackMinutes min)"}) | EnforceMatch: $EnforceMatch | DryRun: $DryRun"

# --- Collect candidate sites ------------------------------------------------
Connect-PnPOnline -Url $adminUrl -ManagedIdentity

$cutoff = (Get-Date).ToUniversalTime().AddMinutes(-$LookbackMinutes)
$candidates = foreach ($t in $templates) {
    Get-PnPTenantSite -Template $t | Where-Object {
        $FullSync -or ($_.LastContentModifiedDate.ToUniversalTime() -ge $cutoff)
    }
}
$candidates = @($candidates | Sort-Object Url -Unique)
Write-Output "Candidate sites: $($candidates.Count)"

# --- Process sites ------------------------------------------------------------
foreach ($c in $candidates) {
    $stats.SitesChecked++
    try {
        # single-site call returns full properties incl. SensitivityLabel
        Connect-PnPOnline -Url $adminUrl -ManagedIdentity
        $site    = Get-PnPTenantSite -Identity $c.Url
        $labelId = [string]$site.SensitivityLabel

        if ([string]::IsNullOrWhiteSpace($labelId) -or $labelId -eq "00000000-0000-0000-0000-000000000000") {
            $stats.SitesSkippedNoLabel++
            Write-Output "NOLABEL: $($c.Url)"
            continue
        }

        Connect-PnPOnline -Url $c.Url -ManagedIdentity
        $libraries = Get-PnPList -Includes DefaultSensitivityLabelForLibrary, IrmEnabled |
            Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden -and $_.Title -notin $excludedLibraries }

        foreach ($lib in $libraries) {
            $current = [string]$lib.DefaultSensitivityLabelForLibrary

            if ($lib.IrmEnabled) {
                $stats.LibrariesIrm++
                Write-Warning "IRM enabled, cannot set default: $($c.Url) [$($lib.Title)]"
                continue
            }
            if ($current -eq $labelId) { $stats.LibrariesOk++; continue }
            if ($current -and -not $EnforceMatch) {
                $stats.LibrariesSkippedDifferent++
                Write-Output "SKIP (different default $current): $($c.Url) [$($lib.Title)]"
                continue
            }

            if ($DryRun) {
                Write-Output "DRYRUN would set $labelId : $($c.Url) [$($lib.Title)]"
            } else {
                Set-PnPList -Identity $lib -DefaultSensitivityLabelForLibrary $labelId | Out-Null
                Write-Output "SET $labelId : $($c.Url) [$($lib.Title)]"
            }
            $stats.LibrariesSet++
        }
    }
    catch {
        # e.g. site still provisioning right after team creation -> next run catches it
        $stats.Errors++
        Write-Warning "ERROR $($c.Url): $($_.Exception.Message)"
    }
}

Write-Output "----- Summary -----"
$stats.GetEnumerator() | ForEach-Object { Write-Output ("{0}: {1}" -f $_.Key, $_.Value) }
