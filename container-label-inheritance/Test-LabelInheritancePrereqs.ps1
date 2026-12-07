<#
.SYNOPSIS
  Read-only pre-check for "team label -> default library label" scenario.
  Verifies tenant, label, label policy and (optionally) a test team site.

.DESCRIPTION
  Checks:
    1. Entra ID    : Group.Unified setting exists, EnableMIPLabels = True
    2. SharePoint  : EnableAIPIntegration = True, PDF labeling (info)
    3. Purview     : label exists, scopes File + Site + UnifiedGroup,
                     encryption vs. co-authoring
    4. Label policy: label is published, container-mandatory,
                     default labels, downgrade justification (info)
    5. Test site   : (optional) site label matches, library defaults set, no IRM

  The script changes nothing.

.REQUIREMENTS
  PowerShell 7.x
  Modules: Microsoft.Graph.Beta.Identity.DirectoryManagement,
           Microsoft.Online.SharePoint.PowerShell,
           ExchangeOnlineManagement
           PnP.PowerShell (only if -TestSiteUrl is used; needs your own Entra app -> -PnPClientId)
  Roles  : Global Reader / Groups Admin (Graph read), SharePoint Admin,
           Compliance Admin or Information Protection Admin

.EXAMPLE
  .\Test-LabelInheritancePrereqs.ps1 -TenantName contoso -LabelName "Confidential"

.EXAMPLE
  .\Test-LabelInheritancePrereqs.ps1 -TenantName contoso -LabelName "Confidential" `
      -TestSiteUrl "https://contoso.sharepoint.com/sites/Internal" -PnPClientId "<app-id>"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $TenantName,     # "contoso" for contoso.onmicrosoft.com
    [Parameter(Mandatory)] [string] $LabelName,      # display name or GUID of the label
    [string] $TestSiteUrl,                           # optional: a team site created with the label
    [string] $PnPClientId                            # required together with -TestSiteUrl
)

$ErrorActionPreference = "Stop"
$results = [System.Collections.Generic.List[object]]::new()

function Add-Result {
    param([string]$Area, [string]$Check, [ValidateSet("PASS","FAIL","WARN","INFO")] [string]$Status, [string]$Detail)
    $results.Add([pscustomobject]@{ Area = $Area; Check = $Check; Status = $Status; Detail = $Detail })
}

function Get-PolicySetting {
    # Label policy settings come as strings like "[siteandgroupmandatory, true]"
    param($Policy, [string]$Key)
    foreach ($s in @($Policy.Settings)) {
        if ($s -match "^\[\s*$([regex]::Escape($Key))\s*,\s*(.+?)\s*\]$") { return $Matches[1] }
    }
    return $null
}

# ---------------------------------------------------------------------------
# 1. Entra ID - EnableMIPLabels
# ---------------------------------------------------------------------------
try {
    Connect-MgGraph -Scopes "Directory.Read.All" -NoWelcome
    $grpSetting = Get-MgBetaDirectorySetting | Where-Object DisplayName -eq "Group.Unified"

    if (-not $grpSetting) {
        Add-Result "Entra ID" "Group.Unified directory setting" "FAIL" "Setting does not exist - create it from the template, then set EnableMIPLabels=True"
    } else {
        Add-Result "Entra ID" "Group.Unified directory setting" "PASS" "Exists"
        $mip = ($grpSetting.Values | Where-Object Name -eq "EnableMIPLabels").Value
        if ($mip -eq "True") {
            Add-Result "Entra ID" "EnableMIPLabels" "PASS" "True"
        } else {
            Add-Result "Entra ID" "EnableMIPLabels" "FAIL" "Value: '$mip' - must be True, then run Execute-AzureADLabelSync once"
        }
    }
} catch {
    Add-Result "Entra ID" "Graph connection / query" "FAIL" $_.Exception.Message
}

# ---------------------------------------------------------------------------
# 2. SharePoint Online - tenant settings
# ---------------------------------------------------------------------------
try {
    Connect-SPOService -Url "https://$TenantName-admin.sharepoint.com"
    $spoTenant = Get-SPOTenant

    if ($spoTenant.EnableAIPIntegration) {
        Add-Result "SharePoint" "EnableAIPIntegration (labels for Office files)" "PASS" "True"
    } else {
        Add-Result "SharePoint" "EnableAIPIntegration (labels for Office files)" "FAIL" "False - no 'Default sensitivity labels' option in libraries. Fix: Set-SPOTenant -EnableAIPIntegration `$true"
    }

    if ($null -ne $spoTenant.EnableSensitivityLabelforPDF) {
        $pdfStatus = if ($spoTenant.EnableSensitivityLabelforPDF) { "PASS" } else { "WARN" }
        Add-Result "SharePoint" "PDF labeling in SharePoint" $pdfStatus "EnableSensitivityLabelforPDF = $($spoTenant.EnableSensitivityLabelforPDF)"
    }
} catch {
    Add-Result "SharePoint" "SPO connection / query" "FAIL" $_.Exception.Message
}

# ---------------------------------------------------------------------------
# 3. + 4. Purview - label, co-authoring, label policy
# ---------------------------------------------------------------------------
$label = $null
try {
    Connect-IPPSSession -ShowBanner:$false
    $label = Get-Label -Identity $LabelName

    Add-Result "Purview label" "Label exists" "PASS" "$($label.DisplayName) (GUID $($label.ImmutableId))"

    # Scopes
    $ct = [string]$label.ContentType
    $hasFile  = $ct -match "File"
    $hasSite  = $ct -match "Site"
    $hasGroup = $ct -match "UnifiedGroup"
    if ($hasFile -and $hasSite -and $hasGroup) {
        Add-Result "Purview label" "Scopes Files + Groups & sites" "PASS" $ct
    } else {
        Add-Result "Purview label" "Scopes Files + Groups & sites" "FAIL" "ContentType = '$ct' - label needs Files & other data assets AND Groups & sites"
    }

    # Encryption vs. co-authoring
    $coauth = (Get-PolicyConfig).EnableLabelCoauth
    if ($label.EncryptionEnabled) {
        if ($coauth) {
            Add-Result "Purview label" "Encryption + co-authoring" "PASS" "Label encrypts, co-authoring for encrypted files is on"
        } else {
            Add-Result "Purview label" "Encryption + co-authoring" "WARN" "Label encrypts but co-authoring is off - delays with File > Save As. Fix: Set-PolicyConfig -EnableLabelCoauth `$true (review prerequisites first)"
        }
    } else {
        Add-Result "Purview label" "Encryption" "INFO" "Label does not encrypt (co-authoring setting: $coauth)"
    }

    # Label policy
    $labelIds = @($label.Name, $label.DisplayName, [string]$label.Guid, [string]$label.ImmutableId) | Where-Object { $_ }
    $policies = Get-LabelPolicy | Where-Object {
        $p = $_; @($p.Labels) | Where-Object { $labelIds -contains [string]$_ }
    }

    if (-not $policies) {
        Add-Result "Label policy" "Label is published" "FAIL" "No label policy contains this label"
    } else {
        foreach ($pol in $policies) {
            $scope = @()
            if ($pol.ExchangeLocation)      { $scope += "Users: $(@($pol.ExchangeLocation) -join ', ')" }
            if ($pol.ModernGroupLocation)   { $scope += "Groups: $(@($pol.ModernGroupLocation) -join ', ')" }
            Add-Result "Label policy" "Published in '$($pol.Name)'" "PASS" ($scope -join " | ")

            $mand = Get-PolicySetting $pol "siteandgroupmandatory"
            if ($mand -eq "true") {
                Add-Result "Label policy" "[$($pol.Name)] Label required for groups & sites" "PASS" "true"
            } else {
                Add-Result "Label policy" "[$($pol.Name)] Label required for groups & sites" "WARN" "Not required - teams can be created without a label (their libraries get no default)"
            }

            $defSite = Get-PolicySetting $pol "siteandgroupdefaultlabelid"
            Add-Result "Label policy" "[$($pol.Name)] Default label for groups & sites" "INFO" $(if ($defSite) { $defSite } else { "none" })

            $defDoc = Get-PolicySetting $pol "defaultlabelid"
            Add-Result "Label policy" "[$($pol.Name)] Default label for documents" "INFO" $(if ($defDoc) { "$defDoc (library default overrides it if lower priority)" } else { "none" })

            $downg = Get-PolicySetting $pol "requiredowngradejustification"
            Add-Result "Label policy" "[$($pol.Name)] Justification for downgrade" "INFO" $(if ($downg) { $downg } else { "not set" })
        }
    }
} catch {
    Add-Result "Purview" "IPPS connection / label query" "FAIL" $_.Exception.Message
}

# ---------------------------------------------------------------------------
# 5. Optional - test team site
# ---------------------------------------------------------------------------
if ($TestSiteUrl) {
    try {
        $site = Get-SPOSite -Identity $TestSiteUrl
        $siteLabel = [string]$site.SensitivityLabel
        if (-not $siteLabel) {
            Add-Result "Test site" "Site label" "FAIL" "Site has no container label"
        } elseif ($label -and ($siteLabel -eq [string]$label.ImmutableId -or $siteLabel -eq [string]$label.Guid)) {
            Add-Result "Test site" "Site label" "PASS" "Matches '$($label.DisplayName)'"
        } else {
            Add-Result "Test site" "Site label" "WARN" "Site label $siteLabel differs from checked label"
        }
    } catch {
        Add-Result "Test site" "Get-SPOSite" "FAIL" $_.Exception.Message
    }

    if (-not $PnPClientId) {
        Add-Result "Test site" "Library defaults" "INFO" "Skipped - provide -PnPClientId to check library defaults"
    } else {
        try {
            Connect-PnPOnline -Url $TestSiteUrl -ClientId $PnPClientId -Interactive
            $excluded = @("Site Assets", "Style Library", "Form Templates", "Site Pages", "Preservation Hold Library")
            $libs = Get-PnPList -Includes DefaultSensitivityLabelForLibrary, IrmEnabled |
                Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden -and $_.Title -notin $excluded }

            foreach ($lib in $libs) {
                $def = [string]$lib.DefaultSensitivityLabelForLibrary
                if ($lib.IrmEnabled) {
                    Add-Result "Test site" "Library '$($lib.Title)'" "FAIL" "IRM is enabled - default sensitivity label not possible"
                } elseif (-not $def) {
                    Add-Result "Test site" "Library '$($lib.Title)'" "FAIL" "No default sensitivity label set"
                } elseif ($def -eq $siteLabel) {
                    Add-Result "Test site" "Library '$($lib.Title)'" "PASS" "Default label matches site label"
                } else {
                    Add-Result "Test site" "Library '$($lib.Title)'" "WARN" "Default label $def differs from site label $siteLabel"
                }
            }
        } catch {
            Add-Result "Test site" "PnP connection / library query" "FAIL" $_.Exception.Message
        }
    }
}

# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------
$colors = @{ PASS = "Green"; FAIL = "Red"; WARN = "Yellow"; INFO = "Cyan" }
Write-Host "`n===== Label inheritance pre-check =====`n"
foreach ($r in $results) {
    Write-Host ("[{0}] {1} - {2}" -f $r.Status, $r.Area, $r.Check) -ForegroundColor $colors[$r.Status]
    if ($r.Detail) { Write-Host "       $($r.Detail)" }
}

$fail = @($results | Where-Object Status -eq "FAIL").Count
$warn = @($results | Where-Object Status -eq "WARN").Count
Write-Host "`nSummary: $fail FAIL, $warn WARN" -ForegroundColor $(if ($fail) { "Red" } elseif ($warn) { "Yellow" } else { "Green" })

$csv = Join-Path $PWD "LabelPrecheck_$(Get-Date -Format yyyyMMdd_HHmm).csv"
$results | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
Write-Host "Report: $csv"
