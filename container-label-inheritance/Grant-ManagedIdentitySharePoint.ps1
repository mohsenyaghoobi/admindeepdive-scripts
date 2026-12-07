<#
.SYNOPSIS
  One-time setup: grants the Automation Account's managed identity the
  SharePoint application permission Sites.FullControl.All.

.NOTES
  Run once, interactively, as Global Admin or Privileged Role Admin.
  Requires: Microsoft.Graph.Applications module.
#>

param(
    # Object ID of the Automation Account's system-assigned managed identity
    # (Automation Account -> Identity -> System assigned -> Object (principal) ID)
    [Parameter(Mandatory)] [string] $ManagedIdentityObjectId,
    # Tenant that owns the Automation Account (recommended if your account is a guest elsewhere)
    [string] $TenantId
)

$connect = @{ Scopes = "AppRoleAssignment.ReadWrite.All", "Application.Read.All"; NoWelcome = $true }
if ($TenantId) { $connect.TenantId = $TenantId }
Connect-MgGraph @connect

# Office 365 SharePoint Online (first-party app)
$spoSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0ff1-ce00-000000000000'"
$role  = $spoSp.AppRoles | Where-Object { $_.Value -eq "Sites.FullControl.All" -and $_.AllowedMemberTypes -contains "Application" }

$existing = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityObjectId |
    Where-Object { $_.AppRoleId -eq $role.Id -and $_.ResourceId -eq $spoSp.Id }

if ($existing) {
    Write-Host "Sites.FullControl.All already assigned." -ForegroundColor Yellow
} else {
    New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ManagedIdentityObjectId `
        -PrincipalId $ManagedIdentityObjectId -ResourceId $spoSp.Id -AppRoleId $role.Id | Out-Null
    Write-Host "Assigned SharePoint Sites.FullControl.All to managed identity." -ForegroundColor Green
}
