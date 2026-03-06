<#
TENANT WIPE (DESTRUCTIVE) - Uses Microsoft.Graph + Microsoft.Graph.Beta

- Removes group-based licenses from groups
- Deletes all users except excluded UPNs
- Deletes all groups except excluded IDs
- Permanently purges deleted users/groups
- Deletes Intune content (v1.0 + beta where needed)
- Deletes Autopilot devices + deployment profiles
- Deletes Entra devices (+ optional purge of deleted devices)

Run with -WhatIfMode first.
#>

param(
  [switch]$WhatIfMode
)

$ErrorActionPreference = "Stop"

# =========================
# EDIT THESE BEFORE RUNNING
# =========================
$ExcludeUserUPNs = @(
  "admin@sclb070074.onmicrosoft.com"     # <-- CHANGE THIS
)

$ExcludeGroupIds = @(
  # "00000000-0000-0000-0000-000000000000"
)

$ExcludeDeviceIds = @(
  # "00000000-0000-0000-0000-000000000000"
)

$PurgeDeletedDevicesToo = $true
# =========================

function Say($msg, $color = "Yellow") { Write-Host $msg -ForegroundColor $color }

function Invoke-Action {
  param(
    [Parameter(Mandatory=$true)][string]$WhatIfText,
    [Parameter(Mandatory=$true)][scriptblock]$Action
  )
  if ($WhatIfMode) {
    Say "WHATIF: $WhatIfText" "Yellow"
  } else {
    & $Action
  }
}

function Have-Cmd($name) {
  return [bool](Get-Command $name -ErrorAction SilentlyContinue)
}

# --- Install prerequisites if missing (optional) ---
# Install-Module Microsoft.Graph -Scope CurrentUser -Force
# Install-Module Microsoft.Graph.Beta -Scope CurrentUser -Force

# --- Connect ---
$Scopes = @(
  "User.ReadWrite.All",
  "Group.ReadWrite.All",
  "Directory.ReadWrite.All",
  "Device.ReadWrite.All",
  "RoleManagement.ReadWrite.Directory",
  "Policy.ReadWrite.ConditionalAccess",

  "DeviceManagementConfiguration.ReadWrite.All",
  "DeviceManagementApps.ReadWrite.All",
  "DeviceManagementManagedDevices.ReadWrite.All",
  "DeviceManagementServiceConfig.ReadWrite.All",
  "DeviceManagementScripts.ReadWrite.All"
)



Connect-MgGraph -Scopes $Scopes
Say "Connected to Microsoft Graph." "Green"

# =========================
# Autropilot Device profiles section
# =========================

function Remove-AutopilotProfileAssignments-And-Delete {
  param(
    [switch]$WhatIfMode
  )

  if (-not (Get-Command Get-MgBetaDeviceManagementWindowsAutopilotDeploymentProfile -ErrorAction SilentlyContinue)) {
    Say "Autopilot deployment profile beta cmdlets not available." "DarkYellow"
    return
  }

  # List all deployment profiles
  $profiles = @(Get-MgBetaDeviceManagementWindowsAutopilotDeploymentProfile -All)

  if (-not $profiles -or $profiles.Count -eq 0) {
    Say "No Autopilot deployment profiles found." "Gray"
    return
  }

  Say ("Found {0} Autopilot deployment profile(s)." -f $profiles.Count) "Green"

  foreach ($p in $profiles) {
    $pName = $p.DisplayName
    if (-not $pName) { $pName = $p.Id }

    Say "`n--- Autopilot deployment profile: $pName ---" "Cyan"

    # 1) Remove assignments (if any)
    if (Get-Command Get-MgBetaDeviceManagementWindowsAutopilotDeploymentProfileAssignment -ErrorAction SilentlyContinue) {
      $assignments = @(Get-MgBetaDeviceManagementWindowsAutopilotDeploymentProfileAssignment `
        -WindowsAutopilotDeploymentProfileId $p.Id -All)

      if ($assignments.Count -gt 0) {
        Say ("Found {0} assignment(s) to remove." -f $assignments.Count) "Yellow"

        foreach ($a in $assignments) {
          Invoke-Action -WhatIfText ("Would remove assignment {0} from profile {1}" -f $a.Id, $pName) -Action {
            try {
              Say ("Removing assignment: {0}" -f $a.Id) "Red"
              Remove-MgBetaDeviceManagementWindowsAutopilotDeploymentProfileAssignment `
                -WindowsAutopilotDeploymentProfileId $p.Id `
                -WindowsAutopilotDeploymentProfileAssignmentId $a.Id `
                -Confirm:$false -ErrorAction Stop
            } catch {
              Say ("SKIP (failed to remove assignment {0}): {1}" -f $a.Id, $_.Exception.Message) "DarkYellow"
            }
          }
        }
      } else {
        Say "No assignments found." "Gray"
      }
    } else {
      # Fallback: raw Graph beta assignments endpoints (covers module cmdlet gaps)
      $uri = "https://graph.microsoft.com/beta/deviceManagement/windowsAutopilotDeploymentProfiles/$($p.Id)/assignments?`$top=999"
      $assignments = @()
      while ($uri) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $uri
        $assignments += $resp.value
        $uri = $resp.'@odata.nextLink'
      }

      if ($assignments.Count -gt 0) {
        Say ("Found {0} assignment(s) to remove (raw Graph)." -f $assignments.Count) "Yellow"
        foreach ($a in $assignments) {
          Invoke-Action -WhatIfText ("Would remove assignment {0} from profile {1}" -f $a.id, $pName) -Action {
            try {
              Say ("Removing assignment: {0}" -f $a.id) "Red"
              Invoke-MgGraphRequest -Method DELETE `
                -Uri "https://graph.microsoft.com/beta/deviceManagement/windowsAutopilotDeploymentProfiles/$($p.Id)/assignments/$($a.id)"
            } catch {
              Say ("SKIP (failed to remove assignment {0}): {1}" -f $a.id, $_.Exception.Message) "DarkYellow"
            }
          }
        }
      } else {
        Say "No assignments found (raw Graph)." "Gray"
      }
    }

    # 2) Delete the profile after assignments removed
    Invoke-Action -WhatIfText ("Would delete Autopilot deployment profile {0} ({1})" -f $pName, $p.Id) -Action {
      try {
        Say ("Deleting Autopilot deployment profile: {0}" -f $pName) "Red"
        Remove-MgBetaDeviceManagementWindowsAutopilotDeploymentProfile `
          -WindowsAutopilotDeploymentProfileId $p.Id `
          -Confirm:$false -ErrorAction Stop
      } catch {
        Say ("SKIP (failed to delete profile {0}): {1}" -f $pName, $_.Exception.Message) "DarkYellow"
      }
    }
  }
}

# ======================================================================
# 1) REMOVE GROUP-BASED LICENSES
# ======================================================================
Say "`n=== 1) Removing group-based licenses from groups ===" "Cyan"

# --- Get all groups with assignedLicenses using raw Graph (v1.0) ---
Say "`nFetching groups (raw Graph)..." "Cyan"

$uri = "https://graph.microsoft.com/v1.0/groups?`$select=id,displayName,assignedLicenses&`$top=999"
$allGroups = @()

while ($uri) {
  $resp = Invoke-MgGraphRequest -Method GET -Uri $uri
  $allGroups += $resp.value
  $uri = $resp.'@odata.nextLink'
}

$licensedGroups = $allGroups |
  Where-Object { $_.assignedLicenses -and $_.assignedLicenses.Count -gt 0 } |
  Where-Object { $ExcludeGroupIds -notcontains $_.id }

Say ("Found {0} licensed group(s)." -f $licensedGroups.Count) "Green"

foreach ($g in $licensedGroups) {

  # Force skuIds to be a *string array* so JSON becomes: "removeLicenses": ["guid", ...]
  $skuIds = @($g.assignedLicenses | ForEach-Object { [string]$_.skuId }) | Where-Object { $_ }
  if ($skuIds.Count -eq 0) { continue }

  $body = @{
    addLicenses    = @()
    removeLicenses = [string[]]$skuIds
  }

  Invoke-Action -WhatIfText ("Would remove group licenses from '{0}' ({1}) -> {2}" -f $g.displayName, $g.id, ($skuIds -join ",")) -Action {
    try {
      Say ("Removing group licenses from '{0}'..." -f $g.displayName) "Red"
      Invoke-MgGraphRequest -Method POST `
        -Uri ("https://graph.microsoft.com/v1.0/groups/{0}/assignLicense" -f $g.id) `
        -Body ($body | ConvertTo-Json -Depth 6 -Compress) `
        -ContentType "application/json"
    } catch {
      Say ("SKIP (couldn't remove licenses) {0} -> {1}" -f $g.displayName, $_.Exception.Message) "DarkYellow"
    }
  }
}

# ======================================================================
# 2) DELETE USERS (SOFT DELETE)
# ======================================================================
Say "`n=== 2) Deleting users (soft delete) ===" "Cyan"

$usersToDelete = Get-MgUser -All -Property "id,userPrincipalName,displayName" |
  Where-Object { $ExcludeUserUPNs -notcontains $_.UserPrincipalName }

$failedUsers = New-Object System.Collections.Generic.List[object]

foreach ($u in $usersToDelete) {
  Invoke-Action -WhatIfText ("Would delete user {0} ({1})" -f $u.UserPrincipalName, $u.Id) -Action {
    try {
      Say ("Deleting user: {0}" -f $u.UserPrincipalName) "Red"
      Remove-MgUser -UserId $u.Id -Confirm:$false -ErrorAction Stop
    } catch {
      Say ("SKIP (failed to delete user): {0} -> {1}" -f $u.UserPrincipalName, $_.Exception.Message) "DarkYellow"
      $failedUsers.Add([pscustomobject]@{
        UserPrincipalName = $u.UserPrincipalName
        Id               = $u.Id
        Error            = $_.Exception.Message
      }) | Out-Null
    }
  }
}

if ($failedUsers.Count -gt 0) {
  Say "`nUsers that could NOT be deleted:" "DarkYellow"
  $failedUsers | Sort-Object UserPrincipalName | Format-Table -AutoSize
}


# ======================================================================
# 3) DELETE GROUPS (SOFT DELETE)
# ======================================================================
Say "`n=== 3) Deleting groups (soft delete) ===" "Cyan"

$groupsToDelete = Get-MgGroup -All -Property "id,displayName" |
  Where-Object { $ExcludeGroupIds -notcontains $_.Id }

foreach ($g in $groupsToDelete) {
  Invoke-Action -WhatIfText "Would delete group '$($g.DisplayName)' ($($g.Id))" -Action {
    Say "Deleting group: $($g.DisplayName)" "Red"
    Remove-MgGroup -GroupId $g.Id -Confirm:$false
  }
}

# ======================================================================
# 4) PURGE DELETED USERS + GROUPS (PERMANENT)
# ======================================================================
Say "`n=== 4) Purging deleted users & groups (permanent) ===" "Cyan"

if (Have-Cmd "Get-MgDirectoryDeletedItemAsUser") {
  $deletedUsers = Get-MgDirectoryDeletedItemAsUser -All -Property "id,userPrincipalName" |
    Where-Object { $ExcludeUserUPNs -notcontains $_.UserPrincipalName }

  foreach ($du in $deletedUsers) {
    Invoke-Action -WhatIfText "Would permanently purge deleted user $($du.UserPrincipalName) ($($du.Id))" -Action {
      Say "Purging deleted user: $($du.UserPrincipalName)" "DarkRed"
      Remove-MgDirectoryDeletedItem -DirectoryObjectId $du.Id -Confirm:$false
    }
  }
} else {
  Say "Skipping deleted users purge: Get-MgDirectoryDeletedItemAsUser not found." "DarkYellow"
}

if (Have-Cmd "Get-MgDirectoryDeletedItemAsGroup") {
  $deletedGroups = Get-MgDirectoryDeletedItemAsGroup -All -Property "id,displayName" |
    Where-Object { $ExcludeGroupIds -notcontains $_.Id }

  foreach ($dg in $deletedGroups) {
    Invoke-Action -WhatIfText "Would permanently purge deleted group '$($dg.DisplayName)' ($($dg.Id))" -Action {
      Say "Purging deleted group: $($dg.DisplayName)" "DarkRed"
      Remove-MgDirectoryDeletedItem -DirectoryObjectId $dg.Id -Confirm:$false
    }
  }
} else {
  Say "Skipping deleted groups purge: Get-MgDirectoryDeletedItemAsGroup not found." "DarkYellow"
}

# ======================================================================
# 5) INTUNE WIPE (v1.0 + beta)
# ======================================================================
Say "`n=== 5) Wiping Intune content ===" "Cyan"

function Delete-Set {
  param(
    [Parameter(Mandatory=$true)][string]$Label,
    [Parameter(Mandatory=$true)][scriptblock]$GetAll,
    [Parameter(Mandatory=$true)][scriptblock]$RemoveById
  )

  Say "`n--- $Label ---" "Cyan"
  $items = @(& $GetAll)
  if (-not $items -or $items.Count -eq 0) { Say "None found." "Gray"; return }

  foreach ($i in $items) {
    $id = $i.Id
    $name = $i.DisplayName
    if (-not $name) { $name = $i.Name }
    if (-not $name) { $name = $id }

    Invoke-Action -WhatIfText "Would delete ${Label}: $name ($id)" -Action {
      Say "Deleting {$Label}: $name" "Red"
      & $RemoveById $id
    }
  }
}

# v1.0
Delete-Set "Device configuration profiles (deviceConfigurations)" `
  { Get-MgDeviceManagementDeviceConfiguration -All } `
  { param($id) Remove-MgDeviceManagementDeviceConfiguration -DeviceConfigurationId $id -Confirm:$false }

Delete-Set "Compliance policies (deviceCompliancePolicies)" `
  { Get-MgDeviceManagementDeviceCompliancePolicy -All } `
  { param($id) Remove-MgDeviceManagementDeviceCompliancePolicy -DeviceCompliancePolicyId $id -Confirm:$false }

if (Have-Cmd "Get-MgDeviceManagementScript") {
  Delete-Set "Device management scripts (deviceManagementScripts)" `
    { Get-MgDeviceManagementScript -All } `
    { param($id) Remove-MgDeviceManagementScript -DeviceManagementScriptId $id -Confirm:$false }
}

Delete-Set "Intune mobile apps (mobileApps)" `
  { Get-MgDeviceAppManagementMobileApp -All } `
  { param($id) Remove-MgDeviceAppManagementMobileApp -MobileAppId $id -Confirm:$false }

Delete-Set "Managed devices (managedDevices) - Intune records" `
  { Get-MgDeviceManagementManagedDevice -All } `
  { param($id) Remove-MgDeviceManagementManagedDevice -ManagedDeviceId $id -Confirm:$false }

Delete-Set "Windows Autopilot device identities" `
  { Get-MgDeviceManagementWindowsAutopilotDeviceIdentity -All } `
  { param($id) Remove-MgDeviceManagementWindowsAutopilotDeviceIdentity -WindowsAutopilotDeviceIdentityId $id -Confirm:$false }

# beta
if (Have-Cmd "Get-MgBetaDeviceManagementConfigurationPolicy") {
  Delete-Set "Settings catalog configuration policies (configurationPolicies) [beta]" `
    { Get-MgBetaDeviceManagementConfigurationPolicy -All } `
    { param($id) Remove-MgBetaDeviceManagementConfigurationPolicy -DeviceManagementConfigurationPolicyId $id -Confirm:$false }
}

if (Have-Cmd "Get-MgBetaDeviceManagementGroupPolicyConfiguration") {
  Delete-Set "Administrative Templates / Group Policy configs [beta]" `
    { Get-MgBetaDeviceManagementGroupPolicyConfiguration -All } `
    { param($id) Remove-MgBetaDeviceManagementGroupPolicyConfiguration -GroupPolicyConfigurationId $id -Confirm:$false }
}

if (Have-Cmd "Get-MgBetaDeviceManagementIntent") {
  Delete-Set "Endpoint security intents (intents) [beta]" `
    { Get-MgBetaDeviceManagementIntent -All } `
    { param($id) Remove-MgBetaDeviceManagementIntent -DeviceManagementIntentId $id -Confirm:$false }
}

if (Have-Cmd "Get-MgBetaDeviceManagementDeviceHealthScript") {
  Delete-Set "Proactive remediation scripts (deviceHealthScripts) [beta]" `
    { Get-MgBetaDeviceManagementDeviceHealthScript -All } `
    { param($id) Remove-MgBetaDeviceManagementDeviceHealthScript -DeviceHealthScriptId $id -Confirm:$false }
}

#if (Have-Cmd "Get-MgBetaDeviceManagementWindowsAutopilotDeploymentProfile") {
#  Delete-Set "Autopilot deployment profiles [beta]" `
#    { Get-MgBetaDeviceManagementWindowsAutopilotDeploymentProfile -All } `
#    { param($id) Remove-MgBetaDeviceManagementWindowsAutopilotDeploymentProfile -WindowsAutopilotDeploymentProfileId $id -Confirm:$false }
#}

Say "`n--- Autopilot deployment profiles (remove assignments first) [beta] ---" "Cyan"
Remove-AutopilotProfileAssignments-And-Delete -WhatIfMode:$WhatIfMode

if (Have-Cmd "Get-MgBetaDeviceManagementDeviceEnrollmentConfiguration") {

  Say "`n--- Device enrollment configurations (ESP/restrictions etc.) [beta] ---" "Cyan"

  $configs = Get-MgBetaDeviceManagementDeviceEnrollmentConfiguration -All

  foreach ($config in $configs) {

    $name = $config.DisplayName
    $id   = $config.Id

    # Skip the built-in default policy
    if ($name -eq "All users and all devices" -or $id -match "_Default") {
        Say "Skipping built-in enrollment config: $name" "Gray"
        continue
    }

    Invoke-Action -WhatIfText ("Would delete enrollment config: {0} ({1})" -f $name, $id) -Action {
        try {
            Say "Deleting enrollment config: $name" "Red"
            Remove-MgBetaDeviceManagementDeviceEnrollmentConfiguration `
                -DeviceEnrollmentConfigurationId $id `
                -Confirm:$false -ErrorAction Stop
        }
        catch {
            Say ("Failed to delete {0} -> {1}" -f $name, $_.Exception.Message) "DarkYellow"
        }
    }
  }
}




# ======================================================================
# 5a) DELETE WIN32 APPS
# ======================================================================

Say "`n--- Intune Apps (ALL types) - remove assignments then delete ---" "Cyan"

# IMPORTANT: do NOT request @odata.type via -Property / $select (Graph rejects it)
$allApps = @(Get-MgDeviceAppManagementMobileApp -All -Property "id,displayName,publisher")

if (-not $allApps -or $allApps.Count -eq 0) {
  Say "No Intune apps found." "Gray"
} else {
  Say ("Found {0} app(s) total." -f $allApps.Count) "Yellow"

  foreach ($app in $allApps) {
    $appId = $app.Id
    $appName = $app.DisplayName
    if (-not $appName) { $appName = $appId }

    # This may or may not be present depending on response shape, so treat as optional
    $odataType = $null
    if ($app.PSObject.Properties.Name -contains "AdditionalProperties") {
      $odataType = $app.AdditionalProperties.'@odata.type'
    }

    # 1) Remove assignments first (if any)
    $assignments = @()
    try {
      $uri = "https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps/$appId/assignments?`$top=999"
      while ($uri) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $uri
        $assignments += $resp.value
        $uri = $resp.'@odata.nextLink'
      }
    } catch {
      Say ("WARN: couldn't read assignments for app '{0}' ({1}) -> {2}" -f $appName, $appId, $_.Exception.Message) "DarkYellow"
      $assignments = @()
    }

    if ($assignments.Count -gt 0) {
      Say ("App '{0}' has {1} assignment(s) - removing..." -f $appName, $assignments.Count) "Yellow"

      foreach ($a in $assignments) {
        $assignmentId = $a.id

        Invoke-Action -WhatIfText ("Would remove assignment {0} from app {1}" -f $assignmentId, $appName) -Action {
          try {
            Invoke-MgGraphRequest -Method DELETE `
              -Uri "https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps/$appId/assignments/$assignmentId"
          } catch {
            Say ("SKIP (failed to remove assignment {0} from '{1}'): {2}" -f $assignmentId, $appName, $_.Exception.Message) "DarkYellow"
          }
        }
      }
    }

    # 2) Delete the app
    $typeSuffix = ""
    if ($odataType) { $typeSuffix = " $odataType" }

    Invoke-Action -WhatIfText ("Would delete Intune app '{0}' ({1}){2}" -f $appName, $appId, $typeSuffix) -Action {
      try {
        Say ("Deleting Intune app: {0} ({1}){2}" -f $appName, $appId, $typeSuffix) "Red"
        Remove-MgDeviceAppManagementMobileApp -MobileAppId $appId -Confirm:$false -ErrorAction Stop
      } catch {
        Say ("SKIP (failed to delete app '{0}' ({1})): {2}" -f $appName, $appId, $_.Exception.Message) "DarkYellow"
      }
    }
  }
}


# ======================================================================
# 5b) DELETE CA (ACTIVE)
# ======================================================================

Say "`n=== Deleting Conditional Access policy: Conditional1 ===" "Cyan"

# Get only custom (user-created) CA policies
$policies = Get-MgIdentityConditionalAccessPolicy -All |
            Where-Object { $_.PolicyType -eq "custom" }

# Delete them
foreach ($policy in $policies) {
    Write-Host "Deleting $($policy.DisplayName)"
    Remove-MgIdentityConditionalAccessPolicy -ConditionalAccessPolicyId $policy.Id -Confirm:$false
}

Write-Host "Done."


# ======================================================================
# 6) DELETE ENTRA DEVICES (ACTIVE)
# ======================================================================
Say "`n=== 6) Deleting Entra devices (active) ===" "Cyan"

$devices = Get-MgDevice -All -Property "id,displayName" |
  Where-Object { $ExcludeDeviceIds -notcontains $_.Id }

foreach ($d in $devices) {
  Invoke-Action -WhatIfText "Would delete device '$($d.DisplayName)' ($($d.Id))" -Action {
    Say "Deleting device: $($d.DisplayName)" "Red"
    Remove-MgDevice -DeviceId $d.Id -Confirm:$false
  }
}

# Optional: purge deleted devices too
if ($PurgeDeletedDevicesToo -and (Have-Cmd "Get-MgDirectoryDeletedItemAsDevice")) {
  Say "`n=== 7) Purging deleted devices (permanent) ===" "Cyan"
  $deletedDevices = Get-MgDirectoryDeletedItemAsDevice -All -Property "id,displayName" |
    Where-Object { $ExcludeDeviceIds -notcontains $_.Id }

  foreach ($dd in $deletedDevices) {
    Invoke-Action -WhatIfText "Would permanently purge deleted device '$($dd.DisplayName)' ($($dd.Id))" -Action {
      Say "Purging deleted device: $($dd.DisplayName)" "DarkRed"
      Remove-MgDirectoryDeletedItem -DirectoryObjectId $dd.Id -Confirm:$false
    }
  }
}

Disconnect-MgGraph

Say "`nDONE." "Green"
if ($WhatIfMode) {
  Say "You ran in -WhatIfMode. Re-run without -WhatIfMode to actually delete." "Yellow"
}

