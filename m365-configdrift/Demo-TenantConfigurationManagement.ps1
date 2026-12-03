<#
.SYNOPSIS
    Demo: the building blocks of Tenant Configuration Management (TCM) with Microsoft Graph PowerShell.

.DESCRIPTION
    Session: "Catch configuration drift in Microsoft 365 before it catches you"

    Walks through the building blocks in the order of the deck:
      0. Connect
      1. Set up the TCM service principal (one time)
      2. Resources: pick what to watch
      3. Snapshot: export the current configuration
      4. Baseline: the desired state, taken from the snapshot
      5. Template (preview): store the baseline with versions
      6. Monitor: compare the baseline with the tenant every 6 hours
      7. Monitoring results and drifts
      8. Fix a drift (preview)
      9. Check for new drifts (the start of an alert)
     10. Clean up

    Fill in the Input region first. Then run one region at a time (F8 on a
    selection in VS Code), not top to bottom. Every region can run again: when a
    service principal, template or monitor with the same name exists, the script
    uses it instead of creating a second one. A monitor runs at fixed times
    (00, 06, 12 and 18 GMT), so stage the monitor and the drift before the
    session and show regions 7 to 9 live.

    Some actions have no cmdlet in the Microsoft.Graph.ConfigurationManagement
    module (createSnapshot, templates, remediate), and the drift values don't come
    through the cmdlet. For those the script calls Invoke-MgGraphRequest directly.
    Request bodies go through ConvertTo-Json -Depth 20 because baselines are nested
    deeper than the default depth of 2.

    v1.0 (generally available): snapshots, monitors, monitoring results, drifts.
    beta (preview): templates, remediate, applyOnce monitors.

.NOTES
    Requires PowerShell 7 and these modules:
      Microsoft.Graph.Authentication, Microsoft.Graph.Applications,
      Microsoft.Graph.ConfigurationManagement
    Use a test tenant. Region 8 changes configuration.

    Docs:
      https://learn.microsoft.com/graph/api/resources/unified-tenant-configuration-management-api-overview
      https://learn.microsoft.com/graph/utcm-authentication-setup
      https://learn.microsoft.com/graph/utcm-entra-resources
#>

#region Input: change these for your tenant ---------------------------------------

# Display names in TCM (snapshots, baselines, templates) allow letters, numbers
# and spaces only. A hyphen, colon or other character returns 400 Bad Request.

# The Conditional Access policy to watch. Create it before the session: target
# guests or external users, grant access with your terms of use (Entra ID P1,
# included in E3), State: On.
$PolicyDisplayName   = 'Terms of use for guests'

# Resource types to snapshot. Full list per workload:
# https://learn.microsoft.com/graph/utcm-entra-resources (and the Exchange, Intune,
# Teams, Security and Compliance pages)
$ResourceTypes       = @('microsoft.entra.conditionalaccesspolicy')

# Snapshot (region 3). The date and time are added to the name.
# $NewSnapshot = $false reuses the newest successful snapshot with this name
# (TCM keeps snapshots 7 days) instead of starting a new job.
$SnapshotName        = 'Demo snapshot'
$SnapshotDescription = 'Conditional Access before the session'
$NewSnapshot         = $true

# Baseline (region 4)
$BaselineDescription = 'Desired state for the guest terms of use demo'
$BaselineFileName    = 'ca-guest-terms-of-use.baseline.json'

# Template (region 5, preview)
$TemplateName        = 'Conditional Access baseline'
$TemplateDescription = 'Approved Conditional Access settings'

# Monitor (regions 6 and 7)
$MonitorName         = 'Guest terms of use watch'
$MonitorDescription  = 'Conditional Access policy for guests'

# Read permissions (application) for the TCM service principal (region 1).
# Conditional Access needs Policy.Read.All; the users, groups and apps in a policy
# need the matching Read.All; Agreement.Read.All resolves the terms of use.
$TcmPermissions      = @('Policy.Read.All', 'User.Read.All', 'Group.Read.All', 'Application.Read.All', 'Agreement.Read.All')

# Alerting (region 9): look back this many hours, and post to this Teams
# Workflows webhook. Leave the URL empty to only show the result.
$AlertLookbackHours  = 6
$TeamsWebhookUrl     = ''

# Folder for snapshots and baselines, next to this script. Commit it to Git.
$OutputFolderName    = 'baselines'

#endregion

#region Settings: no changes needed -------------------------------------------------

# $PSScriptRoot is empty when you run a selection with F8, so fall back to the
# folder of the file open in VS Code, or else the current folder.
$ScriptFolder = if ($PSScriptRoot) { $PSScriptRoot }
                elseif ($psEditor) { Split-Path $psEditor.GetEditorContext().CurrentFile.Path }
                else { $PWD.Path }
$OutputFolder = Join-Path $ScriptFolder $OutputFolderName
New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null

# Well-known app IDs
$TcmAppId           = '03b07b79-c5bc-4b5e-9bfa-13acf4a99998'   # Tenant Configuration Management
$AdminServicesAppId = '6b91db1b-f05b-405a-a0b2-e3f60b28d645'   # M365 Admin Services
$GraphAppId         = '00000003-0000-0000-c000-000000000000'   # Microsoft Graph

# When does a monitor run next? Monitors are picked up at 00, 06, 12 and 18 GMT.
function Get-NextMonitorRun {
    $now  = [DateTime]::UtcNow
    $next = $now.Date.AddHours([math]::Floor($now.Hour / 6) * 6 + 6)
    '{0:yyyy-MM-dd HH:mm} UTC (in {1:hh\:mm})' -f $next, ($next - $now)
}

# Shows a value from Graph's Json type as text
function Format-TcmValue ($Value) {
    if ($Value -is [string]) { $Value } else { $Value | ConvertTo-Json -Compress -Depth 5 }
}

#endregion

#region 0. Connect ----------------------------------------------------------------

# The Graph modules must all have the same version. If they don't, the second
# module fails with "A different copy of assembly 'Microsoft.Graph.Authentication'
# is already loaded". Fix: install the same version of each, then restart the
# PowerShell session (VS Code: "PowerShell: Restart Session").
$graphModules = 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Applications', 'Microsoft.Graph.ConfigurationManagement'
$installed = foreach ($name in $graphModules) {
    Get-Module -ListAvailable -Name $name | Sort-Object Version -Descending | Select-Object -First 1
}
$installed | Format-Table Name, Version
if (@($installed.Version | Select-Object -Unique).Count -gt 1 -or $installed.Count -lt $graphModules.Count) {
    Write-Warning 'The Microsoft Graph modules are missing or have different versions. See the comment above.'
}

# Delegated sign-in. Remediation (region 8) only works delegated.
#   ConfigurationMonitoring.ReadWrite.All : snapshots, monitors, templates, remediate
#   Application.ReadWrite.All             : create the TCM service principal (region 1)
#   AppRoleAssignment.ReadWrite.All       : grant it read permissions (region 1)
Connect-MgGraph -Scopes @(
    'ConfigurationMonitoring.ReadWrite.All',
    'Application.ReadWrite.All',
    'AppRoleAssignment.ReadWrite.All'
) -NoWelcome

Get-MgContext | Select-Object Account, TenantId, Scopes

#endregion

#region 1. Set up the TCM service principal (one time) ---------------------------

# Create the TCM service principal if it doesn't exist yet
$tcm = Get-MgServicePrincipal -Filter "appId eq '$TcmAppId'"
if (-not $tcm) { $tcm = New-MgServicePrincipal -AppId $TcmAppId }
$tcm | Select-Object DisplayName, AppId, Id

# M365 Admin Services must exist too. It usually does: just check.
Get-MgServicePrincipal -Filter "appId eq '$AdminServicesAppId'" | Select-Object DisplayName, AppId

# Grant the read permissions from the Input region. Keep it read-only: Microsoft's
# sample grants User.ReadWrite.All, which monitoring doesn't need.
$graph    = Get-MgServicePrincipal -Filter "appId eq '$GraphAppId'"
$assigned = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $tcm.Id -All

foreach ($permission in $TcmPermissions) {
    $role = $graph.AppRoles | Where-Object { $_.Value -eq $permission -and $_.AllowedMemberTypes -contains 'Application' }
    if ($assigned.AppRoleId -contains $role.Id) { Write-Host "Already granted: $permission"; continue }

    New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $tcm.Id -BodyParameter @{
        principalId = $tcm.Id
        resourceId  = $graph.Id
        appRoleId   = $role.Id
    } | Out-Null
    Write-Host "Granted: $permission"
}

# You can also grant these in the Entra admin center: Tenant Governance >
# Configuration management permissions. Teams needs the Teams Reader role.
# Exchange, Defender and Purview need Exchange.ManageAsApp plus a role assigned
# with PowerShell. Fixing drift needs delegated grants as well (see region 8).

#endregion

#region 2. Resources: what can TCM watch? -----------------------------------------

# A resource is one kind of setting, named <workload>.<type>, for example:
#   microsoft.entra.conditionalaccesspolicy
#   microsoft.entra.authenticationmethodpolicy
#   microsoft.exchange.accepteddomain
# There's no API that lists them; the resource pages on Microsoft Learn do.
$ResourceTypes

#endregion

#region 3. Snapshot: export the current configuration -----------------------------

# Existing snapshot jobs with this name, newest first. TCM keeps 12 jobs at most.
$existingJobs = Get-MgAdminConfigurationManagementConfigurationSnapshotJob -All `
    -Property id, displayName, status, createdDateTime, resourceLocation |
    Where-Object DisplayName -like "$SnapshotName *" |
    Sort-Object CreatedDateTime -Descending
$existingJobs | Select-Object DisplayName, Status, CreatedDateTime

$job = $existingJobs | Where-Object Status -eq 'succeeded' | Select-Object -First 1

if ($NewSnapshot -or -not $job) {
    $jobCount = @(Get-MgAdminConfigurationManagementConfigurationSnapshotJob -All).Count
    if ($jobCount -ge 12) {
        throw "There are already $jobCount snapshot jobs, the maximum. Delete old ones first (region 10)."
    }

    # There's no cmdlet for createSnapshot, so this is the REST call
    $snapshotRequest = @{
        displayName = '{0} {1:yyyyMMdd HHmm}' -f $SnapshotName, (Get-Date)
        description = $SnapshotDescription
        resources   = $ResourceTypes
    }
    $job = Invoke-MgGraphRequest -Method POST `
        -Uri 'v1.0/admin/configurationManagement/configurationSnapshots/createSnapshot' `
        -Body ($snapshotRequest | ConvertTo-Json -Depth 20) -ContentType 'application/json'
    Write-Host "Started snapshot job $($job.id)"

    # Poll the job until it's done. resourceLocation and errorDetails need -Property.
    do {
        Start-Sleep -Seconds 10
        $job = Get-MgAdminConfigurationManagementConfigurationSnapshotJob `
            -ConfigurationSnapshotJobId $job.id `
            -Property id, displayName, status, createdDateTime, resourceLocation, errorDetails
        Write-Host "Snapshot job: $($job.Status)"
    } while ($job.Status -in 'notStarted', 'running')

    if ($job.Status -ne 'succeeded') { $job.ErrorDetails; throw "Snapshot job ended as $($job.Status)" }
}
else {
    Write-Host "Reusing snapshot '$($job.DisplayName)' from $($job.CreatedDateTime)"
}

# Download the JSON, unless this job's file is already there. It has the same
# format as a baseline. Snapshots are deleted after 7 days, so save it (and
# commit it to Git).
$snapshotFile = Join-Path $OutputFolder ('snapshot-{0:yyyyMMdd-HHmm}.json' -f $job.CreatedDateTime.ToLocalTime())
if (-not (Test-Path $snapshotFile)) {
    Invoke-MgGraphRequest -Method GET -Uri $job.ResourceLocation -OutputFilePath $snapshotFile
}
Get-Content $snapshotFile -TotalCount 25

#endregion

#region 4. Baseline: the desired state --------------------------------------------

# Take the policy from the snapshot. A baseline is a list of resources, each with
# a resourceType, a displayName and the properties you want.
$snapshot = Get-Content $snapshotFile -Raw | ConvertFrom-Json -AsHashtable
$policy   = $snapshot.resources | Where-Object { $_.properties.DisplayName -eq $PolicyDisplayName }
if (-not $policy) { throw "Policy '$PolicyDisplayName' not found in the snapshot." }

$baseline = @{
    displayName = $PolicyDisplayName
    description = $BaselineDescription
    resources   = @(
        @{
            displayName  = $PolicyDisplayName
            resourceType = 'microsoft.entra.conditionalaccesspolicy'
            properties   = $policy.properties
        }
    )
}

# The properties the demo is about: who it targets, what it requires, and State,
# the one that will drift (enabled, disabled or enabledForReportingButNotEnforced)
$props = $baseline.resources[0].properties
[pscustomobject]@{
    IncludeGuestOrExternalUserTypes = $props.IncludeGuestOrExternalUserTypes -join ', '
    TermsOfUse                      = $props.TermsOfUse
    State                           = $props.State
}

# Save the baseline next to the snapshot: this is configuration as code
$baselineFile = Join-Path $OutputFolder $BaselineFileName
$baseline | ConvertTo-Json -Depth 20 | Set-Content $baselineFile
Write-Host "Baseline saved to $baselineFile"

#endregion

#region 5. Template (preview): store the baseline with versions -------------------

# Beta API, no cmdlet. A template keeps up to 3 versions. A monitor points to one
# version and doesn't follow newer ones.
# Use the template with this name if it exists; create it otherwise.
$template = (Invoke-MgGraphRequest -Method GET -Uri 'beta/admin/configurationManagement/configurationTemplates').value |
    Where-Object { $_.displayName -eq $TemplateName } | Select-Object -First 1

if ($template) {
    Write-Host "Using existing template '$TemplateName' ($($template.id))"
}
else {
    $template = Invoke-MgGraphRequest -Method POST `
        -Uri 'beta/admin/configurationManagement/configurationTemplates' `
        -ContentType 'application/json' -Body (@{
            displayName = $TemplateName
            description = $TemplateDescription
            versions    = @(@{ baseline = $baseline })
        } | ConvertTo-Json -Depth 20)
    Write-Host "Created template '$TemplateName' ($($template.id))"
}

# List its versions
(Invoke-MgGraphRequest -Method GET `
    -Uri "beta/admin/configurationManagement/configurationTemplates/$($template.id)/versions").value |
    ForEach-Object { [pscustomobject]$_ } | Select-Object version, createdDateTime

# A change on purpose? Add a version instead of editing the old one:
# Invoke-MgGraphRequest -Method POST `
#   -Uri "beta/admin/configurationManagement/configurationTemplates/$($template.id)/versions" `
#   -Body (@{ baseline = $baseline } | ConvertTo-Json -Depth 20) -ContentType 'application/json'

#endregion

#region 6. Monitor: compare the baseline with the tenant every 6 hours ------------

# Use the monitor with this name if it exists. The script doesn't update it:
# updating a monitor's baseline deletes its earlier results and drifts.
$monitor = Get-MgAdminConfigurationManagementConfigurationMonitor -All |
    Where-Object DisplayName -eq $MonitorName | Select-Object -First 1

if ($monitor) {
    Write-Host "Using existing monitor '$MonitorName' ($($monitor.Id))"
}
else {
    # Option A (v1.0): a monitor with the baseline inline
    $monitor = New-MgAdminConfigurationManagementConfigurationMonitor -BodyParameter @{
        displayName = $MonitorName
        description = $MonitorDescription
        baseline    = $baseline
    }
    Write-Host "Created monitor '$MonitorName' ($($monitor.Id))"

    # Option B (beta): a monitor that uses version 1 of the template from region 5
    # $monitor = Invoke-MgGraphRequest -Method POST `
    #   -Uri 'beta/admin/configurationManagement/configurationMonitors' -ContentType 'application/json' `
    #   -Body (@{ displayName = $MonitorName; template = @{ templateId = $template.id; version = '1' } } | ConvertTo-Json)
}

$monitor | Select-Object Id, DisplayName, Status, Mode, MonitorRunFrequencyInHours
Write-Host "Next run: $(Get-NextMonitorRun)"

# Quota: 1 resource x 4 runs a day = 4 of your 800 resource checks a day.
# To change the baseline on purpose (this deletes earlier results and drifts):
# Update-MgAdminConfigurationManagementConfigurationMonitor -ConfigurationMonitorId $monitor.Id -BodyParameter @{ baseline = $baseline }

# All monitors in the tenant (30 at most)
Get-MgAdminConfigurationManagementConfigurationMonitor -All | Select-Object DisplayName, Status, Mode

#endregion

# ---- Make the drift now: in the Entra admin center, set the policy from
# ---- $PolicyDisplayName to Report-only. Then wait for the next run
# ---- (staged before the session).

#region 7. Monitoring results and drifts -------------------------------------------

# For the demo, use the monitor staged the day before
$monitor = Get-MgAdminConfigurationManagementConfigurationMonitor -All |
    Where-Object DisplayName -eq $MonitorName | Select-Object -First 1
if (-not $monitor) { throw "No monitor named '$MonitorName'. Run region 6 first." }

# One result per run: did it work, and how many drifts did it find?
Get-MgAdminConfigurationManagementConfigurationMonitoringResult -Filter "monitorId eq '$($monitor.Id)'" -All |
    Sort-Object RunInitiationDateTime -Descending |
    Select-Object -First 4 RunInitiationDateTime, RunStatus, DriftsCount

# The drifts themselves. driftedProperties only comes back when you ask for it.
$drifts = Get-MgAdminConfigurationManagementConfigurationDrift `
    -Filter "monitorId eq '$($monitor.Id)' and status eq 'active'" `
    -Property id, resourceType, baselineResourceDisplayName, status, firstReportedDateTime, driftedProperties -All

$drifts | Select-Object ResourceType, BaselineResourceDisplayName, Status, FirstReportedDateTime

# Current and desired value per property. The cmdlet can't show these: Graph types
# them as Json and the SDK turns them into {"AdditionalProperties":{}}. So ask
# Graph directly: Invoke-MgGraphRequest returns the raw values.
$rawDrifts = (Invoke-MgGraphRequest -Method GET -Uri ('v1.0/admin/configurationManagement/configurationDrifts' +
    "?`$filter=monitorId eq '$($monitor.Id)' and status eq 'active'" +
    '&$select=id,baselineResourceDisplayName,driftedProperties')).value

$rawDrifts | ForEach-Object {
    $drift = $_
    $drift.driftedProperties | ForEach-Object {
        [pscustomobject]@{
            Resource = $drift.baselineResourceDisplayName
            Property = $_.propertyName
            Current  = Format-TcmValue $_.currentValue
            Desired  = Format-TcmValue $_.desiredValue
        }
    }
} | Format-Table -AutoSize

# The drift doesn't say who made the change: look that up in the Entra audit log
# (Get-MgAuditLogDirectoryAudit, Microsoft.Graph.Reports module).

#endregion

#region 8. Fix a drift (preview) ---------------------------------------------------

# Beta API, no cmdlet. Delegated only: you must be signed in with the workload role
# (Conditional Access Administrator or higher for this policy), and the TCM service
# principal needs a tenant-wide delegated grant, see
# https://learn.microsoft.com/graph/utcm-authentication-setup#set-up-permissions-for-remediation-and-applyonce-preview
# This CHANGES the policy back to the baseline: State goes from report-only to
# enabled, and guests must accept the terms again at their next sign-in. Check
# first that nobody switched it on purpose, for example during an incident.
$driftToFix = $drifts | Where-Object Status -eq 'active' | Select-Object -First 1

if (-not $driftToFix) {
    Write-Host 'No active drift to fix.' -ForegroundColor Green
}
else {
    try {
        $result = Invoke-MgGraphRequest -Method POST `
            -Uri "beta/admin/configurationManagement/configurationDrifts/$($driftToFix.Id)/remediate"
        $result.status                                     # succeeded or failed
        $result.remediatedProperties | ForEach-Object { [pscustomobject]$_ } |
            Select-Object propertyName, previousValue, currentValue
        # On success the drift is marked fixed right away
    }
    catch {
        # A drift that's already fixed returns 409 Conflict
        if ($_.Exception.Response.StatusCode -eq 409 -or "$_" -match 'Conflict') { Write-Host 'This drift is already fixed.' -ForegroundColor Green }
        else { throw }
    }
}

# Accept the change instead? Update the baseline (in Git first), then the monitor.

#endregion

#region 9. Check for new drifts: the start of an alert ----------------------------

# TCM sends no alerts of its own. Schedule this about 30 minutes after each run
# (00:30, 06:30, 12:30, 18:30 GMT), for example in Azure Automation with a managed
# identity that has ConfigurationMonitoring.Read.All.
$since = [DateTime]::UtcNow.AddHours(-$AlertLookbackHours).ToString('yyyy-MM-ddTHH:mm:ssZ')

$newDrifts = Get-MgAdminConfigurationManagementConfigurationDrift `
    -Filter "status eq 'active' and firstReportedDateTime ge $since" `
    -Property id, resourceType, baselineResourceDisplayName, firstReportedDateTime, driftedProperties -All

if ($newDrifts) {
    $message = ($newDrifts | ForEach-Object {
        "$($_.ResourceType) / $($_.BaselineResourceDisplayName): $($_.DriftedProperties.PropertyName -join ', ')"
    }) -join "`n"
    Write-Host "New drift found:`n$message" -ForegroundColor Yellow

    if ($TeamsWebhookUrl) {
        Invoke-RestMethod -Method POST -Uri $TeamsWebhookUrl -ContentType 'application/json' `
            -Body (@{ text = "New drift:`n$message" } | ConvertTo-Json)
    }
}
else {
    Write-Host 'No new drift since the last check.' -ForegroundColor Green
}

#endregion

#region 10. Clean up ---------------------------------------------------------------

# Remove-MgAdminConfigurationManagementConfigurationMonitor -ConfigurationMonitorId $monitor.Id
# Remove-MgAdminConfigurationManagementConfigurationSnapshotJob -ConfigurationSnapshotJobId $job.Id
# Make room for new snapshots: keep the newest job with this name, delete the rest
# $existingJobs | Select-Object -Skip 1 | ForEach-Object {
#     Remove-MgAdminConfigurationManagementConfigurationSnapshotJob -ConfigurationSnapshotJobId $_.Id }
# Invoke-MgGraphRequest -Method DELETE -Uri "beta/admin/configurationManagement/configurationTemplates/$($template.id)"
# Disconnect-MgGraph

#endregion
