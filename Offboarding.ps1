[CmdletBinding()]
param(
    # Preview what the script would do (AD changes, mailbox conversion, license removal, summary email)
    # without making any actual changes. Recommended for validating scope before enabling automation.
    [switch]$DryRun
)

# Config File import
$configFile = Join-Path $PSScriptRoot "config.json"
$config = Get-Content -Path $configFile | ConvertFrom-Json

$sourceOU = $config.SourceOU
$disabledOU = $config.DisabledOU
$offboardFolder = Join-Path $PSScriptRoot "Offboarded Users"
$logFolder = Join-Path $PSScriptRoot "Logs"
$logFile = Join-Path $logFolder "offboarding.log"
$offboardedUsers = @()

# Ensure offboard folder exists
if (!(Test-Path $offboardFolder)) {
    New-Item -Path $offboardFolder -ItemType Directory | Out-Null
}

# Ensure log folder exists (created early so logging is available for the module checks below)
if (!(Test-Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory | Out-Null
}

# Import required modules up front so a missing dependency fails fast with a clear message
# instead of failing deep inside a Get-ADUser/Connect-* call.
$requiredModules = @("ActiveDirectory", "ExchangeOnlineManagement", "Microsoft.Graph")
foreach ($moduleName in $requiredModules) {
    try {
        Import-Module -Name $moduleName -ErrorAction Stop
    }
    catch {
        Add-LogEntry "FATAL: Required module '$moduleName' is not installed or failed to load: $_" "ERROR"
        Write-Error "Required module '$moduleName' is not installed or failed to load. See $logFile for details."
        exit 1
    }
}
Add-LogEntry "Required modules loaded: $($requiredModules -join ', ')"

if ($DryRun) {
    Add-LogEntry "==================== DRY RUN MODE - NO CHANGES WILL BE MADE ====================" "WARNING"
}

# O365 Configuration
if (!$config.O365) {
    Add-LogEntry "ERROR: O365 configuration section missing from config.json" "ERROR"
    exit 1
}

$tenantId = $config.O365.TenantId
$organization = $config.O365.Organization
$appId = $config.O365.AppId
$certThumbprint = $config.O365.CertificateThumbprint

if (!$tenantId -or !$organization -or !$appId -or !$certThumbprint) {
    Add-LogEntry "ERROR: O365 configuration incomplete - missing TenantId, Organization, AppId, or CertificateThumbprint" "ERROR"
    exit 1
}

# Email Configuration
$emailSender     = $config.Email.SenderAddress
$emailRecipients = @($config.Email.Recipients)

# Auto-reply Configuration
$autoReplyEnabled      = [bool]$config.AutoReply.Enabled
$autoReplyTemplatePath = Join-Path $PSScriptRoot "OOO-Template.txt"

# Notifications Configuration (Teams webhook)
$teamsWebhookEnabled = [bool]$config.Notifications.TeamsWebhookEnabled
$teamsWebhookUrl     = $config.Notifications.TeamsWebhookUrl

# Inactivity Automation Configuration (coordinates with Disable-InactiveUsers.ps1)
$inactivityAutoFeed           = [bool]$config.Inactivity.AutoFeedToOffboarding
$inactivityPendingReviewGroup = $config.Inactivity.PendingReviewGroup

# Summary tracking
$script:userResults = @{}
$script:runErrors   = [System.Collections.Generic.List[string]]::new()

# Logging function
function Add-LogEntry {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "$timestamp [$Level] $Message`n"
    [System.IO.File]::AppendAllText($logFile, $logMessage, [System.Text.Encoding]::UTF8)
    if ($Level -eq "ERROR") { $script:runErrors.Add("$timestamp - $Message") }
}

# User-specific logging function
function Add-UserLogEntry {
    param (
        [string]$Username,
        [string]$Message,
        [string]$Level = "INFO"
    )
    $userFolder = Join-Path $offboardFolder $username
    $userLogFile = "$userFolder\o365-operations.log"
    
    if (!(Test-Path $userFolder)) {
        New-Item -Path $userFolder -ItemType Directory -Force | Out-Null
    }
    
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "$timestamp [$Level] $Message`n"
    [System.IO.File]::AppendAllText($userLogFile, $logMessage, [System.Text.Encoding]::UTF8)
    if ($Level -eq "ERROR") { $script:runErrors.Add("$timestamp [$Username] - $Message") }
}

# Find certificate in either LocalMachine or CurrentUser store
function Get-AuthenticationCertificate {
    param(
        [string]$CertThumbprint
    )
    
    try {
        # Try LocalMachine store first (preferred for services)
        $cert = Get-ChildItem Cert:\LocalMachine\My -ErrorAction SilentlyContinue | Where-Object {$_.Thumbprint -eq $CertThumbprint}
        if ($cert) {
            Add-LogEntry "Found certificate in LocalMachine\\My store"
            return $cert
        }
        
        # Fall back to CurrentUser store
        $cert = Get-ChildItem Cert:\CurrentUser\My -ErrorAction SilentlyContinue | Where-Object {$_.Thumbprint -eq $CertThumbprint}
        if ($cert) {
            Add-LogEntry "WARNING: Certificate found in CurrentUser\\My store (not recommended for scheduled tasks)" "WARNING"
            return $cert
        }
        
        Add-LogEntry "Certificate not found in any store. Thumbprint: $CertThumbprint" "ERROR"
        return $null
    }
    catch {
        Add-LogEntry "Error retrieving certificate: $_" "ERROR"
        return $null
    }
}

# Connect to O365 services using certificate-based authentication
function Connect-O365Services {
    param(
        [string]$TenantId,
        [string]$Organization,
        [string]$AppId,
        [string]$CertThumbprint
    )
    
    try {
        # Verify certificate exists
        $cert = Get-AuthenticationCertificate -CertThumbprint $CertThumbprint
        if (!$cert) {
            Add-LogEntry "Cannot proceed with O365 operations - certificate not found" "ERROR"
            return $false
        }
        
        Add-LogEntry "Connecting to Exchange Online (Organization: $Organization)..."
        Connect-ExchangeOnline `
            -AppId $AppId `
            -CertificateThumbprint $CertThumbprint `
            -Organization $Organization
        Add-LogEntry "Successfully connected to Exchange Online"
        
        Add-LogEntry "Connecting to Microsoft Graph..."
        Connect-MgGraph -CertificateThumbprint $CertThumbprint `
                        -ClientId $AppId `
                        -TenantId $TenantId `
                        -NoWelcome | Out-Null
        Add-LogEntry "Successfully connected to Microsoft Graph"
        
        return $true
    }
    catch {
        Add-LogEntry "Failed to connect to O365 services: $_" "ERROR"
        return $false
    }
}

# Convert mailbox to shared and wait for confirmation
function Convert-MailboxToShared {
    param(
        [string]$Username,
        [string]$UserPrincipalName,
        [int]$TimeoutSeconds = 300,
        [int]$CheckIntervalSeconds = 30,
        [switch]$DryRun
    )
    
    try {
        if ($DryRun) {
            Add-UserLogEntry $Username "[DRYRUN] Would convert mailbox to shared and wait for confirmation"
            return $true
        }

        Add-UserLogEntry $Username "Starting mailbox conversion to shared mailbox..."
        
        # Convert mailbox to shared
        Set-Mailbox -Identity $UserPrincipalName -Type Shared -ErrorAction Stop
        Add-UserLogEntry $Username "Mailbox converted to shared type"
        
        # Wait for confirmation with retries
        $elapsed = 0
        $maxWait = $TimeoutSeconds
        $checkInterval = $CheckIntervalSeconds
        $confirmed = $false
        
        Add-UserLogEntry $Username "Waiting for mailbox conversion to be confirmed (max $TimeoutSeconds seconds, checking every $CheckIntervalSeconds seconds)..."
        
        while ($elapsed -lt $maxWait) {
            Start-Sleep -Seconds $checkInterval
            $elapsed += $checkInterval
            
            try {
                $mailbox = Get-Mailbox -Identity $UserPrincipalName -ErrorAction Stop
                
                if ($mailbox.RecipientTypeDetails -eq "SharedMailbox") {
                    Add-UserLogEntry $Username "Mailbox successfully confirmed as shared mailbox after $elapsed seconds"
                    $confirmed = $true
                    break
                }
                else {
                    Add-UserLogEntry $Username "Mailbox conversion pending... Current type: $($mailbox.RecipientTypeDetails) (checked at $elapsed seconds)"
                }
            }
            catch {
                Add-UserLogEntry $Username "Error checking mailbox status at $elapsed seconds: $_" "WARNING"
            }
        }
        
        if ($confirmed) {
            Add-UserLogEntry $Username "Mailbox conversion confirmed successfully"
            return $true
        }
        else {
            Add-UserLogEntry $Username "Mailbox conversion did not complete within $TimeoutSeconds seconds timeout" "ERROR"
            return $false
        }
    }
    catch {
        Add-UserLogEntry $Username "Failed to convert mailbox to shared: $_" "ERROR"
        return $false
    }
}

# Get current licenses and remove all assigned licenses
function Remove-AllUserLicenses {
    param(
        [string]$Username,
        [string]$UserPrincipalName,
        [switch]$DryRun
    )
    
    try {
        Add-UserLogEntry $Username "Retrieving current licenses assigned to user..."
        
        # Get user object from Microsoft Graph
        $user = Get-MgUser -UserId $UserPrincipalName -ErrorAction Stop
        
        # Get assigned licenses
        $assignedLicenses = Get-MgUserLicenseDetail -UserId $user.Id -ErrorAction Stop
        
        if ($assignedLicenses -and $assignedLicenses.Count -gt 0) {
            Add-UserLogEntry $Username "Current assigned licenses:"
            foreach ($license in $assignedLicenses) {
                Add-UserLogEntry $Username "  - $($license.SkuDisplayName) (SKU ID: $($license.SkuId))"
            }
            
            # Build array of SKU IDs to remove (must be proper GUID array, not hashtables)
            $skuIds = @()
            foreach ($license in $assignedLicenses) {
                $skuIds += $license.SkuId
            }
            
            if ($DryRun) {
                Add-UserLogEntry $Username "[DRYRUN] Would remove $($skuIds.Count) license(s)"
                return $true
            }

            # Remove all licenses using proper format
            Set-MgUserLicense -UserId $user.Id -AddLicenses @() -RemoveLicenses $skuIds -ErrorAction Stop
            Add-UserLogEntry $Username "Successfully removed all licenses ($($skuIds.Count) license(s))"
            
            return $true
        }
        else {
            Add-UserLogEntry $Username "No licenses currently assigned to user"
            return $true
        }
    }
    catch {
        Add-UserLogEntry $Username "Failed to remove licenses: $_" "ERROR"
        return $false
    }
}

# Disconnect O365 services
function Disconnect-O365Services {
    try {
        Add-LogEntry "Disconnecting from O365 services..."
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
        Add-LogEntry "Disconnected from O365 services"
    }
    catch {
        Add-LogEntry "Warning during O365 disconnection: $_" "WARNING"
    }
}

# Revoke all active sign-in sessions / refresh tokens for a user, so existing browser sessions
# and cached tokens on devices are immediately invalidated (disabling the AD account alone does
# not do this for Entra ID/cloud sessions).
function Revoke-UserSessions {
    param(
        [string]$Username,
        [string]$UserPrincipalName,
        [switch]$DryRun
    )

    try {
        if ($DryRun) {
            Add-UserLogEntry $Username "[DRYRUN] Would revoke all sign-in sessions and refresh tokens"
            return $true
        }

        Revoke-MgUserSignInSession -UserId $UserPrincipalName -ErrorAction Stop | Out-Null
        Add-UserLogEntry $Username "Revoked all sign-in sessions and refresh tokens"
        return $true
    }
    catch {
        Add-UserLogEntry $Username "Failed to revoke sign-in sessions: $_" "ERROR"
        return $false
    }
}

# Remove all registered authentication methods (Authenticator app, phone, FIDO2, Windows Hello,
# software OTP, etc.) so cached/registered devices can no longer complete MFA. The default
# password method cannot be removed this way and is skipped automatically.
function Remove-UserAuthenticationMethods {
    param(
        [string]$Username,
        [string]$UserPrincipalName,
        [switch]$DryRun
    )

    try {
        $methods = Get-MgUserAuthenticationMethod -UserId $UserPrincipalName -ErrorAction Stop
        $removableMethods = @($methods | Where-Object {
            $_.AdditionalProperties['@odata.type'] -ne '#microsoft.graph.passwordAuthenticationMethod'
        })

        if ($removableMethods.Count -eq 0) {
            Add-UserLogEntry $Username "No removable authentication methods found (only password method present)"
            return $true
        }

        $allSucceeded = $true
        foreach ($method in $removableMethods) {
            $methodType = ($method.AdditionalProperties['@odata.type'] -replace '#microsoft\.graph\.', '')
            try {
                if ($DryRun) {
                    Add-UserLogEntry $Username "[DRYRUN] Would remove authentication method: $methodType"
                    continue
                }

                Remove-MgUserAuthenticationMethod -UserId $UserPrincipalName -AuthenticationMethodId $method.Id -ErrorAction Stop
                Add-UserLogEntry $Username "Removed authentication method: $methodType"
            }
            catch {
                Add-UserLogEntry $Username "Failed to remove authentication method (${methodType}): $_" "WARNING"
                $allSucceeded = $false
            }
        }

        return $allSucceeded
    }
    catch {
        Add-UserLogEntry $Username "Failed to retrieve authentication methods: $_" "ERROR"
        return $false
    }
}

# Remove the user from any cloud-only Microsoft 365 Groups/Teams. Remove-ADGroupMember only
# touches on-prem AD-synced groups, so cloud-native group/Team memberships need a separate
# Graph call. Results are written to a dedicated file in the user's folder. Groups where the
# user is the sole owner are skipped (to avoid orphaning the group/Team) and flagged for
# manual review.
function Remove-UserM365GroupMemberships {
    param(
        [string]$Username,
        [string]$UserPrincipalName,
        [string]$UserFolder,
        [switch]$DryRun
    )

    $results = [System.Collections.Generic.List[object]]::new()

    try {
        $mgUser = Get-MgUser -UserId $UserPrincipalName -ErrorAction Stop
        $memberships = @(Get-MgUserMemberOf -UserId $mgUser.Id -All -ErrorAction Stop |
            Where-Object { $_.AdditionalProperties['@odata.type'] -eq '#microsoft.graph.group' })

        foreach ($membership in $memberships) {
            $groupId = $membership.Id
            try {
                $group = Get-MgGroup -GroupId $groupId -Property "Id,DisplayName,OnPremisesSyncEnabled" -ErrorAction Stop

                # Skip groups synced from on-prem AD - those are already handled via Remove-ADGroupMember
                if ($group.OnPremisesSyncEnabled) {
                    continue
                }

                # Skip if the user is the sole owner, to avoid orphaning the group/Team
                $owners = @(Get-MgGroupOwner -GroupId $groupId -All -ErrorAction SilentlyContinue)
                if ($owners.Count -eq 1 -and $owners[0].Id -eq $mgUser.Id) {
                    Add-UserLogEntry $Username "Skipped M365 Group '$($group.DisplayName)' - user is the sole owner. Assign a new owner and remove manually." "WARNING"
                    $results.Add([PSCustomObject]@{ GroupName = $group.DisplayName; Action = "Skipped-SoleOwner" })
                    continue
                }

                if ($DryRun) {
                    Add-UserLogEntry $Username "[DRYRUN] Would remove from M365 Group/Team '$($group.DisplayName)'"
                    $results.Add([PSCustomObject]@{ GroupName = $group.DisplayName; Action = "DryRun" })
                    continue
                }

                Remove-MgGroupMemberByRef -GroupId $groupId -DirectoryObjectId $mgUser.Id -ErrorAction Stop
                Add-UserLogEntry $Username "Removed from M365 Group/Team '$($group.DisplayName)'"
                $results.Add([PSCustomObject]@{ GroupName = $group.DisplayName; Action = "Removed" })
            }
            catch {
                Add-UserLogEntry $Username "Failed to process M365 Group '$groupId': $_" "ERROR"
                $results.Add([PSCustomObject]@{ GroupName = $groupId; Action = "Failed" })
            }
        }

        # Save results to a dedicated file in the user's folder (overwritten each run)
        $m365GroupsFile = Join-Path $UserFolder "m365-groups.txt"
        if ($results.Count -gt 0) {
            $results | ForEach-Object { "$($_.GroupName) [$($_.Action)]" } | Set-Content -Path $m365GroupsFile
        }
        else {
            Set-Content -Path $m365GroupsFile -Value "No cloud-only Microsoft 365 Group/Team memberships found."
        }

        return @($results | Where-Object { $_.Action -eq "Removed" }).Count
    }
    catch {
        Add-UserLogEntry $Username "Failed to retrieve Microsoft 365 Group memberships: $_" "ERROR"
        return 0
    }
}

# Apply an out-of-office auto-reply using the customizable template file at the repo root
# (OOO-Template.txt). Supports {DisplayName}, {ManagerName}, and {ManagerEmail} placeholders.
function Set-UserAutoReply {
    param(
        [string]$Username,
        [string]$DisplayName,
        [string]$UserPrincipalName,
        [string]$ManagerName,
        [string]$ManagerEmail,
        [string]$TemplatePath,
        [switch]$DryRun
    )

    try {
        if (!(Test-Path $TemplatePath)) {
            Add-UserLogEntry $Username "Auto-reply template not found at '$TemplatePath' - skipping auto-reply" "WARNING"
            return $false
        }

        $template    = Get-Content -Path $TemplatePath -Raw
        $managerName = if ($ManagerName) { $ManagerName } else { "the relevant department" }
        $message     = $template.Replace('{DisplayName}', $DisplayName).Replace('{ManagerName}', $managerName).Replace('{ManagerEmail}', $ManagerEmail)

        if ($DryRun) {
            Add-UserLogEntry $Username "[DRYRUN] Would set auto-reply using template '$TemplatePath'"
            return $true
        }

        Set-MailboxAutoReplyConfiguration -Identity $UserPrincipalName -AutoReplyState Enabled `
            -InternalMessage $message -ExternalMessage $message -ExternalAudience All -ErrorAction Stop
        Add-UserLogEntry $Username "Auto-reply enabled using template '$TemplatePath'"
        return $true
    }
    catch {
        Add-UserLogEntry $Username "Failed to set auto-reply: $_" "ERROR"
        return $false
    }
}

# Export a structured CSV + JSON manifest of this run's results for reporting/compliance
# (e.g. Power BI, SharePoint list import, long-term audit evidence) alongside the HTML email.
function Export-RunManifest {
    param(
        [string]$LogFolder
    )

    try {
        $timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
        $runDate   = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

        $manifest = foreach ($u in ($script:userResults.Keys | Sort-Object)) {
            $r = $script:userResults[$u]
            [PSCustomObject]@{
                Username          = $u
                RunDate           = $runDate
                ADStatus          = $r.ADStatus
                GroupsRemoved     = $r.GroupsRemoved
                M365GroupsRemoved = $r.M365GroupsRemoved
                MailboxConverted  = $r.MailboxConverted
                LicensesRemoved   = $r.LicensesRemoved
                AccessRevoked     = $r.AccessRevoked
                AutoReplySet      = $r.AutoReplySet
            }
        }

        if ($manifest) {
            $csvPath  = Join-Path $LogFolder "offboarding-manifest-$timestamp.csv"
            $jsonPath = Join-Path $LogFolder "offboarding-manifest-$timestamp.json"
            $manifest | Export-Csv -Path $csvPath -NoTypeInformation
            $manifest | ConvertTo-Json -Depth 4 | Set-Content -Path $jsonPath
            Add-LogEntry "Exported run manifest: $csvPath and $jsonPath"
        }
    }
    catch {
        Add-LogEntry "Failed to export run manifest: $_" "ERROR"
    }
}

# Send a Microsoft Teams incoming-webhook notification summarizing this run. Only fires when
# there's something worth notifying about (users offboarded or errors), not on empty no-op runs.
function Send-TeamsWebhookNotification {
    param(
        [string]$WebhookUrl,
        [switch]$DryRun
    )

    $userCount  = $script:userResults.Count
    $errorCount = $script:runErrors.Count

    if ($userCount -eq 0 -and $errorCount -eq 0) {
        return
    }

    $color = if ($errorCount -gt 0) { "C62828" } else { "2E7D32" }
    $title = if ($errorCount -gt 0) {
        "[ACTION REQUIRED] Offboarding run completed with $errorCount error(s)"
    } else {
        "Offboarding run completed - $userCount user(s) processed"
    }
    $userList = ($script:userResults.Keys | Sort-Object) -join ', '

    $payload = @{
        "@type"    = "MessageCard"
        "@context" = "http://schema.org/extensions"
        themeColor = $color
        summary    = $title
        title      = $title
        text       = "**Users processed:** $userList  `n`n**Errors:** $errorCount"
    } | ConvertTo-Json -Depth 4

    try {
        if ($DryRun) {
            Add-LogEntry "[DRYRUN] Would send Teams webhook notification: $title"
            return
        }

        Invoke-RestMethod -Uri $WebhookUrl -Method Post -Body $payload -ContentType 'application/json' -ErrorAction Stop | Out-Null
        Add-LogEntry "Teams webhook notification sent"
    }
    catch {
        Add-LogEntry "Failed to send Teams webhook notification: $_" "ERROR"
    }
}

# Send a summary email via Microsoft Graph
# NOTE: Requires Mail.Send application permission on the app registration in Azure AD
function Send-SummaryEmail {
    param(
        [string]$SenderAddress,
        [string[]]$Recipients,
        [switch]$DryRun
    )

    if (-not $SenderAddress -or $Recipients.Count -eq 0) {
        Add-LogEntry "Email configuration incomplete - skipping summary email" "WARNING"
        return
    }

    try {
        $runDate    = Get-Date -Format "dd MMMM yyyy HH:mm"
        $userCount  = $script:userResults.Count
        $errorCount = $script:runErrors.Count
        $subject    = "Offboarding Summary - $(Get-Date -Format 'dd MMM yyyy') - $userCount user(s) processed"
        if ($errorCount -gt 0) { $subject = "[ACTION REQUIRED] $subject" }

        # Build user results table rows
        $rows = ""
        foreach ($u in ($script:userResults.Keys | Sort-Object)) {
            $r        = $script:userResults[$u]
            $adClass  = if ($r.ADStatus -eq "Success") { "ok" } else { "err" }
            $mbClass  = switch ($r.MailboxConverted) { "Success" { "ok" } "Failed" { "err" } default { "na" } }
            $licClass = switch ($r.LicensesRemoved)  { "Success" { "ok" } "Failed" { "err" } default { "na" } }
            $accClass = switch ($r.AccessRevoked)    { "Success" { "ok" } "Partial" { "warn" } "Failed" { "err" } default { "na" } }
            $arClass  = switch ($r.AutoReplySet)     { "Success" { "ok" } "Failed" { "err" } default { "na" } }
            $rows += "<tr><td>$u</td><td class=`"$adClass`">$($r.ADStatus)</td><td>$($r.GroupsRemoved)</td><td>$($r.M365GroupsRemoved)</td><td class=`"$mbClass`">$($r.MailboxConverted)</td><td class=`"$licClass`">$($r.LicensesRemoved)</td><td class=`"$accClass`">$($r.AccessRevoked)</td><td class=`"$arClass`">$($r.AutoReplySet)</td></tr>"
        }

        # Build errors section
        if ($errorCount -gt 0) {
            $errRows = ""
            foreach ($e in $script:runErrors) {
                $escaped  = $e.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;')
                $errRows += "<tr><td>$escaped</td></tr>"
            }
            $errSection = "<h3 style='color:#c62828;'>Errors ($errorCount)</h3><table><thead><tr><th>Error Detail</th></tr></thead><tbody>$errRows</tbody></table>"
        } else {
            $errSection = "<p style='color:#2e7d32;font-weight:bold;'>&#10003; No errors occurred during this run.</p>"
        }

        $html = @"
<html><head><style>
body{font-family:Arial,sans-serif;font-size:13px;color:#333}
h2{color:#003366}h3{color:#444;margin-top:20px}
table{border-collapse:collapse;width:100%;margin-bottom:16px}
th{background:#003366;color:#fff;padding:8px 10px;text-align:left}
td{padding:7px 10px;border-bottom:1px solid #ddd}
tr:nth-child(even) td{background:#f7f7f7}
.ok{color:#2e7d32;font-weight:bold}.err{color:#c62828;font-weight:bold}.warn{color:#f57f17;font-weight:bold}.na{color:#888}
</style></head><body>
<h2>Offboarding Summary</h2>
<p><strong>Run date:</strong> $runDate &nbsp;&nbsp; <strong>Users processed:</strong> $userCount</p>
<table>
<thead><tr><th>Username</th><th>AD Status</th><th>Groups Removed</th><th>M365 Groups</th><th>Mailbox Converted</th><th>Licenses Removed</th><th>Access Revoked</th><th>Auto-Reply</th></tr></thead>
<tbody>$rows</tbody>
</table>
$errSection
</body></html>
"@

        $toList = @($Recipients | ForEach-Object { @{ EmailAddress = @{ Address = $_ } } })
        $params = @{
            Message = @{
                Subject = $subject
                Body = @{
                    ContentType = "HTML"
                    Content     = $html
                }
                ToRecipients = $toList
            }
            SaveToSentItems = $false
        }

        if ($DryRun) {
            Add-LogEntry "[DRYRUN] Would send summary email to: $($Recipients -join ', ') (Subject: $subject)"
            return
        }

        Send-MgUserMail -UserId $SenderAddress -BodyParameter $params -ErrorAction Stop
        Add-LogEntry "Summary email sent to: $($Recipients -join ', ')"
    }
    catch {
        Add-LogEntry "Failed to send summary email: $_" "ERROR"
    }
}

# Get disabled users from both OUs
$usersFromSourceOU = Get-ADUser -SearchBase $sourceOU -Filter {Enabled -eq $false} -Properties MemberOf, Manager
#$usersFromDisabledOU = Get-ADUser -SearchBase $disabledOU -Filter * -Properties MemberOf, Manager
$allUsers = $usersFromSourceOU # + $usersFromDisabledOU

# Exclude users disabled by Disable-InactiveUsers.ps1 that are pending manual review (unless
# AutoFeedToOffboarding is enabled in config.json) - these shouldn't be swept into a full
# offboarding pipeline run until a human confirms the account is actually meant to leave.
if (!$inactivityAutoFeed -and $inactivityPendingReviewGroup) {
    try {
        $pendingReviewGroupDN = (Get-ADGroup -Identity $inactivityPendingReviewGroup -ErrorAction Stop).DistinguishedName
        $allUsers = @($allUsers | Where-Object { $_.MemberOf -notcontains $pendingReviewGroupDN })
    }
    catch {
        Add-LogEntry "Could not resolve pending-review group '$inactivityPendingReviewGroup' - no exclusion applied: $_" "WARNING"
    }
}

# Build a lookup of direct reports by manager DN once, instead of re-querying the whole
# SourceOU for every processed user (which was previously O(n^2) against the OU).
Add-LogEntry "Building manager lookup for direct-report cleanup..."
$allSourceOUUsers = Get-ADUser -SearchBase $sourceOU -Filter * -Properties Manager
$directReportsByManager = @{}
foreach ($u in $allSourceOUUsers) {
    if ($u.Manager) {
        if (!$directReportsByManager.ContainsKey($u.Manager)) {
            $directReportsByManager[$u.Manager] = [System.Collections.Generic.List[object]]::new()
        }
        $directReportsByManager[$u.Manager].Add($u)
    }
}

# Phase 1: Process AD operations for all disabled users
foreach ($user in $allUsers) {
    try {
        $username = $user.SamAccountName
        $script:userResults[$username] = @{ ADStatus = "Success"; GroupsRemoved = 0; M365GroupsRemoved = 0; MailboxConverted = "N/A"; LicensesRemoved = "N/A"; AccessRevoked = "N/A"; AutoReplySet = "N/A"; ManagerName = ""; ManagerEmail = "" }
        $userFolder = Join-Path $offboardFolder $username

        # Create user folder
        if (!(Test-Path $userFolder)) {
            New-Item -Path $userFolder -ItemType Directory | Out-Null
            Add-LogEntry "Created folder for $username"
        }

        # Export and remove group memberships
        $groups = $user.MemberOf | ForEach-Object { Get-ADGroup $_ }
        $groups | Select-Object -ExpandProperty Name | Out-File -FilePath "$userFolder\groups.txt" -Append
        Add-LogEntry "Exported group memberships for $username"

        foreach ($group in $groups) {
            try {
                if ($DryRun) {
                    Add-LogEntry "[DRYRUN] Would remove $username from group $($group.Name)"
                }
                else {
                    Remove-ADGroupMember -Identity $group -Members $user -Confirm:$false -ErrorAction Stop
                    Add-LogEntry "Removed $username from group $($group.Name)"
                }
            } catch {
                Add-LogEntry "Failed to remove $username from group $($group.Name): $_" "ERROR"
            }
        }
        $script:userResults[$username].GroupsRemoved = $groups.Count

        # Capture manager details before clearing the attribute (used later for the auto-reply template)
        if ($user.Manager) {
            try {
                $managerUser = Get-ADUser -Identity $user.Manager -Properties DisplayName, EmailAddress -ErrorAction Stop
                $script:userResults[$username].ManagerName = $managerUser.DisplayName
                $script:userResults[$username].ManagerEmail = $managerUser.EmailAddress
            }
            catch {
                Add-LogEntry "Could not resolve manager details for ${username}: $_" "WARNING"
            }
        }

        # Clear manager attribute
        try {
            if ($DryRun) {
                Add-LogEntry "[DRYRUN] Would clear manager attribute for $username"
            }
            else {
                Set-ADUser -Identity $user.DistinguishedName -Manager $null -ErrorAction Stop
                Add-LogEntry "Cleared manager attribute for $username"
            }
        }
        catch {
            Add-LogEntry "Failed to clear manager attribute for ${username}: $_" "ERROR"
        }

        # Clear direct reports (remove this user as manager from others)
        $directReports = if ($directReportsByManager.ContainsKey($user.DistinguishedName)) { $directReportsByManager[$user.DistinguishedName] } else { @() }

        foreach ($report in $directReports) {
            try {
                if ($DryRun) {
                    Add-LogEntry "[DRYRUN] Would clear $username as manager for direct report $($report.SamAccountName)"
                }
                else {
                    Set-ADUser -Identity $report.DistinguishedName -Manager $null -ErrorAction Stop
                    Add-LogEntry "Cleared $username as manager for direct report $($report.SamAccountName)"
                }
            }
            catch {
                Add-LogEntry "Failed to clear $username as manager for direct report $($report.SamAccountName): $_" "ERROR"
            }
        }

        
        # Move to Disabled OU if not already there
        if ($user.DistinguishedName -notlike "*$disabledOU*") {
            try {
        # Check for CN conflict in target OU
            $existingConflict = Get-ADObject -SearchBase $disabledOU -LDAPFilter "(cn=$($user.Name))" -ErrorAction SilentlyContinue

            if ($existingConflict) {
                # Build a unique CN – include sAMAccountName and a tag
                $newCN = "Disabled - $($user.SamAccountName) - $($user.Name)"

                if ($DryRun) {
                    Add-LogEntry "[DRYRUN] Would rename RDN for $($user.SamAccountName) to '$newCN' to avoid CN conflict in Disabled OU"
                }
                else {
                    # Rename the object to avoid RDN collision
                    Rename-ADObject -Identity $user.DistinguishedName -NewName $newCN -ErrorAction Stop
                    Add-LogEntry "Renamed RDN for $($user.SamAccountName) to '$newCN' to avoid CN conflict in Disabled OU"

                    # Refresh the DN after rename (DN changes when CN changes)
                    $user = Get-ADUser -Identity $user.SamAccountName
                }
            }

            if ($DryRun) {
                Add-LogEntry "[DRYRUN] Would move $($user.SamAccountName) to Disabled Accounts OU"
            }
            else {
                # Now move into the Disabled OU
                Move-ADObject -Identity $user.DistinguishedName -TargetPath $disabledOU -ErrorAction Stop
                Add-LogEntry "Moved $($user.SamAccountName) to Disabled Accounts OU"
            }
            }
        catch {
            Add-LogEntry "Failed to move $($user.SamAccountName) to Disabled OU: $_" "ERROR"
        }
        }

        $offboardedUsers += $username
    }
    catch {
        Add-LogEntry "Error processing $($user.SamAccountName): $_" "ERROR"
        if ($username -and $script:userResults.ContainsKey($username)) {
            $script:userResults[$username].ADStatus = "Error"
        }
    }
}

# Phase 2: Connect to O365 and process mailbox/licenses
if ($offboardedUsers.Count -gt 0) {
    $o365Connected = Connect-O365Services -TenantId $tenantId -Organization $organization -AppId $appId -CertThumbprint $certThumbprint
    
    if ($o365Connected) {
        Add-LogEntry "Processing O365 operations for $($offboardedUsers.Count) offboarded user(s)..."
        
        foreach ($username in $offboardedUsers) {
            try {
                Add-UserLogEntry $username "=== O365 Offboarding Operations Started ==="
                
                # Get the user's UPN from AD
                $adUser = Get-ADUser -Identity $username -Properties UserPrincipalName, DisplayName
                $userPrincipalName = $adUser.UserPrincipalName
                
                Add-UserLogEntry $username "User Principal Name: $userPrincipalName"
                
                # Step 1: Convert mailbox to shared
                $mailboxConverted = Convert-MailboxToShared -Username $username -UserPrincipalName $userPrincipalName -DryRun:$DryRun
                $script:userResults[$username].MailboxConverted = if ($mailboxConverted) { "Success" } else { "Failed" }

                # Step 2: Set an out-of-office auto-reply (independent of mailbox conversion outcome)
                if ($autoReplyEnabled) {
                    $displayName = if ($adUser.DisplayName) { $adUser.DisplayName } else { $adUser.Name }
                    $autoReplySet = Set-UserAutoReply -Username $username -DisplayName $displayName `
                        -UserPrincipalName $userPrincipalName `
                        -ManagerName $script:userResults[$username].ManagerName `
                        -ManagerEmail $script:userResults[$username].ManagerEmail `
                        -TemplatePath $autoReplyTemplatePath -DryRun:$DryRun
                    $script:userResults[$username].AutoReplySet = if ($autoReplySet) { "Success" } else { "Failed" }
                }
                else {
                    $script:userResults[$username].AutoReplySet = "Disabled"
                }

                # Step 3: Remove licenses only if mailbox conversion was successful
                if ($mailboxConverted) {
                    $licensesRemoved = Remove-AllUserLicenses -Username $username -UserPrincipalName $userPrincipalName -DryRun:$DryRun
                    $script:userResults[$username].LicensesRemoved = if ($licensesRemoved) { "Success" } else { "Failed" }

                    if ($licensesRemoved) {
                        Add-UserLogEntry $username "=== O365 Offboarding Operations Completed Successfully ==="
                    }
                    else {
                        Add-UserLogEntry $username "=== O365 Offboarding Operations Completed with License Removal Failure ===" "WARNING"
                    }
                }
                else {
                    Add-UserLogEntry $username "=== Skipping license removal due to mailbox conversion failure ===" "WARNING"
                }

                # Step 4: Revoke active sign-in sessions/refresh tokens
                $sessionsRevoked = Revoke-UserSessions -Username $username -UserPrincipalName $userPrincipalName -DryRun:$DryRun

                # Step 5: Remove registered MFA/authentication methods so cached devices can't re-authenticate
                $authMethodsRevoked = Remove-UserAuthenticationMethods -Username $username -UserPrincipalName $userPrincipalName -DryRun:$DryRun

                $script:userResults[$username].AccessRevoked = if ($sessionsRevoked -and $authMethodsRevoked) { "Success" } elseif ($sessionsRevoked -or $authMethodsRevoked) { "Partial" } else { "Failed" }

                # Step 6: Remove cloud-only Microsoft 365 Group / Teams memberships
                $o365UserFolder = Join-Path $offboardFolder $username
                $m365GroupsRemoved = Remove-UserM365GroupMemberships -Username $username -UserPrincipalName $userPrincipalName -UserFolder $o365UserFolder -DryRun:$DryRun
                $script:userResults[$username].M365GroupsRemoved = $m365GroupsRemoved
            }
            catch {
                Add-UserLogEntry $username "Error during O365 operations: $_" "ERROR"
            }
        }
        
        Send-SummaryEmail -SenderAddress $emailSender -Recipients $emailRecipients -DryRun:$DryRun
        Disconnect-O365Services
    }
    else {
        Add-LogEntry "Skipping O365 operations due to connection failure" "ERROR"
    }
}

# Export a CSV/JSON manifest of this run for reporting/compliance evidence
if ($offboardedUsers.Count -gt 0) {
    Export-RunManifest -LogFolder $logFolder
}

# Send a Teams webhook notification (only for runs with offboarded users or errors - not empty no-op runs)
if ($teamsWebhookEnabled -and $teamsWebhookUrl) {
    Send-TeamsWebhookNotification -WebhookUrl $teamsWebhookUrl -DryRun:$DryRun
}

# Final Logs entry
Add-LogEntry "=========================================="
if ($offboardedUsers.Count -gt 0) {
   Add-LogEntry "AD Offboarding completed for users: $($offboardedUsers -join ", ")"
}
else {
    Add-LogEntry "No users were offboarded in this run"
}
Add-LogEntry "=========================================="