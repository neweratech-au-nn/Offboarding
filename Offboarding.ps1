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
            $rows += "<tr><td>$u</td><td class=`"$adClass`">$($r.ADStatus)</td><td>$($r.GroupsRemoved)</td><td class=`"$mbClass`">$($r.MailboxConverted)</td><td class=`"$licClass`">$($r.LicensesRemoved)</td></tr>"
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
.ok{color:#2e7d32;font-weight:bold}.err{color:#c62828;font-weight:bold}.na{color:#888}
</style></head><body>
<h2>Offboarding Summary</h2>
<p><strong>Run date:</strong> $runDate &nbsp;&nbsp; <strong>Users processed:</strong> $userCount</p>
<table>
<thead><tr><th>Username</th><th>AD Status</th><th>Groups Removed</th><th>Mailbox Converted</th><th>Licenses Removed</th></tr></thead>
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
        $script:userResults[$username] = @{ ADStatus = "Success"; GroupsRemoved = 0; MailboxConverted = "N/A"; LicensesRemoved = "N/A" }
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
                $adUser = Get-ADUser -Identity $username -Properties UserPrincipalName
                $userPrincipalName = $adUser.UserPrincipalName
                
                Add-UserLogEntry $username "User Principal Name: $userPrincipalName"
                
                # Step 1: Convert mailbox to shared
                $mailboxConverted = Convert-MailboxToShared -Username $username -UserPrincipalName $userPrincipalName -DryRun:$DryRun
                $script:userResults[$username].MailboxConverted = if ($mailboxConverted) { "Success" } else { "Failed" }

                # Step 2: Remove licenses only if mailbox conversion was successful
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

# Final Logs entry
Add-LogEntry "=========================================="
if ($offboardedUsers.Count -gt 0) {
   Add-LogEntry "AD Offboarding completed for users: $($offboardedUsers -join ", ")"
}
else {
    Add-LogEntry "No users were offboarded in this run"
}
Add-LogEntry "=========================================="