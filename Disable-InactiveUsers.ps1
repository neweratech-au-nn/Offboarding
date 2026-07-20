[CmdletBinding()]
param(
    # Preview which accounts would be disabled, without making any actual changes.
    [switch]$DryRun
)

# Config File import
$configFile = Join-Path $PSScriptRoot "config.json"
$config = Get-Content -Path $configFile | ConvertFrom-Json

$logFolder = Join-Path $PSScriptRoot "Logs"
$logFile = Join-Path $logFolder "inactive-users.log"

# Ensure log folder exists (created early so logging is available for the checks below)
if (!(Test-Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory | Out-Null
}

# Logging function
function Add-LogEntry {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "$timestamp [$Level] $Message`n"
    [System.IO.File]::AppendAllText($logFile, $logMessage, [System.Text.Encoding]::UTF8)
}

if ($DryRun) {
    Add-LogEntry "==================== DRY RUN MODE - NO CHANGES WILL BE MADE ====================" "WARNING"
}

# Inactivity Configuration
if (!$config.Inactivity) {
    Add-LogEntry "FATAL: Inactivity configuration section missing from config.json" "ERROR"
    Write-Error "Inactivity configuration section missing from config.json. See $logFile for details."
    exit 1
}

$inactivityEnabled = [bool]$config.Inactivity.Enabled
if (!$inactivityEnabled) {
    Add-LogEntry "Inactivity.Enabled is false in config.json - exiting without scanning"
    exit 0
}

$sourceOU              = $config.SourceOU
$thresholdDays         = [int]$config.Inactivity.ThresholdDays
$checkEntraSignIn      = [bool]$config.Inactivity.CheckEntraSignIn
$autoFeedToOffboarding = [bool]$config.Inactivity.AutoFeedToOffboarding
$pendingReviewGroup    = $config.Inactivity.PendingReviewGroup
$excludedGroups        = @($config.Inactivity.ExcludedGroups)
$excludedOUs           = @($config.Inactivity.ExcludedOUs)

if (!$sourceOU) {
    Add-LogEntry "FATAL: SourceOU is missing from config.json" "ERROR"
    Write-Error "SourceOU is missing from config.json. See $logFile for details."
    exit 1
}

if (!$thresholdDays -or $thresholdDays -le 0) {
    Add-LogEntry "FATAL: Inactivity.ThresholdDays is missing or invalid in config.json" "ERROR"
    Write-Error "Inactivity.ThresholdDays is missing or invalid in config.json. See $logFile for details."
    exit 1
}

# Import required modules up front so a missing dependency fails fast with a clear message
# instead of failing deep inside a Get-ADUser/Get-MgUser call.
$requiredModules = @("ActiveDirectory")
if ($checkEntraSignIn) {
    $requiredModules += "Microsoft.Graph"
}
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

# Find certificate in either LocalMachine or CurrentUser store
function Get-AuthenticationCertificate {
    param(
        [string]$CertThumbprint
    )

    try {
        $cert = Get-ChildItem Cert:\LocalMachine\My -ErrorAction SilentlyContinue | Where-Object { $_.Thumbprint -eq $CertThumbprint }
        if ($cert) {
            Add-LogEntry "Found certificate in LocalMachine\My store"
            return $cert
        }

        $cert = Get-ChildItem Cert:\CurrentUser\My -ErrorAction SilentlyContinue | Where-Object { $_.Thumbprint -eq $CertThumbprint }
        if ($cert) {
            Add-LogEntry "WARNING: Certificate found in CurrentUser\My store (not recommended for scheduled tasks)" "WARNING"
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

# Connect to Microsoft Graph (read-only - only used to check Entra ID sign-in activity)
$graphConnected = $false
if ($checkEntraSignIn) {
    if (!$config.O365 -or !$config.O365.TenantId -or !$config.O365.AppId -or !$config.O365.CertificateThumbprint) {
        Add-LogEntry "Inactivity.CheckEntraSignIn is enabled but the O365 configuration section is missing/incomplete - falling back to AD-only for this run" "WARNING"
    }
    else {
        try {
            $cert = Get-AuthenticationCertificate -CertThumbprint $config.O365.CertificateThumbprint
            if ($cert) {
                Add-LogEntry "Connecting to Microsoft Graph..."
                Connect-MgGraph -CertificateThumbprint $config.O365.CertificateThumbprint `
                    -ClientId $config.O365.AppId `
                    -TenantId $config.O365.TenantId `
                    -NoWelcome | Out-Null
                Add-LogEntry "Successfully connected to Microsoft Graph"
                $graphConnected = $true
            }
            else {
                Add-LogEntry "Cannot check Entra ID sign-in activity - certificate not found. Falling back to AD-only for this run." "WARNING"
            }
        }
        catch {
            Add-LogEntry "Failed to connect to Microsoft Graph: $_. Falling back to AD-only for this run." "WARNING"
        }
    }
}

# Build the set of excluded user DNs from configured security groups (e.g. service accounts,
# execs on approved extended leave, etc.) - resolved recursively so nested groups are honored.
$excludedDNs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($groupName in $excludedGroups) {
    if (!$groupName) { continue }
    try {
        Get-ADGroupMember -Identity $groupName -Recursive -ErrorAction Stop |
            Where-Object { $_.objectClass -eq 'user' } |
            ForEach-Object { $excludedDNs.Add($_.distinguishedName) | Out-Null }
    }
    catch {
        Add-LogEntry "Could not resolve excluded group '$groupName' - continuing without it: $_" "WARNING"
    }
}

# Returns $true if the given DN falls under one of the configured excluded OUs.
function Test-InExcludedOU {
    param([string]$DistinguishedName)
    foreach ($ou in $excludedOUs) {
        if ($ou -and $DistinguishedName -like "*$ou") { return $true }
    }
    return $false
}

Add-LogEntry "Scanning '$sourceOU' for enabled users inactive $thresholdDays+ days (Entra check: $checkEntraSignIn)..."

$candidateUsers = Get-ADUser -SearchBase $sourceOU -Filter { Enabled -eq $true } `
    -Properties LastLogonTimestamp, whenCreated, DistinguishedName, DisplayName, UserPrincipalName

$now            = Get-Date
$disabledCount  = 0
$skippedCount   = 0

foreach ($user in $candidateUsers) {
    if ($excludedDNs.Contains($user.DistinguishedName) -or (Test-InExcludedOU $user.DistinguishedName)) {
        $skippedCount++
        continue
    }

    $adLastActivity    = if ($user.LastLogonTimestamp) { [DateTime]::FromFileTime($user.LastLogonTimestamp) } else { $null }
    $entraLastActivity = $null

    if ($checkEntraSignIn -and $graphConnected -and $user.UserPrincipalName) {
        try {
            $mgUser = Get-MgUser -UserId $user.UserPrincipalName -Property "signInActivity" -ErrorAction Stop
            $signIns = @($mgUser.SignInActivity.LastSignInDateTime, $mgUser.SignInActivity.LastNonInteractiveSignInDateTime) | Where-Object { $_ }
            if ($signIns) {
                $entraLastActivity = ($signIns | Sort-Object -Descending | Select-Object -First 1)
            }
        }
        catch {
            Add-LogEntry "Could not retrieve Entra ID sign-in activity for $($user.SamAccountName) - using AD data only: $_" "WARNING"
        }
    }

    # Use whichever data source shows more recent activity
    $lastActivity = @($adLastActivity, $entraLastActivity) | Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1

    # Accounts that have never signed in anywhere have no LastLogonTimestamp/signInActivity -
    # fall back to account creation date so brand-new accounts aren't disabled on day one.
    $usedFallback = $false
    if (!$lastActivity) {
        $lastActivity = $user.whenCreated
        $usedFallback = $true
    }

    $daysInactive = [math]::Floor(($now - $lastActivity).TotalDays)

    if ($daysInactive -lt $thresholdDays) {
        continue
    }

    $reason = if ($usedFallback) {
        "never signed in - account created $daysInactive days ago"
    }
    else {
        "last activity $daysInactive days ago ($($lastActivity.ToString('yyyy-MM-dd')))"
    }

    if ($DryRun) {
        Add-LogEntry "[DRYRUN] Would disable '$($user.SamAccountName)' - $reason"
        $disabledCount++
        continue
    }

    try {
        Disable-ADAccount -Identity $user.DistinguishedName -ErrorAction Stop
        Add-LogEntry "Disabled '$($user.SamAccountName)' - $reason"
        $disabledCount++
    }
    catch {
        Add-LogEntry "Failed to disable '$($user.SamAccountName)': $_" "ERROR"
        continue
    }

    # If auto-feed into the full Offboarding.ps1 pipeline is turned off, mark the account as
    # pending review so it's excluded from that script's next disabled-user sweep.
    if (!$autoFeedToOffboarding -and $pendingReviewGroup) {
        try {
            Add-ADGroupMember -Identity $pendingReviewGroup -Members $user.DistinguishedName -ErrorAction Stop
            Add-LogEntry "Added '$($user.SamAccountName)' to pending-review group '$pendingReviewGroup' - excluded from automatic full offboarding until reviewed"
        }
        catch {
            Add-LogEntry "Disabled '$($user.SamAccountName)' but failed to add it to pending-review group '$pendingReviewGroup': $_" "WARNING"
        }
    }
}

Add-LogEntry "Scan complete. Users disabled: $disabledCount. Users skipped (excluded): $skippedCount."

if ($graphConnected) {
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}
