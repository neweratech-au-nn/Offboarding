# Script to copy permissions (group memberships) from an offboarded user to another user

Write-Host "Script started"

# Config File import
$configFile = Join-Path $PSScriptRoot "config.json"
$config = Get-Content -Path $configFile | ConvertFrom-Json

# Define the offboard folder
$offboardFolder = Join-Path $PSScriptRoot "Offboarded Users"
$logFolder = Join-Path $PSScriptRoot "Logs"
if (!(Test-Path $logFolder)) {
    New-Item -Path $logFolder -ItemType Directory | Out-Null
}
$logFile = Join-Path $logFolder "copy_permissions.log"

# Logging function
function Add-LogEntry {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp [$Level] $Message" | Out-File -FilePath $logFile -Append
}

$offboardedUsers = Get-ChildItem -Path $offboardFolder -Directory | Select-Object -ExpandProperty Name

# Prompt for the source offboarded user
$sourceUser = $null
while (-not $sourceUser) {
    $partialName = Read-Host "Enter the username of the offboarded user to copy permissions from (or 'list' to see available users)"
    if ($partialName -eq "list") {
        Write-Host "Offboarded users:"
        $offboardedUsers | ForEach-Object { Write-Host $_ }
    } else {
        $foundUsers = @($offboardedUsers | Where-Object { $_ -like "*$partialName*" })
        if ($foundUsers.Count -eq 1) {
            $sourceUser = $foundUsers[0]
        } elseif ($foundUsers.Count -gt 1) {
            Write-Host "Multiple matches:"
            $foundUsers | ForEach-Object { Write-Host $_ }
            Write-Host "Please type more characters to narrow down."
        } else {
            $sourceUser = $partialName
        }
    }
}

# Prompt for the target user
$targetUser = $null
while (-not $targetUser) {
    $partialName = Read-Host "Enter the username of the user to apply the permissions to"
    $foundUsers = @(Get-ADUser -Filter "SamAccountName -like '$partialName*'" | Select-Object -ExpandProperty SamAccountName)
    if ($foundUsers.Count -eq 1) {
        $targetUser = $foundUsers[0]
    } elseif ($foundUsers.Count -gt 1) {
        Write-Host "Multiple matches:"
        $foundUsers | ForEach-Object { Write-Host $_ }
        Write-Host "Please type more characters to narrow down."
    } else {
        $targetUser = $partialName
    }
}

Add-LogEntry "Starting permissions copy from '$sourceUser' to '$targetUser'"

# Check if source user folder exists
$userFolder = Join-Path $offboardFolder $sourceUser
if (!(Test-Path $userFolder)) {
    $message = "Offboarded user folder for '$sourceUser' does not exist. Please check the username."
    Add-LogEntry $message "ERROR"
    exit
}

# Check if groups.txt exists
$groupsFile = Join-Path $userFolder "groups.txt"
if (!(Test-Path $groupsFile)) {
    $message = "Groups file for '$sourceUser' does not exist."
    Add-LogEntry $message "ERROR"
    exit
}

# Read the groups from the file
$groups = Get-Content $groupsFile
Add-LogEntry "Read $(($groups | Measure-Object).Count) groups from '$sourceUser'"

# Get the target AD user
try {
    $targetADUser = Get-ADUser -Identity $targetUser
    Add-LogEntry "Found target user '$targetUser' in Active Directory"
} catch {
    $message = "Target user '$targetUser' not found in Active Directory."
    Add-LogEntry $message "ERROR"
    exit
}

# Add the target user to each group
foreach ($groupName in $groups) {
    try {
        $group = Get-ADGroup -Identity $groupName
        Add-ADGroupMember -Identity $group -Members $targetADUser -ErrorAction Stop
        $message = "Added '$targetUser' to group '$groupName'"
        Add-LogEntry $message
    } catch {
        $message = "Failed to add '$targetUser' to group '$groupName': $_"
        Add-LogEntry $message "ERROR"
    }
}

Add-LogEntry "Permissions copy completed."