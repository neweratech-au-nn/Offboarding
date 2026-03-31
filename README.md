# 🚪 Offboarding

> Automates the end-to-end offboarding process for disabled Active Directory users — covering AD cleanup, Exchange Online mailbox conversion, Microsoft 365 license removal, and HTML summary email reporting.

![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-blue?logo=powershell&logoColor=white)
![Platform](https://img.shields.io/badge/Platform-Windows%20Server-0078D4?logo=windows&logoColor=white)
![M365](https://img.shields.io/badge/Microsoft%20365-Exchange%20%7C%20Graph-D83B01?logo=microsoft&logoColor=white)

---

## 📋 Overview

The solution consists of two scripts:

| Script | Type | Purpose |
|---|---|---|
| `Offboarding.ps1` | Scheduled / automated | Full offboarding pipeline — AD cleanup + M365 operations |
| `UserCopyPermissions.ps1` | Interactive | Copy AD group memberships from an offboarded user to a replacement |

---

## ⚙️ How It Works

### `Offboarding.ps1`

Runs in two sequential phases against all **disabled** users found in the configured Source OU.

#### Phase 1 — Active Directory

For each disabled user:

1. Creates a per-user folder under `OffboardedFolder` to store artefacts and logs
2. Exports all AD group memberships to `groups.txt`
3. Removes the user from all AD groups
4. Clears the user's `Manager` attribute
5. Clears this user as manager from any of their direct reports
6. Moves the user to `DisabledOU` (renames the CN automatically to avoid conflicts)

#### Phase 2 — Microsoft 365

For each user processed in Phase 1:

1. Connects to **Exchange Online** and **Microsoft Graph** using certificate-based authentication (no interactive sign-in)
2. Converts the user's mailbox to a **Shared Mailbox**, polling until confirmed (up to 5 minutes)
3. Removes all assigned **Microsoft 365 licenses** (only after successful mailbox conversion)
4. Sends an **HTML summary email** via Microsoft Graph with a per-user results table and error list

> Each user also receives an individual `o365-operations.log` in their folder.

---

### `UserCopyPermissions.ps1`

An interactive utility for when a replacement user needs to inherit the permissions of someone who has already been offboarded.

1. Prompts for a partial username of the offboarded user — supports fuzzy matching, or type `list` to browse all available
2. Prompts for the target AD user who should receive the permissions
3. Reads `groups.txt` saved during offboarding and adds the target user to every group listed
4. Logs all results to `copy_permissions.log`

---

## 🔧 Prerequisites

### PowerShell Modules

```powershell
Install-Module -Name ExchangeOnlineManagement
Install-Module -Name Microsoft.Graph
Install-Module -Name ActiveDirectory  # part of RSAT
```

### Azure AD App Registration

`Offboarding.ps1` authenticates to Microsoft 365 using a registered Entra ID application with **certificate-based (non-interactive) authentication**. The app requires the following **application permissions**:

| Service | Permission | Purpose |
|---|---|---|
| Microsoft Graph | `User.Read.All` | Read user objects |
| Microsoft Graph | `User.ReadWrite.All` | Remove licenses |
| Microsoft Graph | `Mail.Send` | Send the summary email |
| Exchange Online | `Exchange.ManageAsApp` | Convert mailbox to shared |

> [!NOTE]
> The sender mailbox account must also hold an Exchange Online admin role (e.g. **Exchange Administrator**) to send mail via `Send-MgUserMail`.

### Authentication Certificate

A code-signing or self-signed certificate must be:
- Uploaded to the **App Registration** in Entra ID
- Installed in the **`LocalMachine\My`** certificate store on the machine running the script (recommended for scheduled tasks), or `CurrentUser\My` as a fallback

---

## 🗂️ Configuration

Edit `config.json` before first use:

```json
{
    "SourceOU":        "OU=All User Accounts,OU=Company,DC=domain,DC=local",
    "DisabledOU":      "OU=Disabled Accounts,OU=Company,DC=domain,DC=local",
    "OffboardedFolder":"\\\\Server\\Support\\Offboarded Users",
    "LogFolder":       "\\\\Server\\Support\\Logs",
    "Email": {
        "SenderAddress": "notifications@domain.com.au",
        "Recipients":    ["it@domain.com.au"]
    },
    "O365": {
        "TenantId":             "<Entra tenant GUID>",
        "Organization":         "<tenant>.onmicrosoft.com",
        "AppId":                "<App Registration client ID>",
        "CertificateThumbprint":"<thumbprint of installed certificate>"
    }
}
```

| Key | Description |
|---|---|
| `SourceOU` | The OU scanned for disabled users to offboard |
| `DisabledOU` | Target OU that offboarded accounts are moved to |
| `OffboardedFolder` | Network share where per-user folders and logs are stored |
| `Email.SenderAddress` | UPN of the mailbox used to send the summary email |
| `Email.Recipients` | Array of addresses that receive the summary email |
| `O365.TenantId` | Entra ID tenant GUID |
| `O365.Organization` | Primary `.onmicrosoft.com` domain |
| `O365.AppId` | Client ID of the app registration |
| `O365.CertificateThumbprint` | Thumbprint of the certificate uploaded to the app registration |

> [!IMPORTANT]
> `config.json` is loaded from a hardcoded network path at the top of each script (`\\utility\Support\Repo\Wests-User-Application\config.json`). Update this path if your environment differs.

---

## 🚀 Usage

### Running the offboarding pipeline

```powershell
.\Offboarding.ps1
```

Designed to run as a **scheduled task** on a server with the required modules installed and the certificate in the `LocalMachine\My` store. On each run it processes all currently **disabled** users in `SourceOU`.

### Copying permissions to a replacement user

```powershell
.\UserCopyPermissions.ps1
```

Run interactively. You will be prompted for:
1. The username of the offboarded user whose groups you want to copy
2. The username of the target user who should receive those groups

---

## 📄 Logging

| File | Location | Content |
|---|---|---|
| `offboarding.log` | `OffboardedFolder\` | Main run log — AD and M365 pipeline events |
| `o365-operations.log` | `OffboardedFolder\<username>\` | Per-user Exchange/Graph operation detail |
| `copy_permissions.log` | `OffboardedFolder\` | Output from `UserCopyPermissions.ps1` |
| `groups.txt` | `OffboardedFolder\<username>\` | AD group memberships captured at offboarding time |

---

## 📁 File Structure

```
Offboarding/
├── Offboarding.ps1           # Main offboarding pipeline
├── UserCopyPermissions.ps1   # Interactive permissions-copy utility
├── config.json               # Configuration (OUs, paths, O365 app details)
└── README.md
```
