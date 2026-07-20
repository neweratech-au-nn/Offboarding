# 🚪 Offboarding

> Automates the end-to-end offboarding process for disabled Active Directory users — covering AD cleanup, Microsoft 365 Group/Teams cleanup, Exchange Online mailbox conversion and auto-reply, session/MFA revocation, Microsoft 365 license removal, and HTML/Teams/CSV/JSON reporting.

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

1. Creates a per-user folder under `Offboarded Users` (a subfolder created next to the scripts) to store artefacts and logs
2. Exports all AD group memberships to `groups.txt`
3. Removes the user from all AD groups
4. Clears the user's `Manager` attribute
5. Clears this user as manager from any of their direct reports
6. Moves the user to `DisabledOU` (renames the CN automatically to avoid conflicts)

#### Phase 2 — Microsoft 365

For each user processed in Phase 1:

1. Connects to **Exchange Online** and **Microsoft Graph** using certificate-based authentication (no interactive sign-in)
2. Converts the user's mailbox to a **Shared Mailbox**, polling until confirmed (up to 5 minutes)
3. Sets an **out-of-office auto-reply** on the mailbox, built from the customizable [`OOO-Template.txt`](OOO-Template.txt) template (if `AutoReply.Enabled` is `true`)
4. Removes all assigned **Microsoft 365 licenses** (only after successful mailbox conversion)
5. **Revokes all active sign-in sessions and refresh tokens** (`Revoke-MgUserSignInSession`) so existing sessions/cached tokens are immediately invalidated — disabling the AD account alone does not do this for cloud sessions
6. **Removes registered MFA/authentication methods** (Authenticator app, phone, FIDO2, Windows Hello, etc.) so cached devices can no longer complete MFA
7. **Removes the user from cloud-only Microsoft 365 Groups/Teams** — `Remove-ADGroupMember` in Phase 1 only touches on-prem AD-synced groups, so cloud-native group/Team memberships need a separate Graph call. Results are saved to `m365-groups.txt` in the user's folder. If the user is the sole owner of a group/Team, it's skipped and flagged for manual review (to avoid orphaning it).
8. Sends an **HTML summary email** via Microsoft Graph with a per-user results table and error list
9. Exports a **CSV + JSON manifest** of the run to the `Logs` folder for reporting/compliance evidence
10. Sends a **Microsoft Teams webhook notification** if enabled in `config.json` (only when users were offboarded or errors occurred — not on empty no-op runs)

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

### Deployment location

> [!TIP]
> Place `Offboarding.ps1`, `UserCopyPermissions.ps1`, `config.json`, and this `README.md` together in **`C:\Scripts\Offboarding`** on the host server. The `Offboarded Users` and `Logs` folders are created automatically alongside them at runtime, so keeping everything under this single, predictable path makes it easy to locate logs, back up the configuration, and reference in the Task Scheduler action (see [SETUP.md](SETUP.md)).

### PowerShell Modules

```powershell
Install-Module -Name ExchangeOnlineManagement
Install-Module -Name Microsoft.Graph
Install-Module -Name ActiveDirectory  # part of RSAT
```

> [!NOTE]
> **Most installs of this script end up running on a Domain Controller**, since that's often the only server with RSAT/`ActiveDirectory` already available. A few things to keep in mind if that's your case:
> - The `ActiveDirectory` module ships in-box on a DC (part of the AD DS role) — no separate install needed there.
> - DCs are frequently hardened with no direct outbound internet access, which blocks both `Install-Module` and the script's own calls to Exchange Online/Graph — you may need a proxy, or to install modules offline (see [SETUP.md](SETUP.md#3-install-required-powershell-modules)).
> - Local admin rights on a DC **are** Domain Admin rights — don't grant the scheduled task's run-as account local admin/interactive logon there just for convenience (see [SETUP.md](SETUP.md#7-choose-the-task-scheduler-run-as-account)).

### Azure AD App Registration

`Offboarding.ps1` authenticates to Microsoft 365 using a registered Entra ID application with **certificate-based (non-interactive) authentication**. The app requires the following **application permissions**:

| Service | Permission | Purpose |
|---|---|---|
| Microsoft Graph | `User.Read.All` | Read user objects |
| Microsoft Graph | `User.ReadWrite.All` | Remove licenses |
| Microsoft Graph | `Mail.Send` | Send the summary email |
| Microsoft Graph | `User.RevokeSessions.All` | Revoke active sign-in sessions/refresh tokens |
| Microsoft Graph | `UserAuthenticationMethod.ReadWrite.All` | Remove registered MFA/authentication methods |
| Microsoft Graph | `GroupMember.ReadWrite.All` | Remove the user from cloud-only M365 Groups/Teams |
| Microsoft Graph | `Group.Read.All` | Read group sync status and ownership (to skip AD-synced groups and sole-owner groups) |
| Exchange Online | `Exchange.ManageAsApp` | Convert mailbox to shared, set auto-reply |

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
    "Email": {
        "SenderAddress": "notifications@domain.com.au",
        "Recipients":    ["it@domain.com.au"]
    },
    "AutoReply": {
        "Enabled": true
    },
    "Notifications": {
        "TeamsWebhookEnabled": false,
        "TeamsWebhookUrl":     ""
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
| `Email.SenderAddress` | UPN of the mailbox used to send the summary email |
| `Email.Recipients` | Array of addresses that receive the summary email |
| `AutoReply.Enabled` | `true`/`false` — whether to set an out-of-office auto-reply on each offboarded user's mailbox, using [`OOO-Template.txt`](OOO-Template.txt) |
| `Notifications.TeamsWebhookEnabled` | `true`/`false` — whether to send a Microsoft Teams webhook notification after each run |
| `Notifications.TeamsWebhookUrl` | The Teams channel's [incoming webhook URL](https://learn.microsoft.com/microsoftteams/platform/webhooks-and-connectors/how-to/add-incoming-webhook) |
| `O365.TenantId` | Entra ID tenant GUID |
| `O365.Organization` | Primary `.onmicrosoft.com` domain |
| `O365.AppId` | Client ID of the app registration |
| `O365.CertificateThumbprint` | Thumbprint of the certificate uploaded to the app registration |

> [!IMPORTANT]
> `config.json` is loaded from the same folder as the script itself (via `$PSScriptRoot`), so both files must always be kept together — wherever you deploy the scripts, place `config.json` alongside them.
>
> The `Offboarded Users` folder (where per-user artefacts are stored) and the `Logs` folder (where the main run logs are stored) are likewise always created as subfolders next to the scripts — neither is configurable via `config.json`.

---

## 🚀 Usage

### Running the offboarding pipeline

```powershell
.\Offboarding.ps1
```

Designed to run as a **scheduled task** on a server with the required modules installed and the certificate in the `LocalMachine\My` store. On each run it processes all currently **disabled** users in `SourceOU`. Required modules (`ActiveDirectory`, `ExchangeOnlineManagement`, `Microsoft.Graph`) are checked and imported at the start of the script — if one is missing, the script logs a clear error and exits immediately instead of failing partway through.

### Previewing changes with `-DryRun`

```powershell
.\Offboarding.ps1 -DryRun
```

Runs through the full pipeline (AD lookups, group/manager changes, mailbox conversion, license removal, summary email) **without making any actual changes**. Every action that would normally mutate AD, Exchange Online, or Microsoft 365 licensing is instead written to the log as `[DRYRUN] Would ...`, and the summary email is not sent (its subject/recipients are logged instead). Use this to validate scope — especially `SourceOU`/`DisabledOU` — before enabling the scheduled task.

### Copying permissions to a replacement user

```powershell
.\UserCopyPermissions.ps1
```

Run interactively. You will be prompted for:
1. The username of the offboarded user whose groups you want to copy
2. The username of the target user who should receive those groups

### Customizing the auto-reply message

Edit [`OOO-Template.txt`](OOO-Template.txt) in the repo root — it's a plain-text file supporting these placeholders:

| Placeholder | Replaced with |
|---|---|
| `{DisplayName}` | The offboarded user's AD display name |
| `{ManagerName}` | Their former manager's display name (or `the relevant department` if no manager was set) |
| `{ManagerEmail}` | Their former manager's email address |

The same rendered message is used for both the internal and external auto-reply. If the template file is missing, the script logs a warning and skips the auto-reply for that run rather than failing.

---

## 📄 Logging

| File | Location | Content |
|---|---|---|
| `offboarding.log` | `Logs\` | Main run log — AD and M365 pipeline events |
| `offboarding-manifest-<timestamp>.csv` / `.json` | `Logs\` | Structured per-run manifest (one row/object per user) for reporting or compliance evidence |
| `o365-operations.log` | `Offboarded Users\<username>\` | Per-user Exchange/Graph operation detail |
| `copy_permissions.log` | `Logs\` | Output from `UserCopyPermissions.ps1` |
| `groups.txt` | `Offboarded Users\<username>\` | AD group memberships captured at offboarding time |
| `m365-groups.txt` | `Offboarded Users\<username>\` | Cloud-only Microsoft 365 Group/Team memberships and their removal outcome, rewritten each run |

---

## 📁 File Structure

```
Offboarding/
├── Offboarding.ps1           # Main offboarding pipeline
├── UserCopyPermissions.ps1   # Interactive permissions-copy utility
├── config.json               # Configuration (OUs, O365 app details, feature toggles)
├── OOO-Template.txt           # Customizable auto-reply message template
├── README.md
├── Logs/                     # Created automatically at first run
│   ├── offboarding.log
│   ├── offboarding-manifest-<timestamp>.csv
│   ├── offboarding-manifest-<timestamp>.json
│   └── copy_permissions.log
└── Offboarded Users/          # Created automatically at first run
    └── <username>/
        ├── groups.txt
        ├── m365-groups.txt
        └── o365-operations.log
```
