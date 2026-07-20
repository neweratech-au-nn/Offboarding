# 🛠️ Setup Guide

Step-by-step instructions to deploy `Offboarding.ps1` (and `UserCopyPermissions.ps1`, plus the optional `Disable-InactiveUsers.ps1`) on a Windows server and automate it with Task Scheduler.

---

## 1. Choose and prepare a host server

Pick a domain-joined Windows Server (or workstation) that will run the scheduled task. It needs:

- Network access to a Domain Controller (for the AD module)
- Outbound internet access to `login.microsoftonline.com`, `graph.microsoft.com`, and Exchange Online endpoints
- Enough local disk space at the deployment folder — an `Offboarded Users` subfolder (per-user artefacts) and a `Logs` subfolder (run logs) are created automatically next to the scripts

> This guide assumes Windows PowerShell 5.1 (the in-box version on Windows Server), since that's the most common environment for RSAT/ActiveDirectory + these modules. If you're running PowerShell 7+, install the same modules with `-Scope AllUsers` in a PS7 session and launch the scheduled task with `pwsh.exe` instead of `powershell.exe` (see step 6).

> [!NOTE]
> **Running this on a Domain Controller?** Most small/medium environments end up hosting this on a DC rather than a dedicated member server, since that's often the only server with RSAT/AD tools already installed. That's fine, but keep in mind:
> - A DC has no distinction between "local administrator" and "Domain Admin" — local admin rights on a DC **are** Domain Admin rights. Be extra deliberate about which accounts get local admin/interactive logon there (see the run-as account warning in step 7).
> - DCs are frequently locked down with no direct outbound internet access (by design/hardening policy). If that's the case here, you'll need a proxy for `Install-Module`/Graph &amp; Exchange Online traffic, or install modules offline (see step 3).
> - If this is Windows Server **Core** (no desktop shell), the Task Scheduler GUI steps in step 8 aren't available — use the PowerShell (`Register-ScheduledTask`) method instead.
> - Since a DC's availability affects the whole domain, prefer scheduling runs during low-traffic hours and keep an eye on the task's history/duration over time.

---

## 2. Copy the repo to the server

Copy this whole folder (`Offboarding.ps1`, `UserCopyPermissions.ps1`, `Disable-InactiveUsers.ps1`, `config.json`, `OOO-Template.txt`, `README.md`) to a permanent location on the server. It is **recommended to use**:

```
C:\Scripts\Offboarding\
```

Using this exact path keeps things consistent with the examples throughout this guide and the `README.md`, and makes the deployment easy to find later. `config.json` **must stay in the same folder** as the scripts — both scripts now load it via `$PSScriptRoot\config.json`, so the location doesn't matter as long as they're together (the `Offboarded Users` and `Logs` folders will also be created here automatically at runtime).

---

## 3. Install required PowerShell modules

Run as Administrator on the host server:

```powershell
Install-Module -Name ActiveDirectory        # part of RSAT: install via 'Add roles and features' if this fails
Install-Module -Name ExchangeOnlineManagement -Scope AllUsers
Install-Module -Name Microsoft.Graph -Scope AllUsers
```

If `ActiveDirectory` isn't available as a module, enable RSAT instead:

```powershell
Install-WindowsFeature -Name RSAT-AD-PowerShell
```

> [!NOTE]
> **On a Domain Controller**, the `ActiveDirectory` module already ships in-box as part of the AD DS role (it's the `RSAT-AD-PowerShell` Windows feature, which is enabled automatically) — you can skip that line entirely and just confirm it with `Get-Module -ListAvailable ActiveDirectory`.
>
> `Install-Module -Name Microsoft.Graph` pulls in a large number of sub-modules. On a sensitive server like a DC, consider installing only the specific sub-modules this script actually uses, to reduce footprint:
> ```powershell
> Install-Module -Name Microsoft.Graph.Authentication, Microsoft.Graph.Users, `
>     Microsoft.Graph.Users.Actions, Microsoft.Graph.Identity.SignIns, `
>     Microsoft.Graph.Groups, Microsoft.Graph.Mail -Scope AllUsers
> ```
> If the DC has no direct outbound internet access (common on hardened DCs), either configure a proxy for `Install-Module` (`-Proxy`/`-ProxyCredential`), or run `Save-Module -Name <name> -Path <folder>` on a machine that does have internet access and copy the resulting folder(s) into a module path on the DC (e.g. `C:\Program Files\WindowsPowerShell\Modules`).

---

## 4. Create the Entra ID (Azure AD) App Registration

This app lets the script authenticate to Exchange Online and Microsoft Graph **without interactive sign-in**, using a certificate.

### 4.1 Generate a self-signed certificate

Run on the **host server** (so the private key lands in the right store):

```powershell
$cert = New-SelfSignedCertificate `
    -Subject "CN=OffboardingAutomation" `
    -CertStoreLocation "Cert:\LocalMachine\My" `
    -KeyExportPolicy Exportable `
    -KeySpec Signature `
    -KeyLength 2048 `
    -KeyAlgorithm RSA `
    -HashAlgorithm SHA256 `
    -NotAfter (Get-Date).AddYears(2)

# Export the public cert (no private key) for uploading to Entra ID
Export-Certificate -Cert $cert -FilePath "C:\Scripts\Offboarding\OffboardingAutomation.cer"

# Note the thumbprint for config.json later
$cert.Thumbprint
```

> Installing it in `Cert:\LocalMachine\My` matches what `Offboarding.ps1` looks for first, and is the recommended location for unattended/scheduled tasks (no user profile dependency).

### 4.2 Register the application

1. Go to the [Azure Portal](https://portal.azure.com) → **Microsoft Entra ID** → **App registrations** → **New registration**
2. Name it (e.g. `Offboarding Automation`), leave supported account types as **Single tenant**, click **Register**
3. Note down the **Application (client) ID** and **Directory (tenant) ID** from the Overview page — you'll need these for `config.json`

### 4.3 Upload the certificate

1. In the app registration, go to **Certificates & secrets** → **Certificates** tab → **Upload certificate**
2. Select `OffboardingAutomation.cer` exported in step 4.1 → **Add**

### 4.4 Grant API permissions

Go to **API permissions** → **Add a permission**:

**Microsoft Graph → Application permissions:**
- `User.Read.All`
- `User.ReadWrite.All`
- `Mail.Send`
- `User.RevokeSessions.All` — revoke active sign-in sessions/refresh tokens
- `UserAuthenticationMethod.ReadWrite.All` — remove registered MFA/authentication methods
- `GroupMember.ReadWrite.All` — remove the user from cloud-only Microsoft 365 Groups/Teams
- `Group.Read.All` — check a group's on-prem sync status and ownership before removing membership

**APIs my organization uses → Office 365 Exchange Online → Application permissions:**
- `Exchange.ManageAsApp`

After adding all of these, click **Grant admin consent for `<tenant>`** and confirm. Every permission should show a green "Granted" status.

> [!NOTE]
> Only add `AuditLog.Read.All` if you plan to enable `Inactivity.CheckEntraSignIn` in `config.json` (see step 5 and step 11) — it's not needed for the core offboarding pipeline.

### 4.5 Assign an Exchange Online role to the app

`Exchange.ManageAsApp` alone isn't enough — the app also needs an Exchange RBAC role:

1. Go to **Microsoft Entra admin center** → **Roles and administrators** (or Exchange Admin Center → **Roles** → **Admin roles**)
2. Assign the **Exchange Administrator** role to the app registration's service principal (search by the app name)

### 4.6 Grant mailbox access for sending mail

The `SenderAddress` mailbox used by `Send-MgUserMail` needs the app to be able to send as it. Since `Mail.Send` is an application permission, it can send as any mailbox by default — but if your tenant restricts application access to mail via scoped mail policies (`New-ApplicationAccessPolicy`), make sure the sender mailbox is included in the allowed scope.

---

## 5. Configure `config.json`

Edit `config.json` in the repo folder:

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
    "Inactivity": {
        "Enabled":               true,
        "ThresholdDays":         90,
        "CheckEntraSignIn":      false,
        "AutoFeedToOffboarding": false,
        "PendingReviewGroup":    "Pending-Offboard-Review",
        "ExcludedGroups":       ["Do-Not-Disable"],
        "ExcludedOUs":          ["OU=Service Accounts,OU=Company,DC=domain,DC=local"]
    },
    "O365": {
        "TenantId":              "<Directory (tenant) ID from step 4.2>",
        "Organization":          "<yourtenant>.onmicrosoft.com",
        "AppId":                 "<Application (client) ID from step 4.2>",
        "CertificateThumbprint": "<Thumbprint from step 4.1>"
    }
}
```

Confirm:
- `SourceOU` / `DisabledOU` are valid distinguished names in your AD (use `dsquery` or ADUC to copy the exact DN)
- The run-as account (step 6) has write access to the deployment folder, since `Offboarded Users` and `Logs` are created automatically next to the scripts on first run
- `SenderAddress` is a real, licensed mailbox in your tenant

> [!TIP]
> To enable Teams notifications, set `Notifications.TeamsWebhookEnabled` to `true` and set `Notifications.TeamsWebhookUrl` to a channel's [incoming webhook URL](https://learn.microsoft.com/microsoftteams/platform/webhooks-and-connectors/how-to/add-incoming-webhook) (Teams channel → **⋯** → **Connectors** → **Incoming Webhook**). Leave `TeamsWebhookEnabled` as `false` if you don't want this notification.
>
> To customize the auto-reply message sent to offboarded users' contacts, edit [`OOO-Template.txt`](OOO-Template.txt) in the repo root. Set `AutoReply.Enabled` to `false` to disable this feature entirely.
>
> The `Inactivity` section configures the separate, optional `Disable-InactiveUsers.ps1` script — see step 11 for the full setup (including the AD groups it needs) before enabling it.

---

## 6. Test the script manually first

Before scheduling, run it once interactively as the account that will eventually run the scheduled task (see step 7), to confirm modules, permissions, and paths all work.

Start with a dry run to preview what the script *would* do, without making any actual changes:

```powershell
cd C:\Scripts\Offboarding
.\Offboarding.ps1 -DryRun
```

Review `offboarding.log` in the `Logs` subfolder — every AD/mailbox/license action that would normally run is logged as `[DRYRUN] Would ...` instead of being executed, and no summary email is sent. Once the scope (`SourceOU`/`DisabledOU`, users listed) looks correct, run it for real:

```powershell
.\Offboarding.ps1
```

Check `offboarding.log` in the `Logs` subfolder (created next to the scripts) for errors, and confirm the summary email arrives. Fix any permission/path issues before moving on.

---

## 7. Choose the Task Scheduler run-as account

The task needs an account with:

- **Read/Write in Active Directory**: delegated permissions on `SourceOU`/`DisabledOU` to modify group membership, `Manager` attribute, and move/rename objects (or Domain Admin, though a scoped delegated permission set is preferable)
- **Local access** to the certificate in `Cert:\LocalMachine\My` on the host server, **including private key access** (see step 7.1 below — this is not granted by default to any account other than the one that created the certificate)
- **Read/Write access** to the deployment folder (e.g. `C:\Scripts\Offboarding`), since the `Offboarded Users` and `Logs` subfolders and their contents are created there automatically
- **"Log on as a batch job"** right (Task Scheduler grants this automatically when you enter credentials while creating the task)

A dedicated service account (e.g. `svc-offboarding`) with the above delegated permissions is recommended over using a personal admin account or the `SYSTEM` account (SYSTEM has no network identity, so it can't authenticate to a domain controller in another forest/trust scenario, and its cert access is limited to what's under its own computer identity — it does work for local AD/local cert-store access on the box itself, but a dedicated service account is easier to audit and rotate).

> [!WARNING]
> **If the host server is itself a Domain Controller**, there is no such thing as a "local admin" account that isn't also a Domain Admin. Do **not** add the service account to the DC's local Administrators group (or Domain Admins) just to make the certificate/Task Scheduler steps easier — that grants it full domain compromise potential, far beyond what this script needs. The delegated AD permissions above plus the private-key grant in step 7.1 (which only needs local admin *once*, to configure it — not for the account itself to hold) are sufficient. "Log on as a batch job" and "Run whether user is logged on or not" do not require admin rights.

### 7.1 Grant the run-as account access to the certificate's private key

This step is a very common gotcha: `New-SelfSignedCertificate` only grants private-key access to the account that created it. If the scheduled task runs as a **different** account (e.g. `svc-offboarding`), `Connect-ExchangeOnline` and `Connect-MgGraph` will fail with an access-denied error when they try to sign the authentication request, even though `Get-ChildItem Cert:\LocalMachine\My` can still *see* the certificate.

To grant access, once you know which account will run the task:

1. On the host server, run `certlm.msc` (opens the Local Machine certificate store — requires admin rights)
2. Navigate to **Personal → Certificates**, find the certificate created in step 4.1 (by friendly name or thumbprint)
3. Right-click it → **All Tasks → Manage Private Keys...**
4. Click **Add**, enter the run-as account (e.g. `DOMAIN\svc-offboarding`), and grant it at least **Read** permission
5. Click **OK**/**Apply**

> [!TIP]
> Do this *after* deciding on the run-as account in this step, and re-do it if the certificate is ever regenerated (step 10).

---

## 8. Create the Scheduled Task

### Via GUI (Task Scheduler)

1. Open **Task Scheduler** → **Create Task** (not "Basic Task", so you get full options)
2. **General tab**:
   - Name: `AD User Offboarding`
   - Select **"Run whether user is logged on or not"**
   - Check **"Run with highest privileges"**
   - Configure for: your Windows Server version
3. **Triggers tab** → **New**:
   - Begin the task: **On a schedule**
   - Settings: **Daily**, recur every 1 day
   - Advanced settings: check **Repeat task every** → **1 hour**, for a duration of **Indefinitely**
   - This gives you the requested **hourly** run frequency
4. **Actions tab** → **New**:
   - Action: **Start a program**
   - Program/script: `powershell.exe` (or `pwsh.exe` if using PowerShell 7)
   - Add arguments:
     ```
     -NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\Offboarding\Offboarding.ps1"
     ```
   - Start in: `C:\Scripts\Offboarding`
5. **Conditions tab**: uncheck "Start the task only if the computer is on AC power" if this is a server (usually irrelevant, but worth checking)
6. **Settings tab**:
   - Check **"Run task as soon as possible after a scheduled start is missed"**
   - Check **"If the task fails, restart every"** → e.g. 10 minutes, up to 2 attempts
   - Under **"If the task is already running"**, choose **"Do not start a new instance"** (important — prevents overlapping runs since the mailbox-conversion wait loop can take up to 5 minutes)
7. Click **OK**, then enter the service account's credentials when prompted

### Via PowerShell (equivalent, scriptable)

```powershell
$action = New-ScheduledTaskAction -Execute "powershell.exe" `
    -Argument '-NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\Offboarding\Offboarding.ps1"' `
    -WorkingDirectory "C:\Scripts\Offboarding"

$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).Date `
    -RepetitionInterval (New-TimeSpan -Hours 1) `
    -RepetitionDuration ([TimeSpan]::MaxValue)

$settings = New-ScheduledTaskSettingsSet `
    -MultipleInstances IgnoreNew `
    -RestartCount 2 -RestartInterval (New-TimeSpan -Minutes 10) `
    -StartWhenAvailable

Register-ScheduledTask -TaskName "AD User Offboarding" `
    -Action $action -Trigger $trigger -Settings $settings `
    -User "DOMAIN\svc-offboarding" -Password "<enter at runtime prompt>" `
    -RunLevel Highest
```

> Task Scheduler will prompt for the password when you run `Register-ScheduledTask` interactively, or you can pass `-Password` inline (not recommended to hardcode it in a saved script).

---

## 9. Verify the scheduled task

1. In Task Scheduler, right-click the task → **Run** to trigger it immediately
2. Check `Logs\offboarding.log` (next to the scripts) for the run's log entries
3. Confirm the summary email arrives at the configured recipients
4. Check **Task Scheduler → task → History tab** for success/failure codes

---

## 10. Ongoing maintenance

- The self-signed certificate expires after 2 years (per step 4.1) — set a calendar reminder to regenerate and re-upload before expiry. After regenerating, repeat step 7.1 to grant the run-as account private-key access to the new certificate.
- Rotate/review the service account's AD delegated permissions periodically
- Periodically clear old folders under `Offboarded Users` (next to the scripts) per your data retention policy
- Periodically rotate/archive old files under `Logs` (next to the scripts) per your data retention policy
- If using `Disable-InactiveUsers.ps1` with `AutoFeedToOffboarding` set to `false`, periodically review membership of the `Inactivity.PendingReviewGroup` AD group and remove/action accounts as appropriate — they'll sit there indefinitely until a human does

---

## 11. (Optional) Set up automatic inactivity-based disabling

`Disable-InactiveUsers.ps1` is a separate, optional script that disables AD accounts that haven't signed in for a configurable number of days. It shares `config.json` with `Offboarding.ps1` and lives in the same folder, but runs on its **own schedule** — daily is sufficient (inactivity doesn't need hourly checking).

### 11.1 Create the required AD groups

Before enabling it, create the AD security groups referenced in `config.json`:

- **`Inactivity.PendingReviewGroup`** (e.g. `Pending-Offboard-Review`) — only needed if `AutoFeedToOffboarding` is `false`. Accounts disabled for inactivity are added here so `Offboarding.ps1` skips them until a human removes them from the group (or deletes them from it once reviewed).
- Any groups listed in **`Inactivity.ExcludedGroups`** (e.g. `Do-Not-Disable`) — add service accounts, break-glass accounts, or anyone else who should never be auto-disabled, regardless of how long since they last signed in.

```powershell
New-ADGroup -Name "Pending-Offboard-Review" -GroupScope Global -GroupCategory Security -Path "OU=Groups,OU=Company,DC=domain,DC=local"
New-ADGroup -Name "Do-Not-Disable" -GroupScope Global -GroupCategory Security -Path "OU=Groups,OU=Company,DC=domain,DC=local"
```

> [!NOTE]
> If `PendingReviewGroup` doesn't exist (or the run-as account can't write to it), the script still disables the account — it just logs a warning and skips adding it to the group. It's not a hard dependency, but without it and with `AutoFeedToOffboarding: false`, there's no automatic exclusion from `Offboarding.ps1`'s next sweep, so create it before going live.

### 11.2 Test manually with `-DryRun`

```powershell
cd C:\Scripts\Offboarding
.\Disable-InactiveUsers.ps1 -DryRun
```

Review `Logs\inactive-users.log` and confirm the candidate list (who it *would* disable) looks right before removing `-DryRun`.

### 11.3 Create a separate daily Scheduled Task

Same run-as account, certificate, and folder permissions as `Offboarding.ps1` (steps 6–7) apply here too — reuse the same service account rather than creating a second one.

```powershell
$action = New-ScheduledTaskAction -Execute "powershell.exe" `
    -Argument '-NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\Offboarding\Disable-InactiveUsers.ps1"' `
    -WorkingDirectory "C:\Scripts\Offboarding"

$trigger = New-ScheduledTaskTrigger -Daily -At "3:00AM"

$settings = New-ScheduledTaskSettingsSet `
    -MultipleInstances IgnoreNew `
    -RestartCount 2 -RestartInterval (New-TimeSpan -Minutes 10) `
    -StartWhenAvailable

Register-ScheduledTask -TaskName "AD Inactive User Disable" `
    -Action $action -Trigger $trigger -Settings $settings `
    -User "DOMAIN\svc-offboarding" -Password "<enter at runtime prompt>" `
    -RunLevel Highest
```

Or via the Task Scheduler GUI, following the same steps as step 8 but pointing the action at `Disable-InactiveUsers.ps1` and using a daily (non-repeating) trigger at an off-peak time instead of hourly.

Verify the same way as step 9 — trigger the task manually, check `Logs\inactive-users.log`, and confirm accounts appear in `Inactivity.PendingReviewGroup` as expected (if `AutoFeedToOffboarding` is `false`).
