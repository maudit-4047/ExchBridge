# ExchBridge: Entra ID Enterprise App Registration Blueprint

A complete operational reference and 1-click deployment guide for registering the custom migration enterprise application in any Microsoft 365 tenant.

---

## 1. The Complete 8-Permission Enterprise Matrix (Microsoft Graph)

All permissions are **Application Permissions** (acting as an autonomous backend service without an interactive user signed in).

| # | Permission Name | Type | Exact Purpose in Migration Engine |
| :-: | :--- | :---: | :--- |
| **1** | **`Mail.ReadWrite`** | Application | Core RFC822/EML raw MIME stream injection (`importMime`), nested folders, Inbox Rules, Online Archive |
| **2** | **`Mail-Advanced.ReadWrite.All`** | Application | Extended MAPI properties (`Integer 0x0071 = -1` spam bypass, `MSGFLAG_READ`), custom headers, Graph `/beta` mail properties |
| **3** | **`Calendars.ReadWrite`** | Application | Appointments, meetings, recurring events, invitations, and attachments |
| **4** | **`Contacts.ReadWrite`** | Application | Personal address books, corporate contacts, custom subfolders |
| **5** | **`Tasks.ReadWrite.All`** | Application | Microsoft To Do task lists and tasks (`MIGRATE_TASKS=True`) |
| **6** | **`MailboxSettings.ReadWrite`** | Application | Out-of-Office, working hours, Master Categories, regional locale, and quota/settings |
| **7** | **`Group.ReadWrite.All`** | Application | Distribution Lists & idempotent member synchronization (`--sync-groups`) |
| **8** | **`User.Read.All`** | Application | Target user profile matching by GUID/SMTP and license/quota reading |

---

## 2. Option A: Automated CLI Provisioning (`--first-run`) [Recommended]

The simplest approach is running the built-in automated provisioner:
```bash
python main.py --first-run 3
```
- Launches browser for a 1-time Global Admin interactive login via MSAL.
- Automatically provisions 3 pooled App Registrations with all 8 required permissions.
- Grants tenant-wide admin consent automatically.
- Generates 2-year client secrets, writes to `.env`, and encrypts with Windows DPAPI.

---

## 3. Option B: 1-Click Automated PowerShell Provisioner

Run this script in PowerShell as Global Admin to provision the app manually:

```powershell
# 1. Connect as Global Admin
Connect-MgGraph -Scopes "Application.ReadWrite.All", "AppRoleAssignment.ReadWrite.All"

# 2. Resolve Microsoft Graph Service Principal
$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"

# 3. Lookup the 8 Required Enterprise AppRole IDs
$requiredRoles = @(
    "Mail.ReadWrite",
    "Mail-Advanced.ReadWrite.All",
    "Calendars.ReadWrite",
    "Contacts.ReadWrite",
    "Tasks.ReadWrite.All",
    "MailboxSettings.ReadWrite",
    "Group.ReadWrite.All",
    "User.Read.All"
)
$appRolesToAssign = $graphSp.AppRoles | Where-Object { $requiredRoles -contains $_.Value }

# 4. Create App Registration
$app = New-MgApplication -DisplayName "exchange_migration" -SignInAudience "AzureADMyOrg"

# 5. Create Enterprise Application (Service Principal)
$sp = New-MgServicePrincipal -AppId $app.AppId

# 6. Grant Admin Consent for all 8 Permissions
foreach ($role in $appRolesToAssign) {
    New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id -PrincipalId $sp.Id -ResourceId $graphSp.Id -AppRoleId $role.Id | Out-Null
}

# 7. Generate 2-Year Client Secret
$secret = Add-MgApplicationPassword -ApplicationId $app.Id -PasswordCredential @{DisplayName = "MigrationSecret"}

# Output Pre-Formatted .env configuration
Write-Host "`n========================================================" -ForegroundColor Green
Write-Host "ENTERPRISE APP REGISTRATION COMPLETE" -ForegroundColor Green
Write-Host "========================================================" -ForegroundColor Green
Write-Host "M365_TENANT_ID=$((Get-MgContext).TenantId)" -ForegroundColor Yellow
Write-Host "M365_CLIENT_ID=$($app.AppId)" -ForegroundColor Yellow
Write-Host "M365_CLIENT_SECRET=$($secret.SecretText)" -ForegroundColor Yellow
Write-Host "========================================================`n" -ForegroundColor Green
```

---

## 4. Multi-App Registration Pooling (Eliminating the 280-Second Throttle Ceiling)

### Why Commercial Tools Use Multiple App Registrations
Microsoft Graph enforces a **per-App ID rate limit bucket** of approximately 1,500 to 2,000 requests per 10-minute rolling window. When an enterprise migration engine migrates multi-gigabyte mailboxes at 500 Mbps, a single App ID can exhaust this quota, prompting Microsoft Graph to issue:
```text
HTTP 429 Too Many Requests
Retry-After: 280
```
This freezes single-app migration engines for 4.5 minutes.

### The Multi-App Solution
By registering **2 or 3 App Registrations** with identical permissions in the target tenant:
1. Each App ID receives its own independent 10-minute token bucket.
2. 3 App IDs provide ~6,000 requests per 10-minute window (300% throughput).
3. If App 1 receives an HTTP 429, the migration engine automatically reports the throttle and rotates instantly to App 2, keeping worker threads running at full speed.

### Configuration in `.env`:
```ini
M365_TENANT_ID=xxxx-xxxx-xxxx
M365_CLIENT_ID=app_one_id
M365_CLIENT_SECRET=app_one_secret

# Optional Secondary & Tertiary App Registrations
M365_CLIENT_ID_2=app_two_id
M365_CLIENT_SECRET_2=app_two_secret
M365_CLIENT_ID_3=app_three_id
M365_CLIENT_SECRET_3=app_three_secret
```
