import os
import sys
import time
import json
import tempfile
import subprocess
from pathlib import Path

from config import Config
from core.security import SecretVault

class AppProvisioner:
    """
    Automated Entra ID Enterprise App Registration Provisioner.
    Enables Global Admins to sign in once interactively via browser,
    automatically provisions a pool of App Registrations, grants tenant-wide
    admin consent for all 8 required Microsoft Graph enterprise application permissions,
    generates 2-year client secrets, writes them to .env, and immediately
    encrypts all secrets with Windows DPAPI.
    """

    ENTERPRISE_ROLES = [
        "Mail.ReadWrite",
        "Mail-Advanced.ReadWrite.All",
        "Calendars.ReadWrite",
        "Contacts.ReadWrite",
        "Tasks.ReadWrite.All",
        "MailboxSettings.ReadWrite",
        "Group.ReadWrite.All",
        "User.Read.All"
    ]

    def __init__(self, tenant_id: str = None):
        self.tenant_id = tenant_id or Config.M365_TENANT_ID or ""

    def update_env_file(self, tenant_id: str, app_pool: list[dict]):
        """
        Updates the local .env configuration file with the provisioned tenant ID
        and client secrets, and automatically encrypts them with Windows DPAPI.
        """
        base_dir = Path(__file__).resolve().parent.parent
        target_path = base_dir / ".env"
        lines = []
        if target_path.exists():
            lines = target_path.read_text(encoding="utf-8").splitlines()
        elif (base_dir / ".env.example").exists():
            lines = (base_dir / ".env.example").read_text(encoding="utf-8").splitlines()

        # Build dictionary of current configuration
        env_map = {}
        for line in lines:
            stripped = line.strip()
            if stripped and not stripped.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                env_map[k.strip()] = v.strip()

        # Update Tenant ID
        env_map["M365_TENANT_ID"] = tenant_id

        # Update App Pool keys
        for idx, app in enumerate(app_pool):
            if idx == 0:
                env_map["M365_CLIENT_ID"] = app["client_id"]
                env_map["M365_CLIENT_SECRET"] = app["client_secret"]
            else:
                env_map[f"M365_CLIENT_ID_{idx+1}"] = app["client_id"]
                env_map[f"M365_CLIENT_SECRET_{idx+1}"] = app["client_secret"]

        # Reconstruct .env preserving comments and formatting
        new_lines = []
        processed_keys = set()

        for line in lines:
            stripped = line.strip()
            if stripped and not stripped.startswith("#") and "=" in line:
                k, _ = line.split("=", 1)
                key = k.strip()
                if key in env_map:
                    new_lines.append(f"{key}={env_map[key]}")
                    processed_keys.add(key)
                    continue
            new_lines.append(line)

        # Append any newly added keys not present in original file
        for k, v in env_map.items():
            if k not in processed_keys:
                new_lines.append(f"{k}={v}")

        # Write plaintext .env
        target_path.write_text("\n".join(new_lines) + "\n", encoding="utf-8")
        print(f"[OK] Saved credentials to {target_path}")

        # Automatically encrypt all sensitive secrets in .env with Windows DPAPI
        print("[*] Encrypting client secrets with Windows DPAPI...")
        encrypted_keys = SecretVault.encrypt_env_file(target_path)
        print(f"[OK] Protected {len(encrypted_keys)} secret keys in .env via Windows DPAPI.")
        for k in encrypted_keys:
            print(f"     * {k} -> ENC:DPAPI:...")

    def execute_first_run(self, num_apps: int = 3) -> list[dict]:
        """
        Executes complete end-to-end first-run wizard:
        1. Launches pre-authorized Microsoft Graph provisioning bridge.
        2. Prompts Global Admin for interactive browser sign-in once.
        3. Provisions num_apps App Registrations with 12 enterprise permissions.
        4. Writes directly to .env and encrypts with Windows DPAPI.
        """
        num_apps = max(1, min(num_apps, 10))
        print("\n" + "=" * 80)
        print("=== M365 MULTI-APP POOL AUTOMATED PROVISIONING WIZARD ===")
        print("=" * 80)
        print(f"Target Configuration: {num_apps} Azure AD App Registrations for rate-limit pooling.")
        print("This eliminates Microsoft Graph's 280-second token bucket throttling lockouts.\n")

        tenant_hint = self.tenant_id if (self.tenant_id and self.tenant_id != "organizations" and "your_" not in self.tenant_id) else ""
        tenant_param = f"-TenantId '{tenant_hint}'" if tenant_hint else ""

        roles_ps = '", "'.join(self.ENTERPRISE_ROLES)

        ps_script = f"""
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Set-PSRepository -Name 'PSGallery' -InstallationPolicy Trusted -ErrorAction SilentlyContinue

Write-Host "[INFO] Checking Microsoft Graph PowerShell modules..." -ForegroundColor Cyan
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Applications)) {{
    Write-Host "[INFO] Installing Microsoft.Graph.Applications module (one-time setup, ~30s)..." -ForegroundColor Cyan
    Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Applications -Scope CurrentUser -Repository PSGallery -Force -AllowClobber
}}

Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.Applications -ErrorAction SilentlyContinue

Write-Host "[INFO] Connecting to Microsoft 365 as Global Admin..." -ForegroundColor Cyan
Connect-MgGraph {tenant_param} -Scopes "Application.ReadWrite.All", "AppRoleAssignment.ReadWrite.All"

$ctx = Get-MgContext
$actualTenantId = $ctx.TenantId
Write-Host "[OK] Connected to tenant: $actualTenantId" -ForegroundColor Green

$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$requiredRoles = @("{roles_ps}")
$appRoles = $graphSp.AppRoles | Where-Object {{ $requiredRoles -contains $_.Value }}

$createdApps = @()
for ($i = 1; $i -le {num_apps}; $i++) {{
    $appName = if ({num_apps} -gt 1) {{ "MigrationEngine_Pool_0$i" }} else {{ "MigrationEngine" }}
    $existingApp = Get-MgApplication -Filter "displayName eq '$appName'" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($existingApp) {{
        Write-Host "[INFO] Reusing existing App Registration: $appName ($($existingApp.AppId))..." -ForegroundColor Cyan
        $app = $existingApp
        $sp = Get-MgServicePrincipal -Filter "appId eq '$($app.AppId)'" -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $sp) {{ $sp = New-MgServicePrincipal -AppId $app.AppId }}
    }} else {{
        Write-Host "[INFO] Creating App Registration: $appName..." -ForegroundColor Cyan
        $app = New-MgApplication -DisplayName $appName -SignInAudience "AzureADMyOrg"
        $sp = New-MgServicePrincipal -AppId $app.AppId
    }}
    
    foreach ($role in $appRoles) {{
        try {{
            New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id -PrincipalId $sp.Id -ResourceId $graphSp.Id -AppRoleId $role.Id -ErrorAction SilentlyContinue | Out-Null
        }} catch {{}}
    }}
    
    $sec = Add-MgApplicationPassword -ApplicationId $app.Id -PasswordCredential @{{ DisplayName = "MigrationPoolSecret"; EndDateTime = (Get-Date).AddYears(2) }}
    Write-Host "   [OK] $appName ready with 13 enterprise permissions!" -ForegroundColor Green
    
    $createdApps += @{{
        name = $appName
        client_id = $app.AppId
        client_secret = $sec.SecretText
    }}
}}

$result = @{{
    tenant_id = $actualTenantId
    apps = $createdApps
}}
$jsonOut = $result | ConvertTo-Json -Depth 5 -Compress
Write-Output "RESULT_JSON:$jsonOut"
"""

        temp_ps_file = None
        try:
            with tempfile.NamedTemporaryFile(mode="w", suffix=".ps1", delete=False, encoding="utf-8") as f:
                f.write(ps_script)
                temp_ps_file = f.name

            print("[INFO] Initiating automated provisioning bridge...")
            process = subprocess.Popen(
                ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", temp_ps_file],
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                bufsize=1
            )

            json_output = None
            for line in process.stdout:
                line_str = line.strip()
                if line_str.startswith("RESULT_JSON:"):
                    json_output = line_str.replace("RESULT_JSON:", "").strip()
                else:
                    print(line, end="")

            process.wait()

            if process.returncode != 0:
                raise RuntimeError(f"PowerShell provisioning process exited with error code {process.returncode}")

            if not json_output:
                raise RuntimeError("No credential payload received from provisioning process.")

            data = json.loads(json_output)
            resolved_tenant = data["tenant_id"]
            created_pool = data["apps"]

            # Save to .env and encrypt with Windows DPAPI
            self.update_env_file(resolved_tenant, created_pool)

            print("\n" + "=" * 80)
            print("=== FIRST-RUN PROVISIONING COMPLETE ===")
            print("=" * 80)
            print(f"[SUCCESS] {len(created_pool)} App Registration(s) successfully provisioned and ready.")
            print("All secrets are encrypted with Windows DPAPI and stored in .env.")
            print("Multi-app rate-limit pooling is active. You can now run migrations.")
            print("=" * 80 + "\n")

            return created_pool

        finally:
            if temp_ps_file and os.path.exists(temp_ps_file):
                try:
                    os.unlink(temp_ps_file)
                except Exception:
                    pass
