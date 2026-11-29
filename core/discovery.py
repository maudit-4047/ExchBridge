import requests
from config import Config
from auth.m365_auth import M365Auth

class CloudDiscovery:
    EXCHANGE_PLAN1_SERVICE_PLAN_ID = "9aaf7827-d63c-4b61-89c3-182f06f82e5c"
    EXCHANGE_PLAN2_SERVICE_PLAN_ID = "efb87545-963c-4e0d-99df-69c6916d9eb0"

    def __init__(self, m365_auth: M365Auth):
        self.auth = m365_auth

    def get_all_target_mailboxes(self) -> dict:
        """
        Fetches all provisioned users and shared mailboxes from Microsoft 365 Graph API.
        Returns a dictionary indexed by:
        1. Primary SMTP / UPN (lowercase)
        2. Clean username alias (before @)
        3. Normalized Display Name (lowercase)
        4. Target Object ID (GUID)
        """
        headers = self.auth.get_headers()
        url = f"{Config.GRAPH_API_BASE}/users?$select=id,displayName,userPrincipalName,mail,assignedLicenses&$top=999"
        
        res = requests.get(url, headers=headers)
        if res.status_code != 200:
            raise RuntimeError(f"Failed to fetch M365 tenant users from Graph: {res.text}")

        users_data = res.json().get("value", [])
        
        mailboxes_by_email = {}
        mailboxes_by_name = {}
        mailboxes_by_guid = {}
        mailboxes_by_alias = {}

        for u in users_data:
            user_id = u["id"] # ExternalDirectoryObjectId (Target GUID)
            disp_name = (u.get("displayName") or "").strip()
            mail = (u.get("mail") or "").strip().lower()
            upn = (u.get("userPrincipalName") or "").strip().lower()

            user_obj = {
                "target_guid": user_id,
                "display_name": disp_name,
                "primary_smtp": mail if mail else upn,
                "upn": upn,
                "has_license": len(u.get("assignedLicenses", [])) > 0
            }

            if mail:
                mailboxes_by_email[mail] = user_obj
                alias = mail.split("@")[0]
                mailboxes_by_alias[alias] = user_obj
            if upn:
                mailboxes_by_email[upn] = user_obj
                alias_upn = upn.split("@")[0]
                mailboxes_by_alias[alias_upn] = user_obj

            if disp_name:
                mailboxes_by_name[disp_name.lower()] = user_obj

            mailboxes_by_guid[user_id.lower()] = user_obj

        return {
            "by_email": mailboxes_by_email,
            "by_name": mailboxes_by_name,
            "by_alias": mailboxes_by_alias,
            "by_guid": mailboxes_by_guid
        }

    def match_source_to_target(self, source_email: str, source_display_name: str, 
                               target_guid_hint: str = None, tenant_index: dict = None) -> dict:
        """
        Matches a source on-premises mailbox against the tenant directory.
        Strict verification:
        If neither GUID nor Email nor DisplayName matches a valid M365 object, returns None.
        """
        if not tenant_index:
            tenant_index = self.get_all_target_mailboxes()

        src_email_clean = (source_email or "").strip().lower()
        src_alias = src_email_clean.split("@")[0] if "@" in src_email_clean else src_email_clean
        src_name_clean = (source_display_name or "").strip().lower()

        # 1. Match by explicit target GUID if provided
        if target_guid_hint and target_guid_hint.lower() in tenant_index["by_guid"]:
            return tenant_index["by_guid"][target_guid_hint.lower()]

        # 2. Match by exact Primary SMTP or UPN
        if src_email_clean in tenant_index["by_email"]:
            return tenant_index["by_email"][src_email_clean]

        # 3. Match across domains (e.g. source is @contoso.com, target is @contoso.onmicrosoft.com)
        if src_alias in tenant_index["by_alias"]:
            return tenant_index["by_alias"][src_alias]

        # 4. Match by Display Name (e.g. 'John Doe')
        if src_name_clean and src_name_clean in tenant_index["by_name"]:
            return tenant_index["by_name"][src_name_clean]

        # No match found on target tenant!
        return None

    # Aliases for backward compatibility and batch fast-matching
    build_tenant_index = get_all_target_mailboxes
    match_source_to_target_fast = match_source_to_target

    def verify_target_readiness(self, target_user: str, require_license: bool = False) -> dict:
        """
        Pre-flight mailbox readiness check.
        Probes target mailbox store directly via /mailFolders/inbox.
        Supports both licensed user mailboxes and unlicensed Shared Mailboxes (up to 50 GB).
        Returns dict: {"ready": bool, "licensed": bool, "mailbox_active": bool, "details": str}
        """
        headers = self.auth.get_headers()
        result = {"ready": True, "licensed": True, "mailbox_active": True, "details": "Target mailbox is active and ready."}

        # 1. Primary probe: Check if mailbox store is provisioned and responsive
        try:
            mbx_url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailFolders/inbox"
            mbx_res = requests.get(mbx_url, headers=headers, timeout=10)
            if mbx_res.status_code == 200:
                result["mailbox_active"] = True
                result["ready"] = True
                result["details"] = "Mailbox is provisioned and active in Exchange Online."
                return result
            elif mbx_res.status_code == 404:
                result["mailbox_active"] = False
                result["ready"] = False
                result["details"] = "Mailbox is not provisioned or active in Exchange Online."
            elif mbx_res.status_code not in (200, 401, 403):
                result["details"] = f"Mailbox probe returned HTTP {mbx_res.status_code}."
        except Exception as e:
            result["details"] = f"Mailbox probe error: {e}"

        # 2. Check license assignment only if mailbox is not active or explicitly required
        try:
            lic_url = f"{Config.GRAPH_API_BASE}/users/{target_user}/licenseDetails"
            lic_res = requests.get(lic_url, headers=headers, timeout=10)
            if lic_res.status_code == 200:
                plans = lic_res.json().get("value", [])
                if not plans:
                    result["licensed"] = False
                    if require_license or not result["mailbox_active"]:
                        result["ready"] = False
                        result["details"] = "Target account has no Microsoft 365 licenses assigned (unlicensed and unprovisioned)."
        except Exception:
            pass

        return result

    def get_target_mailbox_quota_profile(self, target_user: str, current_primary_bytes: int = 0) -> dict:
        """
        Inspects the target user's Exchange Online service plan via Microsoft Graph
        to distinguish 100 GB Plan 2 / Enterprise mailboxes from 50 GB Plan 1 / Shared mailboxes.
        Returns dict with quota_gb, soft_cap_gb, hard_cap_gb, and plan_label.
        """
        default_is_100gb = Config.PRIMARY_HARD_CAP_GB >= 50.0
        fallback = {
            "quota_gb": 100.0 if default_is_100gb else 50.0,
            "soft_cap_gb": Config.PRIMARY_MAILBOX_CAP_GB,
            "hard_cap_gb": Config.PRIMARY_HARD_CAP_GB,
            "is_shared": False,
            "plan_label": "Configured (.env fallback)",
        }

        if not Config.AUTO_DETECT_PRIMARY_QUOTA:
            fallback["plan_label"] = "Configured (.env)"
            return fallback

        # If target mailbox already holds >49 GB in Primary, it clearly has a 100 GB license.
        if current_primary_bytes > 49 * (1024 ** 3):
            return {
                "quota_gb": 100.0,
                "soft_cap_gb": min(Config.PRIMARY_MAILBOX_CAP_GB, Config.PLAN2_PRIMARY_SOFT_CAP_GB),
                "hard_cap_gb": Config.PLAN2_PRIMARY_HARD_CAP_GB,
                "is_shared": False,
                "plan_label": "100 GB (Detected >49 GB existing Primary)",
            }

        headers = self.auth.get_headers()
        has_plan2 = False
        has_plan1 = False
        has_storage_50gb_addon = False
        has_any_license = False
        query_succeeded = False

        try:
            url = f"{Config.GRAPH_API_BASE}/users/{target_user}?$select=id,assignedPlans,assignedLicenses"
            res = requests.get(url, headers=headers, timeout=15)
            if res.status_code == 200:
                query_succeeded = True
                data = res.json()
                assigned_licenses = data.get("assignedLicenses") or []
                has_any_license = len(assigned_licenses) > 0
                for plan in data.get("assignedPlans") or []:
                    status = str(plan.get("capabilityStatus") or "").lower()
                    sp_id = str(plan.get("servicePlanId") or "").lower()
                    service = str(plan.get("service") or "").lower()
                    if status != "enabled":
                        continue
                    if sp_id == self.EXCHANGE_PLAN2_SERVICE_PLAN_ID:
                        has_plan2 = True
                        break
                    if sp_id == self.EXCHANGE_PLAN1_SERVICE_PLAN_ID or service == "exchange":
                        has_plan1 = True
        except Exception:
            pass

        # Query /licenseDetails when Plan 2 wasn't matched so Business Standard/Basic/Premium
        # (+50 GB EXCHANGE_STORAGE_50GB add-on = 100 GB primary quota) can be inspected by name.
        if not has_plan2 and (not query_succeeded or has_any_license):
            try:
                lic_res = requests.get(f"{Config.GRAPH_API_BASE}/users/{target_user}/licenseDetails", headers=headers, timeout=15)
                if lic_res.status_code == 200:
                    query_succeeded = True
                    skus = lic_res.json().get("value") or []
                    if skus:
                        has_any_license = True
                    for sku in skus:
                        sku_part = str(sku.get("skuPartNumber") or "").upper()
                        for sp in sku.get("servicePlans") or []:
                            sp_id = str(sp.get("servicePlanId") or "").lower()
                            sp_name = str(sp.get("servicePlanName") or "").upper()
                            prov = str(sp.get("provisioningStatus") or "").lower()
                            if prov not in ("success", "pendinginput", ""):
                                continue
                            if sp_id == self.EXCHANGE_PLAN2_SERVICE_PLAN_ID or "EXCHANGE_S_ENTERPRISE" in sp_name:
                                has_plan2 = True
                                break
                            if "EXCHANGE_STORAGE_50GB" in sp_name:
                                has_storage_50gb_addon = True
                            if sp_id == self.EXCHANGE_PLAN1_SERVICE_PLAN_ID or "EXCHANGE_S_STANDARD" in sp_name or "BPOS_S_STANDARD" in sp_name:
                                has_plan1 = True
                        if not has_plan2 and any(tag in sku_part for tag in ("EXCHANGEENTERPRISE", "SPE_E3", "SPE_E5", "ENTERPRISEPACK", "ENTERPRISEPREMIUM")):
                            has_plan2 = True
                        if has_plan2:
                            break
            except Exception:
                pass

        if not query_succeeded:
            return fallback

        if has_plan2 or (has_storage_50gb_addon and (has_plan1 or has_any_license)):
            return {
                "quota_gb": 100.0,
                "soft_cap_gb": min(Config.PRIMARY_MAILBOX_CAP_GB, Config.PLAN2_PRIMARY_SOFT_CAP_GB),
                "hard_cap_gb": Config.PLAN2_PRIMARY_HARD_CAP_GB,
                "is_shared": False,
                "plan_label": "100 GB (Plan 2 / Enterprise)" if has_plan2 else "100 GB (Business + EXCHANGE_STORAGE_50GB)",
            }

        if not (has_plan1 or has_any_license):
            return {
                "quota_gb": 50.0,
                "soft_cap_gb": 50.0,
                "hard_cap_gb": 50.0,
                "is_shared": True,
                "plan_label": "50 GB (Shared Mailbox - Primary Only)",
            }

        return {
            "quota_gb": 50.0,
            "soft_cap_gb": min(Config.PRIMARY_MAILBOX_CAP_GB, Config.PLAN1_PRIMARY_SOFT_CAP_GB),
            "hard_cap_gb": Config.PLAN1_PRIMARY_HARD_CAP_GB,
            "is_shared": False,
            "plan_label": "50 GB (Plan 1 / Standard)",
        }

