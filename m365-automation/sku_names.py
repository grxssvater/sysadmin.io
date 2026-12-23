"""Tenant-facing Microsoft 365 SKU names.

Graph and PowerShell expose ``skuPartNumber`` values such as ``ATP_ENTERPRISE``.
The Microsoft 365 admin center presents friendlier product names. Keep this
translation in one project-owned module so reports, logs, and operator-facing
actions use the admin-center vocabulary consistently.
"""

ADMIN_CENTER_SKU_NAMES = {
    "MICROSOFT_365_COPILOT_FOR_BUSINESS": "Microsoft 365 Copilot Business",
    "STANDARDPACK": "Office 365 E1",
    "EXCHANGESTANDARD": "Exchange Online (Plan 1)",
    "INTUNE_A": "Microsoft Intune Plan 1",
    "INTUNE_P2": "Microsoft Intune Plan 2",
    "VISIOCLIENT": "Visio Plan 2",
    "POWER_BI_PRO": "Power BI Pro",
    "WINDOWS_STORE": "Windows Store for Business",
    "ENTERPRISEPACK": "Office 365 E3",
    "FLOW_FREE": "Microsoft Power Automate Free",
    "SPB": "Microsoft 365 Business Premium",
    "POWERAPPS_VIRAL": "Microsoft Power Apps Plan 2 Trial",
    "Microsoft_Teams_Premium": "Microsoft Teams Premium - Legacy",
    "M365_TEAMS_PREMIUM": "Microsoft Teams Premium",
    "Microsoft_Teams_Exploratory_Dept": "Microsoft Teams Exploratory",
    "AAD_PREMIUM_P2": "Microsoft Entra ID P2",
    "O365_BUSINESS_PREMIUM": "Microsoft 365 Business Standard",
    "POWER_BI_STANDARD": "Microsoft Fabric (Free)",
    "Power_Pages_vTrial_for_Makers": "Power Pages vTrial for Makers",
    "O365_BUSINESS_ESSENTIALS": "Microsoft 365 Business Basic",
    "PROJECTPROFESSIONAL": "Planner and Project Plan 3",
    "EXCHANGEENTERPRISE": "Exchange Online (Plan 2)",
    "POWERAPPS_DEV": "Microsoft Power Apps for Developer",
    "ATP_ENTERPRISE": "Microsoft Defender for Office 365 (Plan 1)",
}


def admin_center_sku_name(sku_part_number: str) -> str:
    """Return the admin-center name, or a clearly marked fallback for a new SKU."""
    normalized = str(sku_part_number or "").strip()
    return ADMIN_CENTER_SKU_NAMES.get(normalized, f"Unmapped SKU ({normalized})")
