"""Commercial classification for Microsoft 365 tenant SKU records.

Microsoft Graph exposes subscription quantities but not invoice prices or an
authoritative paid/free flag. These classifications identify Microsoft's
commercial offer type using official product documentation. Paid SKUs still
require invoice or reseller confirmation to prove the tenant's actual charge.
"""

from __future__ import annotations


SKU_COMMERCIAL_CLASSIFICATION = {
    "EXCHANGEENTERPRISE": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/microsoft-365/exchange/compare-microsoft-exchange-online-plans",
    ),
    "O365_BUSINESS_ESSENTIALS": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/microsoft-365/business/compare-all-microsoft-365-business-products",
    ),
    "SPB": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/microsoft-365/business/compare-all-microsoft-365-business-products",
    ),
    "O365_BUSINESS_PREMIUM": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/microsoft-365/business/compare-all-microsoft-365-business-products",
    ),
    "ATP_ENTERPRISE": (
        "Paid",
        "Commercial paid add-on; confirm the tenant charge and reported suspended units from billing records.",
        "https://www.microsoft.com/en-us/security/business/siem-and-xdr/microsoft-defender-office-365",
    ),
    "AAD_PREMIUM_P2": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/security/business/microsoft-entra-pricing",
    ),
    "Microsoft_Teams_Premium": (
        "Paid",
        "Commercial paid add-on; this tenant record uses the legacy SKU name, so confirm its billing line.",
        "https://www.microsoft.com/en-us/microsoft-teams/premium",
    ),
    "ENTERPRISEPACK": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/microsoft-365/enterprise/office-365-plans-and-pricing",
    ),
    "PROJECTPROFESSIONAL": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/microsoft-365/project/compare-microsoft-project-management-software",
    ),
    "POWER_BI_PRO": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/power-platform/products/power-bi/pricing",
    ),
    "VISIOCLIENT": (
        "Paid",
        "Commercial paid product; confirm the tenant charge from the invoice or reseller agreement.",
        "https://www.microsoft.com/en-us/microsoft-365/visio/visio-plans-and-pricing",
    ),
    "POWER_BI_STANDARD": (
        "Free",
        "Microsoft documents this as a free per-user license.",
        "https://learn.microsoft.com/en-us/fabric/enterprise/licenses",
    ),
    "POWERAPPS_DEV": (
        "Free",
        "Microsoft documents the Developer Plan as free and intended for development and test.",
        "https://learn.microsoft.com/en-us/power-platform/admin/pricing-billing-skus",
    ),
    "FLOW_FREE": (
        "Free",
        "Microsoft documents this as a free user license with basic capabilities.",
        "https://learn.microsoft.com/en-us/power-platform/admin/power-automate-licensing/types",
    ),
    "POWERAPPS_VIRAL": (
        "Free trial",
        "Time-limited Power Apps trial; no paid subscription is inferred from this SKU.",
        "https://learn.microsoft.com/en-us/powerapps/maker/signup-for-powerapps",
    ),
    "Microsoft_Teams_Exploratory_Dept": (
        "Free trial",
        "Self-service Teams Exploratory trial; no paid subscription is inferred from this SKU.",
        "https://learn.microsoft.com/en-us/microsoftteams/teams-exploratory",
    ),
    "Power_Pages_vTrial_for_Makers": (
        "Free trial",
        "Time-limited Power Pages trial; no paid subscription is inferred from this SKU.",
        "https://learn.microsoft.com/en-us/power-pages/getting-started/trial-signup",
    ),
    "WINDOWS_STORE": (
        "Legacy retired",
        "The service is retired and the tenant reports zero enabled and assigned units.",
        "https://learn.microsoft.com/en-us/windows/apps/publish/distribute-lob-apps-to-enterprises",
    ),
}


def commercial_classification(sku_part_number: str) -> tuple[str, str, str]:
    """Return classification, basis, and official source for a tenant SKU."""
    normalized = str(sku_part_number or "").strip()
    return SKU_COMMERCIAL_CLASSIFICATION.get(
        normalized,
        (
            "Billing verification required",
            "No maintained commercial classification exists for this SKU; verify it from the tenant invoice.",
            "https://host009.example.invalid/",
        ),
    )
